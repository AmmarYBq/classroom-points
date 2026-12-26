using System;
using System.IO;
using System.IO.Ports;
using System.Text;
using System.Text.RegularExpressions;
using System.Drawing;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.Globalization;
using System.Diagnostics;
using System.Collections.Generic;

namespace ClassroomScan {
public static class Program {
    public static void Run(string folder) {
        bool created;
        using (var mutex = new System.Threading.Mutex(true, "Local\\ClassroomScanPoints", out created)) {
            if (!created) { MessageBox.Show("Classroom Scan is already running. Use its existing window."); return; }
            try {
                Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
                Application.ThreadException+=delegate(object s,System.Threading.ThreadExceptionEventArgs e) {
                    try {
                        string dir=Path.Combine(folder,"Data");Directory.CreateDirectory(dir);
                        File.AppendAllText(Path.Combine(dir,"error-log.txt"),"["+DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss",CultureInfo.InvariantCulture)+"] "+e.Exception+"\r\n\r\n",Encoding.UTF8);
                    } catch {}
                    MessageBox.Show(e.Exception.Message+"\r\n\r\nDetails were saved to Data\\error-log.txt.","Classroom Points error",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                };
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new ScanForm(folder));
            } finally { mutex.ReleaseMutex(); }
        }
    }
}

public partial class ScanForm : Form {
    // Student/card numbers match the sheet's 60 student rows (10-69).
    const int MaxStudent=60;
    [DllImport("user32.dll", SetLastError=true)] static extern bool RegisterHotKey(IntPtr h, int id, uint modifiers, uint key);
    [DllImport("user32.dll")] static extern bool UnregisterHotKey(IntPtr h, int id);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int message, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);

    readonly string folder;
    readonly string dataFolder;
    dynamic excel;
    dynamic book;
    string connectedPath;
    readonly ComboBox books = new ComboBox();
    readonly NumericUpDown number = new NumericUpDown();
    readonly ToggleSwitch armed = new ToggleSwitch();
    readonly Label status = new Label();
    readonly Label selection = new Label();
    readonly TextBox history = new TextBox();
    readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
    DateTime nextPreview = DateTime.MinValue;
    bool busy;
    bool hotkeyReady;
    readonly Random studentRandom=new Random();
    const string BoardSheet="لوحة الصدارة";
    // Undo history for this connected session, newest last.
    const int MaxUndo=30;
    readonly List<Change> undoStack=new List<Change>();
    // + / − pressed while Excel is still saving the previous point wait here and are applied in order.
    struct PendingScore { public int Id,Delta; public string Source; }
    readonly Queue<PendingScore> pendingScores=new Queue<PendingScore>();
    HelperSettings settings;
    readonly ComboBox ports = new ComboBox();
    readonly TextBox baud = new TextBox();
    readonly Button serialButton = new RoundButton();
    readonly ToggleSwitch serialEnabled = new ToggleSwitch();
    SerialPort serial;
    string serialBuffer = "";
    bool dropSerialLine;
    string lastToken;
    DateTime lastTokenAt = DateTime.MinValue;
    readonly Dictionary<string,int> mappings = new Dictionary<string,int>(StringComparer.Ordinal);
    readonly TextBox uid = new TextBox();
    readonly Label readerStatus = new Label();

    class Change {
        public string Ability; // the ability this point gave the student, if abilities mode gave one
        // Set when this entry is not a point but an ability that was used (/ / /). Undo gives it back.
        // Such an entry has no cell; only Sheet, Student and Number are filled in.
        public Ability UsedAbility;
        public string Sheet, Cell, Student, Week;
        public int Number;
        public object Before;
        public double After;
    }
    // An open workbook in the list: shown by its file name (with its folder when two have the same name);
    // the full path or address is the tooltip.
    class BookChoice {
        public string Path,Display;
        public override string ToString() { return Display ?? Path; }
    }

    public ScanForm(string root) {
        folder = Path.GetFullPath(root);
        dataFolder = PrepareDataFolder(folder);
        settings=new HelperSettings(dataFolder);
        sounds=new ClassroomSounds(dataFolder);
        LoadBannerSettings();
        InitializeUi();
        if(settings.LoadWarning!=null) Report(settings.LoadWarning);
        if(bannerWarning!=null) Report(bannerWarning);
        if(sounds.LoadWarning!=null) Report(sounds.LoadWarning);
        LoadMappings();
        timer.Interval=100; timer.Tick += delegate { TickWork(); }; timer.Start();
        Shown += delegate {
            hotkeyReady=RegisterHotKey(Handle, 101, 0x4003, (uint)Keys.F8);
            bool undoKey=RegisterHotKey(Handle, 102, 0x4003, (uint)Keys.F9);
            bool minusKey=RegisterHotKey(Handle, 103, 0x4003, (uint)Keys.F7);
            bool randomKey=RegisterHotKey(Handle, 104, 0x4003, (uint)Keys.F6);
            bool boardKey=RegisterHotKey(Handle, 105, 0x4003, (uint)Keys.F10);
            bool leagueKey=RegisterHotKey(Handle, 106, 0x4003, (uint)Keys.F11);
            RefreshBooks(); FindPorts();
            if (!hotkeyReady || !undoKey || !minusKey || !randomKey || !boardKey || !leagueKey) Report("A shortcut is already in use. The on-screen buttons still work.");
            RestoreNumpad();
            AutoConnect();
        };
        FormClosed += delegate {
            timer.Stop(); UnregisterHotKey(Handle,101); UnregisterHotKey(Handle,102); UnregisterHotKey(Handle,103);
            UnregisterHotKey(Handle,104); UnregisterHotKey(Handle,105); UnregisterHotKey(Handle,106); UnregisterNumpad();
            if(pcsc!=null) pcsc.Dispose();
            sounds.Dispose();
            if(pointBanner!=null) pointBanner.Dispose();
            if(rankShift!=null) rankShift.Dispose();
            slashTimer.Dispose();
            FlushHeld(true); // a held-ability change from the last moment is saved before closing, and waited for
            heldSaveTimer.Dispose();
            violationTimeout.Dispose();violationsRetry.Dispose();if(violationIndicator!=null)violationIndicator.Dispose();
            if(violationsPending.Count>0)FlushViolations(); // one last try; anything still waiting stays in pending.json for next time
            if(abilityStrip!=null) abilityStrip.Dispose();
            if(abilityCard!=null) abilityCard.Dispose();
            if(leaderboard!=null) leaderboard.Dispose();
            if(serial!=null) { try {serial.Dispose();} catch {} }
            // Excel belongs to the user. Never close the workbook or call Excel.Quit().
            book=null; excel=null;
        };
    }

    static string PrepareDataFolder(string root) {
        string destination=Path.Combine(root,"Data");
        try {
            // A new installation starts empty. Existing portable data is preserved.
            Directory.CreateDirectory(destination);
            string probe=Path.Combine(destination,".write-check-"+Guid.NewGuid().ToString("N"));
            using(var stream=new FileStream(probe,FileMode.CreateNew,FileAccess.Write,FileShare.None,1,FileOptions.DeleteOnClose)) {stream.WriteByte(0);}
            return destination;
        } catch(Exception e) {
            throw new IOException("Cannot prepare the program's Data folder. Extract the whole program into a writable folder, such as Documents, then run Start.cmd again. Existing data was not overwritten. Details: "+e.Message,e);
        }
    }

    protected override void WndProc(ref Message m) {
        if(m.Msg==0x0312) {
            int id=m.WParam.ToInt32();
            if(HandleNumpadHotkey(id)) return;
            if(id==101) AddPoint((int)number.Value,"Fullscreen shortcut");
            if(id==102) Undo();
            if(id==103) ChangePoints((int)number.Value,-1,"Keyboard deduction");
            if(id==104) ChooseRandomStudent();
            if(id==105) ToggleLeaderboard();
            if(id==106) ToggleLeague();
            return;
        }
        base.WndProc(ref m);
    }
    void RefreshBooks() {
        try {
            dynamic app=Marshal.GetActiveObject("Excel.Application");
            books.Items.Clear();
            var found=new List<BookChoice>();
            for(int i=1;i<=(int)app.Workbooks.Count;i++) {
                dynamic wb=app.Workbooks[i];
                string full=(string)wb.FullName;
                found.Add(new BookChoice { Path=full, Display=BookName(full) });
            }
            foreach(BookChoice b in found) {
                int same=0;foreach(BookChoice o in found)if(String.Equals(o.Display,b.Display,StringComparison.OrdinalIgnoreCase))same++;
                if(same>1) {
                    int cut=Math.Max(b.Path.LastIndexOf('/'),b.Path.LastIndexOf('\\'));
                    string folder=cut>0?b.Path.Substring(0,cut):"";
                    b.Display=b.Display+"   —   "+(folder==""?b.Path:BookName(folder));
                }
            }
            foreach(BookChoice b in found){b.Display=Bidi(b.Display);books.Items.Add(b);}
            if(books.Items.Count>0) books.SelectedIndex=0;
            Report("Select the workbook to receive points, then click Connect.");
        } catch { Report("No open Excel workbook found. Open your workbook in desktop Excel, then click Refresh."); }
    }
    void ConnectSelected() {
        try {
            if(books.SelectedItem==null) throw new Exception("Select an open workbook first.");
            string path=((BookChoice)books.SelectedItem).Path;
            dynamic app=Marshal.GetActiveObject("Excel.Application");
            for(int i=1;i<=(int)app.Workbooks.Count;i++) {
                dynamic wb=app.Workbooks[i];
                if(String.Equals((string)wb.FullName,path,StringComparison.OrdinalIgnoreCase)) { ConnectBook(app,wb); return; }
            }
            throw new Exception("Workbook no longer found. Refresh the list.");
        } catch(Exception e) { Fail("Connection failed: "+e.Message); }
    }
    void ConnectBook(dynamic app,dynamic wb) {
        armed.Checked=false;
        if((bool)wb.ReadOnly) throw new Exception("Workbook is read-only. Open a writable local copy.");
        if(String.IsNullOrEmpty((string)wb.Path)) throw new Exception("Save the workbook before connecting.");
        dynamic board=wb.Worksheets["لوحة الصدارة"];
        string cls=Convert.ToString(RangeOf((object)board,"B4").Value2);
        string week=Convert.ToString(RangeOf((object)board,"F4").Value2);
        string backup=Path.Combine(dataFolder,"Backup-"+DateTime.Now.ToString("yyyyMMdd-HHmmss-fff")+Path.GetExtension((string)wb.FullName));
        wb.SaveCopyAs(backup);
        PruneBackups(5);
        excel=app; book=wb; connectedPath=(string)wb.FullName; undoStack.Clear(); pendingScores.Clear();
        selection.Text="Connected: "+connectedPath+Environment.NewLine+"Current selection: "+cls+" / "+week;
        LoadSelectors();
        // Automatic week: set again for this connection by the next tick, after the messages below.
        autoWeekSunday=DateTime.MinValue; autoWeekProblem=""; nextPreview=DateTime.MinValue;
        try { settings.Set("workbook",connectedPath); } catch {}
        Report("Workbook connected. A backup was saved. Turn on scoring when ready.");
        RefreshPreview();
    }
    // Keeps the newest backups only. Names start with a sortable timestamp, so name order is age order.
    void PruneBackups(int keep) {
        try {
            string[] files=Directory.GetFiles(dataFolder,"Backup-*");
            Array.Sort(files,StringComparer.Ordinal);
            for(int i=0;i<files.Length-keep;i++) {
                try { File.Delete(files[i]); }
                catch(Exception e) { Report("Old backup could not be deleted ("+Path.GetFileName(files[i])+"): "+e.Message); }
            }
        } catch(Exception e) { Report("Old backups were not cleaned up: "+e.Message); }
    }
    static string Normal(object value) {
        string s=Convert.ToString(value,CultureInfo.InvariantCulture)??"";
        // This runs for every cell that is read, well over a thousand times per point. Nearly all cells are
        // already clean (a number, or a name with single spaces), and for those the rules below change nothing.
        if(AlreadyNormal(s)) return s;
        var b=new StringBuilder();
        foreach(char ch in s) {
            if(Char.GetUnicodeCategory(ch)==UnicodeCategory.Format) continue;
            if(ch>='٠' && ch<='٩') b.Append((char)('0'+ch-'٠'));
            else if(ch>='۰' && ch<='۹') b.Append((char)('0'+ch-'۰'));
            else b.Append(ch);
        }
        return Regex.Replace(b.ToString(),@"\s+"," ").Trim();
    }
    // True only when Normal would return the text unchanged: no format marks, no Arabic-Indic digits, and no
    // white space except single ordinary spaces between other characters. Anything else, or any doubt,
    // returns false and takes the full path above.
    static bool AlreadyNormal(string s) {
        bool space=true; // the previous character was a space (or this is the start)
        for(int i=0;i<s.Length;i++) {
            char ch=s[i];
            if(ch==' ') { if(space) return false; space=true; continue; }
            space=false;
            if(ch>' ' && ch<(char)127) continue; // printable ASCII
            if(ch<' ' || ch==(char)127 || (ch>='٠' && ch<='٩') || (ch>='۰' && ch<='۹') || Char.IsWhiteSpace(ch)) return false;
            switch(Char.GetUnicodeCategory(ch)) {
                case UnicodeCategory.Format: case UnicodeCategory.Control: case UnicodeCategory.SpaceSeparator:
                case UnicodeCategory.LineSeparator: case UnicodeCategory.ParagraphSeparator: return false;
            }
        }
        return !space || s.Length==0;
    }
    static bool Numeric(object value,out double d) {
        d=0;
        if(value==null || value is bool || value is ErrorWrapper) return false;
        return Double.TryParse(Normal(value),NumberStyles.Float,CultureInfo.InvariantCulture,out d) && !Double.IsNaN(d) && !Double.IsInfinity(d);
    }
    // Looking up a process name makes Windows list every running process, and it is asked twice per point
    // (before and after the save), nearly always for the same PowerPoint window. The last answer is kept.
    IntPtr namedWindow; uint namedProcess; string namedAs;
    string ForegroundName(IntPtr window) {
        try {
            uint id; GetWindowThreadProcessId(window,out id);
            if(namedAs!=null && window==namedWindow && id==namedProcess) return namedAs;
            string name;
            using(Process process=Process.GetProcessById((int)id)) name=process.ProcessName;
            namedWindow=window; namedProcess=id; namedAs=name;
            return name;
        }
        catch { return "unknown"; }
    }
    void CheckBook() {
        if(book==null) throw new Exception("Connect a workbook first.");
        if(!String.Equals((string)book.FullName,connectedPath,StringComparison.OrdinalIgnoreCase)) throw new Exception("Workbook path changed. Reconnect it.");
        if((bool)book.ReadOnly) throw new Exception("Workbook is read-only.");
        if(!(bool)excel.Ready) throw new Exception("Excel is busy or a cell is being edited. Finish editing before retrying.");
    }
    void ChooseRandomStudent() {
        if(busy)return;
        busy=true;
        IntPtr foreground=GetForegroundWindow();
        try {
            CheckBook();
            Roster roster=ReadRoster();
            string cls=roster.Class;
            // Eligible: a name and a unique number from 1 to 60.
            var eligible=new List<int>();var names=new Dictionary<int,string>();var points=new Dictionary<int,double>();
            foreach(Student s in roster.Students){eligible.Add(s.Id);names[s.Id]=s.Name;points[s.Id]=roster.Points(s);}
            if(eligible.Count==0)throw new Exception("This class has no students with a unique number from 1 to "+MaxStudent+" and a name.");
            string progress;
            int chosenIndex=PickIndex(cls,eligible,names,points,out progress);
            int chosen=eligible[chosenIndex];
            // Nothing was written, so the previews below (changing the number raises one too) reuse the roster's read.
            recent=roster.Source;
            try { number.Value=chosen; RefreshPreview(); }
            finally { recent=null; }
            Report("RANDOM PICK | "+cls+" | #"+chosen+" "+names[chosen]+(progress==""?"":" | "+progress)+" | No points changed. Ready for +1 or -1.");
            // The pick is final here; the banner's spin only reveals it.
            var pickIds=eligible.ToArray();var pickNames=new string[pickIds.Length];
            for(int i=0;i<pickIds.Length;i++)pickNames[i]=names[pickIds[i]];
            ShowRandomStudentBanner(pickNames,pickIds,chosenIndex,cls,foreground);
        } catch(Exception e) {Fail("Random selection stopped: "+e.Message);}
        finally {busy=false;}
    }
    void AddPoint(int id,string source) { ChangePoints(id,1,source); }
    void ChangePoints(int id,int delta,string source) {
        if(busy) {
            // Excel is still saving the previous change: keep this one and apply it next (see TickWork).
            if(pendingScores.Count<20) pendingScores.Enqueue(new PendingScore { Id=id, Delta=delta, Source=source });
            return;
        }
        if(!armed.Checked) { pendingScores.Clear(); Fail("Scoring is paused. Enable scoring in the helper."); return; }
        busy=true;
        bool writeAttempted=false;
        IntPtr beforeWindow=GetForegroundWindow();
        string beforeApp=ForegroundName(beforeWindow);
        try {
            CheckBook();
            if(delta!=1 && delta!=-1) throw new Exception("Point change must be +1 or -1.");
            if(id<1 || id>MaxStudent) throw new Exception("Card number must be from 1 to "+MaxStudent+".");
            if(AutoWeekDue) ApplyAutoWeek(); // a new week may have just started: never score into the old one
            dynamic board=book.Worksheets["لوحة الصدارة"];
            object rawClass, rawWeek; ReadChoice(board,out rawClass,out rawWeek);
            string cls=Convert.ToString(rawClass);
            string week=Normal(rawWeek);
            if(String.IsNullOrWhiteSpace(cls)) throw new Exception("Choose a class in leaderboard B4.");
            dynamic sheet=book.Worksheets[cls];
            object[,] headers=(object[,])RangeOf((object)sheet,"E9:X9").Value2;
            int column=0, weekMatches=0;
            for(int c=1;c<=20;c++) if(Normal(headers[1,c])==week && week!="") { column=c+4; weekMatches++; }
            if(weekMatches!=1) throw new Exception("Choose one week (1-20) in leaderboard F4. Total cannot receive points.");
            object[,] students=(object[,])RangeOf((object)sheet,"A10:B69").Value2;
            int row=0, matches=0; string student="";
            for(int r=1;r<=60;r++) {
                double n;
                if(Numeric(students[r,1],out n) && n==id) { matches++; row=r+9; student=Convert.ToString(students[r,2]); }
            }
            if(matches!=1 || String.IsNullOrWhiteSpace(student)) throw new Exception("Student number "+id+" is missing, duplicated, or has no name in class "+cls+".");
            dynamic target=sheet.Cells[row,column];
            if((bool)target.HasFormula) throw new Exception("The points cell contains a formula; it was not overwritten.");
            if((bool)sheet.ProtectContents && (bool)target.Locked) throw new Exception("The points cell is protected.");
            object old=target.Value2;
            bool blank=old==null || (old is string && (string)old=="");
            double previous=0;
            if(!blank && !Numeric(old,out previous)) throw new Exception("The points cell is not numeric.");
            double next=ScoringRules.NextScore(previous,delta);
            ReadChoice(board,out rawClass,out rawWeek);
            if(Convert.ToString(rawClass)!=cls || Normal(rawWeek)!=week) throw new Exception("The class or week changed. Retry the scan.");
            var change=new Change { Sheet=cls, Cell=((char)('A'+column-1)).ToString()+row, Student=student, Week=week, Number=id, Before=old, After=next };
            undoStack.Add(change);
            if(undoStack.Count>MaxUndo) undoStack.RemoveAt(0);
            writeAttempted=true;
            target.Value2=next;
            double readback;
            if(!Numeric(target.Value2,out readback) || readback!=next) throw new Exception("Excel read-back did not match the new score.");
            excel.Calculate();
            book.Save();
            if(!(bool)book.Saved) throw new Exception("Excel did not confirm the workbook was saved.");
            if(!Numeric(target.Value2,out readback) || readback!=next) throw new Exception("The score changed during recalculation or save; inspect Excel.");
            IntPtr afterWindow=GetForegroundWindow();
            string afterApp=ForegroundName(afterWindow);
            // One read of the class sheet after the save serves the rank check, the preview and the leaderboard.
            // If it fails, each of them reads for itself and reports as it always did.
            ClassRead after=null;
            try { after=ReadClass(); } catch {}
            RankRise rise=ReadRankRise(cls,id,previous,next,after);
            string badge=rise!=null && settings.GetBool("rank-badge",true)?rise.Badge:null;
            string outcome="SAVED "+(delta>0?"+1":"-1")+" | "+cls+" | "+week+" | #"+id+" "+student+" | "+change.Cell+": "+(blank?"blank":previous.ToString(CultureInfo.InvariantCulture))+" -> "+next+(badge==null?"":" | "+badge);
            Report(outcome);
            history.AppendText("  Foreground: "+beforeApp+" -> "+afterApp+"; same window: "+(beforeWindow==afterWindow)+Environment.NewLine);
            selection.Text="Connected: "+connectedPath+Environment.NewLine+"Last scored selection: "+cls+" / "+week;
            Audit(source,change,"SAVED",beforeApp,afterApp,beforeWindow==afterWindow);
            RefreshPreview(after);
            PlayCue(delta>0?"add":"deduct");
            ShowPointBanner(change,delta,next,false,beforeWindow,badge);
            RefreshLeaderboard(student,cls,after);
            ShowRankShift(rise,beforeWindow);
            if(delta>0) RollAbility(change,beforeWindow); // abilities mode; does nothing when it is off
        } catch(Exception e) {
            pendingScores.Clear();
            if(writeAttempted) armed.Checked=false;
            Fail((writeAttempted?"Could not confirm save. Scoring PAUSED; inspect Excel before retrying. ":"No score changed. ")+e.Message);
        } finally { busy=false; }
    }
    // Undoes the newest remaining change of this session; press again to step further back (up to MaxUndo).
    void Undo() {
        if(busy) return;
        busy=true;
        bool attempted=false;
        try {
            // An ability that was used is given back without asking Excel anything.
            if(undoStack.Count>0 && undoStack[undoStack.Count-1].UsedAbility!=null) {
                Change used=undoStack[undoStack.Count-1];
                undoStack.RemoveAt(undoStack.Count-1);
                UndoAbilityUse(used);
                return;
            }
            CheckBook();
            if(undoStack.Count==0) throw new Exception("There is no score change to undo in this session.");
            Change last=undoStack[undoStack.Count-1];
            dynamic sheet=book.Worksheets[last.Sheet];
            dynamic target=RangeOf((object)sheet,last.Cell);
            object now=target.Value2;
            double current=0;
            string stale=null;
            if((bool)target.HasFormula || !Numeric(now,out current) || current!=last.After)
                stale=Normal(now)==Normal(last.Before)?"That change was never written to Excel, so there was nothing to undo for it.":"The cell changed since that point was saved, so it was left as it is.";
            else {
                int row=(int)target.Row;
                object rowNumber=sheet.Cells[row,1].Value2, rowName=sheet.Cells[row,2].Value2;
                double id;
                if(!Numeric(rowNumber,out id) || id!=last.Number || Convert.ToString(rowName)!=last.Student) stale="The student row changed, so that point was left as it is. Check the workbook manually.";
            }
            if(stale!=null) {
                // This change can never be undone safely; drop it so earlier changes stay reachable.
                undoStack.RemoveAt(undoStack.Count-1);
                throw new Exception(stale+(undoStack.Count>0?" Press Undo again for the change before it.":""));
            }
            attempted=true;
            if(last.Before==null || (last.Before is string && (string)last.Before=="")) target.ClearContents();
            else target.Value2=last.Before;
            excel.Calculate(); book.Save();
            object restoredValue=target.Value2;
            if(!(bool)book.Saved || Normal(restoredValue)!=Normal(last.Before)) throw new Exception("Could not verify the restored value and save.");
            undoStack.RemoveAt(undoStack.Count-1);
            Audit("Undo",last,"UNDONE","","",false);
            double restored; if(!Numeric(last.Before,out restored))restored=0;
            Report("UNDONE | "+last.Sheet+"!"+last.Cell+" | #"+last.Number+" "+last.Student+" restored to "+(last.Before==null?"blank":Convert.ToString(last.Before,CultureInfo.InvariantCulture))+" | "+(undoStack.Count==0?"nothing more to undo":undoStack.Count+" more can be undone"));
            RevokeAbility(last);
            ShowPointBanner(last,restored-last.After,restored,true,GetForegroundWindow());
            ClassRead after=null;
            try { after=ReadClass(); } catch {}
            RefreshLeaderboard(last.Student,last.Sheet,after);
            RefreshPreview(after); PlayCue("undo");
        } catch(Exception e) {
            pendingScores.Clear();
            if(attempted) armed.Checked=false;
            Fail((attempted?"Undo could not be confirmed; scoring paused. Inspect Excel. ":"Undo stopped. ")+e.Message);
        } finally { busy=false; }
    }
    void TickWork() {
        PollSerial();
        PollPcsc();
        if(!busy && (numpadPendingId>0 || numpadPreviewPending)) ApplyNumpadPending();
        if(!busy && abilityUsePending) { abilityUsePending=false; UseAbility(); }
        if(!busy && pendingScores.Count>0) { PendingScore next=pendingScores.Dequeue(); ChangePoints(next.Id,next.Delta,next.Source); }
        if(!busy && DateTime.UtcNow>=nextPreview) {
            nextPreview=DateTime.UtcNow.AddSeconds(1);
            AutoWeekTick();
            RefreshPreview();
        }
    }
    void FindPorts() {
        ports.Items.Clear(); ports.Items.AddRange(SerialPort.GetPortNames());
        if(ports.Items.Count>0) ports.SelectedIndex=0;
    }
    void ToggleSerial() {
        try {
            if(serial!=null) { serial.Dispose(); serial=null; serialButton.Text="Connect reader"; serialEnabled.Checked=false; readerStatus.Text="Reader disconnected."; return; }
            if(ports.SelectedItem==null) throw new Exception("Choose a COM port.");
            int speed;
            if(!Int32.TryParse(baud.Text,out speed) || speed<300 || speed>115200) throw new Exception("Enter the baud rate specified by the reader (300-115200).");
            if(pcsc!=null) throw new Exception("Disconnect the NFC reader first.");
            var port=new SerialPort(ports.SelectedItem.ToString(),speed,Parity.None,8,StopBits.One);
            try { port.Encoding=Encoding.ASCII; port.Handshake=Handshake.None; port.ReadTimeout=500; port.WriteTimeout=1000; port.Open(); port.DiscardInBuffer(); serial=port; }
            catch { port.Dispose(); throw; }
            serialBuffer=""; dropSerialLine=false; serialButton.Text="Disconnect reader";
            readerStatus.Text="Connected. Scans are observed; enable Accept reader scans to add points.";
        } catch(Exception e) { Fail("Reader: "+e.Message); }
    }
    void PollSerial() {
        if(serial==null || !serial.IsOpen || busy) return;
        try {
            string received=serial.ReadExisting();
            foreach(char c in received) {
                if(c=='\r' || c=='\n') {
                    string token=serialBuffer.Trim(); serialBuffer="";
                    if(dropSerialLine) {dropSerialLine=false; continue;}
                    if(token!="") AcceptToken(token,"Serial reader",true);
                } else if(!dropSerialLine) {
                    if(serialBuffer.Length>=128) { serialBuffer=""; dropSerialLine=true; Fail("Reader line too long; ignored."); }
                    else serialBuffer+=c;
                }
            }
        } catch(Exception e) { serialEnabled.Checked=false; Fail("Reader disconnected or unreadable: "+e.Message); try {serial.Dispose();} catch {} serial=null; serialButton.Text="Connect reader"; }
    }
    void AcceptToken(string token,string source,bool filterRepeats) {
        uid.Text=token;
        readerStatus.Text="Last reader value: "+token;
        if(!serialEnabled.Checked || !armed.Checked) return;
        // A reader should emit one record per presentation. This also ignores rapid duplicate records.
        if(filterRepeats && token==lastToken && (DateTime.UtcNow-lastTokenAt).TotalMilliseconds<1500) { lastTokenAt=DateTime.UtcNow; return; }
        lastToken=token; lastTokenAt=DateTime.UtcNow;
        int id;
        if(!mappings.TryGetValue(token,out id)) {
            string direct=Normal(token);
            if(!Regex.IsMatch(direct,@"^[0-9]{1,2}$") || !Int32.TryParse(direct,out id) || id<1 || id>MaxStudent) {
                Fail("Unknown card ID. Disable reader scoring, map this ID to a number, then re-enable it."); return;
            }
        }
        AddPoint(id,source);
    }
    void MapCard() {
        try {
            if(serialEnabled.Checked) throw new Exception("Disable Accept reader scans before enrolling a card.");
            string token=uid.Text.Trim();
            if(token.Length==0 || token.Length>128 || token.IndexOfAny(new char[]{'\t','\r','\n'})>=0) throw new Exception("Scan a card or enter its ID first.");
            if(mappingsUnread && !LoadMappings()) throw new Exception("cards.tsv could not be read, so it was left unchanged to keep the saved cards. Close any program using it and try again.");
            var updated=new Dictionary<string,int>(mappings,StringComparer.Ordinal);
            updated[token]=(int)mappingNumber.Value;
            var lines=new List<string>(); foreach(var pair in updated) lines.Add(pair.Key+"\t"+pair.Value);
            string mappingPath=Path.Combine(dataFolder,"cards.tsv");
            string tempPath=mappingPath+".tmp";
            File.WriteAllLines(tempPath,lines.ToArray(),new UTF8Encoding(true));
            if(File.Exists(mappingPath)) File.Replace(tempPath,mappingPath,null);
            else File.Move(tempPath,mappingPath);
            mappings[token]=(int)mappingNumber.Value;
            Report("Mapped card ID "+token+" to number "+mappingNumber.Value+" for all classes.");
        } catch(Exception e) { Fail("Mapping: "+e.Message); }
    }
    // True while cards.tsv exists but could not be read; MapCard then refuses to overwrite it.
    bool mappingsUnread;
    bool LoadMappings() {
        string path=Path.Combine(dataFolder,"cards.tsv");
        try {
            if(!File.Exists(path)) { mappingsUnread=false; return true; }
            string[] lines=File.ReadAllLines(path);
            foreach(string line in lines) { string[] p=line.Split('\t'); int n; if(p.Length==2 && Int32.TryParse(p[1],out n) && n>=1 && n<=MaxStudent) mappings[p[0]]=n; }
            mappingsUnread=false;
            return true;
        } catch(Exception e) {
            mappingsUnread=true;
            Report("Card list (Data\\cards.tsv) could not be read: "+e.Message+" Cards will not be recognized until it can be read; close any program using it and restart.");
            return false;
        }
    }
    static string Csv(object value) { return "\""+Convert.ToString(value,CultureInfo.InvariantCulture).Replace("\"","\"\"")+"\""; }
    void Audit(string source,Change change,string result,string before,string after,bool same) {
        try {
            string path=Path.Combine(dataFolder,"scan-log.csv");
            if(!File.Exists(path)) File.AppendAllText(path,"Timestamp,Workbook,Source,Result,Class,Week,Card,Student,Cell,Before,After,ForegroundBefore,ForegroundAfter,SameWindow\r\n",new UTF8Encoding(true));
            object[] fields={DateTimeOffset.Now.ToString("o"),connectedPath,source,result,change.Sheet,change.Week,change.Number,change.Student,change.Cell,change.Before,change.After,before,after,same};
            string[] cells=new string[fields.Length]; for(int i=0;i<fields.Length;i++) cells[i]=Csv(fields[i]);
            File.AppendAllText(path,String.Join(",",cells)+"\r\n",new UTF8Encoding(true));
        } catch(Exception e) { Report("Excel change succeeded, but the local log could not be written: "+e.Message); }
    }
    void Report(string message) {
        message=Bidi(message);
        status.ForeColor=Ink;
        status.Text=message;
        history.AppendText(DateTime.Now.ToString("HH:mm:ss")+" "+message+Environment.NewLine);
    }
    // For display only. Arabic inside an English line (a class such as 2ع1, a week, a name) is shown as one
    // right-to-left piece, the way Excel shows it, instead of being mixed with the numbers and brackets
    // around it ("Held in 2ع1 (3)" was shown as "Held in 3) 1ع2)"). Text without Arabic is unchanged.
    static readonly Regex ArabicRun=new Regex(@"[0-9]*[؀-ۿ](?:[؀-ۿ 0-9]*[؀-ۿ0-9])?",RegexOptions.CultureInvariant);
    internal static string Bidi(string text) {
        if(String.IsNullOrEmpty(text))return text;
        bool arabic=false;
        foreach(char c in text)if(c>='؀' && c<='ۿ'){arabic=true;break;}
        if(!arabic || text.IndexOf('‫')>=0)return text; // nothing to do, or done already
        return ArabicRun.Replace(text,delegate(Match m){return "‎‫"+m.Value+"‬‎";});
    }
    void Fail(string message) { HidePointBanner(); Report(message); status.ForeColor=Red; PlayCue("error"); }
}
}
