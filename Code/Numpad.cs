namespace ClassroomScan {
using System;
using System.Drawing;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

// Numpad remote: type a student number on a (wireless) numpad, then + or −.
// Keys are taken with RegisterHotKey, so while the remote is on they never reach PowerPoint
// (where "12" + Enter would jump to slide 12). The main keyboard's digits are not affected.
public partial class ScanForm {
    [DllImport("user32.dll")] static extern void keybd_event(byte key,byte scan,uint flags,UIntPtr extra);
    const int NumpadBase=200;
    static readonly Keys[] NumpadKeys={Keys.NumPad0,Keys.NumPad1,Keys.NumPad2,Keys.NumPad3,Keys.NumPad4,Keys.NumPad5,Keys.NumPad6,Keys.NumPad7,Keys.NumPad8,Keys.NumPad9,
                                       Keys.Add,Keys.Subtract,Keys.Multiply,Keys.Divide,Keys.Decimal};
    readonly ToggleSwitch numpadEnabled=new ToggleSwitch();
    bool numpadRegistered,numpadSyncing,numpadPreviewPending;
    int numpadPendingId;
    string numpadBuffer="";
    DateTime numpadLast=DateTime.MinValue;

    // The switch itself sits on the Classroom page, beside "Award points".
    void BuildNumpadSwitch() {
        numpadEnabled.Text="Numpad remote";numpadEnabled.Margin=Padding.Empty;
        numpadEnabled.CheckedChanged+=delegate{if(!numpadSyncing)SetNumpad(numpadEnabled.Checked,true);};
        tips.SetToolTip(numpadEnabled,"Type a student number on the numpad, then + or −. While this is on, the numpad works only for this helper.");
    }
    // The key list is on the Options page.
    void BuildNumpadHelp(TableLayoutPanel parent) {
        Heading(parent,"Numpad remote","Switch it on with Numpad remote on the Classroom page. Type the student number, then + or −.");
        KeyTable(parent,new string[]{"1 – "+MaxStudent,"+","−","*","/","0  then  /","0  0  0","/  /  /",".",".  .  ."},
            new string[]{"Select a student; the name appears on the classroom screen","Add 1 point (press again for another point)","Deduct 1 point","Choose a random student, then + or −","Show or hide the class leaderboard","Show or hide the class league","Show every student of the class with their number (any key hides it)","Use the selected student's ability (abilities mode)","Clear the number","Record a behaviour violation: student +, code + (see the Violations page)"});
        Note(parent,"Keep Num Lock on. While the remote is on, the numpad works only for this helper; turn it off to type numbers in Excel.");
    }
    string NumpadSettingPath {get{return Path.Combine(dataFolder,"numpad.txt");}}
    bool LoadNumpadSetting() {
        try {var p=File.ReadAllLines(NumpadSettingPath,Encoding.UTF8);return p.Length==2 && p[0]=="classroom-numpad-v1" && p[1]=="1";}
        catch {return false;}
    }
    void SaveNumpadSetting(bool on) {
        string path=NumpadSettingPath,temp=path+".tmp";
        try {
            File.WriteAllLines(temp,new string[]{"classroom-numpad-v1",on?"1":"0"},new UTF8Encoding(true));
            if(File.Exists(path))File.Replace(temp,path,null);else File.Move(temp,path);
        } finally {try{if(File.Exists(temp))File.Delete(temp);}catch{}}
    }
    // Called once the window handle exists: restores the saved choice without touching Num Lock.
    void RestoreNumpad() {
        if(!LoadNumpadSetting())return;
        SyncNumpadCheck(true);SetNumpad(true,false);
    }
    void SyncNumpadCheck(bool value){numpadSyncing=true;numpadEnabled.Checked=value;numpadSyncing=false;}
    bool RegisterNumpad() {
        for(int i=0;i<NumpadKeys.Length;i++)
            if(!RegisterHotKey(Handle,NumpadBase+i,0x4000,(uint)NumpadKeys[i])){UnregisterNumpad();return false;} // MOD_NOREPEAT
        numpadRegistered=true;return true;
    }
    void UnregisterNumpad() {
        for(int i=0;i<NumpadKeys.Length;i++)UnregisterHotKey(Handle,NumpadBase+i);
        numpadRegistered=false;numpadBuffer="";numpadPendingId=0;numpadPreviewPending=false;
    }
    void SetNumpad(bool on,bool userAction) {
        if(on) {
            if(!numpadRegistered && !RegisterNumpad()) {
                SyncNumpadCheck(false);
                Fail("Numpad remote unavailable: another program is already using the numpad keys.");
                return;
            }
            // Only when the teacher switches it on in the helper (focused, so the Num Lock state is current).
            if(userAction && !Control.IsKeyLocked(Keys.NumLock)) {
                keybd_event(0x90,0x45,0x1,UIntPtr.Zero);keybd_event(0x90,0x45,0x1|0x2,UIntPtr.Zero);
                Report("Num Lock was turned on for the numpad remote.");
            }
            Report("Numpad remote ON. Type a number, then + or −. The numpad now works only for this helper.");
        } else {
            UnregisterNumpad();
            if(userAction)Report("Numpad remote off. The numpad types normally again.");
        }
        if(userAction)try{SaveNumpadSetting(on);}catch(Exception e){Report("Numpad setting was not saved: "+e.Message);}
    }
    bool HandleNumpadHotkey(int id) {
        if(id<NumpadBase || id>=NumpadBase+NumpadKeys.Length)return false;
        Keys key=NumpadKeys[id-NumpadBase];
        if(key!=Keys.NumPad0)HideRosterBanner();
        if(violationStep>0){HandleViolationKey(key);return true;} // ". . ." mode: violation entry
        if(key!=Keys.Decimal)dotCount=0; // ". . ." means three dots in a row, with no other key between them
        if(key>=Keys.NumPad0 && key<=Keys.NumPad9){NumpadDigit((char)('0'+(key-Keys.NumPad0)));return true;}
        // "0" then "/" within the usual 2.5 s asks for the class league instead of the class leaderboard.
        bool zeroFirst=numpadBuffer=="0" && (DateTime.UtcNow-numpadLast).TotalSeconds<=2.5;
        numpadBuffer="";
        if(key==Keys.Add)NumpadScore(1);
        else if(key==Keys.Subtract)NumpadScore(-1);
        else if(key==Keys.Multiply){numpadPendingId=0;numpadPreviewPending=false;ChooseRandomStudent();}
        else if(key==Keys.Divide){if(zeroFirst)ToggleLeague();else NumpadSlash();} // "/ / /" uses an ability when abilities mode is on
        else if(key==Keys.Decimal){numpadPendingId=0;numpadPreviewPending=false;HidePointBanner();Report("Numpad: number cleared.");CountViolationDot();}
        return true;
    }
    // Digits build a one- or two-digit number. A pause over 2.5 s, a third digit, "." or + / − starts a new number.
    void NumpadDigit(char digit) {
        DateTime now=DateTime.UtcNow;
        bool quick=(now-numpadLast).TotalSeconds<=2.5;
        // "0 0 0": the class list with every student's number.
        if(digit=='0' && quick && numpadBuffer=="0"){numpadBuffer="00";numpadLast=now;return;}
        if(digit=='0' && quick && numpadBuffer=="00"){numpadBuffer="";numpadLast=now;ShowRosterBanner();return;}
        if(numpadBuffer.Length>=2 || !quick)numpadBuffer="";
        numpadBuffer+=digit;numpadLast=now;
        int id=Int32.Parse(numpadBuffer,CultureInfo.InvariantCulture);
        if(id==0 && numpadBuffer.Length==1)return; // leading zero, e.g. 0 then 7
        if(id<1 || id>MaxStudent){numpadBuffer="";Fail("Numpad: there is no student number "+id+". Type 1–"+MaxStudent+".");return;}
        // While Excel is saving, remember the number and apply it as soon as the save finishes.
        numpadPendingId=id;numpadPreviewPending=true;
        if(!busy)ApplyNumpadPending();
    }
    RosterBanner rosterBanner;
    void HideRosterBanner(){try{if(rosterBanner!=null && !rosterBanner.IsDisposed)rosterBanner.Dismiss();}catch{}}
    void ShowRosterBanner() {
        if(book==null){Fail("Numpad 0 0 0: connect the points workbook first.");return;}
        if(busy){Fail("Numpad 0 0 0: Excel is saving a point; press 0 0 0 again.");return;}
        try {
            if(!(bool)excel.Ready){Fail("Numpad 0 0 0: Excel is busy (a cell may be in edit mode).");return;}
            ClassRead data=ReadClass();
            List<Student> students=ReadRoster(data).Students;
            if(students.Count==0){Fail("Numpad 0 0 0: there are no students in "+data.Class+".");return;}
            var ids=new List<int>();var names=new List<string>();
            foreach(Student s in students){ids.Add(s.Id);names.Add(s.Name.Trim());}
            HidePointBanner();
            if(rosterBanner==null || rosterBanner.IsDisposed)rosterBanner=new RosterBanner();
            rosterBanner.Present("أرقام الطلاب  —  "+data.Class,ids,names,BannerTarget(GetForegroundWindow()),30);
            Report("Numpad 0 0 0: student numbers of "+data.Class+" on screen ("+students.Count+" students). Any key hides them.");
        } catch(Exception e){HideRosterBanner();Fail("Numpad 0 0 0: the class list could not be shown: "+e.Message);}
    }
    void ApplyNumpadPending() {
        // One read of the class sheet serves both the helper's preview (raised by changing the number) and
        // the SELECTED banner. If it fails, each reads for itself and reports as before.
        if(numpadPreviewPending && book!=null)try{if((bool)excel.Ready)recent=ReadClass();}catch{recent=null;}
        try {
            if(numpadPendingId>0){number.Value=numpadPendingId;numpadPendingId=0;}
            if(numpadPreviewPending){numpadPreviewPending=false;NumpadPreview();}
        } finally {recent=null;}
    }
    void NumpadScore(int delta) {
        if(busy) {
            // Excel is still saving the previous point: keep this press for the student just typed (or still selected).
            // ChangePoints queues it; TickWork applies it as soon as the save finishes.
            numpadPreviewPending=false;
            ChangePoints(numpadPendingId>0?numpadPendingId:(int)number.Value,delta,"Numpad remote");
            return;
        }
        if(numpadPendingId>0){number.Value=numpadPendingId;numpadPendingId=0;}
        numpadPreviewPending=false;
        // Remove the SELECTED preview even when point banners are switched off. A "new ability" strip from the
        // previous point is left for the point to keep (same student) or remove (another student).
        try{if(pointBanner!=null)pointBanner.Dismiss();}catch{}
        if(stripAbility==null)HideAbilityStrip();
        ChangePoints((int)number.Value,delta,"Numpad remote");
    }
    // Shows the selected student on screen so a teacher away from the laptop can confirm before pressing + or −.
    void NumpadPreview() {
        if(busy){numpadPreviewPending=true;return;}
        busy=true;
        try {
            IntPtr foreground=GetForegroundWindow();
            CheckBook();
            int id=(int)number.Value;
            ClassRead data=recent??ReadClass();
            string cls=data.Class;
            string name="";int matches=0;
            for(int r=1;r<=60;r++){double n;if(Numeric(data.Cell(r,1),out n) && n==id){matches++;name=Convert.ToString(data.Cell(r,2));}}
            if(matches!=1 || String.IsNullOrWhiteSpace(name))throw new Exception("there is no unique student #"+id+" in "+cls+".");
            if(pointBanner==null || pointBanner.IsDisposed)pointBanner=new PointBanner();
            // With abilities mode on, a strip directly under the banner shows what the student holds.
            Ability holds=abilitiesOn.Checked?HeldAbility(cls,name):null;
            string hint=holds==null?"Press + to add   ·   − to deduct":"+ add   ·   − deduct   ·   / / / use ability";
            Screen screen=BannerTarget(foreground);
            pointBanner.Present(name,"",id.ToString(CultureInfo.InvariantCulture),hint,Color.FromArgb(226,232,240),bannerSeconds,screen,true,false,"SELECTED");
            if(holds!=null)ShowAbilityStrip(holds,false,true,screen);else HideAbilityStrip();
        } catch(Exception e) {Fail("Numpad: "+e.Message);}
        finally {busy=false;}
    }
}
}
