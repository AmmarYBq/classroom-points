namespace ClassroomScan {
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Timer=System.Windows.Forms.Timer;

// Abilities mode. After a saved +1 a student may win an ability at random and holds it until it is used.
// The teacher enforces what an ability allows; the program only draws, remembers and announces them.
// Nothing here reads or writes points: it runs after a point has been saved, and never touches the workbook
// except to read the selected student's name. With the mode switched off, none of it runs.
//   Data\abilities.tsv        the list: weight, name, what it allows
//   Data\abilities-held.tsv   who holds what: class, student, ability name, what it allows
public sealed class Ability {
    public string Name="",Text="";
    public int Weight=10; // rarity: an ability's chance among the abilities is its weight divided by the sum of all weights
}

public partial class ScanForm {
    readonly ToggleSwitch abilitiesOn=new ToggleSwitch();
    readonly NumericUpDown abilityChance=new NumericUpDown();
    readonly DataGridView abilityGrid=new DataGridView();
    readonly ListBox heldList=new ListBox();
    readonly Label heldTitle=new Label();
    readonly Timer slashTimer=new Timer();
    readonly List<Ability> abilities=new List<Ability>();
    // class -> student name -> the ability held. A copy of the ability is kept, so editing or removing it
    // from the list later does not change what a student already holds.
    readonly Dictionary<string,Dictionary<string,Ability>> heldAbilities=new Dictionary<string,Dictionary<string,Ability>>(StringComparer.Ordinal);
    readonly Random abilityRandom=new Random();
    AbilityCard abilityCard;
    AbilityStrip abilityStrip;
    // Saving who holds what is a file write; it is done just after the banners are on screen, not before.
    readonly Timer heldSaveTimer=new Timer();
    bool heldDirty;
    // The file is written on a background thread so that it can never hold up a point. Saves are numbered
    // so that an older one finishing late never overwrites a newer one.
    readonly object heldWriteLock=new object();
    int heldSaveNumber,heldWrittenNumber;
    // The strip and its sound follow the point banner once it is on screen (its fade-in), not in the same step.
    readonly Timer revealTimer=new Timer();
    Ability revealAbility;Screen revealScreen;bool revealUnder;
    // When the current point banner appeared, so a strip shown after it ends together with it.
    readonly System.Diagnostics.Stopwatch bannerShown=new System.Diagnostics.Stopwatch();
    // The class and student of the "new ability" strip on screen or about to appear, and the ability it shows.
    string stripClass,stripStudent,stripAbility;
    Button useAbilityButton,giveAbilityButton;
    int slashCount;
    bool abilityUsePending,abilityFilling;
    string shownClass="",abilityWarning;
    // The last ability used, so a mistaken "/ / /" can be given back.
    string lastUsedClass,lastUsedStudent;Ability lastUsed;

    string AbilitiesPath {get{return Path.Combine(dataFolder,"abilities.tsv");}}
    string HeldPath {get{return Path.Combine(dataFolder,"abilities-held.tsv");}}
    static string Clean(object value){return Convert.ToString(value,CultureInfo.InvariantCulture).Replace('\t',' ').Replace('\r',' ').Replace('\n',' ').Trim();}

    // Five abilities a teacher can enforce without any equipment. The weights add up to 90.
    static List<Ability> StarterAbilities() {
        return new List<Ability> {
            new Ability{Weight=25,Name="تلميح المعلم",Text="احصل على تلميح بسيط للاجابة"},
            new Ability{Weight=25,Name="اختار الطالب القادم",Text="اختر احد زملائك للاجابة"},
            new Ability{Weight=15,Name="ضعف النقاط",Text="احصل على ضعف نقاط الاجابة"},
            new Ability{Weight=15,Name="مضاد حيوي",Text="الغي قدرة احد زملائك قبل ان يستخدمها"},
            new Ability{Weight=10,Name="قنبلة",Text="اسال زميلك ان لم يجب ينقص درجة"}
        };
    }

    // ── Files ──────────────────────────────────────────────────────────────────────
    void LoadAbilities() {
        abilities.Clear();
        try {
            if(!File.Exists(AbilitiesPath))abilities.AddRange(StarterAbilities());
            else {
                string[] lines=File.ReadAllLines(AbilitiesPath,Encoding.UTF8);
                if(lines.Length==0 || lines[0]!="classroom-abilities-v1")throw new Exception();
                for(int i=1;i<lines.Length;i++) {
                    string[] p=lines[i].Split('\t');int weight;
                    if(p.Length<3 || p[1]=="" || !Int32.TryParse(p[0],NumberStyles.None,CultureInfo.InvariantCulture,out weight))continue;
                    abilities.Add(new Ability{Weight=Math.Min(100,weight),Name=p[1],Text=p[2]});
                }
            }
        } catch {abilities.Clear();abilities.AddRange(StarterAbilities());abilityWarning="The abilities list could not be read; the built-in abilities are being used.";}
        heldAbilities.Clear();
        try {
            if(File.Exists(HeldPath)) {
                string[] lines=File.ReadAllLines(HeldPath,Encoding.UTF8);
                if(lines.Length==0 || lines[0]!="classroom-abilities-held-v1")throw new Exception();
                for(int i=1;i<lines.Length;i++) {
                    string[] p=lines[i].Split('\t');
                    if(p.Length<4 || p[0]=="" || p[1]=="" || p[2]=="")continue;
                    ClassHeld(p[0],true)[p[1]]=new Ability{Name=p[2],Text=p[3]};
                }
            }
        } catch {heldAbilities.Clear();abilityWarning=(abilityWarning==null?"":abilityWarning+" ")+"Held abilities could not be read; they start empty.";}
    }
    static void WriteLines(string path,List<string> lines) {
        string temp=path+".tmp";
        try {
            File.WriteAllLines(temp,lines.ToArray(),new UTF8Encoding(true));
            if(File.Exists(path))File.Replace(temp,path,null);else File.Move(temp,path);
        } finally {try{if(File.Exists(temp))File.Delete(temp);}catch{}}
    }
    void SaveAbilities() {
        try {
            var lines=new List<string>{"classroom-abilities-v1"};
            foreach(Ability a in abilities)lines.Add(a.Weight.ToString(CultureInfo.InvariantCulture)+"\t"+Clean(a.Name)+"\t"+Clean(a.Text));
            WriteLines(AbilitiesPath,lines);
        } catch(Exception e) {Report("The abilities list was not saved: "+e.Message);}
    }
    void SaveHeld(){SaveHeld(false);}
    // The list is copied here, on the main thread; only the file write runs in the background.
    void SaveHeld(bool wait) {
        var lines=new List<string>{"classroom-abilities-held-v1"};
        foreach(var cls in heldAbilities)foreach(var student in cls.Value)lines.Add(Clean(cls.Key)+"\t"+student.Key+"\t"+Clean(student.Value.Name)+"\t"+Clean(student.Value.Text));
        int number=++heldSaveNumber;string path=HeldPath;
        WaitCallback write=delegate {
            try {
                lock(heldWriteLock) {
                    if(number<heldWrittenNumber)return; // a newer save has already been written
                    WriteLines(path,lines);heldWrittenNumber=number;
                }
            } catch(Exception e) {
                string message="Held abilities were not saved: "+e.Message;
                try{if(wait)history.AppendText(message+Environment.NewLine);else BeginInvoke((MethodInvoker)delegate{history.AppendText(message+Environment.NewLine);});}catch{}
            }
        };
        if(wait)write(null);else ThreadPool.QueueUserWorkItem(write);
    }

    // ── Who holds what ─────────────────────────────────────────────────────────────
    Dictionary<string,Ability> ClassHeld(string cls,bool create) {
        Dictionary<string,Ability> held;
        if(!heldAbilities.TryGetValue(cls??"",out held) && create){held=new Dictionary<string,Ability>(StringComparer.Ordinal);heldAbilities[cls??""]=held;}
        return held;
    }
    // Students are tracked by name, like recent random picks, so renumbering a list keeps their abilities.
    Ability HeldAbility(string cls,string student) {
        Dictionary<string,Ability> held=ClassHeld(cls,false);Ability ability;
        return held!=null && held.TryGetValue(Clean(Normal(student)),out ability)?ability:null;
    }
    void SetHeld(string cls,string student,Ability ability) {
        string key=Clean(Normal(student));
        if(ability==null){Dictionary<string,Ability> held=ClassHeld(cls,false);if(held!=null)held.Remove(key);}
        else ClassHeld(cls,true)[key]=new Ability{Name=ability.Name,Text=ability.Text,Weight=ability.Weight};
        // The file and the list on the Abilities page are updated a moment later, once the banners are showing.
        heldDirty=true;heldSaveTimer.Stop();heldSaveTimer.Start();
    }
    void FlushHeld(){FlushHeld(false);}
    void FlushHeld(bool wait) {
        heldSaveTimer.Stop();
        if(!heldDirty)return;
        heldDirty=false;
        SaveHeld(wait);RefreshAbilityList();
    }
    Ability PickAbility() {
        int total=0;
        foreach(Ability a in abilities)total+=Math.Max(0,a.Weight);
        if(total<=0)return null;
        int roll=abilityRandom.Next(total);
        foreach(Ability a in abilities){roll-=Math.Max(0,a.Weight);if(roll<0)return a;}
        return null;
    }

    // ── Winning: called after a +1 has been saved and announced ────────────────────
    void RollAbility(Change change,IntPtr foreground) {
        try {
            if(!abilitiesOn.Checked || String.IsNullOrWhiteSpace(change.Student))return;
            if(HeldAbility(change.Sheet,change.Student)!=null)return; // one ability at a time
            if(abilityRandom.Next(100)>=(int)abilityChance.Value)return;
            Ability won=PickAbility();
            if(won==null)return;
            SetHeld(change.Sheet,change.Student,won);
            change.Ability=won.Name;
            history.AppendText("  ABILITY | "+change.Sheet+" | #"+change.Number+" "+change.Student+" won "+won.Name+Environment.NewLine);
            // The ability is decided and recorded now; the strip and its sound come once the point banner is up.
            revealAbility=won;revealScreen=BannerTarget(foreground);revealUnder=bannersEnabled;
            stripClass=change.Sheet;stripStudent=change.Student;stripAbility=won.Name;
            revealTimer.Stop();revealTimer.Start();
        } catch(Exception e) {try{history.AppendText("Abilities unavailable: "+e.Message+Environment.NewLine);}catch{}}
    }
    void RevealAbility() {
        revealTimer.Stop();
        Ability won=revealAbility;revealAbility=null;
        if(won==null || !abilitiesOn.Checked)return;
        PlayCue("ability");
        // Ends together with the point banner, which appeared a moment earlier.
        int left=bannerSeconds*1000-(revealUnder && bannerShown.IsRunning?(int)bannerShown.ElapsedMilliseconds:0);
        ShowAbilityStrip(won,true,revealUnder,revealScreen,Math.Max(1500,left));
    }
    // Undoing a point takes back the ability that point gave, if the student still holds it.
    void RevokeAbility(Change undone) {
        try {
            if(undone.Ability==null)return;
            Ability held=HeldAbility(undone.Sheet,undone.Student);
            if(held==null || held.Name!=undone.Ability)return;
            SetHeld(undone.Sheet,undone.Student,null);
            HideAbilityStrip();
            history.AppendText("  ABILITY | "+undone.Ability+" taken back from "+undone.Student+" with the undone point"+Environment.NewLine);
        } catch(Exception e) {try{history.AppendText("Abilities unavailable: "+e.Message+Environment.NewLine);}catch{}}
    }

    // ── Using: "/ / /" on the numpad, or the button on the Abilities page ──────────
    // With abilities mode on, "/" waits a moment to see whether it is the first of three. One press still
    // shows or hides the leaderboard; two presses do nothing, as showing and hiding it at once would.
    void NumpadSlash() {
        if(!abilitiesOn.Checked){ToggleLeaderboard();return;}
        slashTimer.Stop();
        slashCount++;
        if(slashCount>=3){slashCount=0;UseAbility();return;}
        slashTimer.Start();
    }
    void UseAbility() {
        if(!abilitiesOn.Checked){Fail("Abilities mode is off. Switch it on on the Abilities page.");return;}
        if(busy){abilityUsePending=true;return;} // Excel is saving a point; TickWork runs this as soon as it is free
        if(numpadPendingId>0){number.Value=numpadPendingId;numpadPendingId=0;}
        numpadPreviewPending=false;
        busy=true;
        try {
            IntPtr foreground=GetForegroundWindow();
            CheckBook();
            int id=(int)number.Value;
            ClassRead data=ReadClass();
            string cls=data.Class,name="";int matches=0;
            for(int r=1;r<=60;r++){double n;if(Numeric(data.Cell(r,1),out n) && n==id){matches++;name=Convert.ToString(data.Cell(r,2));}}
            if(matches!=1 || String.IsNullOrWhiteSpace(name))throw new Exception("there is no unique student #"+id+" in "+cls+".");
            Ability ability=HeldAbility(cls,name);
            if(ability==null)throw new Exception("#"+id+" "+name+" has no ability to use.");
            SetHeld(cls,name,null);
            lastUsedClass=cls;lastUsedStudent=name;lastUsed=ability;
            // Undo (button, Ctrl + Alt + F9) steps back through points and ability uses in the order they happened.
            undoStack.Add(new Change{Sheet=cls,Student=name,Number=id,UsedAbility=ability});
            if(undoStack.Count>MaxUndo)undoStack.RemoveAt(0);
            HidePointBanner(); // the SELECTED preview, if it is still showing
            Report("ABILITY USED | "+cls+" | #"+id+" "+name+" | "+ability.Name);
            PlayCue("abilityuse");
            ShowAbility(ability,name,true,foreground);
        } catch(Exception e) {Fail("Ability: "+e.Message);}
        finally {busy=false;}
    }
    // Gives the ability selected in the list to the student selected on the Classroom page, whatever the chance.
    // If the student already holds one, it is replaced: a student never holds two.
    void GiveAbility() {
        if(!abilitiesOn.Checked){Fail("Abilities mode is off. Switch it on on the Abilities page.");return;}
        abilityGrid.EndEdit();
        if(abilityGrid.CurrentRow==null || abilityGrid.CurrentRow.Index>=abilities.Count){Report("Select an ability in the list first.");return;}
        if(busy){Report("Excel is still saving a point. Try again in a moment.");return;}
        Ability chosen=abilities[abilityGrid.CurrentRow.Index];
        busy=true;
        try {
            IntPtr foreground=GetForegroundWindow();
            CheckBook();
            int id=(int)number.Value;
            ClassRead data=ReadClass();
            string cls=data.Class,name="";int matches=0;
            for(int r=1;r<=60;r++){double n;if(Numeric(data.Cell(r,1),out n) && n==id){matches++;name=Convert.ToString(data.Cell(r,2));}}
            if(matches!=1 || String.IsNullOrWhiteSpace(name))throw new Exception("there is no unique student #"+id+" in "+cls+".");
            Ability before=HeldAbility(cls,name);
            SetHeld(cls,name,chosen);
            Report("ABILITY GIVEN | "+cls+" | #"+id+" "+name+" | "+chosen.Name+(before==null?"":" (replaced "+before.Name+")"));
            PlayCue("ability");
            Screen screen=BannerTarget(foreground);
            if(pointBanner==null || pointBanner.IsDisposed)pointBanner=new PointBanner();
            pointBanner.Present(name,"",id.ToString(CultureInfo.InvariantCulture),"+ add   ·   − deduct   ·   / / / use ability",Color.FromArgb(226,232,240),bannerSeconds,screen,true,false,"SELECTED");
            bannerShown.Restart();
            ShowAbilityStrip(chosen,true,true,screen);
            stripClass=cls;stripStudent=name;stripAbility=chosen.Name;
        } catch(Exception e) {Fail("Ability: "+e.Message);}
        finally {busy=false;}
    }
    void GiveBackLastAbility() {
        if(lastUsed==null){Report("No ability has been used since the helper was started.");return;}
        if(HeldAbility(lastUsedClass,lastUsedStudent)!=null){Report(lastUsedStudent+" already holds an ability; nothing was given back.");return;}
        SetHeld(lastUsedClass,lastUsedStudent,lastUsed);
        HideAbilityCard();FlushHeld();
        Report("ABILITY GIVEN BACK | "+lastUsedClass+" | "+lastUsedStudent+" | "+lastUsed.Name);
        // The same use is no longer waiting in the undo list, so Undo does not try to give it back a second time.
        for(int i=undoStack.Count-1;i>=0;i--)
            if(undoStack[i].UsedAbility!=null && undoStack[i].Sheet==lastUsedClass && undoStack[i].Student==lastUsedStudent){undoStack.RemoveAt(i);break;}
        lastUsed=null;
    }
    // Undo of a used ability: the student holds it again, as before "/ / /".
    void UndoAbilityUse(Change used) {
        Ability holds=HeldAbility(used.Sheet,used.Student);
        if(holds!=null) {
            Fail("Undo: "+used.Student+" already holds "+holds.Name+" again, so "+used.UsedAbility.Name+" was not given back (one ability at a time)."
                +(undoStack.Count>0?" Press Undo again for the change before it.":""));
            return;
        }
        SetHeld(used.Sheet,used.Student,used.UsedAbility);
        if(lastUsed!=null && lastUsedClass==used.Sheet && lastUsedStudent==used.Student)lastUsed=null;
        HideAbilityCard();
        Report("UNDONE | ability given back | "+used.Sheet+" | #"+used.Number+" "+used.Student+" | "+used.UsedAbility.Name+" | "+(undoStack.Count>0?"press Undo again for the change before it":"nothing left to undo"));
        PlayCue("undo");
        // On screen: the student with an UNDO heading, and the strip showing the ability they hold again.
        try {
            Screen screen=BannerTarget(GetForegroundWindow());
            if(pointBanner==null || pointBanner.IsDisposed)pointBanner=new PointBanner();
            pointBanner.Present(used.Student,"",used.Number.ToString(CultureInfo.InvariantCulture),"Ability given back   ·   "+used.Sheet,Color.FromArgb(96,165,250),bannerSeconds,screen,true,false,"UNDO");
            bannerShown.Restart();
            ShowAbilityStrip(used.UsedAbility,false,true,screen);
        } catch(Exception e) {HidePointBanner();try{history.AppendText("Banner unavailable: "+e.Message+Environment.NewLine);}catch{}}
    }
    void ClearClassAbilities() {
        Dictionary<string,Ability> held=ClassHeld(shownClass,false);
        int count=held==null?0:held.Count;
        if(count==0){Report(shownClass==""?"Connect a workbook and choose a class first.":"No student in "+shownClass+" holds an ability.");return;}
        if(MessageBox.Show(this,"Remove all "+count+" held abilities in "+shownClass+"?\n\nThis cannot be undone.","Clear class abilities",MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
        ClearHeld(shownClass);
    }
    void ClearAllAbilities() {
        int count=0;
        foreach(var cls in heldAbilities)count+=cls.Value.Count;
        if(count==0){Report("No student in any class holds an ability.");return;}
        if(MessageBox.Show(this,"Remove all "+count+" held abilities in ALL classes?\n\nThis cannot be undone.","Clear all abilities",MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
        ClearAllHeld();
    }
    void ClearAllHeld() {
        int count=0;
        foreach(var cls in heldAbilities)count+=cls.Value.Count;
        heldAbilities.Clear();lastUsed=null;
        heldDirty=false;heldSaveTimer.Stop();SaveHeld();RefreshAbilityList();HideAbilityCard();HideAbilityStrip();
        Report("Abilities cleared in all classes: "+count+" removed.");
    }
    void ClearHeld(string cls) {
        Dictionary<string,Ability> held=ClassHeld(cls,false);
        int count=held==null?0:held.Count;
        heldAbilities.Remove(cls);
        heldDirty=false;heldSaveTimer.Stop();SaveHeld();RefreshAbilityList();HideAbilityCard();HideAbilityStrip();
        Report("Abilities cleared in "+cls+": "+count+" removed.");
    }

    // ── The card on the classroom screen ───────────────────────────────────────────
    void ShowAbility(Ability ability,string student,bool used,IntPtr foreground) {
        try {
            if(abilityCard==null || abilityCard.IsDisposed)abilityCard=new AbilityCard();
            abilityCard.Present(ability.Name,ability.Text,student,used,bannerSeconds,BannerTarget(foreground));
        } catch(Exception e) {HideAbilityCard();try{history.AppendText("Ability card unavailable: "+e.Message+Environment.NewLine);}catch{}}
    }
    void HideAbilityCard(){try{if(abilityCard!=null)abilityCard.Dismiss();}catch{}}
    // won: the strip fills up (a new ability); otherwise it shows at once what the student holds.
    // underBanner: placed directly below the point banner; false when point banners are off, so it takes the banner's place.
    // milliseconds: how long it stays; 0 = as long as a point banner.
    void ShowAbilityStrip(Ability ability,bool won,bool underBanner,Screen screen,int milliseconds=0) {
        try {
            if(abilityStrip==null || abilityStrip.IsDisposed)abilityStrip=new AbilityStrip();
            abilityStrip.Present(ability.Name,ability.Text,won,milliseconds>0?milliseconds:bannerSeconds*1000,screen,underBanner);
            if(!won)stripClass=stripStudent=stripAbility=null; // a "holds" strip under SELECTED is not carried to a point banner
        } catch(Exception e) {HideAbilityStrip();try{history.AppendText("Ability strip unavailable: "+e.Message+Environment.NewLine);}catch{}}
    }
    // Also cancels a strip that is still waiting to be shown (a new point or Undo replaced its banner).
    void HideAbilityStrip(){revealTimer.Stop();revealAbility=null;stripClass=stripStudent=stripAbility=null;try{if(abilityStrip!=null)abilityStrip.Dismiss();}catch{}}
    // Called when a new point banner replaces the current one. If the "new ability" strip (on screen, or about
    // to appear) is for this same student and the student still holds that ability, it stays and now ends with
    // the new banner; otherwise it is removed.
    void KeepOrHideAbilityStrip(string cls,string student) {
        Ability holds=stripAbility==null?null:HeldAbility(cls,student);
        bool same=holds!=null && holds.Name==stripAbility && stripClass==cls && Clean(Normal(stripStudent))==Clean(Normal(student));
        if(!same){HideAbilityStrip();return;}
        // Still waiting to appear: RevealAbility times it from the new banner. On screen: it ends with the new banner.
        if(revealAbility==null && abilityStrip!=null && !abilityStrip.IsDisposed)abilityStrip.Extend(bannerSeconds*1000);
    }
    // The strip window is made when abilities mode is switched on, so the first win does not wait for it.
    void PrepareAbilityStrip(){try{if(abilityStrip==null || abilityStrip.IsDisposed){abilityStrip=new AbilityStrip();abilityStrip.Prepare();}}catch{}}
    void PreviewAbility(bool used) {
        Ability sample=abilities.Count>0?abilities[Math.Max(0,abilityGrid.CurrentRow==null?0:Math.Min(abilities.Count-1,abilityGrid.CurrentRow.Index))]:StarterAbilities()[0];
        PlayCue(used?"abilityuse":"ability");
        if(used){HidePointBanner();ShowAbility(sample,"طالب تجريبي",true,GetForegroundWindow());return;}
        // A sample +1 banner with the strip filling up under it, as in class.
        PreviewPointBanner();
        ShowAbilityStrip(sample,true,true,BannerTarget(GetForegroundWindow()));
    }

    // ── The Abilities page ─────────────────────────────────────────────────────────
    void BuildAbilitiesPage(TableLayoutPanel page) {
        LoadAbilities();
        heldSaveTimer.Interval=700;
        heldSaveTimer.Tick+=delegate{FlushHeld();};
        revealTimer.Interval=220; // the point banner's fade-in
        revealTimer.Tick+=delegate{RevealAbility();};
        slashTimer.Interval=450;
        slashTimer.Tick+=delegate {
            slashTimer.Stop();
            int presses=slashCount;slashCount=0;
            if(presses==1)ToggleLeaderboard();
        };

        var mode=Card(page);
        Heading(mode,"Abilities mode","After a saved +1, the student may win an ability at random and keeps it until it is used. You decide what each ability allows and enforce it yourself.");
        abilitiesOn.Text="Abilities mode";abilitiesOn.Margin=new Padding(0,Theme.S(8),0,Theme.S(2));
        abilitiesOn.Checked=settings.GetBool("abilities-on",false);
        abilitiesOn.CheckedChanged+=delegate {
            try {settings.SetBool("abilities-on",abilitiesOn.Checked);}
            catch(Exception e) {Report("This option was not saved: "+e.Message);}
            slashTimer.Stop();slashCount=0;abilityUsePending=false;
            if(!abilitiesOn.Checked){HideAbilityCard();HideAbilityStrip();}else PrepareAbilityStrip();
            Report(abilitiesOn.Checked?"Abilities mode ON. A saved +1 may give the student an ability; / / / on the numpad uses it.":"Abilities mode off. Held abilities are kept for when it is switched on again.");
        };
        mode.Controls.Add(abilitiesOn);
        var chanceRow=Flow();
        abilityChance.Minimum=0;abilityChance.Maximum=100;abilityChance.Width=Theme.S(64);
        abilityChance.Value=settings.GetInt("abilities-chance",25,0,100);
        abilityChance.ValueChanged+=delegate {
            try {settings.Set("abilities-chance",((int)abilityChance.Value).ToString(CultureInfo.InvariantCulture));}
            catch(Exception e) {Report("This option was not saved: "+e.Message);}
        };
        Field(chanceRow,"Chance of an ability after each point",abilityChance);
        abilityChance.Margin=new Padding(0,Theme.S(6),Theme.S(6),Theme.S(4));
        chanceRow.Controls.Add(new Label{Text="%   (0 = never, 100 = every point)",AutoSize=true,Margin=new Padding(0,Theme.S(9),0,0)});
        mode.Controls.Add(chanceRow);
        Note(mode,"A student holds one ability at a time and cannot win another until it is used. Deductions and Undo never give an ability; undoing a point takes back the ability it gave. Abilities are kept until used or cleared, also between lessons.");
        Note(mode,"To use the selected student's ability, press / three times quickly on the numpad, for example 12 / / /, or use the button at the bottom of this page. While this mode is on, a single / waits half a second before it shows the leaderboard.");

        var list=Card(page);
        Heading(list,"Abilities","Click a cell to change it. A higher weight makes an ability more common; Share is how often it comes up when an ability is won. Changes are saved automatically.");
        BuildAbilityGrid();
        list.Controls.Add(abilityGrid);
        var listRow=Flow();
        listRow.Controls.Add(Button("Add ability",delegate{AddAbility();},true));
        listRow.Controls.Add(Button("Remove selected",delegate{RemoveAbility();},false));
        listRow.Controls.Add(Button("Preview: ability won",delegate{PreviewAbility(false);},false));
        listRow.Controls.Add(Button("Preview: ability used",delegate{PreviewAbility(true);},false));
        list.Controls.Add(listRow);
        var giveRow=Flow();
        giveAbilityButton=Button("Give the selected ability to student "+number.Value,delegate{GiveAbility();},true);
        giveRow.Controls.Add(giveAbilityButton);
        list.Controls.Add(giveRow);
        Note(list,"Giving an ability by hand ignores the chance and replaces an ability the student already holds. Previews use a sample student and change nothing. Removing an ability from this list does not take it away from students who already hold it.");

        var heldCard=Card(page);
        heldTitle.AutoSize=true;heldTitle.Font=Theme.Face(12.5f,true);heldTitle.ForeColor=Ink;heldTitle.Margin=new Padding(0,0,0,Theme.S(2));heldTitle.UseMnemonic=false;
        heldCard.Controls.Add(heldTitle);
        Note(heldCard,"The class selected on the Classroom page.");
        heldList.Dock=DockStyle.Top;heldList.Height=Theme.S(132);heldList.IntegralHeight=false;heldList.SelectionMode=SelectionMode.None;heldList.BorderStyle=BorderStyle.FixedSingle;
        heldList.BackColor=Theme.Well;heldList.ForeColor=Ink;heldList.Font=Theme.Face(10.5f,false);heldList.Margin=new Padding(0,Theme.S(6),0,Theme.S(10));
        heldCard.Controls.Add(heldList);
        EmptyHint(heldList,"No one in this class holds an ability.");
        var heldRow=Flow();
        useAbilityButton=Button("Use the ability of student "+number.Value,delegate{UseAbility();},true);
        number.ValueChanged+=delegate{useAbilityButton.Text="Use the ability of student "+number.Value;giveAbilityButton.Text="Give the selected ability to student "+number.Value;};
        heldRow.Controls.Add(useAbilityButton);
        heldRow.Controls.Add(Button("Give back the last used ability",delegate{GiveBackLastAbility();},false));
        heldRow.Controls.Add(Button("Clear this class's abilities…",delegate{ClearClassAbilities();},false));
        heldRow.Controls.Add(Button("Clear ALL classes' abilities…",delegate{ClearAllAbilities();},false));
        heldCard.Controls.Add(heldRow);
        RefreshAbilityList();
        if(abilitiesOn.Checked)PrepareAbilityStrip();
        if(abilityWarning!=null)try{history.AppendText(abilityWarning+Environment.NewLine);}catch{}
    }
    void BuildAbilityGrid() {
        DataGridView g=abilityGrid;
        g.Dock=DockStyle.Top;g.Height=Theme.S(228);g.Margin=new Padding(0,Theme.S(8),0,Theme.S(10));
        g.BackgroundColor=Theme.Surface;g.BorderStyle=BorderStyle.FixedSingle;g.GridColor=Theme.Line;g.CellBorderStyle=DataGridViewCellBorderStyle.SingleHorizontal;
        g.RowHeadersVisible=false;g.AllowUserToAddRows=false;g.AllowUserToDeleteRows=false;g.AllowUserToResizeRows=false;g.AllowUserToOrderColumns=false;
        g.MultiSelect=false;g.SelectionMode=DataGridViewSelectionMode.FullRowSelect;g.EditMode=DataGridViewEditMode.EditOnEnter;
        g.EnableHeadersVisualStyles=false;g.ColumnHeadersBorderStyle=DataGridViewHeaderBorderStyle.None;
        g.ColumnHeadersHeightSizeMode=DataGridViewColumnHeadersHeightSizeMode.DisableResizing;g.ColumnHeadersHeight=Theme.S(32);
        g.ColumnHeadersDefaultCellStyle.BackColor=Theme.Soft;g.ColumnHeadersDefaultCellStyle.ForeColor=Ink;g.ColumnHeadersDefaultCellStyle.Font=Theme.Face(9.5f,true);
        g.ColumnHeadersDefaultCellStyle.SelectionBackColor=Theme.Soft;g.ColumnHeadersDefaultCellStyle.SelectionForeColor=Ink;
        g.DefaultCellStyle.Font=Theme.Face(10f,false);g.DefaultCellStyle.ForeColor=Ink;g.DefaultCellStyle.BackColor=Theme.Surface;
        g.DefaultCellStyle.SelectionBackColor=Theme.Mix(Green,Color.White,0.86);g.DefaultCellStyle.SelectionForeColor=Ink;
        g.RowTemplate.Height=Theme.S(30);
        g.Columns.Add(new DataGridViewTextBoxColumn{Name="name",HeaderText="Ability",Width=Theme.S(190),SortMode=DataGridViewColumnSortMode.NotSortable});
        g.Columns.Add(new DataGridViewTextBoxColumn{Name="text",HeaderText="What the student may do",AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill,SortMode=DataGridViewColumnSortMode.NotSortable});
        g.Columns.Add(new DataGridViewTextBoxColumn{Name="weight",HeaderText="Weight",Width=Theme.S(70),SortMode=DataGridViewColumnSortMode.NotSortable});
        g.Columns.Add(new DataGridViewTextBoxColumn{Name="share",HeaderText="Share",Width=Theme.S(64),ReadOnly=true,SortMode=DataGridViewColumnSortMode.NotSortable});
        g.Columns["share"].DefaultCellStyle.ForeColor=Muted;
        g.CellEndEdit+=delegate{if(!abilityFilling)CommitAbilityGrid();};
        g.DataError+=delegate(object sender,DataGridViewDataErrorEventArgs e){e.ThrowException=false;};
        FillAbilityGrid(0);
    }
    void FillAbilityGrid(int select) {
        abilityFilling=true;
        try {
            abilityGrid.Rows.Clear();
            foreach(Ability a in abilities)abilityGrid.Rows.Add(a.Name,a.Text,a.Weight.ToString(CultureInfo.InvariantCulture),"");
            ShowShares();
            if(abilityGrid.Rows.Count>0){select=Math.Max(0,Math.Min(abilityGrid.Rows.Count-1,select));abilityGrid.CurrentCell=abilityGrid.Rows[select].Cells[0];}
        } finally {abilityFilling=false;}
    }
    void ShowShares() {
        int total=0;
        foreach(Ability a in abilities)total+=Math.Max(0,a.Weight);
        for(int i=0;i<abilities.Count && i<abilityGrid.Rows.Count;i++)
            abilityGrid.Rows[i].Cells[3].Value=total<=0 || abilities[i].Weight<=0?"never":(abilities[i].Weight*100.0/total).ToString("0.#",CultureInfo.InvariantCulture)+"%";
    }
    // Reads the grid back into the list after an edit, tidying what was typed.
    void CommitAbilityGrid() {
        abilityFilling=true;
        try {
            for(int i=0;i<abilities.Count && i<abilityGrid.Rows.Count;i++) {
                DataGridViewRow row=abilityGrid.Rows[i];
                string name=Clean(row.Cells[0].Value);
                if(name=="")name=abilities[i].Name;
                int weight;
                if(!Int32.TryParse(Normal(row.Cells[2].Value),NumberStyles.None,CultureInfo.InvariantCulture,out weight))weight=abilities[i].Weight;
                weight=Math.Max(0,Math.Min(100,weight));
                abilities[i].Name=name;abilities[i].Text=Clean(row.Cells[1].Value);abilities[i].Weight=weight;
                row.Cells[0].Value=name;row.Cells[1].Value=abilities[i].Text;row.Cells[2].Value=weight.ToString(CultureInfo.InvariantCulture);
            }
            ShowShares();
        } finally {abilityFilling=false;}
        SaveAbilities();
    }
    void AddAbility() {
        abilityGrid.EndEdit();
        abilities.Add(new Ability{Name="New ability",Text="What the student may do.",Weight=10});
        FillAbilityGrid(abilities.Count-1);
        SaveAbilities();
        try{abilityGrid.Focus();abilityGrid.BeginEdit(true);}catch{}
    }
    void RemoveAbility() {
        abilityGrid.EndEdit();
        if(abilityGrid.CurrentRow==null || abilityGrid.CurrentRow.Index>=abilities.Count)return;
        int index=abilityGrid.CurrentRow.Index;
        string name=abilities[index].Name;
        abilities.RemoveAt(index);
        FillAbilityGrid(index);
        SaveAbilities();
        Report("Ability removed from the list: "+name+".");
    }
    // Follows the class shown on the Classroom page.
    void ShowAbilityClass(string cls) {
        cls=cls??"";
        if(cls==shownClass)return;
        shownClass=cls;RefreshAbilityList();
    }
    void RefreshAbilityList() {
        try {
            Dictionary<string,Ability> held=ClassHeld(shownClass,false);
            var lines=new List<string>();
            if(held!=null)foreach(var pair in held)lines.Add(pair.Key+"    —    "+pair.Value.Name);
            lines.Sort(StringComparer.CurrentCulture);
            heldList.BeginUpdate();heldList.Items.Clear();
            foreach(string line in lines)heldList.Items.Add(line);
            heldList.EndUpdate();
            heldTitle.Text=shownClass==""?"Held abilities":Bidi("Held in "+shownClass+" ("+lines.Count+")");
            ShowEmptyHint(heldList);
        } catch {}
    }
}

// The card shown on the classroom screen when an ability is won (top right, compact) or used (centre, large).
// Same non-activating, click-through overlay behaviour as the other banners.
public sealed class AbilityCard : Form {
    [DllImport("user32.dll",SetLastError=true)] static extern bool SetWindowPos(IntPtr window,IntPtr after,int x,int y,int width,int height,uint flags);
    // Design units: 460 × 176. Emblem on the left, text on the right.
    const float DesignWidth=460,DesignHeight=176,EmblemX=86,EmblemY=88,EmblemRadius=48,TextLeft=160,TextWidth=284;
    // Used: a ring charges around the emblem, then bursts. Won: the emblem pops in and bursts at once.
    const double FadeIn=150,Charge=380,Burst=420;
    double Moving {get{return used?Charge+Burst:120+Burst;}} // after this nothing moves and the card is not repainted
    static readonly Color Orange=Color.FromArgb(255,146,52),Glow=Color.FromArgb(255,206,120);
    readonly Timer animation=new Timer();
    readonly System.Diagnostics.Stopwatch elapsed=new System.Diagnostics.Stopwatch();
    int displayMilliseconds;
    float nameSize=30,nameLimit=30,studentSize=20; // measured once per card, not on every frame
    string ability="",text="",student="";
    bool used;

    public AbilityCard() {
        FormBorderStyle=FormBorderStyle.None;ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;
        AutoScaleMode=AutoScaleMode.None;BackColor=PointBanner.Navy;DoubleBuffered=true;
        Opacity=0;TopMost=true;
        animation.Interval=25;
        animation.Tick+=delegate {
            try {
                double ms=elapsed.Elapsed.TotalMilliseconds;
                if(ms>=displayMilliseconds){Dismiss();return;}
                double progress=Math.Max(0,Math.Min(1,Math.Min(ms/FadeIn,(displayMilliseconds-ms)/250.0)));
                double opacity=0.97*progress*progress*(3-2*progress);
                if(Opacity!=opacity)Opacity=opacity; // unchanged once fully shown
                if(ms<Moving+50)Invalidate(); // repaint only while something moves
            } catch {Dismiss();} // A visual effect must never interrupt scoring.
        };
    }
    protected override bool ShowWithoutActivation {get{return true;}}
    protected override CreateParams CreateParams {
        get {var p=base.CreateParams;p.ExStyle|=0x08000000|0x00000080|0x00000020|0x00080000;return p;}
    }
    protected override void WndProc(ref Message m) {
        if(m.Msg==0x0021){m.Result=new IntPtr(3);return;} // MA_NOACTIVATE
        if(m.Msg==0x0084){m.Result=new IntPtr(-1);return;} // HTTRANSPARENT
        base.WndProc(ref m);
    }
    public void Present(string abilityName,string abilityText,string studentName,bool wasUsed,int seconds,Screen screen) {
        animation.Stop();elapsed.Reset();Opacity=0;
        ability=abilityName??"";text=abilityText??"";student=studentName??"";used=wasUsed;
        Bounds=Placement(screen.Bounds,used);int width=Bounds.Width;
        using(Graphics measure=CreateGraphics()) {
            float scale=width/DesignWidth;
            nameSize=FitSize(measure,ability,30,15,TextWidth,scale);nameLimit=FitSize(measure,ability,36,15,TextWidth+12,scale);
            studentSize=FitSize(measure,student,20,12,TextWidth,scale);
        }
        using(var shape=PointBanner.Rounded(new RectangleF(0,0,ClientSize.Width,ClientSize.Height),20*width/DesignWidth)) {
            Region oldRegion=Region;Region=new Region(shape);if(oldRegion!=null)oldRegion.Dispose();
        }
        Invalidate();if(!Visible)Show();
        if(!SetWindowPos(Handle,new IntPtr(-1),Left,Top,Width,Height,0x0010|0x0040)) {
            Hide();throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        }
        displayMilliseconds=Math.Max(1,seconds)*1000;
        elapsed.Restart();animation.Start();
    }
    public void Dismiss(){animation.Stop();elapsed.Reset();Hide();}
    // Won: top right of the screen, mirroring the rank-change banner; below the point banner when the screen
    // is too narrow for both. Used: large, in the middle of the screen.
    internal static Rectangle Placement(Rectangle area,bool used) {
        if(used) {
            int wide=Math.Min(area.Width-32,Math.Max(520,Math.Min(980,(int)(area.Width*0.5))));
            int tall=(int)(wide*DesignHeight/DesignWidth);
            return new Rectangle(area.Left+(area.Width-wide)/2,area.Top+(int)(area.Height*0.45)-tall/2,wide,tall);
        }
        int width=Math.Max(320,Math.Min(560,(int)(area.Width*0.29)));
        int height=(int)(width*DesignHeight/DesignWidth);
        int left=area.Right-16-width,top=area.Top+16;
        Rectangle point=PointBanner.BannerBounds(area);
        if(left<point.Right+8)top=point.Bottom+12;
        return new Rectangle(left,top,width,height);
    }

    static double Ease(double p){p=Math.Max(0,Math.Min(1,p));return p*p*(3-2*p);}
    // Text has no transparency of its own, so it fades in by moving from the card's colour to its own.
    static Color Fade(Color color,double t) {
        t=Math.Max(0,Math.Min(1,t));Color from=Color.FromArgb(14,28,46);
        return Color.FromArgb((int)(from.R+(color.R-from.R)*t),(int)(from.G+(color.G-from.G)*t),(int)(from.B+(color.B-from.B)*t));
    }
    static bool Arabic(string s){foreach(char ch in s)if(ch>='֐' && ch<='ࣿ')return true;return false;}
    protected override void OnPaint(PaintEventArgs e) {
        base.OnPaint(e);
        Graphics g=e.Graphics;float scale=ClientSize.Width/DesignWidth;
        double ms=elapsed.Elapsed.TotalMilliseconds;
        double burstStart=used?Charge:120,burst=(ms-burstStart)/Burst; // below 0 before the burst, above 1 after it
        // Emblem size: grows in, and pops at the burst.
        double pop=burst>=0 && burst<1?1+0.32*(1-burst)*(1-burst):1;
        double size=(used?1:Ease(ms/260))*pop;
        float shake=used && ms<Charge?(float)(1.6*Math.Sin(ms/22.0)*(ms/Charge)):0;
        var state=g.Save();g.ScaleTransform(scale,scale);g.SmoothingMode=SmoothingMode.AntiAlias;
        PointBanner.Surface(g,DesignWidth,DesignHeight,17,Orange);
        float cx=EmblemX+shake,cy=EmblemY;
        // Slow rays behind the emblem; they settle after the first seconds.
        double turn=Math.Min(ms,Moving)/1500.0;
        using(var ray=new SolidBrush(Color.FromArgb(used && ms<Charge?10:24,Orange)))
            for(int i=0;i<10;i++) {
                double a=turn+i*Math.PI/5,b=a+Math.PI/14;
                g.FillPolygon(ray,new PointF[]{new PointF(cx,cy),new PointF(cx+(float)Math.Cos(a)*84,cy+(float)Math.Sin(a)*84),new PointF(cx+(float)Math.Cos(b)*84,cy+(float)Math.Sin(b)*84)});
            }
        // Used: the ring that charges up before the burst.
        if(used && ms<Charge+Burst)
            using(var ring=new Pen(Color.FromArgb(burst<0?255:(int)(255*(1-Math.Min(1,burst))),Glow),5){StartCap=LineCap.Round,EndCap=LineCap.Round})
                g.DrawArc(ring,cx-EmblemRadius-10,cy-EmblemRadius-10,(EmblemRadius+10)*2,(EmblemRadius+10)*2,-90,(float)Math.Max(1,360*Math.Min(1,ms/Charge)));
        // The burst: short sparks flying outwards.
        if(burst>=0 && burst<1)
            using(var spark=new Pen(Color.FromArgb((int)(255*(1-burst)),Glow),3.5f){StartCap=LineCap.Round,EndCap=LineCap.Round})
                for(int i=0;i<12;i++) {
                    double a=i*Math.PI/6+0.26;float near=(float)(EmblemRadius+12+burst*30),far=near+(float)(18*(1-burst)+4);
                    g.DrawLine(spark,cx+(float)Math.Cos(a)*near,cy+(float)Math.Sin(a)*near,cx+(float)Math.Cos(a)*far,cy+(float)Math.Sin(a)*far);
                }
        if(size>0.02) {
            var emblem=g.Save();
            g.TranslateTransform(cx,cy);g.ScaleTransform((float)size,(float)size);
            var disc=new RectangleF(-EmblemRadius,-EmblemRadius,EmblemRadius*2,EmblemRadius*2);
            using(var fill=new LinearGradientBrush(RectangleF.Inflate(disc,1,1),Color.FromArgb(255,176,74),Color.FromArgb(236,104,28),90f))g.FillEllipse(fill,disc);
            using(var edge=new Pen(Glow,3))g.DrawEllipse(edge,disc);
            // Lightning bolt.
            PointF[] bolt={new PointF(9,-31),new PointF(-17,5),new PointF(-2,5),new PointF(-9,31),new PointF(17,-7),new PointF(2,-7)};
            using(var shadow=new SolidBrush(Color.FromArgb(70,120,40,0))) {
                var shifted=new PointF[bolt.Length];
                for(int i=0;i<bolt.Length;i++)shifted[i]=new PointF(bolt[i].X+2,bolt[i].Y+3);
                g.FillPolygon(shadow,shifted);
            }
            using(var white=new LinearGradientBrush(new RectangleF(-20,-33,40,66),Color.White,Color.FromArgb(255,236,150),90f))g.FillPolygon(white,bolt);
            g.Restore(emblem);
        }
        g.Restore(state);
        // Text arrives just after the emblem; when an ability is used, the name pops with the burst.
        double show=used?1:Ease((ms-140)/320);
        double namePop=used && burst>=0 && burst<1?1+0.16*(1-burst)*(1-burst):1;
        PointBanner.Draw(g,used?"ABILITY USED":"NEW ABILITY",14,Fade(Color.FromArgb(255,176,96),show),new RectangleF(TextLeft,16,TextWidth,22),scale,false);
        // The pop may not push a long name past the edges of the card.
        PointBanner.Draw(g,ability,(float)Math.Min(nameSize*namePop,Math.Max(nameSize,nameLimit)),Fade(Color.White,show),new RectangleF(TextLeft-8,38,TextWidth+16,46),scale,Arabic(ability));
        PointBanner.Draw(g,student,studentSize,Fade(Color.FromArgb(186,230,253),show),new RectangleF(TextLeft,84,TextWidth,30),scale,true);
        DrawWrapped(g,text,13.5f,Fade(PointBanner.Mist,show),new RectangleF(TextLeft,116,TextWidth,46),scale);
    }
    // Largest size from start down to smallest at which the text fits the width on one line.
    static float FitSize(Graphics g,string value,float start,float smallest,float width,float scale) {
        for(float size=start;size>smallest;size-=1)
            using(var font=new Font("Segoe UI",size*scale,FontStyle.Bold,GraphicsUnit.Pixel))
                if(TextRenderer.MeasureText(g,value,font,new Size(Int32.MaxValue,Int32.MaxValue),TextFormatFlags.SingleLine|TextFormatFlags.NoPrefix).Width<=(int)(width*scale))return size;
        return smallest;
    }
    // Up to two centred lines, for what the ability allows.
    static void DrawWrapped(Graphics g,string value,float size,Color color,RectangleF box,float scale) {
        Rectangle bounds=new Rectangle((int)(box.X*scale),(int)(box.Y*scale),(int)(box.Width*scale),(int)(box.Height*scale));
        using(var font=new Font("Segoe UI",size*scale,FontStyle.Bold,GraphicsUnit.Pixel)) {
            TextFormatFlags flags=TextFormatFlags.WordBreak|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix|TextFormatFlags.HorizontalCenter|TextFormatFlags.Top;
            if(Arabic(value))flags|=TextFormatFlags.RightToLeft;
            TextRenderer.DrawText(g,value,font,bounds,color,flags);
        }
    }
    protected override void Dispose(bool disposing){if(disposing){animation.Dispose();elapsed.Stop();}base.Dispose(disposing);}
}
// The strip directly under the point banner (a separate window of the same width). For a new ability it is
// wiped in from left to right with a bright edge; under a SELECTED banner it shows at once what the student
// holds. It lives exactly as long as the banner above it.
// Speed: both looks of the strip (empty and filled) are drawn once into pictures when it is shown. Each frame of
// the animation only copies part of those pictures to the screen, so frames stay cheap on a slow laptop.
public sealed class AbilityStrip : Form {
    [DllImport("user32.dll",SetLastError=true)] static extern bool SetWindowPos(IntPtr window,IntPtr after,int x,int y,int width,int height,uint flags);
    const float DesignWidth=660,DesignHeight=92,TextLeft=96,TextRight=640;
    const double Wipe=700; // ms for the orange to cross the strip; the strip's time on screen does not change
    static readonly Color Orange=Color.FromArgb(255,146,52),Glow=Color.FromArgb(255,206,120);
    readonly Timer animation=new Timer();
    readonly System.Diagnostics.Stopwatch elapsed=new System.Diagnostics.Stopwatch();
    int displayMilliseconds;double fadeIn=120;
    bool won;
    string name=""; // the ability shown
    public string AbilityName{get{return name;}}
    Bitmap empty,full;
    public AbilityStrip() {
        FormBorderStyle=FormBorderStyle.None;ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;
        AutoScaleMode=AutoScaleMode.None;BackColor=Color.FromArgb(5,30,52);DoubleBuffered=true;
        Opacity=0;TopMost=true;
        animation.Interval=16;
        animation.Tick+=delegate {
            try {
                double ms=elapsed.Elapsed.TotalMilliseconds;
                if(ms>=displayMilliseconds){Dismiss();return;}
                double progress=Math.Max(0,Math.Min(1,Math.Min(ms/fadeIn,(displayMilliseconds-ms)/250.0)));
                double opacity=0.97*progress*progress*(3-2*progress);
                if(Opacity!=opacity)Opacity=opacity;
                if(won && ms<Wipe+40)Invalidate(); // repaint only while it wipes in
            } catch {Dismiss();} // A visual effect must never interrupt scoring.
        };
    }
    protected override bool ShowWithoutActivation {get{return true;}}
    protected override CreateParams CreateParams {
        get {var p=base.CreateParams;p.ExStyle|=0x08000000|0x00000080|0x00000020|0x00080000;return p;}
    }
    protected override void WndProc(ref Message m) {
        if(m.Msg==0x0021){m.Result=new IntPtr(3);return;} // MA_NOACTIVATE
        if(m.Msg==0x0084){m.Result=new IntPtr(-1);return;} // HTTRANSPARENT
        base.WndProc(ref m);
    }
    // Makes the window ahead of time, without showing it.
    public void Prepare(){IntPtr handle=Handle;}
    public void Present(string abilityName,string abilityText,bool isNew,int milliseconds,Screen screen,bool underBanner) {
        animation.Stop();elapsed.Reset();
        won=isNew;name=abilityName??"";
        Rectangle banner=PointBanner.BannerBounds(screen.Bounds);
        int width=banner.Width,height=(int)Math.Round(width*DesignHeight/DesignWidth),gap=Math.Max(4,width*6/660);
        Bounds=new Rectangle(banner.X,underBanner?banner.Bottom+gap:banner.Y,width,height);
        float scale=ClientSize.Width/DesignWidth;
        using(var shape=PointBanner.Rounded(new RectangleF(0,0,ClientSize.Width,ClientSize.Height),20*scale)) {
            Region old=Region;Region=new Region(shape);if(old!=null)old.Dispose();
        }
        RenderPictures(abilityName??"",abilityText??"",won?"NEW ABILITY!":"HOLDS AN ABILITY");
        fadeIn=won?120:200; // under SELECTED it comes in together with the banner
        Opacity=0;Invalidate();
        if(!Visible)Show();
        if(!SetWindowPos(Handle,new IntPtr(-1),Left,Top,Width,Height,0x0010|0x0040)) {
            Hide();throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        }
        displayMilliseconds=Math.Max(1000,milliseconds);
        elapsed.Restart();animation.Start();
    }
    // Keeps the strip as it is (the fill carries on if it has not finished) and makes it end the given time from now.
    public void Extend(int milliseconds) {
        if(!Visible || !elapsed.IsRunning)return;
        displayMilliseconds=(int)elapsed.Elapsed.TotalMilliseconds+Math.Max(1000,milliseconds);
    }
    public void Dismiss(){animation.Stop();elapsed.Reset();Hide();}
    static bool Arabic(string s){foreach(char ch in s)if(ch>='\u0590' && ch<='\u08ff')return true;return false;}
    void RenderPictures(string name,string text,string label) {
        DisposePictures();
        int w=Math.Max(1,ClientSize.Width),h=Math.Max(1,ClientSize.Height);
        empty=new Bitmap(w,h,System.Drawing.Imaging.PixelFormat.Format32bppPArgb);
        full=new Bitmap(w,h,System.Drawing.Imaging.PixelFormat.Format32bppPArgb);
        using(Graphics g=Graphics.FromImage(empty))DrawStrip(g,w,false,name,text,label);
        using(Graphics g=Graphics.FromImage(full))DrawStrip(g,w,true,name,text,label);
    }
    void DisposePictures(){if(empty!=null)empty.Dispose();if(full!=null)full.Dispose();empty=full=null;}
    // filled: the orange band, emblem and text; otherwise only the dark frame the orange wipes across.
    static void DrawStrip(Graphics g,int pixelWidth,bool filled,string name,string text,string label) {
        float scale=pixelWidth/DesignWidth;
        var state=g.Save();g.ScaleTransform(scale,scale);g.SmoothingMode=SmoothingMode.AntiAlias;
        using(var background=new LinearGradientBrush(new RectangleF(0,0,DesignWidth,DesignHeight),Color.FromArgb(5,36,61),Color.FromArgb(3,12,31),90f))g.FillRectangle(background,0,0,DesignWidth,DesignHeight);
        var panel=new RectangleF(7,7,DesignWidth-14,DesignHeight-14);
        using(var shape=PointBanner.Rounded(panel,18)) {
            using(var fill=new LinearGradientBrush(panel,Color.FromArgb(9,40,67),Color.FromArgb(3,14,34),90f))g.FillPath(fill,shape);
            if(filled)using(var orange=new LinearGradientBrush(panel,Color.FromArgb(92,Orange),Color.FromArgb(44,Orange),90f))g.FillPath(orange,shape);
            for(int w=12;w>=3;w-=3)using(var glowPen=new Pen(Color.FromArgb(16,Orange),w))g.DrawPath(glowPen,shape);
            using(var edgePen=new Pen(Color.FromArgb(filled?255:120,Orange),2))g.DrawPath(edgePen,shape);
        }
        if(filled) {
            float cx=50,cy=DesignHeight/2,r=27;
            var disc=new RectangleF(cx-r,cy-r,r*2,r*2);
            using(var discFill=new LinearGradientBrush(RectangleF.Inflate(disc,1,1),Color.FromArgb(255,176,74),Color.FromArgb(236,104,28),90f))g.FillEllipse(discFill,disc);
            using(var ring=new Pen(Glow,2.5f))g.DrawEllipse(ring,disc);
            PointF[] bolt={new PointF(5,-18),new PointF(-10,3),new PointF(-1,3),new PointF(-5,18),new PointF(10,-4),new PointF(1,-4)};
            for(int i=0;i<bolt.Length;i++)bolt[i]=new PointF(cx+bolt[i].X,cy+bolt[i].Y);
            using(var white=new SolidBrush(Color.FromArgb(255,250,230)))g.FillPolygon(white,bolt);
        }
        g.Restore(state);
        if(!filled)return;
        float left=TextLeft*scale,width=(TextRight-TextLeft)*scale;
        TextFormatFlags centre=TextFormatFlags.SingleLine|TextFormatFlags.NoPrefix|TextFormatFlags.EndEllipsis|TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter;
        using(var labelFont=new Font("Segoe UI",12*scale,FontStyle.Bold,GraphicsUnit.Pixel))
            TextRenderer.DrawText(g,label,labelFont,new Rectangle((int)left,(int)(9*scale),(int)width,(int)(18*scale)),Color.FromArgb(255,190,120),centre);
        // The name as large as fits on one line, from 28 down to 15.
        for(float size=28;;size-=1)
            using(var font=new Font("Segoe UI",size*scale,FontStyle.Bold,GraphicsUnit.Pixel))
                if(size<=15 || TextRenderer.MeasureText(g,name,font,new Size(Int32.MaxValue,Int32.MaxValue),TextFormatFlags.SingleLine|TextFormatFlags.NoPrefix).Width<=(int)width) {
                    TextRenderer.DrawText(g,name,font,new Rectangle((int)left,(int)(24*scale),(int)width,(int)(38*scale)),Color.White,Arabic(name)?centre|TextFormatFlags.RightToLeft:centre);
                    break;
                }
        if(text!="")using(var textFont=new Font("Segoe UI",13*scale,FontStyle.Bold,GraphicsUnit.Pixel))
            TextRenderer.DrawText(g,text,textFont,new Rectangle((int)left,(int)(61*scale),(int)width,(int)(20*scale)),Color.FromArgb(255,226,190),Arabic(text)?centre|TextFormatFlags.RightToLeft:centre);
    }
    protected override void OnPaintBackground(PaintEventArgs e){} // the pictures cover the whole window
    protected override void OnPaint(PaintEventArgs e) {
        if(empty==null || full==null)return;
        Graphics g=e.Graphics;
        double ms=won?elapsed.Elapsed.TotalMilliseconds:Wipe;
        double p=Math.Max(0,Math.Min(1,ms/Wipe)),reach=1-(1-p)*(1-p)*(1-p); // fast, slowing at the end
        int edge=(int)Math.Round(full.Width*reach);
        if(edge<full.Width)g.DrawImageUnscaled(empty,0,0);
        if(edge>0)g.DrawImage(full,new Rectangle(0,0,edge,full.Height),new Rectangle(0,0,edge,full.Height),GraphicsUnit.Pixel);
        if(edge>0 && edge<full.Width) {
            int glowWidth=Math.Max(3,full.Width/120);
            using(var bright=new SolidBrush(Color.FromArgb((int)(230*(1-reach*0.5)),Glow)))g.FillRectangle(bright,edge-glowWidth/2,full.Height/10,glowWidth,full.Height-full.Height/5);
        }
    }
    protected override void Dispose(bool disposing){if(disposing){animation.Dispose();DisposePictures();}base.Dispose(disposing);}
}
}
