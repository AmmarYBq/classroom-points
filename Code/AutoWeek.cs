namespace ClassroomScan {
using System;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

// "Automatic" in the Week list: the week is worked out from today's date, counting Sunday-to-Thursday school
// weeks from week 1, which the teacher sets once. It is written to leaderboard F4 like any other week choice:
// after connecting the workbook, when Automatic is chosen and when a new week starts. A change made in Excel
// in between is left alone until one of those happens.
public partial class ScanForm {
    const string AutoWeekItem="Automatic";  // first entry of the Week list
    const string TotalPeriod="الإجمالي";    // the whole term: a view, not a week
    DateTime autoWeekSunday=DateTime.MinValue; // Sunday of the week F4 was last set for, in this connection
    string autoWeekLabel="",autoWeekProblem="";
    bool autoWeekOver; // today is past the last week of the class sheet
    readonly Label firstWeekInfo=new Label();

    DateTime? FirstWeek {get {
        DateTime day;
        return DateTime.TryParseExact(settings.Get("week-start",""),"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out day)?(DateTime?)day:null;
    }}
    bool AutoWeekOn {get{return settings.GetBool("week-auto",false) && FirstWeek.HasValue;}}
    bool AutoWeekDue {get{return AutoWeekOn && autoWeekSunday!=ScoringRules.WeekSunday(DateTime.Today);}}
    // True while Excel holds the week that Automatic set for today.
    bool AutoWeekHolds(string week){return AutoWeekOn && !AutoWeekDue && week==autoWeekLabel;}
    // Added to the line under the class and week lists.
    string AutoWeekNote(string week) {
        if(!AutoWeekOn)return "";
        if(!AutoWeekHolds(week))return "   ·   Automatic week paused (choose Automatic to return)";
        return autoWeekOver?"   ·   Automatic: the last week has passed (see Options)":"   ·   Automatic week";
    }

    // Writes today's week to leaderboard F4. Throws when that is not possible; the caller reports it.
    void ApplyAutoWeek() {
        CheckBook();
        dynamic board=book.Worksheets[BoardSheet];
        object rawClass,rawWeek;ReadChoice(board,out rawClass,out rawWeek);
        string cls=Convert.ToString(rawClass);
        if(String.IsNullOrWhiteSpace(cls) || !HasSheet(cls))cls=classNames.Count>0?classNames[0]:"";
        if(cls=="")throw new Exception("choose a class in leaderboard B4.");
        dynamic sheet=book.Worksheets[cls];
        object[,] headers=(object[,])RangeOf((object)sheet,"E9:X9").Value2;
        int last=0;
        for(int c=1;c<=20;c++)if(Normal(headers[1,c])!="")last=c;
        DateTime today=DateTime.Today;
        int week=ScoringRules.SchoolWeek(FirstWeek.Value,today);
        int column=Math.Max(1,Math.Min(last,week));
        string label=last==0?"":Normal(headers[1,column]);
        if(label=="")throw new Exception("the week headings in "+cls+" (E9:X9) are incomplete.");
        // The entry of the workbook's own period list, when there is one, so Excel's drop-down accepts it.
        string value=Convert.ToString(headers[1,column]);
        for(int i=1;i<weekPicker.Items.Count;i++)if(Normal(weekPicker.Items[i])==label){value=(string)weekPicker.Items[i];break;}
        WriteChoice(board,"F4",value,"week");
        autoWeekSunday=ScoringRules.WeekSunday(today);autoWeekLabel=label;autoWeekOver=week>last;autoWeekProblem="";
        if(week<1)Report("Automatic week: week 1 has not started yet, so the sheet is on "+label+".");
        else if(week>last)Report("Automatic week: the last week has passed; staying on "+label+". Set the new week 1 in Options.");
        else Report("Automatic week: "+label+".");
    }
    // Sets the week when one is due. asked: the teacher has just asked for it, so a failure is announced like
    // any other; the once-a-second check shows it once and keeps trying quietly.
    void AutoWeekTick(bool asked=false) {
        if(busy || book==null || !AutoWeekDue)return;
        busy=true;
        bool set=false;
        try {
            if(!asked && !(bool)excel.Ready)return; // a cell is being edited: try again in a second
            ApplyAutoWeek();
            set=true;
        } catch(Exception e) {
            string problem="The automatic week was not set: "+e.Message;
            if(asked)Fail(problem);
            else if(problem!=autoWeekProblem){Report(problem);status.ForeColor=Red;}
            autoWeekProblem=problem;
        } finally {busy=false;}
        if(set)RefreshLeaderboard(null,null);
    }
    // A choice made in the Week list.
    void ChooseWeek() {
        if(busy){Fail("Excel is still saving. Choose the week again in a moment.");return;}
        if(weekPicker.SelectedIndex==0) {
            if(!FirstWeek.HasValue && !AskFirstWeek()){RefreshPreview();return;}
            if(!SaveAutoWeek(true))return;
            autoWeekSunday=DateTime.MinValue;
            AutoWeekTick(true);
            RefreshPreview();
            return;
        }
        // A numbered week turns Automatic off. The total only shows the term's points, so Automatic stays on.
        bool turnOff=AutoWeekOn && Normal(weekPicker.SelectedItem)!=TotalPeriod && SaveAutoWeek(false);
        if(ApplySelector(weekPicker,"F4","week") && turnOff)Report("Week set by hand. Automatic week is off; choose Automatic in the Week list to turn it on again.");
    }
    bool SaveAutoWeek(bool on) {
        try{settings.SetBool("week-auto",on);return true;}
        catch(Exception e){Fail("The automatic week option was not saved: "+e.Message);return false;}
    }

    // ── Week 1 ─────────────────────────────────────────────────────────────────────
    static string WeekDates(DateTime sunday) {
        return sunday.ToString("dddd d MMMM",CultureInfo.InvariantCulture)+" to "+sunday.AddDays(4).ToString("dddd d MMMM yyyy",CultureInfo.InvariantCulture);
    }
    void BuildAutoWeekControls(TableLayoutPanel parent) {
        Heading(parent,"Automatic week","Choose Automatic in the Week list on the Classroom page and the week follows the calendar. School weeks run Sunday to Thursday; Friday and Saturday still count as the week that has just ended.");
        firstWeekInfo.AutoSize=true;firstWeekInfo.ForeColor=Ink;firstWeekInfo.Margin=new Padding(0,Theme.S(6),0,Theme.S(6));
        parent.Controls.Add(firstWeekInfo);
        parent.Controls.Add(Button("Set week 1…",delegate {
            if(!AskFirstWeek())return;
            AutoWeekTick(true);RefreshPreview();
        },false));
        Note(parent,"After a week with no school, set week 1 one week later so that the numbering carries on where it stopped.");
        ShowFirstWeek();
    }
    void ShowFirstWeek() {
        DateTime? first=FirstWeek;
        firstWeekInfo.Text=first.HasValue?"Week 1: "+WeekDates(first.Value):"Week 1 is not set yet.";
    }
    // Asks which week is week 1 and saves it. False when cancelled or not saved.
    bool AskFirstWeek() {
        using(var dialog=new Form{Text="Week 1",FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false,ShowInTaskbar=false,
                                  StartPosition=FormStartPosition.CenterParent,Font=Font,ForeColor=Ink,BackColor=Theme.Surface,
                                  AutoScaleMode=AutoScaleMode.None,ClientSize=new Size(Theme.S(440),Theme.S(210))}) {
            var layout=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,Padding=new Padding(Theme.S(20),Theme.S(16),Theme.S(20),Theme.S(12))};
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            layout.Controls.Add(new Label{Text="Pick any day in week 1 of the term.",AutoSize=true,Font=Theme.Face(11f,true),Margin=new Padding(0,0,0,Theme.S(8))});
            var picker=new DateTimePicker{Format=DateTimePickerFormat.Long,Width=Theme.S(300),Margin=new Padding(0,0,0,Theme.S(8))};
            picker.Value=FirstWeek??ScoringRules.WeekSunday(DateTime.Today);
            layout.Controls.Add(picker);
            var preview=new Label{AutoSize=true,ForeColor=Muted,Margin=new Padding(0,0,0,Theme.S(12))};
            layout.Controls.Add(preview);
            EventHandler show=delegate {
                DateTime sunday=ScoringRules.WeekSunday(picker.Value);
                int week=ScoringRules.SchoolWeek(sunday,DateTime.Today);
                preview.Text="Week 1: "+WeekDates(sunday)+Environment.NewLine+(week<1?"Week 1 has not started yet.":"This week is week "+week+".");
            };
            picker.ValueChanged+=show;show(null,EventArgs.Empty);
            var buttons=Flow();
            var save=Button("Save",null,true);save.DialogResult=DialogResult.OK;
            var cancel=Button("Cancel",null,false);cancel.DialogResult=DialogResult.Cancel;
            buttons.Controls.Add(save);buttons.Controls.Add(cancel);
            layout.Controls.Add(buttons);
            dialog.Controls.Add(layout);dialog.AcceptButton=save;dialog.CancelButton=cancel;
            if(dialog.ShowDialog(this)!=DialogResult.OK)return false;
            try{settings.Set("week-start",ScoringRules.WeekSunday(picker.Value).ToString("yyyy-MM-dd",CultureInfo.InvariantCulture));}
            catch(Exception e){Fail("Week 1 was not saved: "+e.Message);return false;}
        }
        autoWeekSunday=DateTime.MinValue;
        ShowFirstWeek();
        Report("Week 1 saved.");
        return true;
    }
}
}
