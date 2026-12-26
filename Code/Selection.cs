namespace ClassroomScan {
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

// Class and week pickers: the same two cells you would change in Excel (leaderboard B4 and F4),
// filled from the lists on the settings sheet. Also reconnects last time's workbook at start.
public partial class ScanForm {
    const string SetupSheet="الإعدادات";
    readonly ComboBox classPicker=new ComboBox();
    readonly ComboBox weekPicker=new ComboBox();
    readonly List<string> classNames=new List<string>(); // classes listed in the workbook that have a sheet

    void BuildSelectors(TableLayoutPanel parent) {
        var row=Flow();
        classPicker.DropDownStyle=ComboBoxStyle.DropDownList;classPicker.Width=Theme.S(170);classPicker.Enabled=false;
        classPicker.SelectionChangeCommitted+=delegate{ApplySelector(classPicker,"B4","class");};
        Field(row,"Class",classPicker);
        weekPicker.DropDownStyle=ComboBoxStyle.DropDownList;weekPicker.Width=Theme.S(190);weekPicker.Enabled=false;
        weekPicker.SelectionChangeCommitted+=delegate{ChooseWeek();};
        Field(row,"Week",weekPicker);
        // Choosing here changes the leaderboard in Excel, exactly as choosing it there.
        tips.SetToolTip(classPicker,"Also changes the class on the leaderboard in Excel.");
        tips.SetToolTip(weekPicker,"Also changes the week on the leaderboard in Excel.");
        parent.Controls.Add(row);
    }
    bool HasSheet(string name) {
        try {object sheet=book.Worksheets[name];return sheet!=null;}
        catch {return false;}
    }
    // Reads the class list (A5:A28) and period list (D5:D25) of the settings sheet. If that sheet is
    // missing or laid out differently the pickers stay disabled and Excel is used as before.
    void LoadSelectors() {
        classNames.Clear();classPicker.Items.Clear();weekPicker.Items.Clear();
        try {
            dynamic setup=book.Worksheets[SetupSheet];
            object[,] classes=(object[,])RangeOf((object)setup,"A5:A28").Value2;
            object[,] weeks=(object[,])RangeOf((object)setup,"D5:D25").Value2;
            for(int r=classes.GetLowerBound(0);r<=classes.GetUpperBound(0);r++) {
                string name=Convert.ToString(classes[r,classes.GetLowerBound(1)]);
                if(String.IsNullOrWhiteSpace(name) || classNames.Contains(name) || !HasSheet(name))continue;
                classNames.Add(name);classPicker.Items.Add(name);
            }
            for(int r=weeks.GetLowerBound(0);r<=weeks.GetUpperBound(0);r++) {
                string week=Convert.ToString(weeks[r,weeks.GetLowerBound(1)]);
                if(String.IsNullOrWhiteSpace(week) || weekPicker.Items.Contains(week))continue;
                weekPicker.Items.Add(week);
            }
            if(weekPicker.Items.Count>0)weekPicker.Items.Insert(0,AutoWeekItem);
        } catch {classNames.Clear();classPicker.Items.Clear();weekPicker.Items.Clear();}
        classPicker.Enabled=classPicker.Items.Count>0;weekPicker.Enabled=weekPicker.Items.Count>0;
    }
    // Shows what Excel currently holds; never writes. Called by the one-second preview.
    void SyncSelectors(string cls,string week) {
        SyncSelector(classPicker,cls);
        if(weekPicker.DroppedDown || weekPicker.Items.Count==0)return;
        bool automatic=AutoWeekHolds(week);
        string first=automatic?Bidi(AutoWeekItem+" · "+week):AutoWeekItem;
        if((string)weekPicker.Items[0]!=first)weekPicker.Items[0]=first;
        if(!automatic)SyncSelector(weekPicker,week);
        else if(weekPicker.SelectedIndex!=0)weekPicker.SelectedIndex=0;
    }
    static void SyncSelector(ComboBox picker,string value) {
        if(picker.DroppedDown)return; // do not move the list while the teacher is choosing
        int index=-1;string wanted=Normal(value);
        for(int i=0;i<picker.Items.Count;i++)if(Normal(picker.Items[i])==wanted){index=i;break;}
        if(picker.SelectedIndex!=index)picker.SelectedIndex=index;
    }
    // Writes leaderboard B4 or F4 and saves the workbook; nothing happens when it already holds the value.
    void WriteChoice(dynamic board,string cell,string value,string what) {
        dynamic target=RangeOf((object)board,cell);
        object before=target.Value2;
        if(Normal(before)==Normal(value))return;
        if((bool)target.HasFormula)throw new Exception("leaderboard "+cell+" contains a formula.");
        if((bool)board.ProtectContents && (bool)target.Locked)throw new Exception("the leaderboard sheet is protected. Choose the "+what+" in Excel.");
        target.Value2=value;
        excel.Calculate();
        book.Save();
        if(!(bool)book.Saved)throw new Exception("Excel did not confirm the save.");
        Report("Leaderboard "+what+" set to "+value+" (was "+Convert.ToString(before)+").");
    }
    bool ApplySelector(ComboBox picker,string cell,string what) {
        string value=picker.SelectedItem as string;
        if(value==null)return false;
        if(busy){Fail("Excel is still saving. Choose the "+what+" again in a moment.");return false;}
        busy=true;
        bool done=false;
        ClassRead after=null; // one read after the change, shared by the preview and the leaderboard
        try {
            CheckBook();
            WriteChoice(book.Worksheets[BoardSheet],cell,value,what);
            done=true;
            try{after=ReadClass();}catch{}
        } catch(Exception e) {Fail("The "+what+" was not changed: "+e.Message);}
        finally {busy=false;}
        RefreshPreview(after);   // shows what Excel now holds, also after a failure
        RefreshLeaderboard(null,null,after);
        return done;
    }
    // At start: if the workbook used last time is open in Excel, select and connect it.
    void AutoConnect() {
        try {
            string remembered=settings.Get("workbook","");
            if(remembered=="" || book!=null)return;
            for(int i=0;i<books.Items.Count;i++) {
                if(!String.Equals(((BookChoice)books.Items[i]).Path,remembered,StringComparison.OrdinalIgnoreCase))continue;
                books.SelectedIndex=i;
                ConnectSelected();
                if(book!=null)Report("Reconnected to the workbook used last time. Turn on scoring when ready.");
                return;
            }
        } catch {}
    }
}
}
