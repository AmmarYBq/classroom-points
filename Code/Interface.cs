namespace ClassroomScan {
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using System.Diagnostics;

// Version 21 layout: a sidebar instead of tabs, the scoring switch and the connected class in a top bar
// that stays visible on every page, the latest action in a strip at the bottom, and a Classroom page
// that fits on one screen. Options that used to sit between the scoring buttons are on the Options page.
public partial class ScanForm {
    static readonly Color Ink=Theme.Ink;
    static readonly Color Muted=Theme.Muted;
    static readonly Color Green=Theme.Green;
    static readonly Color Red=Theme.Red;
    readonly Label studentLabel=new Label();
    readonly Label scoreLabel=new Label();
    readonly Label scoreCaption=new Label();
    readonly Label pageTitle=new Label();
    readonly Chip link=new Chip();
    readonly Dot statusDot=new Dot();
    readonly ToolTip tips=new ToolTip();
    readonly NumericUpDown mappingNumber=new NumericUpDown();
    readonly ComboBox nfcReaders=new ComboBox();
    readonly Button nfcButton=new RoundButton();
    readonly List<NavButton> navButtons=new List<NavButton>();
    readonly List<Panel> pages=new List<Panel>();
    readonly List<string> pageTitles=new List<string>();
    readonly Panel pageHost=new Panel();
    readonly TableLayoutPanel navList=new TableLayoutPanel();
    NfcPoller pcsc;

    // Opens a file or folder with its default program. If Windows refuses (a missing or
    // broken file association, or a momentary shell failure), Explorer is asked to open it
    // instead, and if that fails too the reason is shown in the status line; never throws.
    void OpenWithShell(string path,string what) {
        try { Process.Start(path); return; } catch(Exception first) {
            try { Process.Start("explorer.exe","\""+path+"\""); }
            catch { Report(what+" could not be opened: "+first.Message); }
        }
    }
    void OpenHelp() {
        string help=Path.Combine(folder,"READ-ME-FIRST.html");
        if(!File.Exists(help)) { Report("Help is missing: READ-ME-FIRST.html should be next to Classroom-Points.exe. Copy the whole Classroom-Points folder, not only the program."); return; }
        OpenWithShell(help,"Help");
    }
    void OpenDataFolder() {
        try { Directory.CreateDirectory(dataFolder); }
        catch(Exception e) { Report("The Data folder could not be opened: "+e.Message); return; }
        OpenWithShell(dataFolder,"The Data folder");
    }

    void InitializeUi() {
        Text="Classroom Points";
        Font=new Font("Segoe UI",10F);
        ForeColor=Ink;
        BackColor=Theme.Page;
        using(Graphics g=Graphics.FromHwnd(IntPtr.Zero))Theme.Scale=Math.Max(1f,g.DpiX/96f);
        ClientSize=new Size(Theme.S(1020),Theme.S(690));
        MinimumSize=new Size(Theme.S(900),Theme.S(600));
        StartPosition=FormStartPosition.CenterScreen;
        AutoScaleMode=AutoScaleMode.Dpi;

        // Shell: sidebar on the left; top bar, pages and status strip on the right.
        var shell=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,RowCount=1,Margin=Padding.Empty};
        shell.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,Theme.S(210)));shell.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        shell.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        Controls.Add(shell);

        var side=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=4,BackColor=Theme.Side,Margin=Padding.Empty,Padding=new Padding(0,Theme.S(6),0,Theme.S(10))};
        side.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        side.RowStyles.Add(new RowStyle(SizeType.Absolute,Theme.S(76)));side.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        side.RowStyles.Add(new RowStyle(SizeType.Percent,100));side.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        side.Controls.Add(new BrandMark{Text="Classroom Points",Caption="version 61",Dock=DockStyle.Fill,Margin=Padding.Empty},0,0);
        navList.Dock=DockStyle.Top;navList.AutoSize=true;navList.AutoSizeMode=AutoSizeMode.GrowAndShrink;navList.ColumnCount=1;navList.Margin=new Padding(0,Theme.S(6),0,0);
        navList.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        side.Controls.Add(navList,0,1);
        var links=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,Margin=Padding.Empty};
        links.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        links.Controls.Add(SideLink("Help",delegate{OpenHelp();}));
        links.Controls.Add(SideLink("Open Data folder",delegate{OpenDataFolder();}));
        side.Controls.Add(links,0,3);
        shell.Controls.Add(side,0,0);

        var main=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=5,Margin=Padding.Empty,BackColor=Theme.Page};
        main.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        main.RowStyles.Add(new RowStyle(SizeType.Absolute,Theme.S(62)));main.RowStyles.Add(new RowStyle(SizeType.Absolute,1));
        main.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        main.RowStyles.Add(new RowStyle(SizeType.Absolute,1));main.RowStyles.Add(new RowStyle(SizeType.Absolute,Theme.S(54)));
        shell.Controls.Add(main,1,0);

        // Top bar: page name, connected class and week, scoring switch.
        var top=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=5,RowCount=1,BackColor=Theme.Surface,Padding=new Padding(Theme.S(22),0,Theme.S(18),0),Margin=Padding.Empty};
        top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        top.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        pageTitle.Dock=DockStyle.Fill;pageTitle.TextAlign=ContentAlignment.MiddleLeft;pageTitle.Font=Theme.Face(15f,true);pageTitle.ForeColor=Ink;pageTitle.AutoEllipsis=true;pageTitle.UseMnemonic=false;pageTitle.Margin=Padding.Empty;
        top.Controls.Add(pageTitle,0,0);
        top.Controls.Add(violationChip,1,0);top.Controls.Add(violationsWaiting,2,0);
        link.Anchor=AnchorStyles.Right;link.Margin=new Padding(0,0,Theme.S(12),0);link.Text="No workbook connected";
        top.Controls.Add(link,3,0);
        armed.Pill=true;armed.OnText="SCORING ON";armed.OffText="PAUSED";armed.Anchor=AnchorStyles.Right;armed.Margin=Padding.Empty;
        armed.CheckedChanged+=delegate{UpdateState();};
        top.Controls.Add(armed,4,0);
        main.Controls.Add(top,0,0);
        main.Controls.Add(new Panel{Dock=DockStyle.Fill,BackColor=Theme.Line,Margin=Padding.Empty},0,1);
        pageHost.Dock=DockStyle.Fill;pageHost.Margin=Padding.Empty;pageHost.BackColor=Theme.Page;
        main.Controls.Add(pageHost,0,2);
        main.Controls.Add(new Panel{Dock=DockStyle.Fill,BackColor=Theme.Line,Margin=Padding.Empty},0,3);

        // Status strip: the latest action, visible from every page.
        var strip=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,RowCount=1,BackColor=Theme.Surface,Padding=new Padding(Theme.S(14),0,Theme.S(18),0),Margin=Padding.Empty};
        strip.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,Theme.S(34)));strip.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        strip.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        statusDot.Dock=DockStyle.Fill;statusDot.Margin=Padding.Empty;statusDot.ForeColor=Muted;strip.Controls.Add(statusDot,0,0);
        status.AutoSize=false;status.Dock=DockStyle.Fill;status.TextAlign=ContentAlignment.MiddleLeft;status.AutoEllipsis=true;status.Margin=new Padding(0,Theme.S(5),0,Theme.S(5));status.Text="Ready when you are.";
        EventHandler tone=delegate{UpdateStatusTone();};
        status.TextChanged+=tone;status.ForeColorChanged+=tone;
        strip.Controls.Add(status,1,0);
        main.Controls.Add(strip,0,4);

        var home=AddPage("Classroom","Classroom");
        BuildAbilitiesPage(AddPage("Abilities","Abilities"));
        BuildViolationsPage(AddPage("Violations","Behaviour violations"));
        BuildReportsPage(AddPage("Reports","Parent reports"));
        var options=AddPage("Options","Options");
        BuildBannerSettings(AddPage("Notifications","Notifications"));
        BuildSoundSettings(AddPage("Sounds","Sounds"));
        var setup=AddPage("Reader & cards","Reader & cards");
        var activity=AddPage("Activity","Activity");

        // ── Classroom ──────────────────────────────────────────────────────────────
        var connect=Card(home);
        Caption(connect,"Workbook, class and week");
        var connectionRow=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,ColumnCount=3,Margin=new Padding(0,Theme.S(6),0,0)};
        connectionRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        connectionRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));connectionRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        books.Dock=DockStyle.Fill;books.DropDownStyle=ComboBoxStyle.DropDownList;books.Margin=new Padding(0,Theme.S(6),Theme.S(10),0);connectionRow.Controls.Add(books,0,0);
        books.SelectedIndexChanged+=delegate{var b=books.SelectedItem as BookChoice;tips.SetToolTip(books,b==null?"":b.Path);};
        connectionRow.Controls.Add(Button("Refresh",delegate{RefreshBooks();},false),1,0);
        var connectButton=Button("Connect workbook",delegate{ConnectSelected();},true);connectButton.Margin=new Padding(0,0,0,Theme.S(6));
        connectionRow.Controls.Add(connectButton,2,0);
        connect.Controls.Add(connectionRow);
        // Class and week on the left, New points workbook on the right of the same line, so the whole
        // Classroom page fits the window without scrolling.
        var pickRow=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=2,RowCount=1,Margin=Padding.Empty};
        pickRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));pickRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        BuildSelectors(pickRow);
        var newBookButton=Button("New points workbook…",delegate{NewWorkbook();},false);newBookButton.Anchor=AnchorStyles.Right;newBookButton.Margin=Padding.Empty;
        tips.SetToolTip(newBookButton,"Saves an empty points workbook (leaderboard, analysis, settings, class template) to fill in.");
        pickRow.Controls.Add(newBookButton,1,0);
        connect.Controls.Add(pickRow);
        selection.AutoSize=false;selection.Dock=DockStyle.Top;selection.Height=Theme.S(20);selection.AutoEllipsis=true;selection.ForeColor=Muted;selection.Font=Theme.Face(9f,false);
        selection.Text="Open your workbook in desktop Excel, choose it above, then connect. Class and week also change the leaderboard in Excel.";selection.Margin=Padding.Empty;
        connect.Controls.Add(selection);

        var points=Card(home);
        var pointsHead=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,ColumnCount=2,Margin=Padding.Empty};
        pointsHead.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));pointsHead.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        var pointsTitle=Eyebrow("Award points");pointsTitle.Anchor=AnchorStyles.Left;pointsHead.Controls.Add(pointsTitle,0,0);
        BuildNumpadSwitch();numpadEnabled.Anchor=AnchorStyles.Right;pointsHead.Controls.Add(numpadEnabled,1,0);
        points.Controls.Add(pointsHead);
        // The student: number on the left, name in the middle, this week's points on the right.
        var hero=new CardPanel{BackColor=Theme.Well,Dock=DockStyle.Top,ColumnCount=3,RowCount=2,Height=Theme.S(96),Padding=new Padding(Theme.S(16),Theme.S(8),Theme.S(16),Theme.S(8)),Margin=new Padding(0,Theme.S(8),0,Theme.S(10))};
        hero.ColumnStyles.Clear();
        hero.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,Theme.S(140)));hero.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));hero.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,Theme.S(140)));
        hero.RowStyles.Add(new RowStyle(SizeType.Absolute,Theme.S(22)));hero.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        hero.Controls.Add(HeroCaption("Number",ContentAlignment.MiddleLeft),0,0);
        hero.Controls.Add(HeroCaption("Student",ContentAlignment.MiddleCenter),1,0);
        scoreCaption.Text="WEEKLY POINTS";HeroCaption(scoreCaption,ContentAlignment.MiddleCenter);hero.Controls.Add(scoreCaption,2,0);
        number.Minimum=1;number.Maximum=MaxStudent;number.Value=2;number.Font=Theme.Face(26f,true);number.Width=Theme.S(112);number.TextAlign=HorizontalAlignment.Center;
        number.BorderStyle=BorderStyle.FixedSingle;number.Anchor=AnchorStyles.Left;number.Margin=Padding.Empty;number.ValueChanged+=delegate{RefreshPreview();};
        hero.Controls.Add(number,0,1);
        studentLabel.Text="Connect a workbook to begin";studentLabel.Dock=DockStyle.Fill;studentLabel.Font=Theme.Face(19f,true);studentLabel.ForeColor=Ink;studentLabel.TextAlign=ContentAlignment.MiddleCenter;
        studentLabel.RightToLeft=RightToLeft.Yes;studentLabel.AutoEllipsis=true;studentLabel.Margin=new Padding(Theme.S(8),0,Theme.S(8),0);
        hero.Controls.Add(studentLabel,1,1);
        scoreLabel.Text="—";scoreLabel.Dock=DockStyle.Fill;scoreLabel.TextAlign=ContentAlignment.MiddleCenter;scoreLabel.ForeColor=Green;scoreLabel.Font=Theme.Face(28f,true);scoreLabel.Margin=Padding.Empty;
        hero.Controls.Add(scoreLabel,2,1);
        points.Controls.Add(hero);
        var actions=new TableLayoutPanel{Dock=DockStyle.Top,ColumnCount=3,RowCount=1,Height=Theme.S(62),Margin=Padding.Empty};
        actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,44));actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,32));actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,24));
        actions.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        actions.Controls.Add(Big("+1   Add point","Ctrl + Alt + F8",delegate{AddPoint((int)number.Value,"Manual addition");},Green,Color.White,14f,true),0,0);
        var minus=Big("−1   Deduct point","Ctrl + Alt + F7",delegate{ChangePoints((int)number.Value,-1,"Manual deduction");},Theme.RedSoft,Red,14f,true);
        minus.Edge=Theme.Mix(Red,Color.White,0.7);actions.Controls.Add(minus,1,0);
        actions.Controls.Add(Big("Undo","Ctrl + Alt + F9",delegate{Undo();},Theme.Soft,Ink,12f,false),2,0);
        points.Controls.Add(actions);

        var screenCard=Card(home);
        Caption(screenCard,"On the classroom screen");
        var screenRow=new TableLayoutPanel{Dock=DockStyle.Top,ColumnCount=3,RowCount=1,Height=Theme.S(56),Margin=new Padding(0,Theme.S(8),0,0)};
        screenRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,44));screenRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,28));screenRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,28));
        screenRow.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        screenRow.Controls.Add(Big("Choose random student","Ctrl + Alt + F6",delegate{ChooseRandomStudent();},Theme.Violet,Color.White,11.5f,true),0,0);
        screenRow.Controls.Add(Big("Leaderboard","Ctrl + Alt + F10  ·  show / hide",delegate{ToggleLeaderboard();},Theme.Soft,Ink,11.5f,true),1,0);
        screenRow.Controls.Add(Big("Class league","Ctrl + Alt + F11",delegate{ToggleLeague();},Theme.Soft,Ink,11.5f,false),2,0);
        screenCard.Controls.Add(screenRow);

        // ── Options ────────────────────────────────────────────────────────────────
        BuildAutoWeekControls(Card(options));
        var pickCard=Card(options);
        Heading(pickCard,"Random pick","Who can be drawn when you choose a random student. The reveal animation is set in Notifications.");
        BuildRecentControls(pickCard);
        var numpadCard=Card(options);
        BuildNumpadHelp(numpadCard);
        var keysCard=Card(options);
        Heading(keysCard,"Keyboard shortcuts","Hold Ctrl + Alt, then press the key. They work while PowerPoint is fullscreen.");
        KeyTable(keysCard,new string[]{"Ctrl + Alt + F8","Ctrl + Alt + F7","Ctrl + Alt + F9","Ctrl + Alt + F6","Ctrl + Alt + F10","Ctrl + Alt + F11"},
            new string[]{"Add 1 point to the selected student","Deduct 1 point","Undo the last change (press again to go further back)","Choose a random student","Show or hide the class leaderboard","Show or hide the class league"});
        Note(keysCard,"Reader taps always add 1. A press made while Excel is still saving is kept and applied next.");

        // ── Reader & cards ─────────────────────────────────────────────────────────
        var readerCard=Card(setup);Heading(readerCard,"Connect a reader","Use NFC / PC/SC for supported ACS readers, or Serial for a COM-port reader.");
        Caption(readerCard,"NFC / PC/SC");
        Note(readerCard,"USB, or Bluetooth through the manufacturer's Windows PC/SC driver.");
        var nfcRow=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,ColumnCount=3,Margin=new Padding(0,Theme.S(4),0,Theme.S(8))};
        nfcRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));nfcRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));nfcRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        nfcReaders.DropDownStyle=ComboBoxStyle.DropDownList;nfcReaders.Dock=DockStyle.Fill;nfcReaders.Margin=new Padding(0,Theme.S(6),Theme.S(10),0);nfcRow.Controls.Add(nfcReaders,0,0);
        nfcRow.Controls.Add(Button("Find NFC readers",delegate{FindNfc();},false),1,0);
        Style(nfcButton,true);nfcButton.Text="Connect NFC";nfcButton.AutoSize=true;nfcButton.Margin=new Padding(0,0,0,Theme.S(6));nfcButton.Click+=delegate{ToggleNfc();};nfcRow.Controls.Add(nfcButton,2,0);
        readerCard.Controls.Add(nfcRow);
        Caption(readerCard,"Serial / virtual COM");
        Note(readerCard,"One card ID per line. Choose the port and the baud rate given by the reader.");
        var serialRow=Flow();ports.Width=Theme.S(110);ports.DropDownStyle=ComboBoxStyle.DropDownList;ports.Margin=new Padding(0,Theme.S(6),Theme.S(8),0);serialRow.Controls.Add(ports);
        baud.Width=Theme.S(90);baud.Text="9600";baud.Margin=new Padding(0,Theme.S(6),Theme.S(10),0);serialRow.Controls.Add(baud);
        serialRow.Controls.Add(Button("Find ports",delegate{FindPorts();},false));
        Style(serialButton,false);serialButton.Text="Connect reader";serialButton.AutoSize=true;serialButton.Click+=delegate{ToggleSerial();};serialRow.Controls.Add(serialButton);readerCard.Controls.Add(serialRow);
        serialEnabled.Text="Accept card scans";serialEnabled.Margin=new Padding(0,Theme.S(12),0,Theme.S(4));readerCard.Controls.Add(serialEnabled);
        serialEnabled.CheckedChanged+=delegate {serialBuffer="";dropSerialLine=false;if(serial!=null && serial.IsOpen)try{serial.DiscardInBuffer();}catch{};};
        readerStatus.AutoSize=true;readerStatus.Tag=WrapTag;readerStatus.ForeColor=Muted;readerStatus.Text="No reader connected. Click Find NFC readers or Find ports to list the readers; manual scoring is available on the Classroom page.";readerStatus.Margin=new Padding(0,Theme.S(4),0,0);readerCard.Controls.Add(readerStatus);

        var cardMap=Card(setup);Heading(cardMap,"Assign cards 1–"+MaxStudent,"Turn off Accept card scans, tap a card, and assign its ID to a classroom number.");
        Caption(cardMap,"Card ID");
        uid.Dock=DockStyle.Top;uid.Margin=new Padding(0,Theme.S(4),0,Theme.S(8));cardMap.Controls.Add(uid);
        var mapRow=Flow();
        mapRow.Controls.Add(new Label{Text="Classroom number",AutoSize=true,Margin=new Padding(0,Theme.S(9),Theme.S(8),0)});
        mappingNumber.Minimum=1;mappingNumber.Maximum=MaxStudent;mappingNumber.Value=1;mappingNumber.Width=Theme.S(70);mappingNumber.Margin=new Padding(0,Theme.S(6),Theme.S(12),0);mapRow.Controls.Add(mappingNumber);
        mapRow.Controls.Add(Button("Assign card to this number",delegate{MapCard();},true));cardMap.Controls.Add(mapRow);
        Note(cardMap,"Assignments are shared by all classes. Label your physical cards with numbers 1–"+MaxStudent+".");

        // ── Activity ───────────────────────────────────────────────────────────────
        var log=Card(activity);Heading(log,"Session activity","Every successful change is saved to Excel and recorded in the program's Data folder.");
        history.Multiline=true;history.ReadOnly=true;history.ScrollBars=ScrollBars.Vertical;history.Dock=DockStyle.Top;history.Height=Theme.S(330);history.BackColor=Theme.Well;history.ForeColor=Ink;history.BorderStyle=BorderStyle.FixedSingle;history.Font=new Font("Consolas",10);history.Margin=new Padding(0,Theme.S(8),0,Theme.S(10));log.Controls.Add(history);
        var logActions=Flow();logActions.Controls.Add(Button("Open log & backups",delegate{OpenDataFolder();},false));logActions.Controls.Add(Button("Help",delegate{OpenHelp();},false));log.Controls.Add(logActions);
        // The log takes whatever height the window has.
        Panel activityPage=pages[pages.Count-1];
        activityPage.ClientSizeChanged+=delegate{history.Height=Math.Max(Theme.S(160),activityPage.ClientSize.Height-Theme.S(196));};

        tips.SetToolTip(link,"The class and week that receive points. Change them on the Classroom page.");
        UpdateState();UpdateStatusTone();
        QuietWheelOnLists(this);
        ShowPage(0);
    }
    // The mouse wheel over a closed drop-down list or a number box scrolls the page instead of changing
    // the choice (a class, week, period…) or the number by accident. An open list still scrolls through
    // its items; number boxes still change by typing, the arrow keys and their ▲▼ buttons.
    void QuietWheelOnLists(Control root) {
        foreach(Control c in root.Controls) {
            if(c is ComboBox || c is NumericUpDown){c.MouseWheel-=QuietWheel;c.MouseWheel+=QuietWheel;}
            else if(c.HasChildren)QuietWheelOnLists(c);
        }
    }
    void QuietWheel(object sender,MouseEventArgs e) {
        var box=sender as Control;
        if(box==null || (box is ComboBox && ((ComboBox)box).DroppedDown))return;
        var handled=e as HandledMouseEventArgs;
        if(handled!=null)handled.Handled=true;
        Control page=box.Parent;
        while(page!=null && !(page is ScrollableControl && ((ScrollableControl)page).AutoScroll))page=page.Parent;
        if(page==null || !page.IsHandleCreated)return;
        Point at=box.PointToScreen(e.Location);
        SendMessage(page.Handle,0x020A,(IntPtr)(e.Delta<<16),(IntPtr)((at.Y<<16)|(at.X&0xFFFF))); // WM_MOUSEWHEEL
    }

    // ── Pages and sidebar ──────────────────────────────────────────────────────────
    const string WrapTag="wrap";
    // Adds a sidebar entry and its page; returns the column that the page's cards are added to.
    TableLayoutPanel AddPage(string name,string title) {
        var page=new Panel{Dock=DockStyle.Fill,AutoScroll=true,BackColor=Theme.Page,Padding=new Padding(Theme.S(22),Theme.S(14),Theme.S(22),Theme.S(2)),Visible=false};
        var stack=new TableLayoutPanel{ColumnCount=1,Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Margin=Padding.Empty};
        stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));page.Controls.Add(stack);
        pageHost.Controls.Add(page);
        int index=pages.Count;
        pages.Add(page);pageTitles.Add(title);
        var nav=new NavButton{Text=name,Height=Theme.S(40)};
        nav.Click+=delegate{ShowPage(index);};
        navButtons.Add(nav);navList.Controls.Add(nav);
        // Notes wrap to the width of the page instead of a fixed width.
        EventHandler wrap=delegate{WrapNotes(page,Math.Max(Theme.S(260),page.ClientSize.Width-page.Padding.Horizontal-Theme.S(44)));};
        page.ClientSizeChanged+=wrap;page.VisibleChanged+=wrap;
        // A card whose rows wrap gets taller after the page has measured it; the page is kept at least as tall
        // as its cards so the last one is never cut off.
        EventHandler fit=delegate {
            int height=stack.Padding.Vertical;
            foreach(Control card in stack.Controls)if(card.Visible)height+=card.Height+card.Margin.Vertical;
            if(stack.MinimumSize.Height!=height)stack.MinimumSize=new Size(0,height);
        };
        stack.ControlAdded+=delegate(object sender,ControlEventArgs e){e.Control.SizeChanged+=fit;fit(null,EventArgs.Empty);};
        return stack;
    }
    static void WrapNotes(Control root,int width) {
        foreach(Control child in root.Controls) {
            if(child is Label && WrapTag.Equals(child.Tag)){if(child.MaximumSize.Width!=width)child.MaximumSize=new Size(width,0);}
            else if(child.HasChildren)WrapNotes(child,width);
        }
    }
    void ShowPage(int index) {
        if(index<0 || index>=pages.Count)return;
        for(int i=0;i<pages.Count;i++){pages[i].Visible=i==index;navButtons[i].Selected=i==index;}
        pageTitle.Text=pageTitles[index];
    }
    static NavButton SideLink(string text,EventHandler handler) {
        var b=new NavButton{Text=text,Quiet=true,Height=Theme.S(32),Font=Theme.Face(9.5f,false)};
        b.Click+=handler;return b;
    }

    // ── Building blocks ────────────────────────────────────────────────────────────
    static CardPanel Card(TableLayoutPanel parent) {
        var card=new CardPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Padding=new Padding(Theme.S(20),Theme.S(14),Theme.S(20),Theme.S(16)),Margin=new Padding(0,0,0,Theme.S(12))};
        card.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));parent.Controls.Add(card);return card;
    }
    static void Heading(TableLayoutPanel parent,string title,string subtitle) {
        parent.Controls.Add(new Label{Text=title,AutoSize=true,Font=Theme.Face(12.5f,true),ForeColor=Ink,Margin=new Padding(0,0,0,Theme.S(2))});
        if(subtitle!=null)Note(parent,subtitle);
    }
    // Small upper-case label above a group of controls.
    static Label Eyebrow(string text) {
        return new Label{Text=text.ToUpperInvariant(),AutoSize=true,Font=Theme.Face(8.25f,true),ForeColor=Muted,Margin=new Padding(0,Theme.S(2),0,0)};
    }
    static void Caption(TableLayoutPanel parent,string text) {
        Label label=Eyebrow(text);
        if(parent.Controls.Count>0)label.Margin=new Padding(0,Theme.S(10),0,0);
        parent.Controls.Add(label);
    }
    static Label HeroCaption(string text,ContentAlignment align){var label=new Label{Text=text.ToUpperInvariant()};HeroCaption(label,align);return label;}
    static void HeroCaption(Label label,ContentAlignment align){label.Dock=DockStyle.Fill;label.TextAlign=align;label.Font=Theme.Face(8.25f,true);label.ForeColor=Muted;label.Margin=Padding.Empty;}
    static void Note(TableLayoutPanel parent,string text) {
        parent.Controls.Add(new Label{Text=Bidi(text),AutoSize=true,Tag=WrapTag,MaximumSize=new Size(Theme.S(660),0),ForeColor=Muted,Margin=new Padding(0,Theme.S(3),0,Theme.S(3))});
    }
    // A grey line in the middle of an empty list ("No alerts"); ShowEmptyHint shows or hides it after the list is filled.
    static void EmptyHint(ListBox list,string text) {
        list.Controls.Add(new Label{Text=text,Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleCenter,ForeColor=Muted,BackColor=list.BackColor,
                                    Font=Theme.Face(9.5f,false),UseMnemonic=false,Visible=list.Items.Count==0});
    }
    static void ShowEmptyHint(ListBox list){if(list.Controls.Count>0)list.Controls[0].Visible=list.Items.Count==0;}
    // The file name of a workbook path or OneDrive / SharePoint address, for display.
    static string BookName(string path) {
        if(String.IsNullOrEmpty(path))return "";
        string name=path.TrimEnd('/','\\');
        int cut=Math.Max(name.LastIndexOf('/'),name.LastIndexOf('\\'));
        if(cut>=0)name=name.Substring(cut+1);
        try{name=Uri.UnescapeDataString(name);}catch{}
        return name==""?path:name;
    }
    static FlowLayoutPanel Flow(){return new FlowLayoutPanel{AutoSize=true,Dock=DockStyle.Top,WrapContents=true,Margin=Padding.Empty};}
    static void Style(Button b,bool primary) {
        b.Font=Theme.Face(10f,true);b.Padding=new Padding(Theme.S(12),Theme.S(4),Theme.S(12),Theme.S(4));b.Margin=new Padding(0,0,Theme.S(8),Theme.S(6));b.MinimumSize=new Size(0,Theme.S(36));
        var round=b as RoundButton;
        if(round!=null){round.Fill=primary?Green:Theme.Soft;round.TextInk=primary?Color.White:Ink;}
    }
    static Button Button(string text,EventHandler handler,bool primary){var b=new RoundButton{Text=text,AutoSize=true};Style(b,primary);b.Click+=handler;return b;}
    // Large action button that fills its cell, with the keyboard shortcut as a second line.
    static RoundButton Big(string text,string hint,EventHandler handler,Color fill,Color ink,float size,bool gapAfter) {
        var b=new RoundButton{Text=text,Hint=hint,Fill=fill,TextInk=ink,Dock=DockStyle.Fill,Font=Theme.Face(size,true),Radius=10,Margin=new Padding(0,0,gapAfter?Theme.S(10):0,0)};
        b.Click+=handler;return b;
    }
    // A switch with a label; behaves as the check box it replaces.
    static ToggleSwitch Switch(string text,bool on){return new ToggleSwitch{Text=text,Checked=on,Margin=new Padding(0,Theme.S(8),Theme.S(14),Theme.S(4))};}
    // A label and its control, kept together when the row wraps.
    static void Field(FlowLayoutPanel row,string label,Control control) {
        var pair=new FlowLayoutPanel{AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,WrapContents=false,Margin=Padding.Empty};
        pair.Controls.Add(new Label{Text=label,AutoSize=true,Margin=new Padding(0,Theme.S(9),Theme.S(8),0)});
        control.Margin=new Padding(0,Theme.S(6),Theme.S(18),Theme.S(4));pair.Controls.Add(control);
        row.Controls.Add(pair);
    }
    // Two columns: a key cap and what it does.
    static void KeyTable(TableLayoutPanel parent,string[] keys,string[] actions) {
        var table=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=2,Margin=new Padding(0,Theme.S(6),0,Theme.S(4))};
        table.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        for(int i=0;i<keys.Length;i++) {
            table.Controls.Add(new Label{Text=keys[i],AutoSize=true,Font=Theme.Face(9.5f,true),BackColor=Theme.Soft,ForeColor=Ink,Padding=new Padding(Theme.S(8),Theme.S(3),Theme.S(8),Theme.S(3)),Margin=new Padding(0,Theme.S(3),Theme.S(14),Theme.S(3))},0,i);
            table.Controls.Add(new Label{Text=actions[i],AutoSize=true,ForeColor=Ink,Margin=new Padding(0,Theme.S(6),0,Theme.S(3))},1,i);
        }
        parent.Controls.Add(table);
    }

    // ── State shown in the top bar and status strip ────────────────────────────────
    void UpdateState(){tips.SetToolTip(armed,armed.Checked?"Points are being recorded. Click to pause.":"Scoring is paused. Click to start recording points.");}
    // Red for a failed action, green for a saved point, blue for Undo, grey otherwise.
    void UpdateStatusTone() {
        string text=status.Text??"";
        statusDot.ForeColor=status.ForeColor==Red?Red:text.StartsWith("SAVED",StringComparison.Ordinal)?Green:text.StartsWith("UNDONE",StringComparison.Ordinal)?Theme.Blue:Color.FromArgb(160,172,186);
    }
    void ShowLink(string text,Color tone){text=Bidi(text);if(link.Text!=text)link.Text=text;link.Tone=tone;}
    void RefreshPreview(){RefreshPreview(recent);}
    // data: a read of the selected class made a moment ago by the action in progress. Without one (the
    // once-a-second refresh) Excel is asked here.
    void RefreshPreview(ClassRead data) {
        if(book==null)return;
        try {
            if(!(bool)excel.Ready)return;
            string cls;object rawWeek;
            if(data==null) {
                dynamic board=book.Worksheets["لوحة الصدارة"];
                object rawClass;ReadChoice(board,out rawClass,out rawWeek);
                cls=Convert.ToString(rawClass);
            } else {cls=data.Class;rawWeek=data.RawWeek;}
            string week=Normal(rawWeek);
            string shown=Bidi("Connected: "+BookName(connectedPath)+"   ·   Excel shows "+cls+"   /   "+week+AutoWeekNote(week));
            if(selection.Text!=shown)selection.Text=shown;
            ShowLink(String.IsNullOrWhiteSpace(cls)?BookName(connectedPath):cls+(week==""?"":"   ·   "+week),Green);
            SyncSelectors(cls,week);
            ShowAbilityClass(cls);
            if(data==null)data=ReadSheet(cls,rawWeek);
            int row=0,matches=0;string name="";
            for(int r=1;r<=60;r++){double n;if(Numeric(data.Cell(r,1),out n)&&n==(int)number.Value){row=r;matches++;name=Convert.ToString(data.Cell(r,2));}}
            if(matches!=1 || String.IsNullOrWhiteSpace(name)){studentLabel.Text="No unique student for this number";scoreLabel.Text="—";return;}
            studentLabel.Text=name;
            int col=0,count=0;
            for(int c=1;c<=20;c++)if(Normal(data.Header(c))==week && week!=""){col=c+4;count++;}
            if(count!=1){scoreLabel.Text="—";scoreCaption.Text="CHOOSE A WEEK";return;}
            object v=data.Cell(row,col);
            scoreLabel.Text=Normal(v)==""?"0":Normal(v);scoreCaption.Text="WEEKLY POINTS";
        }catch{studentLabel.Text="Excel unavailable — check workbook";scoreLabel.Text="—";ShowLink("Excel unavailable",Color.FromArgb(180,110,10));}
    }
    void FindNfc(){try{using(var p=new PcscReader()){nfcReaders.Items.Clear();nfcReaders.Items.AddRange(p.ListReaders());if(nfcReaders.Items.Count>0)nfcReaders.SelectedIndex=0;else readerStatus.Text="No PC/SC reader found. Install the manufacturer's driver and reconnect.";}}catch(Exception e){Fail(e.Message);}}
    void ToggleNfc(){
        try{
            if(pcsc!=null){pcsc.Dispose();pcsc=null;nfcButton.Text="Connect NFC";serialEnabled.Checked=false;readerStatus.Text="NFC reader disconnected.";return;}
            if(serial!=null)throw new Exception("Disconnect the serial reader first.");
            if(nfcReaders.SelectedItem==null)throw new Exception("Find and select an NFC reader first.");
            pcsc=new NfcPoller(nfcReaders.SelectedItem.ToString()); // requires an empty reader before the first tap
            nfcButton.Text="Disconnect NFC";readerStatus.Text="Connected. Remove any card, then tap to read its ID.";
        }catch(Exception e){Fail("NFC: "+e.Message);}
    }
    // The reader thread queues every tap; taps are scored one at a time once Excel is free,
    // so a tap during a save waits instead of being lost. Taps read before an error still count.
    void PollPcsc(){
        if(pcsc==null||busy)return;
        string token;
        if(pcsc.TryTake(out token)){AcceptToken(token,"NFC reader",false);return;}
        if(pcsc.Error!=null){
            string error=pcsc.Error;pcsc.Dispose();pcsc=null;
            serialEnabled.Checked=false;readerStatus.Text="NFC read stopped. Remove the card and reconnect if necessary.";nfcButton.Text="Connect NFC";
            Fail("NFC: "+error);
        }
    }
}
}
