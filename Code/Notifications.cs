namespace ClassroomScan {
using System;
using System.IO;
using System.Collections.Generic;
using System.Text;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Windows.Forms;
using System.Runtime.InteropServices;

public partial class ScanForm {
    bool bannersEnabled=true; // on for a new installation; a saved choice in Data\notifications.txt replaces it
    bool spinEnabled=true;
    int bannerSeconds=3;
    int boardSeconds=10; // 0 keeps the leaderboard until it is hidden again
    string bannerDisplay="",bannerWarning;
    PointBanner pointBanner;
    sealed class BannerScreen {
        public string Device,Title;
        public override string ToString(){return Title;}
    }
    void LoadBannerSettings() {
        string path=Path.Combine(dataFolder,"notifications.txt");
        if(!File.Exists(path))return;
        try {
            string[] p=File.ReadAllLines(path,Encoding.UTF8);int seconds;
            // Older files remain valid: v1 has no spin option (defaults on), v1/v2 have no leaderboard time (defaults to 10 s).
            bool v1=p.Length==4 && p[0]=="classroom-banner-v1",v2=p.Length==5 && p[0]=="classroom-banner-v2",v3=p.Length==6 && p[0]=="classroom-banner-v3";
            int board=10;
            if((!v1 && !v2 && !v3) || (!v1 && p[4]!="0" && p[4]!="1") || (v3 && (!Int32.TryParse(p[5],out board) || board<0 || board>120)))throw new Exception();
            if((p[1]!="0" && p[1]!="1") || !Int32.TryParse(p[2],out seconds) || seconds<1 || seconds>30)throw new Exception();
            string display=Encoding.UTF8.GetString(Convert.FromBase64String(p[3]));
            bannersEnabled=p[1]=="1";bannerSeconds=seconds;bannerDisplay=display;spinEnabled=v1 || p[4]=="1";boardSeconds=board;
        } catch {bannersEnabled=false;bannerWarning="Notification settings could not be read. Banners are off; configure them in Notifications.";}
    }
    void SaveBannerSettings(bool enabled,int seconds,string display,bool spin,int board) {
        string path=Path.Combine(dataFolder,"notifications.txt"),temp=path+".tmp";
        try {
            File.WriteAllLines(temp,new string[]{"classroom-banner-v3",enabled?"1":"0",seconds.ToString(CultureInfo.InvariantCulture),Convert.ToBase64String(Encoding.UTF8.GetBytes(display)),spin?"1":"0",board.ToString(CultureInfo.InvariantCulture)},new UTF8Encoding(true));
            if(File.Exists(path))File.Replace(temp,path,null);else File.Move(temp,path);
        } finally {try{if(File.Exists(temp))File.Delete(temp);}catch{}}
        bannersEnabled=enabled;bannerSeconds=seconds;bannerDisplay=display;spinEnabled=spin;boardSeconds=board;
        HidePointBanner();
    }
    void BuildBannerSettings(TableLayoutPanel page) {
        // ── Point banner ──
        var card=Card(page);
        Heading(card,"Point banner","A glowing star, the student's name, the point change and the new weekly total, shown after Excel confirms the save.");
        var enabled=Switch("Show point banners",bannersEnabled);card.Controls.Add(enabled);
        var bannerRow=Flow();
        var duration=new NumericUpDown{Minimum=1,Maximum=30,Value=bannerSeconds,Width=Theme.S(64)};
        Field(bannerRow,"Display time (seconds)",duration);
        var displays=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList,Width=Theme.S(400)};
        displays.Items.Add(new BannerScreen{Device="",Title="Follow the active window (PowerPoint during a slideshow)"});
        int selected=0,index=0;
        foreach(Screen screen in Screen.AllScreens) {
            index++;displays.Items.Add(new BannerScreen{Device=screen.DeviceName,Title="Display "+index+" — "+screen.Bounds.Width+" × "+screen.Bounds.Height+(screen.Primary?" (primary)":"")});
            if(screen.DeviceName==bannerDisplay)selected=index;
        }
        if(bannerDisplay!="" && selected==0) {
            displays.Items.Add(new BannerScreen{Device=bannerDisplay,Title="Saved display (disconnected; follows active window until available)"});selected=displays.Items.Count-1;
        }
        displays.SelectedIndex=selected;
        Field(bannerRow,"Show on",displays);
        card.Controls.Add(bannerRow);
        var row=Flow();row.Margin=new Padding(0,Theme.S(6),0,0);
        row.Controls.Add(Button("Preview banner",delegate{PreviewPointBanner();},true));row.Controls.Add(Button("Hide banner",delegate{HidePointBanner();},false));card.Controls.Add(row);
        Note(card,"Preview uses a sample student and never changes Excel. It works even with banners switched off. Additions are green, deductions red, and Undo blue.");
        Note(card,"This display and time are also used by the random pick, which always shows its result even when point banners are off.");

        // ── Random pick reveal ──
        var pickCard=Card(page);
        Heading(pickCard,"Random pick reveal","The student is chosen first; the animation only reveals the choice.");
        var spin=Switch("Animate the random pick",spinEnabled);pickCard.Controls.Add(spin);
        var pickRow=Flow();
        var pickStyle=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList,Width=Theme.S(360)};
        for(int i=0;i<PickStyleKeys.Length;i++)pickStyle.Items.Add(PickStyleTitles[i]);
        pickStyle.SelectedIndex=Math.Max(0,Array.IndexOf(PickStyleKeys,settings.Get("pick-style",PointBanner.StyleSpin)));
        pickStyle.SelectedIndexChanged+=delegate {
            try {settings.Set("pick-style",PickStyleKeys[pickStyle.SelectedIndex]);}
            catch(Exception e) {Report("This option was not saved: "+e.Message);}
        };
        Field(pickRow,"Animation",pickStyle);
        var pickLength=new NumericUpDown{Minimum=1,Maximum=6,Value=settings.GetInt("pick-seconds",2,1,6),Width=Theme.S(56)};
        pickLength.ValueChanged+=delegate {
            try {settings.Set("pick-seconds",((int)pickLength.Value).ToString(CultureInfo.InvariantCulture));}
            catch(Exception e) {Report("This option was not saved: "+e.Message);}
        };
        Field(pickRow,"Length (seconds)",pickLength);
        pickCard.Controls.Add(pickRow);
        var pickActions=Flow();pickActions.Margin=new Padding(0,Theme.S(6),0,0);
        pickActions.Controls.Add(Button("Preview pick",delegate{PreviewPick();},false));pickCard.Controls.Add(pickActions);
        Note(pickCard,"Preview pick uses sample names and never reads or changes Excel.");

        // ── Rank changes ──
        var rankCard=Card(page);
        Heading(rankCard,"Rank changes","Shown when a point lifts a student into the class top five.");
        var rank=Switch("Gold badge on the point banner",settings.GetBool("rank-badge",true));
        rank.CheckedChanged+=delegate {
            try {settings.SetBool("rank-badge",rank.Checked);}
            catch(Exception e) {Report("This option was not saved: "+e.Message);}
        };
        rankCard.Controls.Add(rank);
        Note(rankCard,"NEW LEADER, JOINT 1ST or RANK 2 to RANK 5, at the top right of the banner.");
        var shift=Switch("Small animated banner at the top left",settings.GetBool("rank-shift",true));
        shift.CheckedChanged+=delegate {
            try {settings.SetBool("rank-shift",shift.Checked);}
            catch(Exception e) {Report("This option was not saved: "+e.Message);}
            if(!shift.Checked)HideRankShift();
        };
        rankCard.Controls.Add(shift);
        Note(rankCard,"The student's row glides up past the students they overtook. Not shown while the full leaderboard is on screen, which animates the change itself.");
        var shiftRow=Flow();shiftRow.Margin=new Padding(0,Theme.S(6),0,0);
        shiftRow.Controls.Add(Button("Preview rank change",delegate{PreviewRankShift();},false));
        rankCard.Controls.Add(shiftRow);

        // ── Leaderboard ──
        var boardCard=Card(page);
        Heading(boardCard,"Leaderboard and class league",null);
        var boardRow=Flow();
        var boardTime=new NumericUpDown{Minimum=0,Maximum=120,Value=boardSeconds,Width=Theme.S(64)};
        Field(boardRow,"Display time (seconds)",boardTime);
        boardCard.Controls.Add(boardRow);
        Note(boardCard,"0 keeps it on screen until you press Ctrl + Alt + F10 again.");

        bool restoring=false;
        EventHandler save=delegate {
            if(restoring)return;
            try {SaveBannerSettings(enabled.Checked,(int)duration.Value,((BannerScreen)displays.SelectedItem).Device,spin.Checked,(int)boardTime.Value);}
            catch(Exception e) {
                restoring=true;enabled.Checked=bannersEnabled;duration.Value=bannerSeconds;spin.Checked=spinEnabled;boardTime.Value=boardSeconds;
                for(int i=0;i<displays.Items.Count;i++)if(((BannerScreen)displays.Items[i]).Device==bannerDisplay)displays.SelectedIndex=i;
                restoring=false;Report("Notification settings were not saved: "+e.Message);
            }
        };
        enabled.CheckedChanged+=save;duration.ValueChanged+=save;displays.SelectedIndexChanged+=save;spin.CheckedChanged+=save;boardTime.ValueChanged+=save;

        var about=Card(page);
        Heading(about,"Good to know",null);
        Note(about,"Banners fade in and out at the top centre of the chosen display. Fades are included in the selected time. A new change replaces the previous banner and restarts its display time.");
        Note(about,"The banner is designed to stay above a fullscreen slideshow without taking focus or blocking clicks. Choose the projector display explicitly when using Presenter View. Reopen the helper to refresh the display list after connecting a new screen.");
        Note(about,"Settings save automatically in Data. Actual fullscreen behaviour should be checked once on your laptop with PowerPoint.");
    }
    Screen BannerTarget(IntPtr foreground) {
        foreach(Screen screen in Screen.AllScreens)if(screen.DeviceName==bannerDisplay)return screen;
        return Screen.FromHandle(foreground);
    }
    void ShowPointBanner(Change change,double delta,double total,bool undo,IntPtr foreground,string badge=null) {
        // A strip belongs to the banner above it. A "new ability" strip stays when the next point is for the same
        // student; anything else is removed here, and a win shows a new one after this.
        KeepOrHideAbilityStrip(change.Sheet,change.Student);
        if(!bannersEnabled)return;
        try {
            if(pointBanner==null || pointBanner.IsDisposed)pointBanner=new PointBanner();
            bannerShown.Restart();
            bool blank=undo && Normal(change.Before)=="";
            pointBanner.Present(change.Student,(delta>0?"+":"")+delta.ToString("0.##",CultureInfo.InvariantCulture),total.ToString("0.##",CultureInfo.InvariantCulture),
                (undo?"UNDO · ":"")+"#"+change.Number+" · "+change.Sheet+" · "+change.Week+(blank?" · restored blank":""),
                undo?Color.FromArgb(96,165,250):delta>0?Color.FromArgb(74,222,160):Color.FromArgb(251,113,133),bannerSeconds,BannerTarget(foreground),false,false,null,badge);
        } catch(Exception e) {HidePointBanner();try{history.AppendText("Banner unavailable: "+e.Message+Environment.NewLine);}catch{}}
    }
    void ShowRandomStudentBanner(string[] names,int[] ids,int chosen,string cls,IntPtr foreground) {
        // An explicit random-pick action always displays its result, independently of scoring notifications.
        HideAbilityStrip();
        try {
            if(pointBanner==null || pointBanner.IsDisposed)pointBanner=new PointBanner();
            Color color=Color.FromArgb(196,181,253);string context=cls+" · No points changed";Screen screen=BannerTarget(foreground);
            // Abilities mode: if the chosen student holds an ability, the strip shows it under the banner as the name
            // is revealed (not during the animation, which would give the result away).
            Ability holds=abilitiesOn.Checked?HeldAbility(cls,names[chosen]):null;
            MethodInvoker revealed=delegate {
                PlayCue("pick");
                if(holds!=null){bannerShown.Restart();ShowAbilityStrip(holds,false,true,screen);}
            };
            if(spinEnabled && names.Length>1)
                pointBanner.Spin(names,ids,chosen,context,color,bannerSeconds,screen,delegate{PlayCue("tick");},delegate{revealed();},PickStyle(),settings.GetInt("pick-seconds",2,1,6));
            else {
                pointBanner.Present(names[chosen],"",ids[chosen].ToString(CultureInfo.InvariantCulture),context,color,bannerSeconds,screen,true);
                revealed();
            }
        } catch(Exception e) {HidePointBanner();Report("Student #"+ids[chosen]+" selected, but the banner could not be displayed: "+e.Message);}
    }
    void PreviewPointBanner() {
        try {
            if(pointBanner==null || pointBanner.IsDisposed)pointBanner=new PointBanner();
            pointBanner.Present("طالب تجريبي","+1","7","PREVIEW · sample student · no score changed",Color.FromArgb(74,222,160),bannerSeconds,BannerTarget(GetForegroundWindow()),false,false,null,settings.GetBool("rank-badge",true)?"NEW LEADER":null);
        } catch(Exception e) {HidePointBanner();Report("Banner preview unavailable: "+e.Message);}
    }
    void HidePointBanner(){try{if(pointBanner!=null)pointBanner.Dismiss();}catch{}HideAbilityStrip();HideRosterBanner();}

    // Random-pick reveal animations (Notifications tab). "random" uses a different one each time.
    static readonly string[] PickStyleKeys={PointBanner.StyleSpin,PointBanner.StyleReel,PointBanner.StyleCountdown,PointBanner.StyleWords,"random"};
    static readonly string[] PickStyleTitles={"Spin — names flash past and slow down","Slot reel — names roll upwards and slow down","Countdown — 3, 2, 1, then the name","Word by word — the name appears one word at a time","Surprise — a different animation each time"};
    string PickStyle() {
        string style=settings.Get("pick-style",PointBanner.StyleSpin);
        if(style=="random")return PickStyleKeys[studentRandom.Next(PickStyleKeys.Length-1)];
        return Array.IndexOf(PickStyleKeys,style)>=0?style:PointBanner.StyleSpin;
    }
    void PreviewPick() {
        try {
            if(pointBanner==null || pointBanner.IsDisposed)pointBanner=new PointBanner();
            string[] names={"أحمد علي حسن يوسف","محمد جاسم عبدالله","علي حسين سلمان أحمد","حسن عبدالله محمد","يوسف محمد علي جاسم","جاسم علي حسن"};
            int[] ids={1,2,3,4,5,6};
            pointBanner.Spin(names,ids,studentRandom.Next(names.Length),"PREVIEW · sample names · no points changed",Color.FromArgb(196,181,253),bannerSeconds,BannerTarget(GetForegroundWindow()),
                delegate{PlayCue("tick");},delegate{PlayCue("pick");},PickStyle(),settings.GetInt("pick-seconds",2,1,6));
        } catch(Exception e) {HidePointBanner();Report("Pick preview unavailable: "+e.Message);}
    }
}

// Independent, non-activating overlay: no owner, no taskbar entry, no input focus.
public sealed class PointBanner : Form {
    [DllImport("user32.dll",SetLastError=true)] static extern bool SetWindowPos(IntPtr window,IntPtr after,int x,int y,int width,int height,uint flags);
    readonly Timer animation=new Timer();
    readonly System.Diagnostics.Stopwatch elapsed=new System.Diagnostics.Stopwatch();
    int displayMilliseconds;
    double fadeIn=200;
    string student="",delta="",total="",detail="",heading,badge;
    bool randomSelection,spinning;
    string violationLine; // set: a behaviour-violation banner (warning sign; the bottom line is the violation)
    Color accent;
    // Random-pick reveal. The student is chosen before any animation starts; the animation only reveals the choice.
    // All styles are driven by elapsed time, so a busy moment in Excel cannot stretch them.
    public const string StyleSpin="spin",StyleReel="reel",StyleCountdown="countdown",StyleWords="words";
    readonly Timer spinTimer=new Timer();
    readonly System.Diagnostics.Stopwatch spinClock=new System.Diagnostics.Stopwatch(),tickClock=new System.Diagnostics.Stopwatch(),emphasis=new System.Diagnostics.Stopwatch();
    readonly Random spinRandom=new Random();
    string[] spinNames,spinWords;int[] spinIds,reel;int spinFinal,spinStep,spinShown,spinSeconds;
    string spinStyle=StyleSpin;double spinTotal=2000;double[] spinMarks;
    string spinContext;Color spinColor;Screen spinScreen;Action spinTick,spinLanded;
    public PointBanner() {
        spinTimer.Interval=25;
        spinTimer.Tick+=delegate {
            try {
                double ms=spinClock.Elapsed.TotalMilliseconds;
                if(ms>=spinTotal) {
                    spinTimer.Stop();spinClock.Reset();
                    Present(spinNames[spinFinal],"",spinIds[spinFinal].ToString(CultureInfo.InvariantCulture),spinContext,spinColor,spinSeconds,spinScreen,true,true);
                    if(spinLanded!=null)spinLanded();
                    return;
                }
                AdvanceSpin(ms);
                Invalidate();
            } catch {Dismiss();}
        };
        FormBorderStyle=FormBorderStyle.None;ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;
        AutoScaleMode=AutoScaleMode.None;BackColor=Color.FromArgb(20,35,49);DoubleBuffered=true;
        // Opacity initializes the layered window; transparent extended style passes mouse input through.
        Opacity=0;TopMost=true;
        animation.Interval=25;
        animation.Tick+=delegate {
            try {
                double milliseconds=elapsed.Elapsed.TotalMilliseconds;
                if(milliseconds>=displayMilliseconds){Dismiss();return;}
                // 200 ms in, 250 ms out; elapsed time prevents delayed ticks extending the animation.
                double progress=Math.Max(0,Math.Min(1,Math.Min(milliseconds/fadeIn,(displayMilliseconds-milliseconds)/250.0)));
                double opacity=0.97*progress*progress*(3-2*progress);
                if(Opacity!=opacity)Opacity=opacity; // unchanged once fully shown
                // The reveal "pop" of a landed name or a new rank badge lasts under half a second.
                if(emphasis.IsRunning){if(emphasis.ElapsedMilliseconds>EmphasisLength+60)emphasis.Reset();Invalidate();}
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
    public void Present(string name,string change,string points,string context,Color color,int seconds,Screen screen,bool selectionOnly=false,bool instant=false,string selectionHeading=null,string badgeText=null) {
        // Any new banner (a point, Undo, preview) cancels a spin in progress.
        spinTimer.Stop();spinClock.Reset();spinning=false;
        heading=selectionHeading;badge=selectionOnly?null:badgeText;violationLine=null;
        animation.Stop();elapsed.Reset();
        // "instant" continues an already-visible spin into its result without a fade flash.
        fadeIn=instant && Visible?1:200;if(fadeIn>1)Opacity=0;
        // A landed pick and a new rank badge arrive with a short pop.
        if((instant && Visible) || badge!=null)emphasis.Restart();else emphasis.Reset();
        student=name;delta=change;total=points;detail=context;accent=color;
        randomSelection=selectionOnly;
        Place(screen);
        displayMilliseconds=seconds*1000;elapsed.Restart();animation.Start();
    }
    public string Heading{get{return heading;}}
    public bool ShowsViolation{get{return violationLine!=null && Visible;}}
    // Behaviour violation: heading (VIOLATION / REMOVED), the student's name, the violation, and a detail line.
    public void PresentViolation(string heading,string name,string violation,string context,Color color,int seconds,Screen screen) {
        Present(name,"","",context,color,seconds,screen,true,false,heading);
        violationLine=violation??"";Invalidate();
    }
    // style: StyleSpin, StyleReel, StyleCountdown or StyleWords. duration: seconds until the name is revealed.
    public void Spin(string[] names,int[] ids,int chosen,string context,Color color,int seconds,Screen screen,Action tick,Action landed,string style=StyleSpin,double duration=2) {
        animation.Stop();elapsed.Reset();spinTimer.Stop();emphasis.Reset();tickClock.Reset();
        spinNames=names;spinIds=ids;spinFinal=chosen;spinShown=-1;spinSeconds=seconds;
        spinContext=context;spinColor=color;spinScreen=screen;spinTick=tick;spinLanded=landed;
        spinTotal=Math.Max(500,Math.Min(10000,duration*1000));
        randomSelection=true;spinning=true;delta="";detail="Choosing a student…";accent=color;violationLine=null;
        heading=null;badge=null; // clear a previous SELECTED banner so the spin keeps the random-pick colour
        student="";total="?";
        int n=names.Length;
        if(style==StyleReel && n>1) {
            // A strip of names that rolls past and stops on the chosen one (the last entry).
            spinStyle=StyleReel;
            int count=Math.Max(8,(int)(spinTotal/100));
            reel=new int[count+1];reel[count]=chosen;
            for(int i=count-1;i>=0;i--){int pick=spinRandom.Next(n-1);if(pick>=reel[i+1])pick++;reel[i]=pick;} // neighbours always differ
        } else if(style==StyleCountdown) spinStyle=StyleCountdown;
        else if(style==StyleWords) {
            spinStyle=StyleWords;
            spinWords=(names[chosen]??"").Split(new char[]{' '},StringSplitOptions.RemoveEmptyEntries);
        } else {
            // Names flash past: quick at first, slowing towards the reveal.
            spinStyle=StyleSpin;
            int steps=Math.Max(6,(int)Math.Round(spinTotal/110));
            spinMarks=new double[steps];double sum=0;
            for(int i=0;i<steps;i++){spinMarks[i]=sum;double t=(double)i/steps;sum+=45+260*t*t*t;}
            for(int i=0;i<steps;i++)spinMarks[i]*=spinTotal/sum;
        }
        spinStep=-1;spinClock.Restart();
        AdvanceSpin(0);
        Place(screen);Opacity=0.97;
        spinTimer.Start();
    }
    // Where the reel is after ms milliseconds, in names: fast at first, easing to a stop on the last one.
    double ReelPosition(double ms){double left=1-Math.Max(0,Math.Min(1,ms/spinTotal));return (reel.Length-1)*(1-left*left*left);}
    // Moves the animation on to the step that belongs to this moment and plays a tick when the step changes.
    void AdvanceSpin(double ms) {
        int step;
        if(spinStyle==StyleReel)step=(int)Math.Floor(ReelPosition(ms)+0.5);
        else if(spinStyle==StyleCountdown)step=Math.Min(2,(int)(ms*3/spinTotal));
        else if(spinStyle==StyleWords)step=Math.Min(Math.Max(0,spinWords.Length-1),(int)(ms*Math.Max(1,spinWords.Length)/spinTotal));
        else {step=0;while(step+1<spinMarks.Length && spinMarks[step+1]<=ms)step++;}
        if(step==spinStep)return;
        spinStep=step;
        if(spinStyle==StyleSpin) {
            int n=spinNames.Length,i;
            if(n==1)i=0;else if(spinShown<0)i=spinRandom.Next(n);else {i=spinRandom.Next(n-1);if(i>=spinShown)i++;} // never the same name twice in a row
            spinShown=i;student=spinNames[i];total=spinIds[i].ToString(CultureInfo.InvariantCulture);
        }
        if(spinStyle==StyleWords && step==0)return; // nothing has appeared yet
        // The reel starts faster than a sound can follow; keep ticks at least 45 ms apart.
        if(spinTick!=null && (!tickClock.IsRunning || tickClock.ElapsedMilliseconds>=45)){tickClock.Restart();spinTick();}
    }
    // Where the banner goes on a screen: top centre. The rank-change banner uses this to stay clear of it.
    internal static Rectangle BannerBounds(Rectangle area) {
        int width=Math.Min(area.Width-32,Math.Max(520,(int)(area.Width*0.38)));
        width=Math.Max(240,Math.Min(width,800));int height=(int)(width*210.0/660.0);
        return new Rectangle(area.Left+(area.Width-width)/2,area.Top+Math.Max(12,area.Height/30),width,height);
    }
    void Place(Screen screen) {
        Bounds=BannerBounds(screen.Bounds);int width=Bounds.Width;
        using(var shape=Rounded(new RectangleF(0,0,ClientSize.Width,ClientSize.Height),30*width/660f)) {
            Region oldRegion=Region;Region=new Region(shape);if(oldRegion!=null)oldRegion.Dispose();
        }
        Invalidate();if(!Visible)Show();
        if(!SetWindowPos(Handle,new IntPtr(-1),Left,Top,Width,Height,0x0010|0x0040)) {
            Hide();throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        }
    }
    public void Dismiss(){spinTimer.Stop();spinClock.Reset();emphasis.Reset();spinning=false;animation.Stop();elapsed.Reset();Hide();}
    const int EmphasisLength=420;
    // 1 when idle. A landed name starts a little large and settles; a badge grows in with a small overshoot.
    double NamePop(){if(!emphasis.IsRunning)return 1;double p=Math.Min(1,emphasis.ElapsedMilliseconds/(double)EmphasisLength);return 1+0.2*(1-p)*(1-p);}
    double BadgePop(){if(!emphasis.IsRunning)return 1;double p=Math.Min(1,emphasis.ElapsedMilliseconds/(double)EmphasisLength);return p<0.6?0.3+0.9*(p/0.6):1.2-0.2*((p-0.6)/0.4);}
    protected override void OnPaint(PaintEventArgs e) {
        base.OnPaint(e);float scale=ClientSize.Width/660f;Graphics g=e.Graphics;
        bool undo=!randomSelection && detail.StartsWith("UNDO",StringComparison.Ordinal);
        bool deduction=!undo && delta.StartsWith("-",StringComparison.Ordinal);
        // SELECTED (numpad preview) is neutral silver = "this student", no reward or penalty; random pick stays purple.
        Color rim=violationLine!=null || heading=="SELECTED"?accent:randomSelection?(heading!=null?Color.FromArgb(226,232,240):Color.FromArgb(180,150,255)):undo?Color.FromArgb(115,170,255):deduction?Color.FromArgb(255,112,144):Color.FromArgb(32,213,255);
        var state=g.Save();g.ScaleTransform(scale,scale);g.SmoothingMode=SmoothingMode.AntiAlias;
        using(var background=new LinearGradientBrush(new RectangleF(0,0,660,210),Color.FromArgb(5,36,61),Color.FromArgb(3,12,31),90f))g.FillRectangle(background,0,0,660,210);
        using(var panel=Rounded(new RectangleF(9,9,642,192),24)) {
            using(var fill=new LinearGradientBrush(new RectangleF(9,9,642,192),Color.FromArgb(9,40,67),Color.FromArgb(3,14,34),90f))g.FillPath(fill,panel);
            for(int width=15;width>=3;width-=3)using(var glow=new Pen(Color.FromArgb(16,rim),width))g.DrawPath(glow,panel);
            using(var edge=new Pen(rim,2))g.DrawPath(edge,panel);
        }
        using(var sheen=new Pen(Color.FromArgb(90,180,239,255),1))g.DrawLine(sheen,44,18,613,18);
        // The gold star and sparkles mean "points changed"; picks and selections use a plain student icon instead.
        if(violationLine!=null)DrawWarning(g,rim);
        else if(randomSelection)DrawStudent(g,rim,spinning);
        else {
            DrawStar(g,rim,deduction,undo);
            Sparkle(g,42,58,7,Color.FromArgb(255,221,101));
            Sparkle(g,143,144,5,rim);Sparkle(g,148,61,4,Color.FromArgb(180,245,255));
        }
        using(var line=new Pen(Color.FromArgb(70,rim),1))g.DrawLine(line,181,43,181,169);
        using(var line=new Pen(Color.FromArgb(65,rim),1))g.DrawLine(line,212,139,612,139);
        // Gold badge at the top right for a student who has just climbed the class ranking.
        var badgeBox=new RectangleF(500,28,138,30);
        float badgeScale=(float)BadgePop();
        if(badge!=null) {
            // The badge pops in around its own centre.
            var inner=g.Save();
            g.TranslateTransform(badgeBox.X+badgeBox.Width/2,badgeBox.Y+badgeBox.Height/2);g.ScaleTransform(badgeScale,badgeScale);
            var local=new RectangleF(-badgeBox.Width/2,-badgeBox.Height/2,badgeBox.Width,badgeBox.Height);
            using(var pill=Rounded(local,15)) {
                using(var fill=new LinearGradientBrush(local,Color.FromArgb(255,241,136),Color.FromArgb(255,177,28),90f))g.FillPath(fill,pill);
                using(var edge=new Pen(Color.FromArgb(176,110,10),1.5f))g.DrawPath(edge,pill);
            }
            g.Restore(inner);
        }
        g.Restore(state);
        string title=spinning?"PICKING…":randomSelection?(heading??"RANDOM PICK"):undo?"UNDO  "+delta:delta+(delta=="+1" || delta=="-1"?" POINT":" POINTS");
        float titleWidth=badge!=null?294:427; // the title moves left to make room for the badge
        Draw(g,title,34,Color.FromArgb(75,accent),new RectangleF(198,24,titleWidth,44),scale,false);
        Draw(g,title,34,spinning?Color.FromArgb(226,232,240):accent,new RectangleF(198,22,titleWidth,44),scale,false);
        if(badge!=null)Draw(g,badge,14*badgeScale,Color.FromArgb(70,40,0),badgeBox,scale,false);
        var nameBox=new RectangleF(198,72,427,48);
        Color spinInk=Color.FromArgb(190,210,228);
        if(!spinning)Draw(g,student,(float)(28*(randomSelection?NamePop():1)),Color.White,nameBox,scale,true);
        else if(spinStyle==StyleReel) {
            // Two neighbouring names slide upwards through the name box; everything outside the box is clipped.
            double position=ReelPosition(spinClock.Elapsed.TotalMilliseconds);
            int index=Math.Min(reel.Length-1,(int)Math.Floor(position));float shift=(float)(position-index)*nameBox.Height;
            g.SetClip(new Rectangle((int)(nameBox.X*scale),(int)((nameBox.Y-4)*scale),(int)(nameBox.Width*scale),(int)((nameBox.Height+8)*scale)));
            Draw(g,spinNames[reel[index]],28,spinInk,new RectangleF(nameBox.X,nameBox.Y-shift,nameBox.Width,nameBox.Height),scale,true,TextFormatFlags.HorizontalCenter|TextFormatFlags.PreserveGraphicsClipping);
            if(index+1<reel.Length)Draw(g,spinNames[reel[index+1]],28,spinInk,new RectangleF(nameBox.X,nameBox.Y-shift+nameBox.Height,nameBox.Width,nameBox.Height),scale,true,TextFormatFlags.HorizontalCenter|TextFormatFlags.PreserveGraphicsClipping);
            g.ResetClip();
        } else if(spinStyle==StyleCountdown) {
            // 3, 2, 1: each number starts large and settles.
            double third=spinTotal/3,within=(spinClock.Elapsed.TotalMilliseconds-spinStep*third)/third;
            double settle=Math.Max(0,1-Math.Max(0,Math.Min(1,within))*2.5);
            Draw(g,(3-Math.Max(0,Math.Min(2,spinStep))).ToString(CultureInfo.InvariantCulture),(float)(40+14*settle*settle),accent,new RectangleF(nameBox.X,nameBox.Y-10,nameBox.Width,nameBox.Height+20),scale,false);
        } else if(spinStyle==StyleWords) {
            // The first words of the name, in reading order; the last word arrives with the reveal.
            string shown=spinStep<=0?"…":String.Join(" ",spinWords,0,Math.Min(spinStep,spinWords.Length))+" …";
            Draw(g,shown,28,spinInk,nameBox,scale,true);
        } else Draw(g,student,28,spinInk,nameBox,scale,true);
        if(violationLine!=null)Draw(g,violationLine,22,Color.FromArgb(255,226,214),new RectangleF(198,143,427,34),scale,true);
        else Draw(g,(randomSelection?"Student number: ":"Weekly points: ")+total,24,Color.FromArgb(186,240,255),new RectangleF(198,143,427,34),scale,false);
        Draw(g,detail,11,Color.FromArgb(151,181,203),new RectangleF(198,179,427,18),scale,false);
    }
    // ── Shared by the leaderboard and the rank-change banner (their version 23 look): a flat navy card with
    // one thin accent outline, set a little inside the window edge so the edge itself stays dark.
    // The point banner above keeps its own, original drawing and does not use these.
    internal static readonly Color Navy=Color.FromArgb(10,21,36),NavyTop=Color.FromArgb(18,35,57),Mist=Color.FromArgb(150,170,192),Gold=Color.FromArgb(255,200,60);
    internal static void Surface(Graphics g,float width,float height,float radius,Color accent) {
        using(var fill=new LinearGradientBrush(new RectangleF(0,-1,width,height+2),NavyTop,Navy,90f))g.FillRectangle(fill,0,0,width,height);
        using(var shape=Rounded(new RectangleF(4,4,width-8,height-8),radius))using(var pen=new Pen(Color.FromArgb(170,accent),2))g.DrawPath(pen,shape);
    }
    // Slightly lighter inset panel, e.g. behind the class and period in the leaderboard header.
    internal static void Glass(Graphics g,RectangleF box,float radius) {
        using(var shape=Rounded(box,radius)) {
            using(var fill=new SolidBrush(Color.FromArgb(18,255,255,255)))g.FillPath(fill,shape);
            using(var edge=new Pen(Color.FromArgb(30,255,255,255),1))g.DrawPath(edge,shape);
        }
    }
    // Gold star in the leaderboard header, centred on (cx,cy).
    internal static void Star(Graphics g,float cx,float cy,float outer) {
        var points=new PointF[10];
        for(int i=0;i<points.Length;i++) {
            double angle=-Math.PI/2+i*Math.PI/5;float radius=i%2==0?outer:outer*0.48f;
            points[i]=new PointF(cx+(float)Math.Cos(angle)*radius,cy+(float)Math.Sin(angle)*radius);
        }
        using(var star=new GraphicsPath()) {
            star.AddPolygon(points);
            using(var glow=new Pen(Color.FromArgb(36,255,200,60),outer*0.45f){LineJoin=LineJoin.Round})g.DrawPath(glow,star);
            using(var gold=new LinearGradientBrush(new RectangleF(cx-outer-1,cy-outer-1,outer*2+2,outer*2+2),Color.FromArgb(255,241,136),Color.FromArgb(255,177,28),75f))g.FillPath(gold,star);
            using(var edge=new Pen(Color.FromArgb(255,214,92),Math.Max(1f,outer/10f)){LineJoin=LineJoin.Round})g.DrawPath(edge,star);
        }
    }
    internal static GraphicsPath Rounded(RectangleF r,float radius) {
        var path=new GraphicsPath();float d=radius*2;
        path.AddArc(r.Left,r.Top,d,d,180,90);path.AddArc(r.Right-d,r.Top,d,d,270,90);
        path.AddArc(r.Right-d,r.Bottom-d,d,d,0,90);path.AddArc(r.Left,r.Bottom-d,d,d,90,90);path.CloseFigure();return path;
    }
    // Neutral "this student" icon: a person silhouette in a ring. While names are spinning the ring holds a "?".
    // A warning sign in a ring, for behaviour violations.
    static void DrawWarning(Graphics g,Color rim) {
        var disc=new RectangleF(55,58,96,96);
        for(int width=21;width>=9;width-=4)using(var glow=new Pen(Color.FromArgb(22,rim),width))g.DrawEllipse(glow,disc);
        using(var fill=new LinearGradientBrush(disc,Color.FromArgb(70,40,44),Color.FromArgb(28,14,24),90f))g.FillEllipse(fill,disc);
        using(var edge=new Pen(rim,4))g.DrawEllipse(edge,disc);
        using(var triangle=new GraphicsPath()) {
            triangle.AddLines(new PointF[]{new PointF(103,76),new PointF(134,130),new PointF(72,130)});triangle.CloseFigure();
            using(var body=new LinearGradientBrush(new RectangleF(72,76,62,54),Color.FromArgb(255,236,170),rim,90f))g.FillPath(body,triangle);
            using(var pen=new Pen(Color.FromArgb(255,244,214),3){LineJoin=LineJoin.Round})g.DrawPath(pen,triangle);
        }
        using(var mark=new SolidBrush(Color.FromArgb(60,20,20))) {
            g.FillRectangle(mark,100,93,6,22);
            g.FillEllipse(mark,99.5f,119,7,7);
        }
    }
    static void DrawStudent(Graphics g,Color rim,bool spinning) {
        var disc=new RectangleF(55,58,96,96);
        for(int width=21;width>=9;width-=4)using(var glow=new Pen(Color.FromArgb(22,rim),width))g.DrawEllipse(glow,disc);
        using(var fill=new LinearGradientBrush(disc,Color.FromArgb(40,58,92),Color.FromArgb(14,24,48),90f))g.FillEllipse(fill,disc);
        using(var edge=new Pen(rim,4))g.DrawEllipse(edge,disc);
        if(spinning) {
            using(var font=new Font("Segoe UI",58,FontStyle.Bold,GraphicsUnit.Pixel))using(var brush=new SolidBrush(Color.FromArgb(226,232,240)))
            using(var format=new StringFormat{Alignment=StringAlignment.Center,LineAlignment=StringAlignment.Center})g.DrawString("?",font,brush,new RectangleF(55,60,96,96),format);
            return;
        }
        using(var clip=new GraphicsPath()) {
            clip.AddEllipse(disc);
            var state=g.Save();g.SetClip(clip,CombineMode.Intersect);
            using(var body=new LinearGradientBrush(disc,Color.FromArgb(236,242,255),rim,90f)) {
                g.FillEllipse(body,86,75,34,34);   // head
                g.FillEllipse(body,69,114,68,64);  // shoulders, cut off by the ring
            }
            g.Restore(state);
        }
    }
    static void DrawStar(Graphics g,Color rim,bool deduction,bool undo) {
        var points=new PointF[10];
        for(int i=0;i<points.Length;i++) {
            double angle=-Math.PI/2+i*Math.PI/5;float radius=i%2==0?50:24;
            points[i]=new PointF(103+(float)Math.Cos(angle)*radius,106+(float)Math.Sin(angle)*radius);
        }
        using(var star=new GraphicsPath()) {
            star.AddPolygon(points);
            for(int width=23;width>=11;width-=4)using(var glow=new Pen(Color.FromArgb(22,rim),width){LineJoin=LineJoin.Round})g.DrawPath(glow,star);
            using(var outer=new Pen(rim,9){LineJoin=LineJoin.Round})g.DrawPath(outer,star);
            using(var inset=new Pen(Color.FromArgb(5,22,42),5){LineJoin=LineJoin.Round})g.DrawPath(inset,star);
            Color light=deduction?Color.FromArgb(255,188,199):undo?Color.FromArgb(185,224,255):Color.FromArgb(255,241,136);
            Color dark=deduction?Color.FromArgb(222,55,100):undo?Color.FromArgb(62,127,239):Color.FromArgb(255,177,28);
            using(var gold=new LinearGradientBrush(new RectangleF(53,56,100,100),light,dark,75f))g.FillPath(gold,star);
            using(var highlight=new Pen(light,2){LineJoin=LineJoin.Round})g.DrawPath(highlight,star);
        }
        using(var shine=new Pen(Color.FromArgb(220,255,255,230),3){StartCap=LineCap.Round,EndCap=LineCap.Round})g.DrawLine(shine,83,94,96,90);
        using(var ray=new Pen(Color.FromArgb(205,rim),3){StartCap=LineCap.Round,EndCap=LineCap.Round}) {
            g.DrawLine(ray,37,91,28,86);g.DrawLine(ray,39,119,28,122);g.DrawLine(ray,149,84,159,76);
        }
    }
    internal static void Sparkle(Graphics g,float x,float y,float size,Color color) {
        PointF[] points={new PointF(x,y-size),new PointF(x+size*0.3f,y-size*0.3f),new PointF(x+size,y),new PointF(x+size*0.3f,y+size*0.3f),new PointF(x,y+size),new PointF(x-size*0.3f,y+size*0.3f),new PointF(x-size,y),new PointF(x-size*0.3f,y-size*0.3f)};
        using(var brush=new SolidBrush(color))g.FillPolygon(brush,points);
    }
    internal static void Draw(Graphics g,string text,float size,Color color,RectangleF box,float scale,bool rtl,TextFormatFlags align=TextFormatFlags.HorizontalCenter) {
        Rectangle bounds=new Rectangle((int)(box.X*scale),(int)(box.Y*scale),(int)(box.Width*scale),(int)(box.Height*scale));
        // Shrink long student names before using an ellipsis, preserving Arabic shaping.
        if(rtl) {
            while(size>18)using(var candidate=new Font("Segoe UI",size*scale,FontStyle.Bold,GraphicsUnit.Pixel)) {
                if(TextRenderer.MeasureText(g,text,candidate,new Size(Int32.MaxValue,Int32.MaxValue),TextFormatFlags.SingleLine|TextFormatFlags.NoPrefix).Width<=bounds.Width)break;
                size-=1;
            }
        }
        using(var font=new Font("Segoe UI",size*scale,FontStyle.Bold,GraphicsUnit.Pixel)) {
            TextFormatFlags flags=TextFormatFlags.SingleLine|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix|TextFormatFlags.VerticalCenter|align;
            if(rtl)flags|=TextFormatFlags.RightToLeft;
            TextRenderer.DrawText(g,text,font,bounds,color,flags);
        }
    }
    protected override void Dispose(bool disposing){if(disposing){animation.Dispose();spinTimer.Dispose();elapsed.Stop();spinClock.Stop();tickClock.Stop();emphasis.Stop();}base.Dispose(disposing);}
}

// "0 0 0" on the numpad: every student of the class with their number, large enough to read from the back of the room.
// Columns read top to bottom, the first column on the right. It never takes focus and lets clicks through.
public sealed class RosterBanner : Form {
    [DllImport("user32.dll",SetLastError=true)] static extern bool SetWindowPos(IntPtr window,IntPtr after,int x,int y,int width,int height,uint flags);
    readonly Timer clock=new Timer();
    readonly System.Diagnostics.Stopwatch shown=new System.Diagnostics.Stopwatch();
    string title="";string[] numbers=new string[0],names=new string[0];
    int columns=1,rows=1,seconds=30;
    static readonly Color Rim=Color.FromArgb(125,211,252);
    public RosterBanner() {
        FormBorderStyle=FormBorderStyle.None;ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;
        AutoScaleMode=AutoScaleMode.None;BackColor=Color.FromArgb(9,20,36);DoubleBuffered=true;Opacity=0;TopMost=true;
        clock.Interval=30;
        clock.Tick+=delegate {
            try {
                double ms=shown.ElapsedMilliseconds;
                if(ms<220)Opacity=0.97*ms/220.0;
                else if(ms>seconds*1000.0){double fade=(ms-seconds*1000.0)/300.0;if(fade>=1){Dismiss();return;}Opacity=0.97*(1-fade);}
                else if(Opacity<0.97)Opacity=0.97;
            } catch {Dismiss();}
        };
    }
    protected override bool ShowWithoutActivation {get{return true;}}
    protected override CreateParams CreateParams {get{var p=base.CreateParams;p.ExStyle|=0x08000000|0x00000080|0x00000020|0x00080000;return p;}}
    protected override void WndProc(ref Message m) {
        if(m.Msg==0x0021){m.Result=new IntPtr(3);return;}
        if(m.Msg==0x0084){m.Result=new IntPtr(-1);return;}
        base.WndProc(ref m);
    }
    public int Count{get{return names.Length;}}
    static string Students(int n){return n==1?"طالب واحد":n==2?"طالبان":n<=10?n+" طلاب":n+" طالبًا";}
    public void Present(string heading,List<int> ids,List<string> studentNames,Screen screen,int showSeconds) {
        title=heading??"";seconds=Math.Max(5,showSeconds);
        numbers=new string[ids.Count];names=new string[ids.Count];
        for(int i=0;i<ids.Count;i++){numbers[i]=ids[i].ToString(CultureInfo.InvariantCulture);names[i]=studentNames[i];}
        int n=Math.Max(1,names.Length);
        columns=n<=12?1:n<=26?2:n<=42?3:4;
        rows=(n+columns-1)/columns;
        Rectangle area=screen.Bounds;
        int width=(int)(area.Width*(columns==1?0.42:columns==2?0.66:columns==3?0.84:0.94));
        int rowHeight=Math.Min((int)(area.Height*0.072),(int)((area.Height*0.92-area.Height*0.13)/rows));
        int height=(int)(area.Height*0.13)+rows*rowHeight+(int)(area.Height*0.025);
        Bounds=new Rectangle(area.Left+(area.Width-width)/2,area.Top+(area.Height-height)/2,width,height);
        using(var shape=PointBanner.Rounded(new RectangleF(0,0,width,height),Math.Min(28,height/10f))){Region old=Region;Region=new Region(shape);if(old!=null)old.Dispose();}
        if(!Visible){Opacity=0;Show();}
        shown.Restart();clock.Start();Invalidate();
        if(!SetWindowPos(Handle,new IntPtr(-1),Left,Top,Width,Height,0x0010|0x0040)){Hide();throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());}
    }
    public void Dismiss(){clock.Stop();shown.Reset();Hide();}
    protected override void OnPaint(PaintEventArgs e) {
        base.OnPaint(e);Graphics g=e.Graphics;g.SmoothingMode=SmoothingMode.AntiAlias;
        int w=ClientSize.Width,h=ClientSize.Height;
        using(var fill=new LinearGradientBrush(new Rectangle(0,0,w,h),Color.FromArgb(20,42,70),Color.FromArgb(8,16,30),90f))g.FillRectangle(fill,0,0,w,h);
        using(var shape=PointBanner.Rounded(new RectangleF(2,2,w-4,h-4),Math.Min(26,h/10f)))using(var pen=new Pen(Rim,3))g.DrawPath(pen,shape);
        float head=Screen.FromControl(this).Bounds.Height*0.13f;
        float titleSize=head*0.36f;
        DrawText(g,title,titleSize,true,Color.White,new RectangleF(20,head*0.12f,w-40,head*0.5f),TextFormatFlags.HorizontalCenter);
        DrawText(g,Students(names.Length),titleSize*0.5f,false,Color.FromArgb(160,190,220),new RectangleF(20,head*0.58f,w-40,head*0.3f),TextFormatFlags.HorizontalCenter);
        using(var line=new Pen(Color.FromArgb(70,Rim),1.5f))g.DrawLine(line,30,head-4,w-30,head-4);
        float rowH=(h-head-Screen.FromControl(this).Bounds.Height*0.025f)/Math.Max(1,rows);
        float pad=24,colW=(w-pad*2)/columns;
        float badge=rowH*0.74f,nameSize=rowH*0.42f;
        for(int i=0;i<names.Length;i++) {
            int col=i/rows,row=i%rows;
            float right=w-pad-col*colW,y=head+row*rowH;
            if(row%2==1)using(var stripe=new SolidBrush(Color.FromArgb(14,255,255,255)))g.FillRectangle(stripe,right-colW+6,y,colW-12,rowH);
            var circle=new RectangleF(right-badge-8,y+(rowH-badge)/2,badge,badge);
            using(var b=new SolidBrush(Color.FromArgb(40,Rim)))g.FillEllipse(b,circle);
            using(var p=new Pen(Rim,2))g.DrawEllipse(p,circle);
            DrawText(g,numbers[i],badge*0.42f,true,Color.White,circle,TextFormatFlags.HorizontalCenter);
            DrawText(g,names[i],nameSize,true,Color.FromArgb(236,242,250),new RectangleF(right-colW+12,y,colW-badge-30,rowH),TextFormatFlags.Right|TextFormatFlags.RightToLeft);
        }
    }
    static void DrawText(Graphics g,string text,float pixels,bool bold,Color color,RectangleF box,TextFormatFlags align) {
        pixels=Math.Max(8,pixels);
        var bounds=Rectangle.Round(box);
        const TextFormatFlags common=TextFormatFlags.SingleLine|TextFormatFlags.VerticalCenter|TextFormatFlags.NoPrefix|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPadding;
        // Long names shrink a little before they are cut short.
        for(int i=0;i<6;i++) {
            using(var font=new Font("Segoe UI",pixels,bold?FontStyle.Bold:FontStyle.Regular,GraphicsUnit.Pixel)) {
                if(i==5 || TextRenderer.MeasureText(g,text,font,new Size(int.MaxValue,bounds.Height),common).Width<=bounds.Width){TextRenderer.DrawText(g,text,font,bounds,color,common|align);return;}
            }
            pixels*=0.9f;
        }
    }
    protected override void Dispose(bool disposing){if(disposing)clock.Dispose();base.Dispose(disposing);}
}
}
