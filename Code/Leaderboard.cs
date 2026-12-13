namespace ClassroomScan {
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

public sealed class BoardRow { public int Rank; public string Name; public double Points; }

public partial class ScanForm {
    LeaderboardBanner leaderboard;
    sealed class BoardData {
        public string Class,Period;
        public readonly List<BoardRow> Rows=new List<BoardRow>();
        public double Total; public int Scored,Students;
    }

    // Reads the class sheet directly (not the leaderboard formulas), using the same class/week as scoring.
    // read: a read already made by the action in progress; without one the sheet is read here.
    BoardData ReadBoard(ClassRead read=null) {
        if(read==null)read=ReadClass();
        string cls=read.Class;
        string week=Normal(read.RawWeek);
        int column=0,matches=0;
        for(int c=1;c<=20;c++)if(week!="" && Normal(read.Header(c))==week){column=c;matches++;}
        if(matches>1)throw new Exception(week+" appears more than once in row 9 of "+cls+".");
        // Sheet columns: B (2) = name, E..X (5-24) = weeks 1-20. No matching week (e.g. الإجمالي) means the whole term.
        var data=new BoardData{Class=cls,Period=column==0?"الإجمالي":week};
        var all=new List<BoardRow>();
        for(int r=1;r<=60;r++) {
            string name=Normal(read.Cell(r,2));if(name=="")continue;
            double points=0,v;
            if(column==0){for(int c=5;c<=24;c++)if(Numeric(read.Cell(r,c),out v))points+=v;}
            else if(Numeric(read.Cell(r,column+4),out v))points=v;
            data.Students++;data.Total+=points;if(points>0)data.Scored++;
            all.Add(new BoardRow{Name=name,Points=points});
        }
        // Ties share a rank and the next score takes the next rank (1, 1, 1, 2). Ranks 1-5 are shown, up to 8 rows.
        var ranked=all.Where(x=>x.Points>0).OrderByDescending(x=>x.Points).ToList();
        AssignRanks(ranked);
        foreach(var row in ranked) {
            if(row.Rank>5 || data.Rows.Count>=8)break;
            data.Rows.Add(row);
        }
        return data;
    }
    // rows must already be sorted, highest points first. Equal points share a rank; ranks never skip a number.
    public static void AssignRanks(List<BoardRow> rows) {
        int rank=0;
        for(int i=0;i<rows.Count;i++) {
            if(i==0 || rows[i].Points!=rows[i-1].Points)rank++;
            rows[i].Rank=rank;
        }
    }
    static string BoardFooter(BoardData d) {
        return "Class total: "+d.Total.ToString("0.##",CultureInfo.InvariantCulture)+" points  ·  "+d.Scored+" of "+d.Students+" students scored";
    }
    // Class league: every class listed in the workbook, ranked by average points per student for the
    // period selected in the leaderboard, so classes of different sizes compare fairly. Read-only.
    bool leagueShowing;
    // known: a read of one class already made by the action in progress; that class is not read again.
    BoardData ReadLeague(ClassRead known=null) {
        if(classNames.Count==0)throw new Exception("No classes were found in "+SetupSheet+"!A5:A28.");
        dynamic board=book.Worksheets[BoardSheet];
        object rawWeek=RangeOf((object)board,"F4").Value2;
        string week=Normal(rawWeek);
        var data=new BoardData{Class="All classes",Period="الإجمالي"};
        var all=new List<BoardRow>();
        foreach(string cls in classNames) {
            // Header row and student rows in one round trip per class.
            ClassRead read=known!=null && known.Class==cls?known:ReadSheet(cls,rawWeek);
            int column=0,matches=0;
            for(int c=1;c<=20;c++)if(week!="" && Normal(read.Header(c))==week){column=c;matches++;}
            if(matches!=1)column=0;else data.Period=week;
            int students=0;double total=0,v;
            for(int r=1;r<=60;r++) {
                if(Normal(read.Cell(r,2))=="")continue;
                students++;
                if(column==0){for(int c=5;c<=24;c++)if(Numeric(read.Cell(r,c),out v))total+=v;}
                else if(Numeric(read.Cell(r,column+4),out v))total+=v;
            }
            if(students==0)continue;
            data.Students+=students;data.Total+=total;data.Scored++; // Scored = classes counted
            all.Add(new BoardRow{Name=cls,Points=Math.Round(total/students,1)});
        }
        var ranked=all.OrderByDescending(x=>x.Points).ToList();
        AssignRanks(ranked);
        foreach(var row in ranked) {
            if(data.Rows.Count>=8)break;
            data.Rows.Add(row);
        }
        return data;
    }
    static string LeagueFooter(BoardData d) {
        return "Average points per student  ·  "+d.Scored+" classes  ·  "+d.Students+" students";
    }
    void PresentBoard(BoardData data,bool league,string highlight,Screen screen,bool update) {
        if(league)leaderboard.Present(data.Class,data.Period,data.Rows,LeagueFooter(data),highlight,boardSeconds,screen,update,"CLASS LEAGUE","CLASS","avg");
        else leaderboard.Present(data.Class,data.Period,data.Rows,BoardFooter(data),highlight,boardSeconds,screen,update);
        leagueShowing=league;
    }
    void ToggleLeaderboard() {ToggleBoard(false);}
    void ToggleLeague() {ToggleBoard(true);}
    // Pressing the same shortcut again hides the board; the other shortcut switches straight to the other board.
    void ToggleBoard(bool league) {
        if(busy)return;
        if(leaderboard!=null && !leaderboard.IsDisposed && leaderboard.Visible && leagueShowing==league){leaderboard.Dismiss();return;}
        busy=true;
        IntPtr foreground=GetForegroundWindow();
        try {
            CheckBook();
            BoardData data=league?ReadLeague():ReadBoard();
            if(leaderboard==null || leaderboard.IsDisposed)leaderboard=new LeaderboardBanner();
            HidePointBanner();HideRankShift();
            PresentBoard(data,league,null,BannerTarget(foreground),false);
            PlayCue("board");
            Report((league?"CLASS LEAGUE | ":"LEADERBOARD | "+data.Class+" | ")+data.Period+" | "+(boardSeconds==0?"Shown until hidden":"Shown for "+boardSeconds+" s")+". Ctrl + Alt + "+(league?"F11":"F10")+" again hides it.");
        } catch(Exception e) {Fail((league?"Class league":"Leaderboard")+" unavailable: "+e.Message);}
        finally {busy=false;}
    }
    // After a confirmed save (or a class/week change): if a board is on screen, update it in place and
    // highlight the student, or the student's class in the league.
    // Read-only and fully guarded, so it can never affect the score that was just saved.
    // read: a read of the selected class already made by the action in progress, if there is one.
    void RefreshLeaderboard(string student,string cls,ClassRead read=null) {
        try {
            if(leaderboard==null || leaderboard.IsDisposed || !leaderboard.Visible)return;
            bool league=leagueShowing;
            BoardData data=league?ReadLeague(read):ReadBoard(read);
            PresentBoard(data,league,league?cls:student,BannerTarget(GetForegroundWindow()),true);
        } catch(Exception e) {try{history.AppendText("Leaderboard refresh unavailable: "+e.Message+Environment.NewLine);}catch{}}
    }
}

// Same non-activating, click-through overlay behaviour as PointBanner, centred on the chosen display.
public sealed class LeaderboardBanner : Form {
    [DllImport("user32.dll",SetLastError=true)] static extern bool SetWindowPos(IntPtr window,IntPtr after,int x,int y,int width,int height,uint flags);
    // Right-to-left rows: rank badge on the right, name in the middle, points on the left.
    const int HeaderHeight=106,RowHeight=62,FooterHeight=52;
    const float RankX=602,PointsX=42,PointsWidth=108;
    const double RevealStart=250,RevealGap=140,RevealLength=280,PulseLength=3000,MoveLength=750,ArrowLength=3200;
    static readonly Color Panel=Color.FromArgb(14,28,46);   // about the middle of the card's gradient; text fades towards it
    static readonly Color Highlight=Color.FromArgb(74,222,160);
    static readonly Color Slate=Color.FromArgb(46,64,92);
    readonly Timer animation=new Timer();
    readonly System.Diagnostics.Stopwatch elapsed=new System.Diagnostics.Stopwatch();
    int displayMilliseconds;
    bool instant;
    string cls="",period="",footer="",highlight,title="LEADERBOARD",nameLabel="STUDENT",unit;
    List<BoardRow> rows=new List<BoardRow>();
    double topPoints; // highest points on the board; each row's bar is its share of this
    // Rank-change animation after a saved point: each row glides from the place it had (by name) to its new one.
    Dictionary<string,int> movedFrom;                                             // null = nothing is moving
    readonly HashSet<string> climbed=new HashSet<string>(StringComparer.Ordinal); // rows that gained a rank or joined the board

    public LeaderboardBanner() {
        FormBorderStyle=FormBorderStyle.None;ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;
        AutoScaleMode=AutoScaleMode.None;BackColor=Panel;DoubleBuffered=true;
        Opacity=0;TopMost=true;
        animation.Interval=25;
        animation.Tick+=delegate {
            try {
                double ms=elapsed.Elapsed.TotalMilliseconds;
                if(ms>=displayMilliseconds){Dismiss();return;}
                double progress=Math.Max(0,Math.Min(1,Math.Min(instant?1:ms/200.0,(displayMilliseconds-ms)/250.0)));
                double opacity=0.97*progress*progress*(3-2*progress);
                if(Opacity!=opacity)Opacity=opacity; // once fully shown the value stops changing; do not push it to Windows 40 times a second
                // Repaint only while rows are sliding in or a highlighted row is pulsing.
                if((!instant && ms<RevealStart+rows.Count*RevealGap+RevealLength+50) || (highlight!=null && ms<PulseLength+50) || (movedFrom!=null && ms<ArrowLength+50))Invalidate();
            } catch {Dismiss();}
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
    // update=true refreshes a visible board in place (no fade or row animation) and restarts its timer.
    // valueUnit=null shows whole points ("7 pts"); the class league passes "avg" and shows one decimal ("4.3 avg").
    public void Present(string className,string periodName,List<BoardRow> list,string footerText,string highlightName,int seconds,Screen screen,bool update,
                        string heading="LEADERBOARD",string nameHeading="STUDENT",string valueUnit=null) {
        animation.Stop();elapsed.Reset();
        instant=update && Visible;
        if(!instant)Opacity=0;
        // Same board refreshed in place: remember where every row was, so the change can be animated.
        Dictionary<string,int> before=null,beforeRank=null;
        if(instant && className==cls && periodName==period && heading==title) {
            before=new Dictionary<string,int>(StringComparer.Ordinal);beforeRank=new Dictionary<string,int>(StringComparer.Ordinal);
            for(int i=0;i<rows.Count;i++)if(!before.ContainsKey(rows[i].Name)){before[rows[i].Name]=i;beforeRank[rows[i].Name]=rows[i].Rank;}
        }
        cls=className;period=periodName;rows=list;footer=footerText;highlight=highlightName;
        title=heading;nameLabel=nameHeading;unit=valueUnit;
        movedFrom=null;climbed.Clear();
        if(before!=null) {
            bool changed=before.Count!=rows.Count;
            for(int i=0;i<rows.Count;i++) {
                int from;
                if(!before.TryGetValue(rows[i].Name,out from)){changed=true;climbed.Add(rows[i].Name);}
                else {
                    if(from!=i)changed=true;
                    if(rows[i].Rank<beforeRank[rows[i].Name]){changed=true;climbed.Add(rows[i].Name);}
                }
            }
            if(changed)movedFrom=before;
        }
        Rectangle area=screen.Bounds;
        int designHeight=HeaderHeight+Math.Max(1,rows.Count)*RowHeight+FooterHeight;
        int width=Math.Max(320,Math.Min(Math.Min(area.Width-32,900),Math.Max(560,(int)(area.Width*0.40))));
        int height=(int)(width*(double)designHeight/660);
        if(height>area.Height-32){height=area.Height-32;width=(int)(height*660.0/designHeight);}
        Bounds=new Rectangle(area.Left+(area.Width-width)/2,area.Top+(area.Height-height)/2,width,height);
        using(var shape=PointBanner.Rounded(new RectangleF(0,0,ClientSize.Width,ClientSize.Height),30*width/660f)) {
            Region oldRegion=Region;Region=new Region(shape);if(oldRegion!=null)oldRegion.Dispose();
        }
        Invalidate();if(!Visible)Show();
        if(!SetWindowPos(Handle,new IntPtr(-1),Left,Top,Width,Height,0x0010|0x0040)) {
            Hide();throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        }
        displayMilliseconds=seconds==0?Int32.MaxValue:seconds*1000; // 0 = until hidden
        elapsed.Restart();animation.Start();
    }
    public void Dismiss(){animation.Stop();elapsed.Reset();Hide();}

    internal static Color Medal(int rank) {
        return rank==1?Color.FromArgb(255,200,60):rank==2?Color.FromArgb(203,213,225):rank==3?Color.FromArgb(222,145,84):Color.FromArgb(132,178,226);
    }
    // Rank badge for places 2 and below, centred on (cx,cy): a rounded tile, 38 × 38. Gold, silver and bronze are
    // filled; lower ranks are slate. Returns the colour to write the number in.
    internal static Color DrawRankTile(Graphics g,float cx,float cy,int rank,double t) {
        Color fill=rank>0 && rank<=3?Medal(rank):Slate;
        using(var shape=PointBanner.Rounded(new RectangleF(cx-19,cy-19,38,38),11))using(var brush=new SolidBrush(Blend(fill,t)))g.FillPath(brush,shape);
        return rank>0 && rank<=3?Color.FromArgb(5,22,42):Blend(Color.White,t);
    }
    // GDI text has no alpha, so text "fades" by blending toward the panel colour.
    static Color Blend(Color c,double t) {
        return Color.FromArgb((int)(Panel.R+(c.R-Panel.R)*t),(int)(Panel.G+(c.G-Panel.G)*t),(int)(Panel.B+(c.B-Panel.B)*t));
    }
    // Gold crown for rank 1, centred on (cx,cy) in design units; about 46 × 38, so it fits inside a row.
    internal static void DrawCrown(Graphics g,float cx,float cy,double t) {
        PointF[] outline={new PointF(cx-20,cy+17),new PointF(cx-23,cy-11),new PointF(cx-10,cy-1),new PointF(cx,cy-17),
                          new PointF(cx+10,cy-1),new PointF(cx+23,cy-11),new PointF(cx+20,cy+17)};
        Color light=Blend(Color.FromArgb(255,241,136),t),dark=Blend(Color.FromArgb(255,170,20),t),edge=Blend(Color.FromArgb(176,110,10),t);
        using(var glow=new Pen(Color.FromArgb((int)(40*t),255,214,92),9){LineJoin=LineJoin.Round})g.DrawPolygon(glow,outline);
        using(var fill=new LinearGradientBrush(new RectangleF(cx-23,cy-17,46,34),light,dark,90f))g.FillPolygon(fill,outline);
        using(var pen=new Pen(edge,2){LineJoin=LineJoin.Round})g.DrawPolygon(pen,outline);
        using(var band=new Pen(edge,1.5f))g.DrawLine(band,cx-20.6f,cy-1,cx+20.6f,cy-1);
        using(var jewel=new SolidBrush(Blend(Color.FromArgb(255,250,220),t))) {
            g.FillEllipse(jewel,cx-26.5f,cy-14.5f,7,7);g.FillEllipse(jewel,cx-3.5f,cy-20.5f,7,7);g.FillEllipse(jewel,cx+19.5f,cy-14.5f,7,7);
        }
    }
    double Reveal(int index,double ms) {
        if(instant)return 1;
        double p=Math.Max(0,Math.Min(1,(ms-RevealStart-index*RevealGap)/RevealLength));
        return p*p*(3-2*p);
    }
    static double Ease(double p){p=Math.Max(0,Math.Min(1,p));return p*p*(3-2*p);}
    // One row: background, points pill, rank badge and texts. Shapes use design units (660 wide); text uses pixels.
    void PaintRow(Graphics g,float scale,int i,double ms,double pulse) {
        double t;float off,y=HeaderHeight+i*RowHeight;
        bool lifted=false,arrow=false;
        if(movedFrom!=null) {
            double p=Ease(ms/MoveLength);int from;
            if(movedFrom.TryGetValue(rows[i].Name,out from)){t=1;off=0;y=HeaderHeight+(float)(from+(i-from)*p)*RowHeight;lifted=from!=i && p<1;}
            else {t=p;off=(float)((1-p)*60);} // new on the board: slides in like the first reveal
            arrow=climbed.Contains(rows[i].Name) && ms<ArrowLength;
        } else {t=Reveal(i,ms);off=(float)((1-t)*60);}
        if(t<=0)return;
        float cy=y+RowHeight/2f;
        Color medal=Medal(rows[i].Rank);
        var state=g.Save();g.ScaleTransform(scale,scale);g.SmoothingMode=SmoothingMode.AntiAlias;
        Color rankInk=Color.FromArgb(5,22,42);
        var rowBox=new RectangleF(30+off,y+4,600,RowHeight-8);
        using(var shape=PointBanner.Rounded(rowBox,14)) {
            // A moving row gets a solid base so the row it passes does not show through.
            if(lifted)using(var solid=new SolidBrush(Color.FromArgb(16,31,51)))g.FillPath(solid,shape);
            using(var fill=new SolidBrush(Color.FromArgb((int)((rows[i].Rank==1?26:14)*t),rows[i].Rank==1?medal:Color.White)))g.FillPath(fill,shape);
            // Share of the leading score, as a soft bar that grows from the rank side.
            if(topPoints>0 && rows[i].Points>0) {
                float bar=(float)(rowBox.Width*Math.Min(1,rows[i].Points/topPoints)*t);
                var clipped=g.Save();g.SetClip(shape,CombineMode.Intersect);
                bar=Math.Max(bar,28); // never narrower than its own rounded end
                using(var end=PointBanner.Rounded(new RectangleF(rowBox.Right-bar,rowBox.Y,bar,rowBox.Height),14))
                using(var fill=new SolidBrush(Color.FromArgb((int)(30*t),medal)))g.FillPath(fill,end);
                g.Restore(clipped);
            }
            if(rows[i].Name==highlight)using(var ring=new Pen(Color.FromArgb((int)(110+145*pulse),Highlight),3))g.DrawPath(ring,shape);
        }
        // Points: a dark chip, so the number stays readable over the bar.
        using(var pill=PointBanner.Rounded(new RectangleF(PointsX+off,cy-19,PointsWidth,38),12))
        using(var fill=new SolidBrush(Color.FromArgb((int)(150*t),PointBanner.Navy)))g.FillPath(fill,pill);
        if(rows[i].Rank==1)DrawCrown(g,RankX+off,cy,t);
        else rankInk=DrawRankTile(g,RankX+off,cy,rows[i].Rank,t);
        if(arrow) {
            // Green "moved up" arrow beside the points; it bobs while the row travels, then fades.
            double fade=ms<ArrowLength-700?1:Math.Max(0,(ArrowLength-ms)/700);
            float ax=PointsX+PointsWidth+24+off,ay=cy-(float)(3*Math.Sin(ms/130.0)*(ms<MoveLength+600?1:0));
            PointF[] tip={new PointF(ax,ay-10),new PointF(ax+10,ay+3),new PointF(ax+4,ay+3),new PointF(ax+4,ay+10),new PointF(ax-4,ay+10),new PointF(ax-4,ay+3),new PointF(ax-10,ay+3)};
            using(var up=new SolidBrush(Color.FromArgb((int)(255*fade*t),Highlight)))g.FillPolygon(up,tip);
        }
        g.Restore(state);
        // The crown's number sits on its band; other ranks are centred in their badge.
        RectangleF rankBox=rows[i].Rank==1?new RectangleF(RankX-19+off,cy-3,38,20):new RectangleF(RankX-19+off,cy-19,38,38);
        PointBanner.Draw(g,rows[i].Rank.ToString(CultureInfo.InvariantCulture),rows[i].Rank==1?16:20,rankInk,rankBox,scale,false);
        float nameLeft=arrow?192:164; // leave room for the arrow
        PointBanner.Draw(g,rows[i].Name,25,Blend(rows[i].Name==highlight?Highlight:Color.White,t),new RectangleF(nameLeft+off,y+6,568-nameLeft,RowHeight-12),scale,true,TextFormatFlags.Right);
        string points=unit!=null?rows[i].Points.ToString("0.0",CultureInfo.InvariantCulture)+" "+unit:
            rows[i].Points.ToString("0.##",CultureInfo.InvariantCulture)+(rows[i].Points==1?" pt":" pts");
        PointBanner.Draw(g,points,20,Blend(medal,t),new RectangleF(PointsX+off,cy-19,PointsWidth,38),scale,false);
    }
    protected override void OnPaint(PaintEventArgs e) {
        base.OnPaint(e);
        Graphics g=e.Graphics;float scale=ClientSize.Width/660f;float h=ClientSize.Height/scale;
        double ms=elapsed.Elapsed.TotalMilliseconds;
        double pulse=highlight!=null && ms<PulseLength?0.5+0.5*Math.Sin(ms/120.0):1;
        topPoints=0;foreach(BoardRow row in rows)topPoints=Math.Max(topPoints,row.Points);
        var state=g.Save();g.ScaleTransform(scale,scale);g.SmoothingMode=SmoothingMode.AntiAlias;
        PointBanner.Surface(g,660,h,26,PointBanner.Gold);
        // Header: star and title on the left, class and period in a panel on the right.
        PointBanner.Star(g,54,47,16);
        PointBanner.Glass(g,new RectangleF(384,28,246,38),14);
        g.Restore(state);
        PointBanner.Draw(g,title,28,Color.White,new RectangleF(80,24,296,46),scale,false,TextFormatFlags.Left);
        PointBanner.Draw(g,cls+"  ·  "+period,18,Color.FromArgb(186,230,253),new RectangleF(392,28,230,38),scale,true);
        if(rows.Count>0) {
            Color label=PointBanner.Mist;
            PointBanner.Draw(g,"RANK",11,label,new RectangleF(RankX-34,80,68,22),scale,false);
            PointBanner.Draw(g,nameLabel,11,label,new RectangleF(164,80,404,22),scale,false,TextFormatFlags.Right);
            PointBanner.Draw(g,"POINTS",11,label,new RectangleF(PointsX,80,PointsWidth,22),scale,false);
        }
        // Rows that are climbing are painted last, so they pass in front of the rows they overtake.
        for(int pass=0;pass<2;pass++)
            for(int i=0;i<rows.Count;i++)
                if((pass==1)==(movedFrom!=null && climbed.Contains(rows[i].Name)))PaintRow(g,scale,i,ms,pulse);
        if(rows.Count==0)PointBanner.Draw(g,"No points yet — be the first!",22,Color.FromArgb(186,240,255),new RectangleF(30,HeaderHeight+4,600,RowHeight-8),scale,false);
        PointBanner.Draw(g,footer,13.5f,PointBanner.Mist,new RectangleF(30,h-FooterHeight+6,600,28),scale,false);
    }
    protected override void Dispose(bool disposing){if(disposing){animation.Dispose();elapsed.Stop();}base.Dispose(disposing);}
}
}
