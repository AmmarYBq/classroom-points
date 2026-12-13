namespace ClassroomScan {
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// Small top-left banner that animates a rank change: when a point lifts a student into the class top five,
// the student's row glides up past the students they overtook. Read-only; it never touches Excel.
public partial class ScanForm {
    RankShiftBanner rankShift;
    void ShowRankShift(RankRise rise,IntPtr foreground) {
        try {
            if(rise==null || !settings.GetBool("rank-shift",true))return;
            // A full leaderboard on screen animates the change itself.
            if(leaderboard!=null && !leaderboard.IsDisposed && leaderboard.Visible)return;
            if(rankShift==null || rankShift.IsDisposed)rankShift=new RankShiftBanner();
            rankShift.Present(rise.Badge,rise.Class+"  ·  "+rise.Period,RankShift.Compute(rise.Others,rise.Student,rise.Previous,rise.Next),
                RankShiftSeconds(),BannerTarget(foreground));
        } catch(Exception e) {HideRankShift();try{history.AppendText("Rank-change banner unavailable: "+e.Message+Environment.NewLine);}catch{}}
    }
    // Stays a little longer than the point banner, so the move can be watched after the point banner has gone.
    int RankShiftSeconds(){return Math.Max(4,bannerSeconds+2);}
    void HideRankShift(){try{if(rankShift!=null)rankShift.Dismiss();}catch{}}
    void PreviewRankShift() {
        try {
            var others=new List<KeyValuePair<string,double>>();
            string[] names={"طالب أ","طالب ب","طالب ج","طالب د","طالب هـ"};double[] points={7,6,5,5,2};
            for(int i=0;i<names.Length;i++)others.Add(new KeyValuePair<string,double>(names[i],points[i]));
            if(rankShift==null || rankShift.IsDisposed)rankShift=new RankShiftBanner();
            rankShift.Present(ScoringRules.RankBadge(points,5,6),"PREVIEW · sample students",RankShift.Compute(others,"طالب تجريبي",5,6),
                RankShiftSeconds(),BannerTarget(GetForegroundWindow()));
        } catch(Exception e) {HideRankShift();Report("Rank-change preview unavailable: "+e.Message);}
    }
}

public sealed class ShiftRow {
    public string Name;
    public double Before,After;   // points before and after the point (they differ only for the mover)
    public int From,To;           // place in the ranking before and after, 0 = top
    public int FromRank,ToRank;   // shared ranks (1, 1, 1, 2 …); 0 = no points
    public bool Mover;
}
public static class RankShift {
    public const int MaxRows=4;
    // Every student's place before and after the point, sorted by the place after. Highest points first;
    // equal points keep sheet order, with the mover last among them, so joining a tie never jumps the queue.
    public static List<ShiftRow> Compute(List<KeyValuePair<string,double>> others,string mover,double previous,double next) {
        var rows=new List<ShiftRow>();
        foreach(var pair in others)rows.Add(new ShiftRow{Name=pair.Key,Before=pair.Value,After=pair.Value});
        rows.Add(new ShiftRow{Name=mover,Before=previous,After=next,Mover=true});
        Place(rows,true);Place(rows,false);
        rows.Sort(delegate(ShiftRow a,ShiftRow b){return a.To.CompareTo(b.To);});
        return rows;
    }
    static void Place(List<ShiftRow> rows,bool before) {
        var order=new List<int>();
        for(int i=0;i<rows.Count;i++)order.Add(i);
        order.Sort(delegate(int a,int b) {
            double pa=before?rows[a].Before:rows[a].After,pb=before?rows[b].Before:rows[b].After;
            if(pa!=pb)return pb.CompareTo(pa);
            if(rows[a].Mover!=rows[b].Mover)return rows[a].Mover?1:-1;
            return a.CompareTo(b);
        });
        int rank=0;double last=Double.NaN;
        for(int place=0;place<order.Count;place++) {
            ShiftRow row=rows[order[place]];
            double points=before?row.Before:row.After;
            if(points>0 && points!=last){rank++;last=points;}
            if(before){row.From=place;row.FromRank=points>0?rank:0;}
            else {row.To=place;row.ToRank=points>0?rank:0;}
        }
    }
    // The rows shown: one row above the mover's new place, for context, then up to MaxRows rows with points.
    public static int WindowStart(List<ShiftRow> rows) {
        foreach(ShiftRow row in rows)if(row.Mover)return Math.Max(0,row.To-1);
        return 0;
    }
    public static int WindowCount(List<ShiftRow> rows,int start) {
        int count=0;
        foreach(ShiftRow row in rows)if(row.To>=start && row.ToRank>0 && count<MaxRows)count++;
        return Math.Max(1,count);
    }
}

// Same non-activating, click-through overlay behaviour as PointBanner and LeaderboardBanner.
public sealed class RankShiftBanner : Form {
    [DllImport("user32.dll",SetLastError=true)] static extern bool SetWindowPos(IntPtr window,IntPtr after,int x,int y,int width,int height,uint flags);
    // Design units: 360 wide. Right-to-left rows, like the leaderboard: rank on the right, points on the left.
    const float DesignWidth=360,HeaderHeight=60,RowHeight=44,BottomPadding=10;
    const float RankX=328,PointsX=20,PointsWidth=72;
    const double FadeIn=200,MoveDelay=450,MoveLength=900,PopLength=420,ArrowLength=MoveDelay+MoveLength+1800;
    static readonly Color Gold=Color.FromArgb(255,214,92),Mint=Color.FromArgb(74,222,160);
    readonly Timer animation=new Timer();
    readonly System.Diagnostics.Stopwatch elapsed=new System.Diagnostics.Stopwatch();
    int displayMilliseconds,start,count;
    string title="",subtitle="";
    List<ShiftRow> rows=new List<ShiftRow>();

    public RankShiftBanner() {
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
                if(ms<ArrowLength+50)Invalidate(); // repaint only while something moves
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
    public void Present(string heading,string context,List<ShiftRow> list,int seconds,Screen screen) {
        animation.Stop();elapsed.Reset();Opacity=0;
        title=heading??"RANK UP";subtitle=context;rows=list;
        start=RankShift.WindowStart(rows);count=RankShift.WindowCount(rows,start);
        Bounds=Placement(screen.Bounds,count);int width=Bounds.Width;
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
    // Top left of the screen. On a narrow screen the point banner (top centre) would cover it, so it goes below that.
    internal static Rectangle Placement(Rectangle area,int rowCount) {
        int width=Math.Max(300,Math.Min(460,(int)(area.Width*0.23)));
        int height=(int)(width*(HeaderHeight+rowCount*RowHeight+BottomPadding)/DesignWidth);
        int left=area.Left+16,top=area.Top+16;
        Rectangle point=PointBanner.BannerBounds(area);
        if(left+width>point.Left-8)top=point.Bottom+12;
        return new Rectangle(left,top,width,height);
    }

    static double Ease(double p){p=Math.Max(0,Math.Min(1,p));return p*p*(3-2*p);}
    protected override void OnPaint(PaintEventArgs e) {
        base.OnPaint(e);
        Graphics g=e.Graphics;float scale=ClientSize.Width/DesignWidth;float h=ClientSize.Height/scale;
        double ms=elapsed.Elapsed.TotalMilliseconds,p=Ease((ms-MoveDelay)/MoveLength);
        var state=g.Save();g.ScaleTransform(scale,scale);g.SmoothingMode=SmoothingMode.AntiAlias;
        PointBanner.Surface(g,DesignWidth,h,17,Mint);
        Arrow(g,28,31,1.05f,Gold,1);Arrow(g,DesignWidth-28,31,1.05f,Gold,1);
        g.Restore(state);
        PointBanner.Draw(g,title,20,Gold,new RectangleF(44,6,DesignWidth-88,28),scale,false);
        PointBanner.Draw(g,subtitle,11.5f,Color.FromArgb(186,230,253),new RectangleF(44,34,DesignWidth-88,18),scale,true);
        // Rows move inside the list area only; the mover is painted last so it passes in front.
        g.SetClip(new Rectangle(0,(int)(HeaderHeight*scale),ClientSize.Width,(int)(count*RowHeight*scale+1)));
        for(int pass=0;pass<2;pass++)
            foreach(ShiftRow row in rows)if(row.Mover==(pass==1))PaintRow(g,scale,row,ms,p);
        g.ResetClip();
    }
    // Windows draws text without looking at the list's clip unless asked to. Without this, the name and points of a
    // row sliding out above the list (shapes clipped, text not) showed over the title.
    const TextFormatFlags Clipped=TextFormatFlags.PreserveGraphicsClipping;
    void PaintRow(Graphics g,float scale,ShiftRow row,double ms,double p) {
        // A mover coming from far below enters from just under the list instead of racing through hidden rows.
        float from=Math.Min(row.From-start,count),to=row.To-start;
        // A row that stays above the list (both places before it) is never visible, so it is not drawn at all.
        if(Math.Max(from,to)<0 || Math.Min(from,to)>count)return;
        float y=HeaderHeight+(float)(from+(to-from)*p)*RowHeight,cy=y+RowHeight/2f;
        bool moving=row.Mover && p>0 && p<1;
        bool after=p>=0.5;
        int rank=after?row.ToRank:row.FromRank;
        double points=after?row.After:row.Before;
        // A rank number that changes pops as it switches over, halfway through the move.
        double pop=1;
        if(row.FromRank!=row.ToRank && after) {
            double since=ms-(MoveDelay+MoveLength/2);
            if(since<PopLength){double q=Math.Max(0,since/PopLength);pop=1+0.45*(1-q)*(1-q);}
        }
        Color medal=rank>0?LeaderboardBanner.Medal(rank):Color.FromArgb(100,116,139);
        bool arrow=row.Mover && ms<ArrowLength;
        var state=g.Save();g.ScaleTransform(scale,scale);g.SmoothingMode=SmoothingMode.AntiAlias;
        Color rankInk=Color.FromArgb(5,22,42);
        using(var shape=PointBanner.Rounded(new RectangleF(14,y+3,DesignWidth-28,RowHeight-6),11)) {
            if(row.Mover)using(var solid=new SolidBrush(Color.FromArgb(16,31,51)))g.FillPath(solid,shape);
            using(var fill=new SolidBrush(Color.FromArgb(rank==1?40:16,rank==1?medal:Color.White)))g.FillPath(fill,shape);
            if(row.Mover) {
                double pulse=ms<ArrowLength?0.5+0.5*Math.Sin(ms/120.0):1;
                using(var ring=new Pen(Color.FromArgb((int)(110+145*pulse),Mint),moving?3f:2.5f))g.DrawPath(ring,shape);
            }
        }
        using(var pill=PointBanner.Rounded(new RectangleF(PointsX,cy-14,PointsWidth,28),9))
        using(var fill=new SolidBrush(Color.FromArgb(150,PointBanner.Navy)))g.FillPath(fill,pill);
        var badge=g.Save();
        g.TranslateTransform(RankX,cy);g.ScaleTransform((float)pop*0.78f,(float)pop*0.78f);
        if(rank==1)LeaderboardBanner.DrawCrown(g,0,0,1);
        else rankInk=LeaderboardBanner.DrawRankTile(g,0,0,rank,1);
        g.Restore(badge);
        if(arrow) {
            double fade=ms<ArrowLength-600?1:Math.Max(0,(ArrowLength-ms)/600);
            float bob=moving?(float)(2.5*Math.Sin(ms/110.0)):0;
            Arrow(g,PointsX+PointsWidth+16,cy+bob,0.85f,Mint,fade);
        }
        g.Restore(state);
        // Same badge geometry as the leaderboard, scaled down: the crown's number sits on its band.
        float s=(float)pop*0.78f;
        RectangleF rankBox=rank==1?new RectangleF(RankX-19*s,cy-3*s,38*s,20*s):new RectangleF(RankX-19*s,cy-19*s,38*s,38*s);
        PointBanner.Draw(g,rank>0?rank.ToString(CultureInfo.InvariantCulture):"–",(rank==1?16:20)*s,rankInk,rankBox,scale,false,TextFormatFlags.HorizontalCenter|Clipped);
        float nameLeft=PointsX+PointsWidth+(arrow?30:10);
        PointBanner.Draw(g,row.Name,16,row.Mover?Mint:Color.White,new RectangleF(nameLeft,y+4,RankX-24-nameLeft,RowHeight-8),scale,true,TextFormatFlags.Right|Clipped);
        string text=points.ToString("0.##",CultureInfo.InvariantCulture)+(points==1?" pt":" pts");
        PointBanner.Draw(g,text,14,medal,new RectangleF(PointsX,cy-14,PointsWidth,28),scale,false,TextFormatFlags.HorizontalCenter|Clipped);
    }
    // Upward arrow centred on (x,y), about 20 × 20 at size 1.
    static void Arrow(Graphics g,float x,float y,float size,Color color,double alpha) {
        PointF[] tip={new PointF(x,y-10*size),new PointF(x+10*size,y+3*size),new PointF(x+4*size,y+3*size),new PointF(x+4*size,y+10*size),
                      new PointF(x-4*size,y+10*size),new PointF(x-4*size,y+3*size),new PointF(x-10*size,y+3*size)};
        using(var brush=new SolidBrush(Color.FromArgb((int)(255*Math.Max(0,Math.Min(1,alpha))),color)))g.FillPolygon(brush,tip);
    }
    protected override void Dispose(bool disposing){if(disposing){animation.Dispose();elapsed.Stop();}base.Dispose(disposing);}
}
}
