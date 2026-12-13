namespace ClassroomScan {
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

// Version 21: the look of the helper window. Colours and custom-drawn controls only;
// nothing here reads Excel, changes points or stores settings.
static class Theme {
    public static readonly Color Ink=Color.FromArgb(24,42,57);
    public static readonly Color Muted=Color.FromArgb(94,111,126);
    public static readonly Color Page=Color.FromArgb(240,244,248);
    public static readonly Color Surface=Color.White;
    public static readonly Color Well=Color.FromArgb(245,248,251);   // tinted panel inside a card
    public static readonly Color Line=Color.FromArgb(220,227,235);
    public static readonly Color Soft=Color.FromArgb(232,238,244);   // secondary buttons, key caps
    public static readonly Color Side=Color.FromArgb(13,27,42);      // sidebar: the navy of the classroom banners
    public static readonly Color SideHover=Color.FromArgb(23,42,62);
    public static readonly Color SideActive=Color.FromArgb(31,55,80);
    public static readonly Color SideText=Color.FromArgb(176,193,209);
    public static readonly Color Mint=Color.FromArgb(74,222,160);
    public static readonly Color Green=Color.FromArgb(13,122,101);
    public static readonly Color Red=Color.FromArgb(179,55,62);
    public static readonly Color RedSoft=Color.FromArgb(253,238,239);
    public static readonly Color Violet=Color.FromArgb(94,73,174);
    public static readonly Color Blue=Color.FromArgb(37,99,180);
    public static readonly Color Slate=Color.FromArgb(71,85,105);

    // 1 on a standard display. Fixed sizes are multiplied by this so they keep pace with the text on a scaled display.
    public static float Scale=1;
    public static int S(int pixels){return (int)Math.Round(pixels*Scale);}

    static readonly Dictionary<string,Font> faces=new Dictionary<string,Font>(StringComparer.Ordinal);
    // Shared fonts: never dispose the result.
    public static Font Face(float size,bool strong) {
        string key=(strong?"s":"r")+size.ToString(System.Globalization.CultureInfo.InvariantCulture);
        Font font;
        if(!faces.TryGetValue(key,out font)){font=new Font(strong?"Segoe UI Semibold":"Segoe UI",size);faces[key]=font;}
        return font;
    }
    public static Color Mix(Color a,Color b,double t) {
        return Color.FromArgb((int)(a.R+(b.R-a.R)*t),(int)(a.G+(b.G-a.G)*t),(int)(a.B+(b.B-a.B)*t));
    }
    public static Color Shade(Color c,double amount){return Mix(c,Color.Black,amount);}
    public static Color Behind(Control c){return c.Parent!=null?c.Parent.BackColor:Page;}
    public static RectangleF Box(Control c){return new RectangleF(0.5f,0.5f,c.Width-1,c.Height-1);}
    // Rounds a control that has already painted itself as a rectangle: the corners are painted over
    // with the colour behind it, then the outline is drawn.
    public static void RoundCorners(Graphics g,Control c,float radius,Color border) {
        g.SmoothingMode=SmoothingMode.AntiAlias;
        using(var shape=PointBanner.Rounded(Box(c),radius))
        using(var mask=new GraphicsPath()) {
            mask.AddRectangle(new RectangleF(-1,-1,c.Width+2,c.Height+2));mask.AddPath(shape,false);
            using(var brush=new SolidBrush(Behind(c)))g.FillPath(brush,mask);
            if(!border.IsEmpty)using(var pen=new Pen(border))g.DrawPath(pen,shape);
        }
    }
    public static void FocusRing(Graphics g,Control c,float radius,Color color) {
        using(var ring=new Pen(color,1){DashStyle=DashStyle.Dot})
        using(var inner=PointBanner.Rounded(RectangleF.Inflate(Box(c),-3,-3),Math.Max(1,radius-3)))g.DrawPath(ring,inner);
    }
    public const TextFormatFlags OneLine=TextFormatFlags.SingleLine|TextFormatFlags.NoPrefix|TextFormatFlags.EndEllipsis|TextFormatFlags.VerticalCenter;
}

// White rounded card (or a tinted panel inside one). Lays out its children like any TableLayoutPanel.
sealed class CardPanel : TableLayoutPanel {
    public int Radius=10;
    public CardPanel() {
        SetStyle(ControlStyles.ResizeRedraw|ControlStyles.OptimizedDoubleBuffer|ControlStyles.AllPaintingInWmPaint,true);
        ColumnCount=1;BackColor=Theme.Surface;
    }
    protected override void OnPaint(PaintEventArgs e) {
        base.OnPaint(e);
        Theme.RoundCorners(e.Graphics,this,Theme.S(Radius),Theme.Line);
    }
    // Measured at its real width. The table measures itself as narrow as its widest fixed row, so rows
    // of buttons or fields that would wrap at that width count as two lines, and the card kept an empty
    // band at the bottom once laid out wider. A one-column card adds up the heights its rows were given
    // when laid out at its real width (only while shown, when Visible is reliable); never taller than
    // the table's own answer.
    public override Size GetPreferredSize(Size proposedSize) {
        Size size=base.GetPreferredSize(proposedSize);
        if(!AutoSize || ColumnCount!=1 || Width<=0 || !Visible)return size;
        int height=Padding.Vertical;
        foreach(Control c in Controls)if(c.Visible)height+=c.Height+c.Margin.Vertical;
        if(height<size.Height)size.Height=height;
        return size;
    }
    int measuredWidth;
    protected override void OnSizeChanged(EventArgs e) {
        base.OnSizeChanged(e);
        if(AutoSize && Width!=measuredWidth){measuredWidth=Width;if(Parent!=null)Parent.PerformLayout(this,"Bounds");}
    }
}

// Rounded button. Hint is an optional small second line, used for the keyboard shortcut.
sealed class RoundButton : Button {
    public Color Fill=Theme.Soft,TextInk=Theme.Ink,Edge=Color.Empty;
    public string Hint;
    public int Radius=8;
    bool hover,down;
    public RoundButton() {
        FlatStyle=FlatStyle.Flat;FlatAppearance.BorderSize=0;UseMnemonic=false;Cursor=Cursors.Hand;
        SetStyle(ControlStyles.ResizeRedraw,true);
    }
    protected override void OnMouseEnter(EventArgs e){hover=true;Invalidate();base.OnMouseEnter(e);}
    protected override void OnMouseLeave(EventArgs e){hover=false;down=false;Invalidate();base.OnMouseLeave(e);}
    protected override void OnMouseDown(MouseEventArgs e){down=true;Invalidate();base.OnMouseDown(e);}
    protected override void OnMouseUp(MouseEventArgs e){down=false;Invalidate();base.OnMouseUp(e);}
    protected override void OnEnabledChanged(EventArgs e){Invalidate();base.OnEnabledChanged(e);}
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g=e.Graphics;Color behind=Theme.Behind(this);
        g.Clear(behind);g.SmoothingMode=SmoothingMode.AntiAlias;
        Color fill=!Enabled?Theme.Mix(Fill,behind,0.55):down?Theme.Shade(Fill,0.14):hover?Theme.Shade(Fill,0.07):Fill;
        float radius=Theme.S(Radius);
        using(var shape=PointBanner.Rounded(Theme.Box(this),radius)) {
            using(var brush=new SolidBrush(fill))g.FillPath(brush,shape);
            if(!Edge.IsEmpty)using(var pen=new Pen(Edge))g.DrawPath(pen,shape);
        }
        Color ink=Enabled?TextInk:Theme.Mix(TextInk,fill,0.5);
        if(Focused && ShowFocusCues)Theme.FocusRing(g,this,radius,Theme.Mix(ink,fill,0.4));
        TextFormatFlags flags=Theme.OneLine|TextFormatFlags.HorizontalCenter;
        if(String.IsNullOrEmpty(Hint)){TextRenderer.DrawText(g,Text,Font,ClientRectangle,ink,flags);return;}
        Font small=Theme.Face(8.25f,false);
        int textHeight=Font.Height,hintHeight=small.Height,top=(Height-textHeight-hintHeight)/2;
        TextRenderer.DrawText(g,Text,Font,new Rectangle(4,top,Width-8,textHeight),ink,flags);
        TextRenderer.DrawText(g,Hint,small,new Rectangle(4,top+textHeight,Width-8,hintHeight),Theme.Mix(ink,fill,0.3),flags);
    }
}

// Sidebar entry. Quiet = a smaller link at the bottom of the sidebar (Help, Data folder).
sealed class NavButton : Button {
    bool hover,selected;
    public bool Quiet;
    public bool Selected {get{return selected;} set{if(selected==value)return;selected=value;Invalidate();}}
    public NavButton() {
        FlatStyle=FlatStyle.Flat;FlatAppearance.BorderSize=0;UseMnemonic=false;Cursor=Cursors.Hand;
        SetStyle(ControlStyles.ResizeRedraw,true);
        Dock=DockStyle.Top;Margin=Padding.Empty;Font=Theme.Face(10.5f,true);
    }
    protected override void OnMouseEnter(EventArgs e){hover=true;Invalidate();base.OnMouseEnter(e);}
    protected override void OnMouseLeave(EventArgs e){hover=false;Invalidate();base.OnMouseLeave(e);}
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g=e.Graphics;g.Clear(Theme.Side);g.SmoothingMode=SmoothingMode.AntiAlias;
        int inset=Theme.S(10);
        var box=new RectangleF(inset,2.5f,Width-2*inset,Height-5);
        if(selected || hover)using(var shape=PointBanner.Rounded(box,Theme.S(8)))using(var brush=new SolidBrush(selected?Theme.SideActive:Theme.SideHover))g.FillPath(brush,shape);
        if(selected) {
            float barHeight=Height*0.42f;
            using(var bar=PointBanner.Rounded(new RectangleF(inset+Theme.S(7),(Height-barHeight)/2,Theme.S(4),barHeight),Theme.S(2)))using(var brush=new SolidBrush(Theme.Mint))g.FillPath(brush,bar);
        }
        if(Focused && ShowFocusCues)using(var ring=new Pen(Theme.SideText,1){DashStyle=DashStyle.Dot})using(var shape=PointBanner.Rounded(RectangleF.Inflate(box,-2,-2),Theme.S(6)))g.DrawPath(ring,shape);
        Color ink=selected?Color.White:hover?Color.FromArgb(226,234,242):Quiet?Theme.Mix(Theme.SideText,Theme.Side,0.25):Theme.SideText;
        int left=inset+Theme.S(22);
        TextRenderer.DrawText(g,Text,Font,new Rectangle(left,0,Width-left-inset,Height),ink,Theme.OneLine|TextFormatFlags.Left);
    }
}

// A check box drawn as a switch. It is still a CheckBox: Checked and CheckedChanged work as before.
// Pill = the large filled status button used for "Scoring on / paused".
sealed class ToggleSwitch : CheckBox {
    string onText,offText;
    bool pill,hover;
    public string OnText {get{return onText;} set{onText=value;Fit();}}
    public string OffText {get{return offText;} set{offText=value;Fit();}}
    public bool Pill {get{return pill;} set{pill=value;Fit();}}
    public ToggleSwitch() {
        SetStyle(ControlStyles.ResizeRedraw|ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);
        AutoSize=false;Cursor=Cursors.Hand;UseMnemonic=false;Font=Theme.Face(10f,true);
    }
    string Caption {get{return Checked?(onText??Text):(offText??Text);}}
    int TrackWidth {get{return Theme.S(pill?38:34);}}
    int TrackHeight {get{return Theme.S(pill?20:18);}}
    int Lead {get{return pill?Theme.S(13):1;}}
    int Gap {get{return Theme.S(pill?10:8);}}
    // Sizes the control for its longest caption, so switching it never moves its neighbours.
    void Fit() {
        int width=0;
        foreach(string caption in new string[]{onText??Text,offText??Text})width=Math.Max(width,TextRenderer.MeasureText(caption??"",Font,new Size(Int32.MaxValue,Int32.MaxValue),TextFormatFlags.SingleLine|TextFormatFlags.NoPrefix).Width);
        Size=new Size(Lead+TrackWidth+Gap+width+(pill?Theme.S(16):Theme.S(4)),Theme.S(pill?38:26));
        Invalidate();
    }
    protected override void OnTextChanged(EventArgs e){base.OnTextChanged(e);Fit();}
    protected override void OnFontChanged(EventArgs e){base.OnFontChanged(e);Fit();}
    protected override void OnMouseEnter(EventArgs e){hover=true;Invalidate();base.OnMouseEnter(e);}
    protected override void OnMouseLeave(EventArgs e){hover=false;Invalidate();base.OnMouseLeave(e);}
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g=e.Graphics;Color behind=Theme.Behind(this);
        g.Clear(behind);g.SmoothingMode=SmoothingMode.AntiAlias;
        Color body=behind,track,ink=Enabled?Theme.Ink:Theme.Muted;
        if(pill) {
            body=Checked?Theme.Green:Theme.Slate;if(hover)body=Theme.Shade(body,0.08);
            using(var shape=PointBanner.Rounded(Theme.Box(this),(Height-1)/2f))using(var brush=new SolidBrush(body))g.FillPath(brush,shape);
            track=Theme.Mix(body,Checked?Color.White:Color.Black,Checked?0.32:0.28);ink=Color.White;
        } else track=Checked?Theme.Green:hover?Color.FromArgb(160,172,186):Color.FromArgb(178,189,201);
        if(!Enabled)track=Theme.Mix(track,behind,0.5);
        float y=(Height-TrackHeight)/2f,x=Lead;
        using(var shape=PointBanner.Rounded(new RectangleF(x,y,TrackWidth,TrackHeight),TrackHeight/2f))using(var brush=new SolidBrush(track))g.FillPath(brush,shape);
        float knob=TrackHeight-4;
        using(var brush=new SolidBrush(Color.White))g.FillEllipse(brush,Checked?x+TrackWidth-knob-2:x+2,y+2,knob,knob);
        if(Focused && ShowFocusCues)Theme.FocusRing(g,this,pill?Height/2f:4,Theme.Mix(ink,body,0.4));
        int left=Lead+TrackWidth+Gap;
        TextRenderer.DrawText(g,Caption,Font,new Rectangle(left,0,Width-left,Height),ink,Theme.OneLine|TextFormatFlags.Left);
    }
}

// Small status label with a coloured dot, e.g. the connected workbook in the top bar.
sealed class Chip : Control {
    Color tone=Theme.Muted;
    public int MaxWidth=340;
    public Color Tone {get{return tone;} set{if(tone==value)return;tone=value;Invalidate();}}
    public Chip() {
        SetStyle(ControlStyles.ResizeRedraw|ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);
        SetStyle(ControlStyles.Selectable,false);
        TabStop=false;Font=Theme.Face(9.5f,true);
    }
    void Fit() {
        int width=TextRenderer.MeasureText(Text??"",Font,new Size(Int32.MaxValue,Int32.MaxValue),TextFormatFlags.SingleLine|TextFormatFlags.NoPrefix).Width;
        Size=new Size(Math.Min(Theme.S(MaxWidth),width+Theme.S(40)),Theme.S(30));
        Invalidate();
    }
    protected override void OnTextChanged(EventArgs e){base.OnTextChanged(e);Fit();}
    protected override void OnFontChanged(EventArgs e){base.OnFontChanged(e);Fit();}
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g=e.Graphics;g.Clear(Theme.Behind(this));g.SmoothingMode=SmoothingMode.AntiAlias;
        using(var shape=PointBanner.Rounded(Theme.Box(this),(Height-1)/2f)) {
            using(var brush=new SolidBrush(Theme.Mix(tone,Color.White,0.9)))g.FillPath(brush,shape);
            using(var pen=new Pen(Theme.Mix(tone,Color.White,0.62)))g.DrawPath(pen,shape);
        }
        float dot=Theme.S(8);
        using(var brush=new SolidBrush(tone))g.FillEllipse(brush,Theme.S(12),(Height-dot)/2f,dot,dot);
        int left=Theme.S(27);
        TextRenderer.DrawText(g,Text,Font,new Rectangle(left,0,Width-left-Theme.S(10),Height),Theme.Mix(tone,Theme.Ink,0.6),Theme.OneLine|TextFormatFlags.Left);
    }
}

// A filled circle in the control's ForeColor (the status light beside "Latest action").
sealed class Dot : Control {
    public Dot() {
        SetStyle(ControlStyles.ResizeRedraw|ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);
        SetStyle(ControlStyles.Selectable,false);TabStop=false;
    }
    protected override void OnForeColorChanged(EventArgs e){base.OnForeColorChanged(e);Invalidate();}
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g=e.Graphics;g.Clear(Theme.Behind(this));g.SmoothingMode=SmoothingMode.AntiAlias;
        float size=Theme.S(10);
        using(var halo=new SolidBrush(Theme.Mix(ForeColor,Theme.Behind(this),0.78)))g.FillEllipse(halo,(Width-size)/2f-3,(Height-size)/2f-3,size+6,size+6);
        using(var brush=new SolidBrush(ForeColor))g.FillEllipse(brush,(Width-size)/2f,(Height-size)/2f,size,size);
    }
}

// Program name at the top of the sidebar, with the gold star of the point banner.
sealed class BrandMark : Control {
    public string Caption="";
    public BrandMark() {
        SetStyle(ControlStyles.ResizeRedraw|ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);
        SetStyle(ControlStyles.Selectable,false);TabStop=false;
    }
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g=e.Graphics;g.Clear(Theme.Side);g.SmoothingMode=SmoothingMode.AntiAlias;
        float cx=Theme.S(34),cy=Height/2f,outer=Theme.S(14),inner=outer*0.48f;
        var points=new PointF[10];
        for(int i=0;i<points.Length;i++) {
            double angle=-Math.PI/2+i*Math.PI/5;float radius=i%2==0?outer:inner;
            points[i]=new PointF(cx+(float)Math.Cos(angle)*radius,cy+(float)Math.Sin(angle)*radius);
        }
        using(var star=new GraphicsPath()) {
            star.AddPolygon(points);
            using(var glow=new Pen(Color.FromArgb(40,255,200,60),Theme.S(6)){LineJoin=LineJoin.Round})g.DrawPath(glow,star);
            using(var gold=new LinearGradientBrush(new RectangleF(cx-outer,cy-outer,outer*2,outer*2),Color.FromArgb(255,241,136),Color.FromArgb(255,177,28),75f))g.FillPath(gold,star);
            using(var edge=new Pen(Color.FromArgb(255,214,92),1.5f){LineJoin=LineJoin.Round})g.DrawPath(edge,star);
        }
        Font name=Theme.Face(11.5f,true),small=Theme.Face(8.5f,false);
        int left=Theme.S(58),top=(Height-name.Height-small.Height)/2;
        TextRenderer.DrawText(g,Text,name,new Rectangle(left,top,Width-left-4,name.Height),Color.White,Theme.OneLine|TextFormatFlags.Left);
        TextRenderer.DrawText(g,Caption,small,new Rectangle(left,top+name.Height,Width-left-4,small.Height),Theme.Mix(Theme.SideText,Theme.Side,0.2),Theme.OneLine|TextFormatFlags.Left);
    }
}
}
