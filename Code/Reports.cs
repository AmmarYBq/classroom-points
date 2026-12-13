namespace ClassroomScan {
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows.Forms;

// Parent reports (تقرير سلوكي لولي الأمر): a right-to-left Word file per student, saved as PDF too when
// Microsoft Word is installed, and one report per student of a class at once. They have a page of their own.
// Participation points come from the weekly columns of the points workbook, for the weeks the teacher chooses.

// The minimum of the .docx format needed for the report: right-to-left paragraphs and tables.
sealed class DocxWriter {
    const string W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public const int TextWidth=9906; // A4 width minus 1000-twip margins
    readonly StringBuilder body=new StringBuilder();
    public double Scale=1;                                 // smaller text for 2 or 4 students per page
    public int PageW=11906,PageH=16838,MarginV=900,MarginH=1000;
    int S(int v){return Math.Max(1,(int)Math.Round(v*Scale));}
    public string R(string text,int halfPoints,bool bold,string color){return Run(text,S(halfPoints),bold,color);}
    public string P(string runs,string align,int after){return Para(runs,align,S(after),null);}
    public string Take(){string s=body.ToString();body.Length=0;return s;}
    // The teacher's signature: a PNG kept in the file once, shown wherever Picture() is used.
    public byte[] SignaturePng;public int SignatureW,SignatureH; // pixels
    static int pictureIds;
    // A run with the signature, height in twips (before Scale); width follows the picture, at most maxWidth twips.
    public string Picture(int heightTwips,int maxWidthTwips) {
        if(SignaturePng==null || SignatureW<=0 || SignatureH<=0)return "";
        double h=S(heightTwips),w=h*SignatureW/SignatureH;
        if(w>S(maxWidthTwips)){h=h*S(maxWidthTwips)/w;w=S(maxWidthTwips);}
        long cx=(long)(w*635),cy=(long)(h*635); // twips to EMU
        int id=System.Threading.Interlocked.Increment(ref pictureIds);
        return "<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\""+cx+"\" cy=\""+cy+"\"/><wp:docPr id=\""+id+"\" name=\"Signature "+id+"\"/>"
            +"<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
            +"<pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:nvPicPr><pic:cNvPr id=\"0\" name=\"signature.png\"/><pic:cNvPicPr/></pic:nvPicPr>"
            +"<pic:blipFill><a:blip r:embed=\"rIdSignature\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
            +"<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\""+cx+"\" cy=\""+cy+"\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
    }
    // A table of cells written as paragraphs already (used for the signature line).
    public void RawRow(string[] cells,int[] widths) {
        var x=new StringBuilder("<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid>");
        foreach(int w in widths)x.Append("<w:gridCol w:w=\""+w+"\"/>");
        x.Append("</w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr>");
        for(int c=0;c<widths.Length;c++)x.Append("<w:tc><w:tcPr><w:tcW w:w=\""+widths[c]+"\" w:type=\"dxa\"/><w:vAlign w:val=\"bottom\"/></w:tcPr>"+cells[c]+"</w:tc>");
        x.Append("</w:tr></w:tbl>");
        body.Append(x.ToString());
    }
    // A page cut into cols × rows equal cells (first cell on the right), with dashed lines to cut along.
    // A report that does not fit makes its row taller rather than being cut off.
    public void Grid(List<string> cells,int cols,int rows,int colW,int rowH) {
        var x=new StringBuilder("<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w=\""+(cols*colW)+"\" w:type=\"dxa\"/><w:jc w:val=\"center\"/>");
        x.Append("<w:tblBorders><w:top w:val=\"nil\"/><w:left w:val=\"nil\"/><w:bottom w:val=\"nil\"/><w:right w:val=\"nil\"/><w:insideH w:val=\"dashed\" w:sz=\"6\" w:color=\"8C99A6\"/><w:insideV w:val=\"dashed\" w:sz=\"6\" w:color=\"8C99A6\"/></w:tblBorders>");
        x.Append("<w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:top w:w=\"160\" w:type=\"dxa\"/><w:left w:w=\"200\" w:type=\"dxa\"/><w:bottom w:w=\"60\" w:type=\"dxa\"/><w:right w:w=\"200\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>");
        for(int c=0;c<cols;c++)x.Append("<w:gridCol w:w=\""+colW+"\"/>");
        x.Append("</w:tblGrid>");
        for(int r=0;r<rows;r++) {
            x.Append("<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=\""+rowH+"\" w:hRule=\"atLeast\"/></w:trPr>");
            for(int c=0;c<cols;c++) {
                int i=r*cols+c;
                x.Append("<w:tc><w:tcPr><w:tcW w:w=\""+colW+"\" w:type=\"dxa\"/><w:vAlign w:val=\"top\"/></w:tcPr>"+(i<cells.Count?cells[i]:"")+Tiny()+"</w:tc>");
            }
            x.Append("</w:tr>");
        }
        x.Append("</w:tbl>");
        body.Append(x.ToString());
    }
    static string Tiny(){return "<w:p><w:pPr><w:bidi/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"20\" w:lineRule=\"exact\"/><w:rPr><w:sz w:val=\"2\"/></w:rPr></w:pPr></w:p>";}
    public void PageBreak(){body.Append("<w:p><w:pPr><w:bidi/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"20\" w:lineRule=\"exact\"/><w:rPr><w:sz w:val=\"2\"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val=\"2\"/></w:rPr><w:br w:type=\"page\"/></w:r></w:p>");}
    public void End(){body.Append(Tiny());}
    static string Esc(string s) {
        var b=new StringBuilder();
        foreach(char ch in s??"") {
            if(ch=='&')b.Append("&amp;");else if(ch=='<')b.Append("&lt;");else if(ch=='>')b.Append("&gt;");else if(ch=='"')b.Append("&quot;");
            else if(ch<' ' && ch!='\t')continue;
            else b.Append(ch);
        }
        return b.ToString();
    }
    public static string Run(string text,int halfPoints,bool bold,string color) {
        return "<w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/>"+(bold?"<w:b/><w:bCs/>":"")
            +(color==null?"":"<w:color w:val=\""+color+"\"/>")+"<w:sz w:val=\""+halfPoints+"\"/><w:szCs w:val=\""+halfPoints+"\"/><w:rtl/></w:rPr>"
            +"<w:t xml:space=\"preserve\">"+Esc(text)+"</w:t></w:r>";
    }
    // align: null = start of line (right), "center", "end"
    public static string Para(string runs,string align,int after,string border) {
        return "<w:p><w:pPr>"+(border==null?"":"<w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"2\" w:color=\""+border+"\"/></w:pBdr>")
            +"<w:bidi/><w:spacing w:before=\"0\" w:after=\""+after+"\"/>"+(align==null?"":"<w:jc w:val=\""+(align=="end"?"left":align)+"\"/>")+"</w:pPr>"+runs+"</w:p>";
    }
    public void Text(string text,int halfPoints,bool bold,string color,string align,int after){body.Append(Para(Run(text,S(halfPoints),bold,color),align,S(after),null));}
    public void Heading(string text){body.Append(Para(Run(text,S(26),true,"1F4E79"),null,S(120),"9DB7CF"));}
    public void Space(int twips){body.Append("<w:p><w:pPr><w:bidi/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\""+Math.Max(20,S(twips))+"\" w:lineRule=\"exact\"/><w:rPr><w:sz w:val=\"2\"/></w:rPr></w:pPr></w:p>");}
    public void Raw(string xml){body.Append(xml);}
    // rows[0] is the header row when header is true. widths in twips, first column on the right.
    public void Table(List<string[]> rows,int[] widths,bool header,bool borders,int halfPoints,string[] shadeColumns) {
        var x=new StringBuilder("<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w=\"0\" w:type=\"auto\"/>");
        if(borders)x.Append("<w:tblBorders><w:top w:val=\"single\" w:sz=\"4\" w:color=\"A9B8C7\"/><w:left w:val=\"single\" w:sz=\"4\" w:color=\"A9B8C7\"/><w:bottom w:val=\"single\" w:sz=\"4\" w:color=\"A9B8C7\"/><w:right w:val=\"single\" w:sz=\"4\" w:color=\"A9B8C7\"/><w:insideH w:val=\"single\" w:sz=\"4\" w:color=\"A9B8C7\"/><w:insideV w:val=\"single\" w:sz=\"4\" w:color=\"A9B8C7\"/></w:tblBorders>");
        x.Append("<w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:top w:w=\""+S(50)+"\" w:type=\"dxa\"/><w:left w:w=\""+S(90)+"\" w:type=\"dxa\"/><w:bottom w:w=\""+S(50)+"\" w:type=\"dxa\"/><w:right w:w=\""+S(90)+"\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>");
        foreach(int w in widths)x.Append("<w:gridCol w:w=\""+w+"\"/>");
        x.Append("</w:tblGrid>");
        for(int r=0;r<rows.Count;r++) {
            bool head=header && r==0;
            x.Append("<w:tr>"+(head?"<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>":"<w:trPr><w:cantSplit/></w:trPr>"));
            for(int c=0;c<widths.Length;c++) {
                string text=c<rows[r].Length?rows[r][c]:"";
                string fill=head?"DCE6F0":(shadeColumns!=null && c<shadeColumns.Length && shadeColumns[c]!=null?shadeColumns[c]:null);
                x.Append("<w:tc><w:tcPr><w:tcW w:w=\""+widths[c]+"\" w:type=\"dxa\"/>"+(fill==null?"":"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\""+fill+"\"/>")+"<w:vAlign w:val=\"center\"/></w:tcPr>");
                x.Append(Para(Run(text,S(halfPoints),head || (fill!=null),head?"1F3B57":null),head?"center":null,0,null));
                x.Append("</w:tc>");
            }
            x.Append("</w:tr>");
        }
        x.Append("</w:tbl>");
        body.Append(x.ToString());
    }
    static void Put(ZipArchive zip,string name,string text) {
        var entry=zip.CreateEntry(name,CompressionLevel.Optimal);
        using(var w=new StreamWriter(entry.Open(),new UTF8Encoding(false)))w.Write(text);
    }
    public void Save(string path) {
        string temp=path+".tmp";
        using(var stream=new FileStream(temp,FileMode.Create,FileAccess.Write,FileShare.None))
        using(var zip=new ZipArchive(stream,ZipArchiveMode.Create)) {
            Put(zip,"[Content_Types].xml","<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/></Types>");
            Put(zip,"_rels/.rels","<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Put(zip,"word/_rels/document.xml.rels","<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
                +(SignaturePng==null?"":"<Relationship Id=\"rIdSignature\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/signature.png\"/>")+"</Relationships>");
            if(SignaturePng!=null){var entry=zip.CreateEntry("word/media/signature.png",CompressionLevel.NoCompression);using(var o=entry.Open())o.Write(SignaturePng,0,SignaturePng.Length);}
            Put(zip,"word/styles.xml","<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:styles xmlns:w=\""+W+"\"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/><w:sz w:val=\"22\"/><w:szCs w:val=\"22\"/><w:lang w:val=\"en-US\" w:bidi=\"ar-BH\"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:bidi/><w:spacing w:after=\"80\" w:line=\"264\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>"
                +"<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style>"
                +"<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style></w:styles>");
            Put(zip,"word/document.xml","<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document xmlns:w=\""+W+"\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><w:body>"+body
                +"<w:sectPr><w:pgSz w:w=\""+PageW+"\" w:h=\""+PageH+"\""+(PageW>PageH?" w:orient=\"landscape\"":"")+"/><w:pgMar w:top=\""+MarginV+"\" w:right=\""+MarginH+"\" w:bottom=\""+MarginV+"\" w:left=\""+MarginH+"\" w:header=\"200\" w:footer=\"200\" w:gutter=\"0\"/><w:bidi/></w:sectPr></w:body></w:document>");
        }
        if(File.Exists(path))File.Delete(path);
        File.Move(temp,path);
    }
}

public partial class ScanForm {
    sealed class ReportPeriod {public DateTime From,To;}
    sealed class ReportStudent {
        public string Class="",Name="";public int Number;
        public double Points;public bool PointsKnown;public string WeeksText="";
        public List<string[]> Weeks=new List<string[]>(); // week heading, points
        public List<Violation> Violations=new List<Violation>();
    }
    static readonly string[] ArabicDays={"الأحد","الاثنين","الثلاثاء","الأربعاء","الخميس","الجمعة","السبت"};
    static string Day(DateTime d){return ArabicDays[(int)d.DayOfWeek];}
    static string D(DateTime d){return d.ToString("yyyy/MM/dd",CultureInfo.InvariantCulture);}
    static string Num(double v){return v.ToString("0.##",CultureInfo.InvariantCulture);}
    // Arabic counting: نقطة واحدة، نقطتان، 3 نقاط … 10 نقاط، 11 نقطة; fractions take the singular.
    static string Count(double n,string one,string two,string few) {
        if(n!=Math.Floor(n) || n<0)return Num(n)+" "+one;
        if(n==1)return one+" واحدة";
        if(n==2)return two;
        if(n>=3 && n<=10)return Num(n)+" "+few;
        return Num(n)+" "+one;
    }
    static string PointsText(double n){return Count(n,"نقطة","نقطتان","نقاط");}

    readonly ComboBox reportClass=new ComboBox(),reportPeriod=new ComboBox();
    readonly DateTimePicker reportFrom=new DateTimePicker(),reportTo=new DateTimePicker();
    readonly ComboBox pointsFrom=new ComboBox(),pointsTo=new ComboBox(); // weeks 1–20, the columns E to X of a class sheet
    readonly TextBox reportNotes=new TextBox(),reportSchool=new TextBox(),reportTeacher=new TextBox(),reportSubject=new TextBox();
    readonly ComboBox reportGender=new ComboBox(),reportPerPage=new ComboBox();
    readonly ToggleSwitch reportPdf=new ToggleSwitch();
    // Optional parts of the report, chosen by the teacher; all on at first.
    readonly ToggleSwitch includePoints=new ToggleSwitch(),includeDetails=new ToggleSwitch(),includeNotes=new ToggleSwitch(),includeTime=new ToggleSwitch(),includeAction=new ToggleSwitch();
    readonly TextBox cleanText=new TextBox(); // the sentence when there are no violations
    readonly ToggleSwitch signatureOn=new ToggleSwitch();
    readonly PictureBox signaturePreview=new PictureBox();
    string SignaturePath{get{return Path.Combine(dataFolder,"signature.png");}}
    bool cleanFilling;
    readonly CheckedListBox reportStudentsList=new CheckedListBox();
    readonly Label reportGroupCount=new Label();
    readonly List<Button> reportButtons=new List<Button>();
    List<Student> reportRoster; string reportRosterClass;
    bool reportWorking,groupBulkUpdating;
    // The Reports page: parent reports and their settings.
    void BuildReportsPage(TableLayoutPanel page) {
        BuildReportCard(page);
        BuildReportSettings(page);
        if(page.Parent!=null)page.Parent.VisibleChanged+=delegate{
            if(!IsDisposed && IsHandleCreated && page.Parent.Visible)
                try{BeginInvoke((MethodInvoker)delegate{
                    if(IsDisposed || page.Parent==null || !page.Parent.Visible)return;
                    FlushViolations();
                    // Opening the page with no class chosen yet: start with the class on the Classroom page.
                    if(reportClass.SelectedIndex<0 && !reportWorking) {
                        FillReportClasses();
                        if(reportClass.SelectedIndex>=0){reportRoster=null;FillReportStudents();}
                    }
                });}catch{}
        };
    }
    string ReportsFolder{get{return Path.Combine(dataFolder,"reports");}}
    bool Girls{get{return reportGender.SelectedIndex==1;}}

    // ── Page cards ─────────────────────────────────────────────────────────────────
    void BuildReportCard(TableLayoutPanel page) {
        var card=Card(page);
        Heading(card,"Parent reports","A Word file (and PDF) for the parent, with participation points, violations, notes and signatures.");
        var row=Flow();
        reportClass.DropDownStyle=ComboBoxStyle.DropDownList;reportClass.Width=Theme.S(110);
        reportClass.DropDown+=delegate{FillReportClasses();};
        reportClass.SelectionChangeCommitted+=delegate{reportRoster=null;FillReportStudents();};
        Field(row,"Class",reportClass);
        row.Controls.Add(Button("Select all",delegate{SetAllGroupStudents(true);},false));
        row.Controls.Add(Button("Clear",delegate{SetAllGroupStudents(false);},false));
        row.Controls.Add(Button("With violations",delegate{SelectGroupByViolations(true);},false));
        row.Controls.Add(Button("No violations",delegate{SelectGroupByViolations(false);},false));
        reportGroupCount.AutoSize=true;reportGroupCount.ForeColor=Muted;reportGroupCount.Font=Theme.Face(9f,false);
        reportGroupCount.Margin=new Padding(Theme.S(8),Theme.S(8),0,0);
        row.Controls.Add(reportGroupCount);
        card.Controls.Add(row);
        reportStudentsList.CheckOnClick=true;reportStudentsList.IntegralHeight=false;reportStudentsList.RightToLeft=RightToLeft.Yes;
        reportStudentsList.Dock=DockStyle.Top;reportStudentsList.Height=Theme.S(150);
        reportStudentsList.BackColor=Theme.Well;reportStudentsList.ForeColor=Ink;reportStudentsList.Font=Theme.Face(10f,false);
        reportStudentsList.BorderStyle=BorderStyle.FixedSingle;reportStudentsList.Margin=new Padding(0,Theme.S(4),0,Theme.S(8));
        reportStudentsList.ItemCheck+=delegate{
            if(groupBulkUpdating)return;
            try{BeginInvoke((MethodInvoker)delegate{UpdateReportButtons();});}catch{}
        };
        card.Controls.Add(reportStudentsList);
        var when=Flow();
        reportPeriod.DropDownStyle=ComboBoxStyle.DropDownList;reportPeriod.Width=Theme.S(140);
        reportPeriod.Items.AddRange(new object[]{"This week","This month","Custom dates"});
        int savedPeriod=settings.GetInt("report-period",0,0,3);
        reportPeriod.SelectedIndex=savedPeriod>=2?2:savedPeriod; // "This term" (2) is gone: custom dates
        reportPeriod.SelectedIndexChanged+=delegate{
            try{settings.Set("report-period",reportPeriod.SelectedIndex.ToString(CultureInfo.InvariantCulture));}catch{}
            ShowPeriod();
        };
        Field(when,"Period",reportPeriod);
        foreach(DateTimePicker p in new DateTimePicker[]{reportFrom,reportTo}){p.Format=DateTimePickerFormat.Custom;p.CustomFormat="yyyy/MM/dd";p.Width=Theme.S(110);}
        Field(when,"From",reportFrom);Field(when,"To",reportTo);
        card.Controls.Add(when);
        var weeks=Flow();
        foreach(ComboBox box in new ComboBox[]{pointsFrom,pointsTo}) {
            box.DropDownStyle=ComboBoxStyle.DropDownList;box.Width=Theme.S(120);box.RightToLeft=RightToLeft.Yes;
            for(int w=1;w<=20;w++)box.Items.Add("الأسبوع "+w);
        }
        pointsFrom.SelectedIndex=settings.GetInt("report-week-from",1,1,20)-1;
        pointsTo.SelectedIndex=settings.GetInt("report-week-to",20,1,20)-1; // all weeks at first; weeks not reached yet add nothing
        pointsFrom.SelectedIndexChanged+=delegate{
            if(pointsTo.SelectedIndex<pointsFrom.SelectedIndex)pointsTo.SelectedIndex=pointsFrom.SelectedIndex;
            try{settings.Set("report-week-from",(pointsFrom.SelectedIndex+1).ToString(CultureInfo.InvariantCulture));}catch{}
        };
        pointsTo.SelectedIndexChanged+=delegate{
            if(pointsFrom.SelectedIndex>pointsTo.SelectedIndex)pointsFrom.SelectedIndex=pointsTo.SelectedIndex;
            try{settings.Set("report-week-to",(pointsTo.SelectedIndex+1).ToString(CultureInfo.InvariantCulture));}catch{}
        };
        Field(weeks,"Points from",pointsFrom);Field(weeks,"to",pointsTo);
        card.Controls.Add(weeks);
        Caption(card,"Include in the report");
        var parts=Flow();var parts2=Flow(); // two rows, so they never have to wrap
        Part(parts,includePoints,"Participation points (نقاط المشاركة)","report-points");
        Part(parts,includeDetails,"Violation details (تفاصيل المخالفات)","report-details");
        Part(parts2,includeNotes,"Teacher's notes (ملاحظات المعلم وتوصياته)","report-notes");
        var parts3=Flow(); // columns of the violation details
        Part(parts3,includeTime,"Time of each violation (الوقت)","report-time",false);
        Part(parts3,includeAction,"Action taken (الإجراء)","report-action");
        includeDetails.CheckedChanged+=delegate{UpdateReportButtons();};
        includeNotes.CheckedChanged+=delegate{UpdateReportButtons();};
        includePoints.CheckedChanged+=delegate{UpdateReportButtons();};
        card.Controls.Add(parts);card.Controls.Add(parts2);card.Controls.Add(parts3);
        reportNotes.Multiline=true;reportNotes.Height=Theme.S(54);reportNotes.Dock=DockStyle.Top;reportNotes.RightToLeft=RightToLeft.Yes;reportNotes.ScrollBars=ScrollBars.Vertical;
        reportNotes.Margin=new Padding(0,Theme.S(2),0,Theme.S(6));
        Caption(card,"Teacher's notes and recommendations (extra lines are kept below for handwritten notes)");
        card.Controls.Add(reportNotes);
        var layout=Flow();
        reportPerPage.DropDownStyle=ComboBoxStyle.DropDownList;reportPerPage.Width=Theme.S(280);
        reportPerPage.Items.AddRange(new object[]{"1 student per page","2 students per page (A4 landscape, halves)","4 students per page (A4, quarters)"});
        reportPerPage.SelectedIndex=Math.Max(0,Math.Min(2,settings.GetInt("report-per-page",0,0,2)));
        reportPerPage.SelectedIndexChanged+=delegate{
            if(perPageFilling)return; // shown as 1 per page for a single student; the class choice is kept
            try{settings.Set("report-per-page",reportPerPage.SelectedIndex.ToString(CultureInfo.InvariantCulture));}catch{}
        };
        Field(layout,"Print",reportPerPage);
        card.Controls.Add(layout);
        var options=Flow();
        reportPdf.Text="Also save as PDF (needs Microsoft Word)";reportPdf.Checked=settings.GetBool("report-pdf",true);reportPdf.Margin=new Padding(0,Theme.S(4),0,Theme.S(4));
        reportPdf.CheckedChanged+=delegate{try{settings.SetBool("report-pdf",reportPdf.Checked);}catch{}};
        options.Controls.Add(reportPdf);
        card.Controls.Add(options);
        var actions=Flow();
        Button make=Button("Make report",delegate{MakeReports();},true);
        reportButtons.Add(make);
        actions.Controls.Add(make);
        actions.Controls.Add(Button("Open reports folder",delegate{
            try{Directory.CreateDirectory(ReportsFolder);System.Diagnostics.Process.Start(ReportsFolder);}catch(Exception e){ViolationNote("The reports folder could not be opened: "+e.Message,true);}
        },false));
        card.Controls.Add(actions);
        UpdateReportButtons();
        Note(card,"Reports are saved in Data\\reports. Points are the sum of the weekly points from the first to the last week chosen; violations are those of the period. Select one student, a group, or the whole class: separate files with 1 per page, or one file to print with 2 or 4 per page, with dashed lines to cut along.");
        ShowPeriod();
    }
    // A label and a control that fills the rest of its column, in a grid of fields.
    static void GridField(TableLayoutPanel grid,string label,Control control,int column,int row) {
        grid.Controls.Add(new Label{Text=label,AutoSize=true,Anchor=AnchorStyles.Left,Margin=new Padding(column==0?0:Theme.S(10),Theme.S(4),Theme.S(8),Theme.S(4))},column,row);
        control.Anchor=AnchorStyles.Left|AnchorStyles.Right;control.Margin=new Padding(0,Theme.S(4),0,Theme.S(4));
        grid.Controls.Add(control,column+1,row);
    }
    void BuildReportSettings(TableLayoutPanel page) {
        var card=Card(page);
        Heading(card,"Report settings","Printed at the top of every report.");
        // Two lined-up columns: School / Subject on the left, Teacher / Students on the right.
        var grid=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=4,RowCount=2,Margin=new Padding(0,Theme.S(4),0,0)};
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,55));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,45));
        reportSchool.RightToLeft=RightToLeft.Yes;reportSchool.Text=settings.Get("report-school","");
        reportTeacher.RightToLeft=RightToLeft.Yes;reportTeacher.Text=settings.Get("report-teacher","");
        reportSubject.RightToLeft=RightToLeft.Yes;reportSubject.Text=settings.Get("report-subject","العلوم");
        reportSchool.Leave+=delegate{SaveReportText("report-school",reportSchool);};
        reportTeacher.Leave+=delegate{SaveReportText("report-teacher",reportTeacher);};
        reportSubject.Leave+=delegate{SaveReportText("report-subject",reportSubject);};
        reportGender.DropDownStyle=ComboBoxStyle.DropDownList;
        reportGender.Items.AddRange(new object[]{"Boys (الطالب، ابنكم)","Girls (الطالبة، ابنتكم)"});
        reportGender.SelectedIndex=settings.Get("report-gender","boys")=="girls"?1:0;
        reportGender.SelectedIndexChanged+=delegate{try{settings.Set("report-gender",Girls?"girls":"boys");}catch{}ShowCleanText();};
        GridField(grid,"School",reportSchool,0,0);GridField(grid,"Teacher",reportTeacher,2,0);
        GridField(grid,"Subject",reportSubject,0,1);GridField(grid,"Students",reportGender,2,1);
        card.Controls.Add(grid);
        Caption(card,"Sentence when there are no violations (ملخص المخالفات)");
        cleanText.Multiline=true;cleanText.Height=Theme.S(46);cleanText.Dock=DockStyle.Top;cleanText.RightToLeft=RightToLeft.Yes;cleanText.Margin=new Padding(0,Theme.S(2),0,Theme.S(4));
        ShowCleanText();
        cleanText.Leave+=delegate {
            if(cleanFilling)return;
            string text=cleanText.Text.Replace("\r"," ").Replace("\n"," ").Trim();
            try{settings.Set("report-clean-text",text==DefaultCleanText()?"":text);}catch(Exception e){Report("This option was not saved: "+e.Message);}
            ShowCleanText();
        };
        card.Controls.Add(cleanText);
        var cleanRow=Flow();
        cleanRow.Controls.Add(Button("Restore the original sentence",delegate{
            try{settings.Set("report-clean-text","");}catch{}
            ShowCleanText();ViolationNote("The original sentence is used again when there are no violations.",false);
        },false));
        card.Controls.Add(cleanRow);
        Caption(card,"Teacher's signature (توقيع المعلم)");
        var sigRow=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=4,RowCount=1,Margin=new Padding(0,Theme.S(4),0,Theme.S(4))};
        for(int c=0;c<3;c++)sigRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        sigRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        sigRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        signaturePreview.Size=new Size(Theme.S(190),Theme.S(64));signaturePreview.SizeMode=PictureBoxSizeMode.Zoom;signaturePreview.BackColor=Color.White;
        signaturePreview.BorderStyle=BorderStyle.FixedSingle;signaturePreview.Margin=new Padding(0,0,Theme.S(12),0);
        sigRow.Controls.Add(signaturePreview,0,0);
        var choose=Button("Choose signature picture…",delegate{ChooseSignature();},false);choose.Anchor=AnchorStyles.Left;
        var remove=Button("Remove",delegate{RemoveSignature();},false);remove.Anchor=AnchorStyles.Left;
        sigRow.Controls.Add(choose,1,0);sigRow.Controls.Add(remove,2,0);
        card.Controls.Add(sigRow);
        var sigOptions=Flow();
        signatureOn.Text="Print my signature on the reports";signatureOn.Checked=settings.GetBool("report-signature",true);signatureOn.Margin=new Padding(0,Theme.S(2),0,Theme.S(4));
        signatureOn.CheckedChanged+=delegate{try{settings.SetBool("report-signature",signatureOn.Checked);}catch{}};
        sigOptions.Controls.Add(signatureOn);
        card.Controls.Add(sigOptions);
        Note(card,"Sign on white paper, take a photo or scan, and choose it here: the paper around the signature is cleared and the picture is trimmed to the signature. It is printed next to توقيع المعلم on every report; the parent's line stays empty.");
        ShowSignature();
    }
    void Part(FlowLayoutPanel row,ToggleSwitch box,string text,string key,bool on=true) {
        box.Text=text;box.Checked=settings.GetBool(key,on);box.Margin=new Padding(0,Theme.S(4),Theme.S(18),Theme.S(4));
        box.CheckedChanged+=delegate{try{settings.SetBool(key,box.Checked);}catch(Exception e){Report("This option was not saved: "+e.Message);}};
        row.Controls.Add(box);
    }
    // The sentence when there are no violations: the teacher's own, or the built-in one for boys or girls.
    string DefaultCleanText() {
        return Girls?"يسعدنا إبلاغكم بأن ابنتكم لم تُسجَّل عليها أي مخالفة سلوكية خلال هذه الفترة، شاكرين لكم حسن متابعتكم وتعاونكم."
                    :"يسعدنا إبلاغكم بأن ابنكم لم تُسجَّل عليه أي مخالفة سلوكية خلال هذه الفترة، شاكرين لكم حسن متابعتكم وتعاونكم.";
    }
    string CleanSentence() {
        string own=settings.Get("report-clean-text","").Trim();
        return own!=""?own:DefaultCleanText();
    }
    void ShowCleanText() {
        cleanFilling=true;
        try{cleanText.Text=CleanSentence();}finally{cleanFilling=false;}
    }
    // ── Signature ──────────────────────────────────────────────────────────────────
    void ShowSignature() {
        Image old=signaturePreview.Image;signaturePreview.Image=null;if(old!=null)old.Dispose();
        try {
            if(File.Exists(SignaturePath))using(var f=new MemoryStream(File.ReadAllBytes(SignaturePath)))signaturePreview.Image=new Bitmap(Image.FromStream(f));
        } catch {}
        signatureOn.Enabled=signaturePreview.Image!=null;
    }
    void LoadSignature(DocxWriter doc) {
        if(!signatureOn.Checked || !File.Exists(SignaturePath))return;
        try {
            byte[] png=File.ReadAllBytes(SignaturePath);
            using(var m=new MemoryStream(png))using(var img=Image.FromStream(m)){doc.SignatureW=img.Width;doc.SignatureH=img.Height;}
            doc.SignaturePng=png;
        } catch(Exception e){ViolationNote("The signature could not be read ("+e.Message+"); the reports have the dotted line instead.",true);}
    }
    void ChooseSignature() {
        using(var dialog=new OpenFileDialog{Title="Choose the picture of your signature",Filter="Pictures (*.png;*.jpg;*.jpeg;*.bmp;*.gif)|*.png;*.jpg;*.jpeg;*.bmp;*.gif|All files (*.*)|*.*"}) {
            if(dialog.ShowDialog(this)!=DialogResult.OK)return;
            try {
                using(Bitmap clean=CleanSignature(dialog.FileName)) {
                    Directory.CreateDirectory(dataFolder);
                    string temp=SignaturePath+".tmp";
                    clean.Save(temp,ImageFormat.Png);
                    if(File.Exists(SignaturePath))File.Delete(SignaturePath);
                    File.Move(temp,SignaturePath);
                }
                signatureOn.Checked=true;ShowSignature();
                ViolationNote("Signature saved; it is printed on the reports from now on.",false);
            } catch(Exception e){ViolationNote("The signature picture could not be used: "+e.Message,true);}
        }
    }
    void RemoveSignature() {
        if(!File.Exists(SignaturePath)){ViolationNote("There is no signature to remove.",false);return;}
        if(MessageBox.Show(this,"Remove your signature? Reports will have the dotted line again.","Signature",MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)return;
        try{File.Delete(SignaturePath);ViolationNote("Signature removed.",false);}catch(Exception e){ViolationNote("The signature was not removed: "+e.Message,true);}
        ShowSignature();
    }
    // A photo or scan of a signature on paper: the paper becomes transparent, the ink keeps its colour,
    // and the picture is cut to the signature with a small border. Large photos are made smaller first.
    internal static Bitmap CleanSignature(string file) {
        using(var source=new Bitmap(file)) {
            double k=Math.Min(1.0,1400.0/Math.Max(source.Width,source.Height));
            int w=Math.Max(1,(int)(source.Width*k)),h=Math.Max(1,(int)(source.Height*k));
            using(var work=new Bitmap(w,h,PixelFormat.Format32bppArgb)) {
                using(Graphics g=Graphics.FromImage(work)){g.Clear(Color.White);g.InterpolationMode=System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;g.DrawImage(source,0,0,w,h);}
                var rect=new Rectangle(0,0,w,h);
                BitmapData bits=work.LockBits(rect,ImageLockMode.ReadWrite,PixelFormat.Format32bppArgb);
                var px=new byte[bits.Stride*h];
                Marshal.Copy(bits.Scan0,px,0,px.Length);
                // The paper is most of the picture, so its brightness is the median; the ink is the small dark part.
                var histogram=new int[256];
                for(int y=0;y<h;y++)for(int x=0;x<w;x++){int i=y*bits.Stride+x*4;histogram[(px[i]*11+px[i+1]*59+px[i+2]*30)/100]++;}
                int count=0,paper=255;
                for(int v=0;v<256;v++){count+=histogram[v];if(count>=w*h/2){paper=v;break;}}
                double ink=paper*0.72;  // darker than this is ink
                int left=w,right=-1,top=h,bottom=-1;
                for(int y=0;y<h;y++)for(int x=0;x<w;x++) {
                    int i=y*bits.Stride+x*4;
                    int lum=(px[i]*11+px[i+1]*59+px[i+2]*30)/100;
                    if(lum>=ink+(paper-ink)*0.5){px[i+3]=0;continue;}            // paper: transparent
                    double a=lum<=ink?1.0:1.0-(lum-ink)/((paper-ink)*0.5);      // soft edge between ink and paper
                    px[i+3]=(byte)Math.Max(0,Math.Min(255,a*255));
                    if(a>0.5){if(x<left)left=x;if(x>right)right=x;if(y<top)top=y;if(y>bottom)bottom=y;}
                }
                Marshal.Copy(px,0,bits.Scan0,px.Length);
                work.UnlockBits(bits);
                if(right<left || bottom<top)throw new Exception("no signature was found in the picture (it looks empty)");
                int pad=Math.Max(4,(int)(Math.Max(right-left,bottom-top)*0.03));
                var cut=Rectangle.FromLTRB(Math.Max(0,left-pad),Math.Max(0,top-pad),Math.Min(w,right+pad+1),Math.Min(h,bottom+pad+1));
                var result=new Bitmap(cut.Width,cut.Height,PixelFormat.Format32bppArgb);
                using(Graphics g=Graphics.FromImage(result)){g.Clear(Color.Transparent);g.DrawImage(work,new Rectangle(0,0,cut.Width,cut.Height),cut,GraphicsUnit.Pixel);}
                return result;
            }
        }
    }
    void SaveReportText(string key,TextBox box){try{settings.Set(key,box.Text.Trim());}catch(Exception e){Report("This option was not saved: "+e.Message);}}
    void SetAllGroupStudents(bool check) {
        groupBulkUpdating=true;
        try {
            for(int i=0;i<reportStudentsList.Items.Count;i++)reportStudentsList.SetItemChecked(i,check);
        } finally {groupBulkUpdating=false;}
        UpdateReportButtons();
    }
    // Selects the students who have (withViolations) or have not had a violation in the report period.
    void SelectGroupByViolations(bool withViolations) {
        string cls=Convert.ToString(reportClass.SelectedItem);
        if(cls=="" || reportRoster==null || reportRoster.Count==0)return;
        ReportPeriod period=CurrentPeriod();
        var names=new HashSet<string>();
        foreach(Violation v in violationsView.Rows)
            if(Normal(v.Class)==Normal(cls) && v.When.Date>=period.From && v.When.Date<=period.To)names.Add(Normal(v.Name));
        int matched=0;
        groupBulkUpdating=true;
        try {
            for(int i=0;i<reportRoster.Count && i<reportStudentsList.Items.Count;i++) {
                bool pick=names.Contains(Normal(reportRoster[i].Name))==withViolations;
                reportStudentsList.SetItemChecked(i,pick);
                if(pick)matched++;
            }
        } finally {groupBulkUpdating=false;}
        UpdateReportButtons();
        if(matched==0)ViolationNote(withViolations?"No students in "+cls+" have violations in this period."
                                                  :"Every student in "+cls+" has a violation in this period.",false);
    }
    List<Student> SelectedGroupStudents() {
        var list=new List<Student>();
        if(reportRoster==null)return list;
        foreach(int idx in reportStudentsList.CheckedIndices)
            if(idx>=0 && idx<reportRoster.Count)list.Add(reportRoster[idx]);
        return list;
    }
    void UpdateReportButtons() {
        if(IsDisposed || reportStudentsList.IsDisposed)return;
        int total=reportStudentsList.Items.Count,count=reportStudentsList.CheckedIndices.Count;
        bool one=count==1,whole=total>1 && count==total;
        reportGroupCount.Text=total==0?"Choose a class":count+" of "+total+" selected";
        if(reportButtons.Count==1) {
            reportButtons[0].Text=whole?"Make reports for the class":count>1?"Make reports for "+count+" students":"Make report";
            reportButtons[0].Enabled=!reportWorking;
        }
        reportNotes.Enabled=includeNotes.Checked;
        pointsFrom.Enabled=includePoints.Checked;pointsTo.Enabled=includePoints.Checked;
        includeTime.Enabled=includeDetails.Checked;includeAction.Enabled=includeDetails.Checked; // columns of the details
        // One student is always one per page; multiple students use the saved choice.
        perPageFilling=true;
        try {
            reportPerPage.Enabled=!one;
            int index=!one?Math.Max(0,Math.Min(2,settings.GetInt("report-per-page",0,0,2))):0;
            if(reportPerPage.SelectedIndex!=index)reportPerPage.SelectedIndex=index;
        } finally {perPageFilling=false;}
    }
    bool perPageFilling;

    // ── Period ─────────────────────────────────────────────────────────────────────
    ReportPeriod CurrentPeriod() {
        DateTime today=DateTime.Today;
        switch(reportPeriod.SelectedIndex) {
            case 0: {DateTime sunday=today.AddDays(-(int)today.DayOfWeek);return new ReportPeriod{From=sunday,To=sunday.AddDays(4)};} // Sunday to Thursday
            case 1: {var first=new DateTime(today.Year,today.Month,1);return new ReportPeriod{From=first,To=first.AddMonths(1).AddDays(-1)};}
            default: return new ReportPeriod{From=reportFrom.Value.Date,To=reportTo.Value.Date};
        }
    }
    void ShowPeriod() {
        bool custom=reportPeriod.SelectedIndex==2;
        reportFrom.Enabled=custom;reportTo.Enabled=custom;
        if(!custom){ReportPeriod p=CurrentPeriod();reportFrom.Value=p.From;reportTo.Value=p.To;}
    }

    // ── Students and points ────────────────────────────────────────────────────────
    void FillReportClasses() {
        string keep=Convert.ToString(reportClass.SelectedItem);
        var names=new List<string>(classNames);
        if(names.Count==0)foreach(Violation v in violationsView.Rows)if(v.Class!="" && !names.Contains(v.Class))names.Add(v.Class);
        reportClass.Items.Clear();foreach(string n in names)reportClass.Items.Add(n);
        int i=reportClass.Items.IndexOf(keep);
        if(i<0 && classPicker.SelectedItem!=null)i=reportClass.Items.IndexOf(Convert.ToString(classPicker.SelectedItem));
        if(i>=0)reportClass.SelectedIndex=i;
    }
    // Reads the class sheet once: numbers, names and the 20 weekly columns.
    List<Student> ReadReportRoster(string cls,out ClassRead data) {
        data=null;
        if(busy)throw new Exception("Excel is saving a point; try again in a moment.");
        busy=true;
        try {
            CheckBook();
            data=ReadSheet(cls,null);
            return ReadRoster(data).Students;
        } finally {busy=false;}
    }
    void FillReportStudents() {
        string cls=Convert.ToString(reportClass.SelectedItem);
        if(cls==""){reportStudentsList.Items.Clear();UpdateReportButtons();return;}
        var keepChecked=new HashSet<int>();
        if(reportRoster!=null && reportRosterClass==cls)
            foreach(int idx in reportStudentsList.CheckedIndices)if(idx>=0 && idx<reportRoster.Count)keepChecked.Add(reportRoster[idx].Id);
        groupBulkUpdating=true;
        try {
            reportStudentsList.Items.Clear();
            ClassRead data;reportRoster=ReadReportRoster(cls,out data);reportRosterClass=cls;
            foreach(Student s in reportRoster)
                reportStudentsList.Items.Add(s.Id+"  —  "+s.Name,keepChecked.Contains(s.Id));
        } catch(Exception e) {reportRoster=null;ViolationNote("Students of "+cls+" could not be read: "+e.Message,true);}
        finally {groupBulkUpdating=false;}
        UpdateReportButtons();
    }
    // Week number from a heading such as "الأسبوع 6"; otherwise its place among the 20 columns.
    static int WeekNumber(object heading,int column) {
        string s=Normal(heading);int n=0;bool digits=false;
        foreach(char ch in s)if(ch>='0' && ch<='9'){n=n*10+(ch-'0');digits=true;if(n>99)break;}
        return digits && n>=1 && n<=60?n:column;
    }
    ReportStudent Collect(Student s,string cls,ClassRead data,ReportPeriod period) {
        var r=new ReportStudent{Class=cls,Name=s.Name.Trim(),Number=s.Id};
        if(data!=null) {
            r.PointsKnown=true;
            int first=pointsFrom.SelectedIndex+1,last=Math.Max(first,pointsTo.SelectedIndex+1);
            for(int c=first;c<=last;c++) {
                object head=data.Header(c);
                double v;double points=Numeric(data.Cell(s.Row-9,c+4),out v)?v:0;
                r.Points+=points;r.Weeks.Add(new string[]{Normal(head)!=""?Normal(head):"الأسبوع "+c,Num(points)});
            }
            r.WeeksText=first==last?"الأسبوع "+first:"الأسابيع "+first+"–"+last;
        }
        foreach(Violation v in violationsView.Rows)
            if(Normal(v.Class)==Normal(cls) && Normal(v.Name)==Normal(r.Name) && v.When.Date>=period.From && v.When.Date<=period.To)r.Violations.Add(v);
        r.Violations.Sort(delegate(Violation a,Violation b){int c=a.When.CompareTo(b.When);return c!=0?c:a.Id.CompareTo(b.Id);});
        return r;
    }
    // Counts per violation type, in the order of the types sheet.
    List<string[]> Summary(ReportStudent r) {
        var order=new List<string>();var counts=new Dictionary<string,int>();var degrees=new Dictionary<string,string>();
        foreach(ViolationType t in violationsView.Types)if(!order.Contains(t.Name)){order.Add(t.Name);degrees[t.Name]=t.Degree;}
        foreach(Violation v in r.Violations) {
            if(!order.Contains(v.Type))order.Add(v.Type);
            int n;counts.TryGetValue(v.Type,out n);counts[v.Type]=n+1;
            if(!degrees.ContainsKey(v.Type) || degrees[v.Type]=="")degrees[v.Type]=v.Degree;
        }
        var rows=new List<string[]>();
        foreach(string name in order){int n;if(counts.TryGetValue(name,out n))rows.Add(new string[]{name,degrees[name],n.ToString(CultureInfo.InvariantCulture)});}
        return rows;
    }

    // ── The report ─────────────────────────────────────────────────────────────────
    static int[] Split(int total,params double[] parts) {
        double sum=0;foreach(double p in parts)sum+=p;
        var widths=new int[parts.Length];int used=0;
        for(int i=0;i<parts.Length;i++){widths[i]=i==parts.Length-1?total-used:(int)(total*parts[i]/sum);used+=widths[i];}
        return widths;
    }
    // One student's report. width: text width in twips; perPage 1, 2 or 4 shortens the lists so a report fits its part of the page.
    void ReportBody(DocxWriter doc,ReportStudent r,ReportPeriod period,string notes,int width,int perPage) {
        bool girls=Girls;
        string student=girls?"الطالبة":"الطالب";
        int maxDetails=perPage==1?int.MaxValue:perPage==2?6:3,noteLines=perPage==1?3:perPage==2?2:1;
        int gap=perPage==1?240:160;
        string school=reportSchool.Text.Trim();
        if(school!="")doc.Text(school,30,true,"1F3B57","center",40);
        doc.Text("تقرير سلوكي لولي الأمر",36,true,"1F4E79","center",40);
        doc.Text("تاريخ الإصدار: "+D(DateTime.Today),20,false,"5F6B78","center",perPage==1?200:120);

        doc.Heading("بيانات "+student);
        var rows=new List<string[]>{
            new string[]{"الاسم",r.Name,"الفصل",r.Class},
            new string[]{"المادة",reportSubject.Text.Trim(),"المعلم",reportTeacher.Text.Trim()},
            new string[]{"الفترة","من "+D(period.From)+" إلى "+D(period.To),"رقم "+student,r.Number>0?r.Number.ToString(CultureInfo.InvariantCulture):""}};
        doc.Table(rows,Split(width,1700,3253,1700,3253),false,true,22,new string[]{"EEF3F8",null,"EEF3F8",null});
        doc.Space(gap);

        if(includePoints.Checked) {
            doc.Heading("نقاط المشاركة");
            if(!r.PointsKnown)doc.Text("لم تُحسب نقاط المشاركة لهذه الفترة.",22,false,"5F6B78",null,120);
            else if(r.Weeks.Count==0)doc.Text("لا توجد أسابيع مسجّلة في ملف النقاط ضمن هذه الفترة.",22,false,"5F6B78",null,120);
            else {
                doc.Raw(doc.P(doc.R("مجموع نقاط المشاركة في هذه الفترة: ",24,false,null)+doc.R(PointsText(r.Points),24,true,"1E7B4F")
                    +doc.R("  ("+r.WeeksText+")",20,false,"5F6B78"),null,120));
                if(r.Weeks.Count<=(perPage==1?12:perPage==2?8:0)) {
                    int w=Math.Min(width*1400/DocxWriter.TextWidth,width/r.Weeks.Count);var widths=new int[r.Weeks.Count];for(int i=0;i<widths.Length;i++)widths[i]=w;
                    var head=new string[r.Weeks.Count];var vals=new string[r.Weeks.Count];
                    for(int i=0;i<r.Weeks.Count;i++){head[i]=r.Weeks[i][0];vals[i]=r.Weeks[i][1];}
                    doc.Table(new List<string[]>{head,vals},widths,true,true,20,null);
                }
            }
            doc.Space(gap);
        }

        doc.Heading("ملخص المخالفات السلوكية");
        if(r.Violations.Count==0) {
            doc.Text(CleanSentence(),24,true,"1E7B4F",null,120);
        } else {
            var sum=new List<string[]>{new string[]{"المخالفة","الدرجة","العدد"}};
            sum.AddRange(Summary(r));
            sum.Add(new string[]{"المجموع","",r.Violations.Count.ToString(CultureInfo.InvariantCulture)});
            doc.Table(sum,Split(width,5506,2400,2000),true,true,22,null);
            if(includeDetails.Checked) {
                doc.Space(gap);
                doc.Heading("تفاصيل المخالفات");
                // Columns from the right; time and action only when chosen. Widths are shares of the line.
                var titles=new List<string>{"التاريخ","اليوم"};var shares=new List<double>{1300,900};
                if(includeTime.Checked){titles.Add("الوقت");shares.Add(900);}
                titles.Add("المخالفة");shares.Add(2300);titles.Add("الدرجة");shares.Add(1000);
                if(includeAction.Checked){titles.Add("الإجراء");shares.Add(1800);}
                titles.Add("الملاحظة");shares.Add(2100);
                var detail=new List<string[]>{titles.ToArray()};
                // With 2 or 4 per page only the most recent ones fit.
                int from=Math.Max(0,r.Violations.Count-maxDetails);
                for(int k=from;k<r.Violations.Count;k++) {
                    Violation v=r.Violations[k];
                    var cells=new List<string>{D(v.When),Day(v.When)};
                    if(includeTime.Checked)cells.Add(v.When.ToString("HH:mm",CultureInfo.InvariantCulture));
                    cells.Add(v.Type);cells.Add(v.Degree);
                    if(includeAction.Checked)cells.Add(v.Action);
                    cells.Add(v.Note);
                    detail.Add(cells.ToArray());
                }
                doc.Table(detail,Split(width,shares.ToArray()),true,true,20,null);
                if(from>0)doc.Text("(آخر "+maxDetails+" مخالفات من "+r.Violations.Count+")",18,false,"5F6B78",null,0);
            }
        }
        doc.Space(gap);

        if(includeNotes.Checked) {
            doc.Heading("ملاحظات المعلم وتوصياته");
            notes=(notes??"").Trim();
            int blankLines=noteLines;
            if(notes!="") {
                foreach(string line in notes.Replace("\r","").Split('\n'))doc.Text(line,22,false,null,null,60);
                blankLines=perPage==1?2:1;
            }
            for(int i=0;i<blankLines;i++)doc.Text(new string('.',perPage==4?70:perPage==2?100:138),22,false,"9AA5B1",null,160);
        }
        doc.Space(perPage==1?360:200);

        int[] halves=Split(width,1,1);
        string picture=signatureOn.Checked?doc.Picture(820,Math.Min(3400,halves[0]-1800)):"";
        doc.RawRow(new string[]{
            doc.P(doc.R("توقيع المعلم: ",22,false,null)+(picture!=""?picture:doc.R("..............................",22,false,null)),null,0),
            doc.P(doc.R("توقيع ولي الأمر: ..............................",22,false,null),null,0)},halves);
        doc.Space(perPage==1?200:100);
        doc.Text("يُرجى إعادة التقرير موقّعاً",22,true,"8A1C1C","center",0);
    }
    const int RowPadding=400; // twips: cell padding 160 + 60, the dashed line, and a margin of safety
    int PerPage{get{if(reportStudentsList.CheckedIndices.Count==1)return 1;return reportPerPage.SelectedIndex==2?4:reportPerPage.SelectedIndex==1?2:1;}}
    // Reports for one or more students in one Word file: one per page, or 2 (A4 landscape halves) or 4 (A4 quarters) per page.
    void WriteReports(List<ReportStudent> students,ReportPeriod period,string notes,int perPage,string path) {
        var doc=new DocxWriter();
        LoadSignature(doc);
        if(perPage==1) {
            for(int i=0;i<students.Count;i++){if(i>0)doc.PageBreak();ReportBody(doc,students[i],period,notes,DocxWriter.TextWidth,1);}
        } else {
            int cols=2,rows=perPage==2?1:2;
            if(perPage==2){doc.PageW=16838;doc.PageH=11906;}
            // Word and LibreOffice add the cell padding (and the cut line) to a row's minimum height, so the height
            // asked for is a little less than the page allows; otherwise the last row moves to a page of its own.
            doc.MarginV=520;doc.MarginH=360;
            int colW=(doc.PageW-2*doc.MarginH)/cols,rowH=(doc.PageH-2*doc.MarginV-200)/rows-RowPadding;
            // Each report is written on its own, then placed in a cell of its page.
            var cell=new DocxWriter{Scale=perPage==2?0.8:0.62};
            cell.SignaturePng=doc.SignaturePng;cell.SignatureW=doc.SignatureW;cell.SignatureH=doc.SignatureH; // drawn in the cells, stored once in the file
            var page=new List<string>();
            for(int i=0;i<students.Count;i++) {
                ReportBody(cell,students[i],period,notes,colW-400,perPage);
                page.Add(cell.Take());
                if(page.Count==perPage || i==students.Count-1) {
                    if(i>=perPage)doc.PageBreak();
                    doc.Grid(page,cols,rows,colW,rowH);page.Clear();
                }
            }
        }
        doc.End();
        doc.Save(path);
    }
    static string SafeName(string s) {
        var b=new StringBuilder();
        foreach(char ch in s??"")b.Append(Array.IndexOf(Path.GetInvalidFileNameChars(),ch)>=0 || ch=='/' || ch=='\\'?'-':ch);
        return b.ToString().Trim();
    }
    // A file name that is free, or that can be replaced (not open in Word).
    static string FreePath(string folder,string name,string extension) {
        string path=Path.Combine(folder,name+extension);
        for(int i=2;i<100;i++) {
            if(!File.Exists(path) && !File.Exists(Path.ChangeExtension(path,".pdf")))return path;
            try{using(new FileStream(path,FileMode.Open,FileAccess.ReadWrite,FileShare.None)){}File.Delete(path);return path;}catch{}
            path=Path.Combine(folder,name+" ("+i+")"+extension);
        }
        return path;
    }
    bool ReportReady(out string cls,out ReportPeriod period) {
        cls=Convert.ToString(reportClass.SelectedItem);period=CurrentPeriod();
        if(reportWorking){ViolationNote("Reports are still being made.",false);return false;}
        if(cls==""){ViolationNote("Choose a class for the report first.",true);return false;}
        if(period.To<period.From){ViolationNote("The report period ends before it starts.",true);return false;}
        if(reportRoster==null || reportRosterClass!=cls)FillReportStudents();
        if(reportRoster==null){ViolationNote("Students of "+cls+" could not be loaded.",true);return false;}
        return true;
    }
    void MakeReports() {
        string cls;ReportPeriod period;
        if(!ReportReady(out cls,out period))return;
        List<Student> chosen=SelectedGroupStudents();
        if(chosen.Count==0){ViolationNote("Select at least one student for the report first.",true);return;}
        var files=new List<string>();string folder;
        try {
            ClassRead data;List<Student> roster=ReadReportRoster(cls,out data);reportRoster=roster;
            string range=period.From.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)+" to "+period.To.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
            var selectedIds=new HashSet<int>();
            foreach(Student s in chosen)selectedIds.Add(s.Id);
            var list=new List<ReportStudent>();
            foreach(Student s in roster)if(selectedIds.Contains(s.Id))list.Add(Collect(s,cls,data,period));
            if(list.Count==0){ViolationNote("None of the selected students were found in "+cls+".",true);return;}
            bool whole=list.Count==roster.Count && roster.Count>1;
            int perPage=list.Count==1?1:PerPage;
            string notes=reportNotes.Text;
            if(list.Count==1) {
                ReportStudent r=list[0];
                folder=Path.Combine(ReportsFolder,SafeName(cls));Directory.CreateDirectory(folder);
                string path=FreePath(folder,SafeName(r.Name)+" "+range,".docx");
                WriteReports(list,period,notes,1,path);files.Add(path);
                ViolationNote("REPORT | "+cls+" | #"+r.Number+" "+r.Name+" | "+r.Violations.Count+" violations"+(r.PointsKnown?" | "+Num(r.Points)+" points":"")+" | Data\\reports\\"+SafeName(cls)+"\\"+Path.GetFileName(path),false);
            } else if(perPage==1) {
                string sub=whole?SafeName(cls)+" "+range:SafeName(cls)+" "+range+" ("+list.Count+" selected)";
                folder=Path.Combine(ReportsFolder,sub);Directory.CreateDirectory(folder);
                foreach(ReportStudent r in list) {
                    string path=FreePath(folder,r.Number.ToString("00",CultureInfo.InvariantCulture)+" - "+SafeName(r.Name),".docx");
                    WriteReports(new List<ReportStudent>{r},period,notes,1,path);files.Add(path);
                }
                ViolationNote("REPORTS | "+cls+" | "+files.Count+" Word files in Data\\reports\\"+Path.GetFileName(folder),false);
            } else {
                folder=Path.Combine(ReportsFolder,SafeName(cls));Directory.CreateDirectory(folder);
                string name=whole?SafeName(cls)+" "+range+" - "+perPage+" per page":SafeName(cls)+" "+range+" - "+list.Count+" selected - "+perPage+" per page";
                string path=FreePath(folder,name,".docx");
                WriteReports(list,period,notes,perPage,path);files.Add(path);
                int sheets=(list.Count+perPage-1)/perPage;
                ViolationNote("REPORTS | "+cls+" | "+list.Count+" students on "+sheets+(sheets==1?" page":" pages")+" ("+perPage+" per page) | Data\\reports\\"+SafeName(cls)+"\\"+Path.GetFileName(path),false);
            }
        } catch(Exception e){ViolationNote("The report could not be made: "+e.Message,true);return;}
        if(files.Count==0)return;
        string open=files.Count==1?files[0]:folder;
        if(!reportPdf.Checked){OpenReport(open);return;}
        reportWorking=true;UpdateReportButtons();
        ViolationNote("Saving "+(files.Count==1?"the report":files.Count+" reports")+" as PDF with Microsoft Word…",false);
        SavePdfs(files,delegate(int done,string error) {
            if(IsDisposed)return;
            reportWorking=false;UpdateReportButtons();
            if(error!=null)ViolationNote("PDF not saved ("+error+"). The Word file"+(files.Count==1?" is":"s are")+" ready; open "+(files.Count==1?"it":"one")+" and choose Save As → PDF.",true);
            else ViolationNote("PDF saved: "+done+" of "+files.Count+".",false);
            if(files.Count==1 && error==null && File.Exists(Path.ChangeExtension(files[0],".pdf")))open=Path.ChangeExtension(files[0],".pdf");
            OpenReport(open);
        });
    }
    void OpenReport(string path){try{System.Diagnostics.Process.Start(path);}catch(Exception e){ViolationNote("Saved, but it could not be opened: "+e.Message,false);}}

    // ── PDF through Microsoft Word, on a thread of its own so the window stays responsive ───
    static object Com(object target,string name,BindingFlags kind,params object[] args) {
        return target.GetType().InvokeMember(name,kind,null,target,args,CultureInfo.InvariantCulture);
    }
    void SavePdfs(List<string> files,Action<int,string> finished) {
        var worker=new Thread(delegate() {
            int done=0;string error=null;object word=null;
            try {
                Type type=Type.GetTypeFromProgID("Word.Application");
                if(type==null)throw new Exception("Microsoft Word was not found");
                word=Activator.CreateInstance(type);
                Com(word,"Visible",BindingFlags.SetProperty,false);
                Com(word,"DisplayAlerts",BindingFlags.SetProperty,0);
                object docs=Com(word,"Documents",BindingFlags.GetProperty);
                foreach(string file in files) {
                    object doc=Com(docs,"Open",BindingFlags.InvokeMethod,file,false,true,false);
                    try {
                        string pdf=Path.ChangeExtension(file,".pdf");
                        Com(doc,"ExportAsFixedFormat",BindingFlags.InvokeMethod,pdf,17); // wdExportFormatPDF
                        done++;
                    } finally {
                        try{Com(doc,"Close",BindingFlags.InvokeMethod,0);}catch{}
                        try{Marshal.ReleaseComObject(doc);}catch{}
                    }
                }
                try{Marshal.ReleaseComObject(docs);}catch{}
            } catch(Exception e) {
                while(e is TargetInvocationException && e.InnerException!=null)e=e.InnerException;
                error=e.Message;
            } finally {
                if(word!=null){try{Com(word,"Quit",BindingFlags.InvokeMethod,0);}catch{}try{Marshal.ReleaseComObject(word);}catch{}}
            }
            try{BeginInvoke((MethodInvoker)delegate{finished(done,error);});}catch{}
        });
        worker.SetApartmentState(ApartmentState.STA);worker.IsBackground=true;worker.Start();
    }
}
}
