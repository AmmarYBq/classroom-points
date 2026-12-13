namespace ClassroomScan {
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using System.Xml;

// Behaviour violations. Banners on the classroom screen show them (they can be switched off), with their own sounds.
// The record is kept in its own workbook, Data\violations\violations.xlsx, never in the points workbook,
// and it is written while that file is closed. If the file is open in Excel and cannot be saved, the change waits
// in Data\violations\pending.json and is saved again every 20 seconds, at start-up and when the helper closes.
//   Sheet "السجل"   one row per violation
//   Sheet "الأنواع" the violation types, which the teacher can edit in Excel
public sealed class Violation {
    public int Id,Number;
    public DateTime When;
    public string Class="",Name="",Code="",Type="",Degree="",Action="",Note="";
    public Violation Copy(){return (Violation)MemberwiseClone();}
}
public sealed class ViolationType {
    public string Code="",Name="",Degree="";
    public override string ToString(){return Code+"  —  "+Name+(Degree==""?"":"  ("+Degree+")");}
}

// The minimum of the .xlsx format needed here: plain values, bold headers, dates, right-to-left sheets and drop-down
// lists. It reads what Excel saves (shared strings, inline strings, numbers) and writes a fresh file.
static class SimpleXlsx {
    public sealed class Sheet {
        public string Name;
        public List<object[]> Rows=new List<object[]>(); // row 0 = headers; values: string, double, int, DateTime (date), TimeSpan (time)
        public double[] Widths;
        public string ListColumn;string[] listValues;     // a column with a drop-down list, e.g. "J"
        public void List(string column,string[] values){ListColumn=column;listValues=values;}
        public string[] ListValues{get{return listValues;}}
    }
    const string Main="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string Rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static string Esc(string s) {
        var b=new StringBuilder();
        foreach(char ch in s??"") {
            if(ch=='&')b.Append("&amp;");else if(ch=='<')b.Append("&lt;");else if(ch=='>')b.Append("&gt;");else if(ch=='"')b.Append("&quot;");
            else if(ch<' ' && ch!='\t' && ch!='\n' && ch!='\r'){} // not allowed in XML
            else b.Append(ch);
        }
        return b.ToString();
    }
    static string Column(int index){string s="";index++;while(index>0){int m=(index-1)%26;s=(char)('A'+m)+s;index=(index-1)/26;}return s;}
    static void Put(ZipArchive zip,string name,string text) {
        var entry=zip.CreateEntry(name,CompressionLevel.Optimal);
        using(var w=new StreamWriter(entry.Open(),new UTF8Encoding(false)))w.Write(text);
    }
    public static void Write(string path,List<Sheet> sheets) {
        using(var stream=new FileStream(path,FileMode.Create,FileAccess.Write,FileShare.None))
        using(var zip=new ZipArchive(stream,ZipArchiveMode.Create)) {
            var types=new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            types.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            types.Append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
            types.Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            for(int i=0;i<sheets.Count;i++)types.Append("<Override PartName=\"/xl/worksheets/sheet"+(i+1)+".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
            types.Append("</Types>");
            Put(zip,"[Content_Types].xml",types.ToString());
            Put(zip,"_rels/.rels","<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            var book=new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><workbook xmlns=\""+Main+"\" xmlns:r=\""+Rel+"\"><sheets>");
            var rels=new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for(int i=0;i<sheets.Count;i++) {
                book.Append("<sheet name=\""+Esc(sheets[i].Name)+"\" sheetId=\""+(i+1)+"\" r:id=\"rId"+(i+1)+"\"/>");
                rels.Append("<Relationship Id=\"rId"+(i+1)+"\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet"+(i+1)+".xml\"/>");
            }
            book.Append("</sheets></workbook>");
            rels.Append("<Relationship Id=\"rId"+(sheets.Count+1)+"\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
            Put(zip,"xl/workbook.xml",book.ToString());
            Put(zip,"xl/_rels/workbook.xml.rels",rels.ToString());
            // Styles: 0 normal, 1 header (bold, shaded), 2 date yyyy-mm-dd, 3 time hh:mm
            Put(zip,"xl/styles.xml","<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><styleSheet xmlns=\""+Main+"\">"
                +"<numFmts count=\"2\"><numFmt numFmtId=\"164\" formatCode=\"yyyy-mm-dd\"/><numFmt numFmtId=\"165\" formatCode=\"hh:mm\"/></numFmts>"
                +"<fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>"
                +"<fills count=\"3\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFE8EEF4\"/><bgColor indexed=\"64\"/></patternFill></fill></fills>"
                +"<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
                +"<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
                +"<cellXfs count=\"4\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
                +"<xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\"/>"
                +"<xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
                +"<xf numFmtId=\"165\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs>"
                +"<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");
            for(int i=0;i<sheets.Count;i++)Put(zip,"xl/worksheets/sheet"+(i+1)+".xml",SheetXml(sheets[i]));
        }
    }
    static string SheetXml(Sheet sheet) {
        var x=new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><worksheet xmlns=\""+Main+"\" xmlns:r=\""+Rel+"\">");
        x.Append("<sheetViews><sheetView rightToLeft=\"1\" workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"A2\" sqref=\"A2\"/></sheetView></sheetViews>");
        x.Append("<sheetFormatPr defaultRowHeight=\"15\"/>");
        if(sheet.Widths!=null && sheet.Widths.Length>0) {
            x.Append("<cols>");
            for(int c=0;c<sheet.Widths.Length;c++)x.Append("<col min=\""+(c+1)+"\" max=\""+(c+1)+"\" width=\""+sheet.Widths[c].ToString(CultureInfo.InvariantCulture)+"\" customWidth=\"1\"/>");
            x.Append("</cols>");
        }
        x.Append("<sheetData>");
        for(int r=0;r<sheet.Rows.Count;r++) {
            x.Append("<row r=\""+(r+1)+"\">");
            object[] row=sheet.Rows[r];
            for(int c=0;c<row.Length;c++) {
                object v=row[c];if(v==null)continue;
                string cell=Column(c)+(r+1);
                if(v is DateTime)x.Append("<c r=\""+cell+"\" s=\"2\"><v>"+Math.Floor(((DateTime)v).ToOADate()).ToString(CultureInfo.InvariantCulture)+"</v></c>");
                else if(v is TimeSpan)x.Append("<c r=\""+cell+"\" s=\"3\"><v>"+(((TimeSpan)v).TotalMinutes/1440.0).ToString("R",CultureInfo.InvariantCulture)+"</v></c>");
                else if(v is int || v is double)x.Append("<c r=\""+cell+"\""+(r==0?" s=\"1\"":"")+"><v>"+Convert.ToDouble(v).ToString("R",CultureInfo.InvariantCulture)+"</v></c>");
                else {
                    string s=Convert.ToString(v,CultureInfo.InvariantCulture);if(s=="")continue;
                    x.Append("<c r=\""+cell+"\""+(r==0?" s=\"1\"":"")+" t=\"inlineStr\"><is><t xml:space=\"preserve\">"+Esc(s)+"</t></is></c>");
                }
            }
            x.Append("</row>");
        }
        x.Append("</sheetData>");
        if(sheet.ListColumn!=null && sheet.ListValues!=null) {
            x.Append("<dataValidations count=\"1\"><dataValidation type=\"list\" allowBlank=\"1\" showErrorMessage=\"0\" sqref=\""+sheet.ListColumn+"2:"+sheet.ListColumn+"5000\"><formula1>\""
                +Esc(String.Join(",",sheet.ListValues))+"\"</formula1></dataValidation></dataValidations>");
        }
        x.Append("<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></worksheet>");
        return x.ToString();
    }

    // Reads every sheet: sheet name -> rows (row index from 0) -> column index (from 0) -> value (string or double).
    public static Dictionary<string,SortedDictionary<int,Dictionary<int,object>>> Read(string path) {
        var result=new Dictionary<string,SortedDictionary<int,Dictionary<int,object>>>(StringComparer.Ordinal);
        using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
        using(var zip=new ZipArchive(stream,ZipArchiveMode.Read)) {
            XmlDocument book=Load(zip,"xl/workbook.xml");
            if(book==null)throw new InvalidDataException("not a workbook");
            var ns=new XmlNamespaceManager(book.NameTable);ns.AddNamespace("m",Main);ns.AddNamespace("r",Rel);
            var targets=new Dictionary<string,string>(StringComparer.Ordinal);
            XmlDocument rels=Load(zip,"xl/_rels/workbook.xml.rels");
            if(rels!=null)foreach(XmlElement e in rels.GetElementsByTagName("Relationship")) {
                string target=e.GetAttribute("Target");
                target=target.StartsWith("/")?target.Substring(1):"xl/"+target;
                targets[e.GetAttribute("Id")]=target;
            }
            var shared=new List<string>();
            XmlDocument strings=Load(zip,"xl/sharedStrings.xml");
            if(strings!=null)foreach(XmlElement si in strings.GetElementsByTagName("si",Main))shared.Add(Text(si));
            foreach(XmlElement s in book.SelectNodes("//m:sheets/m:sheet",ns)) {
                string id=s.GetAttribute("id",Rel),target;
                if(!targets.TryGetValue(id,out target))continue;
                XmlDocument sheet=Load(zip,target);if(sheet==null)continue;
                var rows=new SortedDictionary<int,Dictionary<int,object>>();
                foreach(XmlElement c in sheet.GetElementsByTagName("c",Main)) {
                    int row,col;if(!Address(c.GetAttribute("r"),out row,out col))continue;
                    object value=null;string type=c.GetAttribute("t");
                    XmlElement v=null;foreach(XmlNode n in c.ChildNodes)if(n.LocalName=="v")v=(XmlElement)n;
                    if(type=="s"){int k;if(v!=null && Int32.TryParse(v.InnerText,NumberStyles.Integer,CultureInfo.InvariantCulture,out k) && k>=0 && k<shared.Count)value=shared[k];}
                    else if(type=="inlineStr"){foreach(XmlNode n in c.ChildNodes)if(n.LocalName=="is")value=Text((XmlElement)n);}
                    else if(type=="str" || type=="e"){if(v!=null)value=v.InnerText;}
                    else if(type=="b"){if(v!=null)value=v.InnerText=="1"?"TRUE":"FALSE";}
                    else if(v!=null){double d;if(Double.TryParse(v.InnerText,NumberStyles.Float,CultureInfo.InvariantCulture,out d))value=d;}
                    if(value==null)continue;
                    Dictionary<int,object> cells;if(!rows.TryGetValue(row,out cells)){cells=new Dictionary<int,object>();rows[row]=cells;}
                    cells[col]=value;
                }
                result[s.GetAttribute("name")]=rows;
            }
        }
        return result;
    }
    static XmlDocument Load(ZipArchive zip,string name) {
        ZipArchiveEntry entry=zip.GetEntry(name);
        if(entry==null)foreach(ZipArchiveEntry e in zip.Entries)if(String.Equals(e.FullName,name,StringComparison.OrdinalIgnoreCase))entry=e;
        if(entry==null)return null;
        var doc=new XmlDocument{XmlResolver=null};
        using(var s=entry.Open())using(var reader=XmlReader.Create(s,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null}))doc.Load(reader);
        return doc;
    }
    // Text of a shared or inline string, including rich-text runs; phonetic hints are left out.
    static string Text(XmlElement e) {
        var b=new StringBuilder();
        foreach(XmlNode n in e.GetElementsByTagName("t",Main)) {
            XmlNode p=n.ParentNode;bool phonetic=false;
            while(p!=null && p!=e){if(p.LocalName=="rPh")phonetic=true;p=p.ParentNode;}
            if(!phonetic)b.Append(n.InnerText);
        }
        return b.ToString();
    }
    static bool Address(string a,out int row,out int col) {
        row=0;col=0;int i=0;
        while(i<a.Length && Char.IsLetter(a[i])){col=col*26+(Char.ToUpperInvariant(a[i])-'A'+1);i++;}
        if(i==0 || i==a.Length || !Int32.TryParse(a.Substring(i),NumberStyles.None,CultureInfo.InvariantCulture,out row))return false;
        row--;col--;return true;
    }
}

public partial class ScanForm {
    static readonly string[] ViolationHeaders={"المعرف","التاريخ","الوقت","الفصل","رقم الطالب","الاسم","رمز المخالفة","المخالفة","الدرجة","الإجراء","ملاحظة"};
    static readonly string[] TypeHeaders={"الرمز","المخالفة","الدرجة"};
    static readonly string[] ViolationActions={"تنبيه شفهي","تواصل مع ولي الأمر","تحويل للأخصائي الاجتماعي"};
    static readonly string[] ViolationDegrees={"بسيطة","متوسطة","جسيمة"};
    const string ParentContact="تواصل مع ولي الأمر";
    static List<ViolationType> StarterTypes() {
        return Types(new string[]{
            "إزعاج / كثرة الكلام","بسيطة",
            "عدم إحضار الكتاب أو الأدوات","بسيطة",
            "عدم الحل في الكراسة أثناء الحصة","بسيطة",
            "النوم في الحصة","بسيطة",
            "الأكل والشرب أثناء الحصة","بسيطة",
            "التأخر عن الحصة","بسيطة",
            "الهروب من الحصة","متوسطة",
            "عدم احترام المعلم أو الزملاء","جسيمة"});
    }
    // The first list of types (version 38). A file that still has exactly this list is given the list above.
    static List<ViolationType> FirstStarterTypes() {
        return Types(new string[]{
            "إزعاج / كثرة الكلام","بسيطة","عدم إحضار الكتاب أو الأدوات","بسيطة","عدم حل الواجب","بسيطة",
            "التأخر عن الحصة","بسيطة","استخدام الجوال","متوسطة","عدم احترام المعلم أو الزملاء","جسيمة"});
    }
    static List<ViolationType> Types(string[] pairs) {
        var list=new List<ViolationType>();
        for(int i=0;i<pairs.Length;i+=2)list.Add(new ViolationType{Code=(i/2+1).ToString(CultureInfo.InvariantCulture),Name=pairs[i],Degree=pairs[i+1]});
        return list;
    }
    static bool SameTypes(List<ViolationType> a,List<ViolationType> b) {
        if(a.Count!=b.Count)return false;
        for(int i=0;i<a.Count;i++)if(a[i].Code!=b[i].Code || a[i].Name!=b[i].Name || a[i].Degree!=b[i].Degree)return false;
        return true;
    }
    sealed class ViolationFile {
        public List<Violation> Rows=new List<Violation>();
        public List<ViolationType> Types=new List<ViolationType>();
        public ViolationFile Copy() {
            var f=new ViolationFile();
            foreach(Violation v in Rows)f.Rows.Add(v.Copy());
            foreach(ViolationType t in Types)f.Types.Add(new ViolationType{Code=t.Code,Name=t.Name,Degree=t.Degree});
            return f;
        }
    }
    // A change that has not reached violations.xlsx yet: "add", "update" (action and note) or "delete".
    sealed class ViolationOp {
        public string Kind;public Violation Row;
    }

    string ViolationFolder {get{return Path.Combine(dataFolder,"violations");}}
    string ViolationPath {get{return Path.Combine(ViolationFolder,"violations.xlsx");}}
    string PendingPath {get{return Path.Combine(ViolationFolder,"pending.json");}}
    ViolationFile violationsSaved=new ViolationFile(); // as last read from or written to the file
    readonly List<ViolationOp> violationsPending=new List<ViolationOp>();
    ViolationFile violationsView=new ViolationFile();  // the file plus what is still waiting: what the teacher sees
    string violationsProblem;
    readonly Timer violationsRetry=new Timer();
    int lastViolationId; // the last violation recorded in this session, for "undo last violation"

    // ── The file ───────────────────────────────────────────────────────────────────
    static string Str(Dictionary<int,object> cells,int col) {
        object v;if(cells==null || col<0 || !cells.TryGetValue(col,out v) || v==null)return "";
        if(v is double)return ((double)v).ToString("0.##########",CultureInfo.InvariantCulture);
        return Convert.ToString(v,CultureInfo.InvariantCulture).Trim();
    }
    static string NormalCode(string code) {
        code=Normal(code);int n;
        return Int32.TryParse(code,NumberStyles.Integer,CultureInfo.InvariantCulture,out n)?n.ToString(CultureInfo.InvariantCulture):code;
    }
    // Columns are found by their header, so they may be moved in Excel; otherwise their usual place is used.
    static int[] HeaderMap(Dictionary<int,object> header,string[] names) {
        var map=new int[names.Length];
        for(int i=0;i<names.Length;i++) {
            map[i]=i;
            if(header==null)continue;
            foreach(var pair in header)if(Normal(pair.Value)==names[i]){map[i]=pair.Key;break;}
        }
        return map;
    }
    static bool ReadDate(Dictionary<int,object> cells,int dateCol,int timeCol,out DateTime when) {
        when=DateTime.MinValue;object d;
        if(cells.TryGetValue(dateCol,out d) && d is double){try{when=DateTime.FromOADate(Math.Floor((double)d));}catch{return false;}}
        else {
            string s=Normal(Str(cells,dateCol));DateTime parsed;
            if(!DateTime.TryParseExact(s,new string[]{"yyyy-MM-dd","yyyy/MM/dd","d/M/yyyy","dd/MM/yyyy","d-M-yyyy"},CultureInfo.InvariantCulture,DateTimeStyles.None,out parsed))return false;
            when=parsed.Date;
        }
        object t;
        if(cells.TryGetValue(timeCol,out t) && t is double){double f=(double)t;f-=Math.Floor(f);when=when.AddMinutes(Math.Round(f*1440));}
        else {
            TimeSpan span;string s=Normal(Str(cells,timeCol));
            if(TimeSpan.TryParseExact(s,new string[]{@"h\:mm",@"hh\:mm",@"h\:mm\:ss",@"hh\:mm\:ss"},CultureInfo.InvariantCulture,out span))when=when.Add(span);
        }
        return true;
    }
    ViolationFile ReadViolationFile() {
        var file=new ViolationFile();
        var sheets=SimpleXlsx.Read(ViolationPath);
        SortedDictionary<int,Dictionary<int,object>> log=null,types=null;
        sheets.TryGetValue("السجل",out log);sheets.TryGetValue("الأنواع",out types);
        if(log==null && types==null)throw new InvalidDataException("the sheets السجل and الأنواع were not found");
        if(types!=null) {
            Dictionary<int,object> header;types.TryGetValue(0,out header);
            int[] m=HeaderMap(header,TypeHeaders);
            foreach(var row in types) {
                if(row.Key==0)continue;
                var t=new ViolationType{Code=NormalCode(Str(row.Value,m[0])),Name=Str(row.Value,m[1]),Degree=Str(row.Value,m[2])};
                if(t.Code!="" && t.Name!="")file.Types.Add(t);
            }
        }
        if(log!=null) {
            Dictionary<int,object> header;log.TryGetValue(0,out header);
            int[] m=HeaderMap(header,ViolationHeaders);
            foreach(var row in log) {
                if(row.Key==0)continue;
                var v=new Violation{Class=Str(row.Value,m[3]),Name=Str(row.Value,m[5]),Code=NormalCode(Str(row.Value,m[6])),Type=Str(row.Value,m[7]),Degree=Str(row.Value,m[8]),Action=Str(row.Value,m[9]),Note=Str(row.Value,m[10])};
                if(v.Name=="" && v.Type=="" && v.Class=="")continue;
                int n;
                if(Int32.TryParse(Normal(Str(row.Value,m[0])),NumberStyles.Integer,CultureInfo.InvariantCulture,out n))v.Id=n;
                if(Int32.TryParse(Normal(Str(row.Value,m[4])),NumberStyles.Integer,CultureInfo.InvariantCulture,out n))v.Number=n;
                DateTime when;if(ReadDate(row.Value,m[1],m[2],out when))v.When=when;
                file.Rows.Add(v);
            }
        }
        // Rows typed in Excel without a number get one, so they can be edited and undone like the others.
        int next=1;foreach(Violation v in file.Rows)next=Math.Max(next,v.Id+1);
        foreach(Violation v in file.Rows)if(v.Id<=0)v.Id=next++;
        return file;
    }
    void WriteViolationFile(ViolationFile file) {
        Directory.CreateDirectory(ViolationFolder);
        var log=new SimpleXlsx.Sheet{Name="السجل",Widths=new double[]{8,12,8,9,11,30,12,32,10,26,36}};
        log.Rows.Add(ViolationHeaders);
        foreach(Violation v in file.Rows)
            log.Rows.Add(new object[]{v.Id,v.When==DateTime.MinValue?(object)"":v.When.Date,v.When==DateTime.MinValue?(object)"":v.When.TimeOfDay,v.Class,v.Number>0?(object)v.Number:"",v.Name,
                NumericOr(v.Code),v.Type,v.Degree,v.Action,v.Note});
        log.List("J",ViolationActions);
        var types=new SimpleXlsx.Sheet{Name="الأنواع",Widths=new double[]{8,36,12}};
        types.Rows.Add(TypeHeaders);
        foreach(ViolationType t in file.Types)types.Rows.Add(new object[]{NumericOr(t.Code),t.Name,t.Degree});
        types.List("C",ViolationDegrees);
        // Written to a new file first; the old one is replaced only once that has worked, and kept as a backup.
        string temp=Path.Combine(ViolationFolder,"violations.saving.tmp");
        try {
            SimpleXlsx.Write(temp,new List<SimpleXlsx.Sheet>{log,types});
            if(File.Exists(ViolationPath))File.Replace(temp,ViolationPath,Path.Combine(ViolationFolder,"violations-backup.xlsx"));
            else File.Move(temp,ViolationPath);
        } finally {try{if(File.Exists(temp))File.Delete(temp);}catch{}}
    }
    static object NumericOr(string s){int n;return Int32.TryParse(s,NumberStyles.Integer,CultureInfo.InvariantCulture,out n)?(object)n:s;}

    // ── Waiting changes (pending.json) ─────────────────────────────────────────────
    static string Json(string s) {
        var b=new StringBuilder("\"");
        foreach(char ch in s??"") {
            if(ch=='"')b.Append("\\\"");else if(ch=='\\')b.Append("\\\\");else if(ch=='\n')b.Append("\\n");else if(ch=='\r')b.Append("\\r");else if(ch=='\t')b.Append("\\t");
            else if(ch<' ')b.Append("\\u"+((int)ch).ToString("x4"));
            else b.Append(ch);
        }
        return b.Append('"').ToString();
    }
    void SavePending() {
        try {
            Directory.CreateDirectory(ViolationFolder);
            var b=new StringBuilder("[\n");
            for(int i=0;i<violationsPending.Count;i++) {
                ViolationOp op=violationsPending[i];Violation v=op.Row;
                b.Append("  {\"kind\":"+Json(op.Kind)+",\"id\":"+Json(v.Id.ToString(CultureInfo.InvariantCulture))+",\"date\":"+Json(v.When.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture))
                    +",\"time\":"+Json(v.When.ToString("HH:mm",CultureInfo.InvariantCulture))+",\"class\":"+Json(v.Class)+",\"number\":"+Json(v.Number.ToString(CultureInfo.InvariantCulture))
                    +",\"name\":"+Json(v.Name)+",\"code\":"+Json(v.Code)+",\"type\":"+Json(v.Type)+",\"degree\":"+Json(v.Degree)+",\"action\":"+Json(v.Action)+",\"note\":"+Json(v.Note)+"}"
                    +(i<violationsPending.Count-1?",":"")+"\n");
            }
            b.Append("]\n");
            string temp=PendingPath+".tmp";
            File.WriteAllText(temp,b.ToString(),new UTF8Encoding(false));
            if(File.Exists(PendingPath))File.Replace(temp,PendingPath,null);else File.Move(temp,PendingPath);
        } catch(Exception e) {Report("Waiting violations could not be written to pending.json: "+e.Message);}
    }
    // A small reader for the file above: an array of objects whose values are all strings.
    static List<Dictionary<string,string>> ParseJson(string text) {
        var list=new List<Dictionary<string,string>>();int i=0;
        Func<string> readString=delegate {
            var b=new StringBuilder();i++; // opening quote
            while(i<text.Length && text[i]!='"') {
                char ch=text[i++];
                if(ch!='\\'){b.Append(ch);continue;}
                char e=text[i++];
                if(e=='n')b.Append('\n');else if(e=='r')b.Append('\r');else if(e=='t')b.Append('\t');
                else if(e=='u'){b.Append((char)Convert.ToInt32(text.Substring(i,4),16));i+=4;}
                else b.Append(e);
            }
            i++;return b.ToString();
        };
        Dictionary<string,string> current=null;string key=null;
        while(i<text.Length) {
            char ch=text[i];
            if(ch=='{'){current=new Dictionary<string,string>(StringComparer.Ordinal);key=null;i++;}
            else if(ch=='}'){if(current!=null)list.Add(current);current=null;i++;}
            else if(ch=='"'){string s=readString();if(current==null)continue;if(key==null)key=s;else{current[key]=s;key=null;}}
            else i++;
        }
        return list;
    }
    void LoadPending() {
        violationsPending.Clear();
        try {
            if(!File.Exists(PendingPath))return;
            foreach(var o in ParseJson(File.ReadAllText(PendingPath,Encoding.UTF8))) {
                Func<string,string> get=delegate(string k){string s;return o.TryGetValue(k,out s)?s:"";};
                var v=new Violation{Class=get("class"),Name=get("name"),Code=get("code"),Type=get("type"),Degree=get("degree"),Action=get("action"),Note=get("note")};
                Int32.TryParse(get("id"),NumberStyles.Integer,CultureInfo.InvariantCulture,out v.Id);
                Int32.TryParse(get("number"),NumberStyles.Integer,CultureInfo.InvariantCulture,out v.Number);
                DateTime d;
                if(DateTime.TryParseExact(get("date")+" "+get("time"),"yyyy-MM-dd HH:mm",CultureInfo.InvariantCulture,DateTimeStyles.None,out d))v.When=d;
                string kind=get("kind");
                if(kind=="add" || kind=="update" || kind=="delete")violationsPending.Add(new ViolationOp{Kind=kind,Row=v});
            }
        } catch(Exception e) {
            // Never lose it: the unreadable file is kept under another name for the teacher.
            try{File.Copy(PendingPath,PendingPath+".unreadable-"+DateTime.Now.ToString("yyyyMMdd-HHmmss"),true);}catch{}
            Report("pending.json could not be read ("+e.Message+"); a copy was kept in the violations folder.");
        }
    }

    // ── Applying changes and saving ────────────────────────────────────────────────
    static void Apply(ViolationFile file,ViolationOp op) {
        if(op.Kind=="add") {
            int next=1;bool clash=false;
            foreach(Violation v in file.Rows){next=Math.Max(next,v.Id+1);if(v.Id==op.Row.Id)clash=true;}
            Violation row=op.Row.Copy();if(clash || row.Id<=0)row.Id=next; // a row typed in Excel took the number meanwhile
            op.Row.Id=row.Id;file.Rows.Add(row);
        } else {
            int index=file.Rows.FindIndex(delegate(Violation v){return v.Id==op.Row.Id;});
            if(index<0)return;
            if(op.Kind=="delete")file.Rows.RemoveAt(index);
            else {file.Rows[index].Action=op.Row.Action;file.Rows[index].Note=op.Row.Note;}
        }
    }
    void RebuildViolationView() {
        violationsView=violationsSaved.Copy();
        foreach(ViolationOp op in violationsPending)Apply(violationsView,op.Kind=="add"?new ViolationOp{Kind="add",Row=op.Row}:op);
        RefreshViolationPage();
    }
    // Writes everything that is waiting. The file is read again first, so what the teacher typed in Excel is kept.
    bool FlushViolations() {
        bool ok=true;
        try {
            Directory.CreateDirectory(ViolationFolder);
            ViolationFile file;
            if(File.Exists(ViolationPath))file=ReadViolationFile();
            else {file=new ViolationFile();file.Types.AddRange(StarterTypes());}
            bool newTypes=file.Types.Count==0 || SameTypes(file.Types,FirstStarterTypes());
            if(newTypes){file.Types.Clear();file.Types.AddRange(StarterTypes());}
            violationsSaved=file.Copy(); // what is in the file now, even if the save below cannot be done yet
            if(violationsPending.Count>0 || newTypes || !File.Exists(ViolationPath)) {
                foreach(ViolationOp op in violationsPending)Apply(file,op);
                WriteViolationFile(file);
                violationsPending.Clear();SavePending();
            }
            violationsSaved=file;violationsProblem=null;
        } catch(InvalidDataException e) {      // not a readable workbook: it is left as it is, and nothing waiting is lost
            ok=false;violationsProblem="violations.xlsx could not be read: "+e.Message;
        } catch(XmlException e) {
            ok=false;violationsProblem="violations.xlsx could not be read: "+e.Message;
        } catch(IOException) {                  // open in Excel
            ok=false;violationsProblem=null;
        } catch(UnauthorizedAccessException) {
            ok=false;violationsProblem=null;
        } catch(Exception e) {
            ok=false;violationsProblem="violations.xlsx could not be read or saved: "+e.Message;
        }
        if(ok)violationsRetry.Stop();else if(violationsPending.Count>0)violationsRetry.Start();
        RebuildViolationView();ShowViolationsWaiting();
        return ok;
    }
    void Commit(ViolationOp op) {
        violationsPending.Add(op);SavePending();
        FlushViolations();
    }
    void ShowViolationsWaiting() {
        int n=violationsPending.Count;
        if(n==0 && violationsProblem==null){violationsWaiting.Visible=false;return;}
        violationsWaiting.Text=n==0?"Violations file problem":(n==1?"1 violation":n+" violations")+" waiting to be saved";
        violationsWaiting.Tone=Red;violationsWaiting.Visible=true;
        tips.SetToolTip(violationsWaiting,violationsProblem??"violations.xlsx is open in Excel. Close it there; the helper saves again every 20 seconds. Nothing is lost.");
    }

    // ── Recording ──────────────────────────────────────────────────────────────────
    // Messages about violations go to the helper window only: no banner, no sound.
    void ViolationNote(string message,bool error){Report(message);if(error)status.ForeColor=Red;}
    static readonly Color ViolationRed=Color.FromArgb(255,107,107),ViolationAmber=Color.FromArgb(255,183,77),ViolationBlue=Color.FromArgb(96,165,250);
    void ViolationBanner(string heading,string name,string line,string context,Color color) {
        if(!violationBanners.Checked)return;
        try {
            HideAbilityStrip();
            if(pointBanner==null || pointBanner.IsDisposed)pointBanner=new PointBanner();
            pointBanner.PresentViolation(heading,name,line,context,color,bannerSeconds,BannerTarget(GetForegroundWindow()));
            violationSelectedUp=false;
        } catch(Exception e){HidePointBanner();Report("Violation banner unavailable: "+e.Message);}
    }
    // Only a violation banner is hidden: a point banner shown since then stays.
    ViolationIndicator violationIndicator;
    // The small "VIOLATION MODE" sign in the corner of the classroom screen, shown for as long as violation entry is on.
    void ShowViolationIndicator(string step,bool withCodes=false) {
        if(!violationBanners.Checked){HideViolationIndicator();return;}
        try {
            if(violationIndicator==null || violationIndicator.IsDisposed)violationIndicator=new ViolationIndicator();
            violationIndicator.Present(step,BannerTarget(GetForegroundWindow()),withCodes?violationsView.Types:null);
        } catch(Exception e){HideViolationIndicator();Report("Violation mode sign unavailable: "+e.Message);}
    }
    // At the code step: the typed code shown as chosen in the list on the classroom screen.
    void HighlightViolationCode(ViolationType chosen) {
        try {
            if(violationIndicator!=null && !violationIndicator.IsDisposed)
                violationIndicator.Highlight(chosen==null?null:chosen.Code,chosen==null?"Code, then +":"+ records it   ·   − cancels");
        } catch {}
    }
    void HideViolationIndicator(){try{if(violationIndicator!=null && !violationIndicator.IsDisposed)violationIndicator.Dismiss();}catch{}}
    // Only a banner from violation entry is hidden: a point banner shown since then stays.
    bool violationSelectedUp; // the SELECTED banner on screen was shown while typing the student in violation mode
    void HideViolationBanner() {
        try {
            if(pointBanner!=null && !pointBanner.IsDisposed && (pointBanner.ShowsViolation || (violationSelectedUp && pointBanner.Visible && pointBanner.Heading=="SELECTED")))pointBanner.Dismiss();
        } catch {}
        violationSelectedUp=false;
    }
    // While the student number is typed: the usual SELECTED banner, so the name can be checked before +.
    void ViolationSelectedBanner(string digits) {
        int id;string cls,name,problem;
        if(!violationBanners.Checked || !Int32.TryParse(digits,NumberStyles.None,CultureInfo.InvariantCulture,out id) || id<1 || id>MaxStudent){HideViolationBanner();return;}
        if(!ResolveStudent(id,out cls,out name,out problem)){HideViolationBanner();return;} // e.g. the first digit of 12; the message stays in the window
        try {
            HideAbilityStrip();
            if(pointBanner==null || pointBanner.IsDisposed)pointBanner=new PointBanner();
            pointBanner.Present(name,"",id.ToString(CultureInfo.InvariantCulture),"Violation   ·   + to confirm   ·   − cancels",ViolationAmber,bannerSeconds,BannerTarget(GetForegroundWindow()),true,false,"SELECTED");
            violationSelectedUp=true;
        } catch(Exception e){HideViolationBanner();Report("Selected banner unavailable: "+e.Message);}
    }
    bool ResolveStudent(int id,out string cls,out string name,out string problem) {
        cls="";name="";problem=null;
        if(book==null){problem="Connect the points workbook first, so the student's name can be found.";return false;}
        if(busy){problem="Excel is busy saving a point; press + again.";return false;}
        try {
            if(!(bool)excel.Ready){problem="Excel is busy (a cell may be in edit mode); press + again.";return false;}
            ClassRead data=ReadClass();cls=data.Class;int matches=0;
            for(int r=1;r<=60;r++){double n;if(Numeric(data.Cell(r,1),out n) && n==id){matches++;name=Convert.ToString(data.Cell(r,2));}}
            if(matches!=1 || String.IsNullOrWhiteSpace(name)){problem="There is no unique student #"+id+" in "+cls+".";return false;}
            name=name.Trim();return true;
        } catch(Exception e){problem="The student could not be read from Excel: "+e.Message;return false;}
    }
    ViolationType FindType(string code) {
        code=NormalCode(code);
        foreach(ViolationType t in violationsView.Types)if(t.Code==code)return t;
        return null;
    }
    bool RecordViolation(int id,ViolationType type) {
        string cls,name,problem;
        if(!ResolveStudent(id,out cls,out name,out problem)){ViolationNote("Violation not recorded: "+problem,true);return false;}
        int next=1;foreach(Violation v in violationsView.Rows)next=Math.Max(next,v.Id+1);
        DateTime now=DateTime.Now;now=new DateTime(now.Year,now.Month,now.Day,now.Hour,now.Minute,0); // the file keeps hours and minutes
        var row=new Violation{Id=next,When=now,Class=cls,Number=id,Name=name,Code=type.Code,Type=type.Name,Degree=type.Degree};
        var op=new ViolationOp{Kind="add",Row=row};
        Commit(op);
        lastViolationId=op.Row.Id;
        PlayCue("violation");
        ViolationBanner("VIOLATION",name,type.Name,"#"+id+"  ·  "+cls+(type.Degree==""?"":"  ·  "+type.Degree),ViolationRed);
        ViolationNote("VIOLATION RECORDED | "+cls+" | #"+id+" "+name+" | "+type.Name+(type.Degree==""?"":" ("+type.Degree+")")
            +(violationsPending.Count>0?" | waiting to be saved: violations.xlsx is open in Excel":""),false);
        return true;
    }
    void UndoLastViolation() {
        if(lastViolationId==0){ViolationNote("No violation has been recorded since the helper was started.",false);return;}
        Violation last=violationsView.Rows.Find(delegate(Violation v){return v.Id==lastViolationId;});
        lastViolationId=0;
        if(last==null){ViolationNote("The last violation is no longer in the record.",false);return;}
        RemoveViolation(last);
        PlayCue("violationremove");
        ViolationBanner("VIOLATION REMOVED",last.Name,last.Type,"Undo  ·  #"+last.Number+"  ·  "+last.Class,ViolationBlue);
        ViolationNote("VIOLATION UNDONE | "+last.Class+" | #"+last.Number+" "+last.Name+" | "+last.Type,false);
    }
    void RemoveViolation(Violation v) {
        if(v.Id==lastViolationId)lastViolationId=0;
        // Still waiting to be saved: it is simply dropped, with any later change to it. Otherwise its row is removed from the file.
        int waiting=violationsPending.FindIndex(delegate(ViolationOp op){return op.Kind=="add" && op.Row.Id==v.Id;});
        if(waiting>=0){violationsPending.RemoveAll(delegate(ViolationOp op){return op.Row.Id==v.Id;});SavePending();FlushViolations();}
        else Commit(new ViolationOp{Kind="delete",Row=v.Copy()});
    }
    // "Remove selected violation…" on the Violations page.
    void RemoveSelectedViolation() {
        DataGridViewRow row=violationGrid.CurrentRow;
        var v=row==null?null:row.Tag as Violation;
        if(v==null){ViolationNote("Select a violation in the record first.",false);return;}
        string text="Remove this violation from the record?\n\n"+v.Name+"   #"+v.Number+"   "+v.Class+"\n"+v.Type
            +"\n"+(v.When==DateTime.MinValue?"":v.When.ToString("yyyy-MM-dd  HH:mm",CultureInfo.InvariantCulture))+(v.Action==""?"":"\n"+v.Action);
        if(MessageBox.Show(this,text,"Remove violation",MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
        if(violationGrid.IsCurrentCellInEditMode)violationGrid.CancelEdit();
        RemoveViolation(v);
        PlayCue("violationremove");
        ViolationNote("VIOLATION REMOVED | "+v.Class+" | #"+v.Number+" "+v.Name+" | "+v.Type,false);
    }

    // ── Numpad: ". . ." then number, +, code, + ───────────────────────────────────
    int violationStep; // 0 off, 1 typing the student, 2 typing the code
    string violationDigits="";int violationStudent;string violationName="";
    DateTime lastDot=DateTime.MinValue;int dotCount;
    readonly Timer violationTimeout=new Timer();
    // Called for every "." on the numpad; three in a row, each within 1.5 s of the last, start violation mode.
    void CountViolationDot() {
        DateTime now=DateTime.UtcNow;
        dotCount=(now-lastDot).TotalSeconds<=1.5?dotCount+1:1;lastDot=now;
        if(dotCount>=3){dotCount=0;EnterViolationMode();}
    }
    void EnterViolationMode() {
        violationStep=1;violationDigits="";
        numpadBuffer="";numpadPendingId=0;numpadPreviewPending=false;
        slashTimer.Stop();slashCount=0;
        violationChip.Visible=true;violationChip.Text="VIOLATION: STUDENT";
        ShowViolationIndicator("Student number, then +");
        violationTimeout.Stop();violationTimeout.Start();
        ViolationNote("VIOLATION | Type the student number, then +.   (− cancels, * undoes the last violation)",false);
    }
    void LeaveViolationMode() {
        HideViolationBanner();HideViolationIndicator();
        violationStep=0;violationDigits="";violationChip.Visible=false;violationTimeout.Stop();dotCount=0;
    }
    void HandleViolationKey(Keys key) {
        violationTimeout.Stop();violationTimeout.Start();
        if(key>=Keys.NumPad0 && key<=Keys.NumPad9) {
            if(violationDigits.Length>=2)violationDigits="";
            violationDigits+=(char)('0'+(key-Keys.NumPad0));
            if(violationStep==1){ViolationNote("VIOLATION | Student "+violationDigits+" — press + to confirm.",false);ViolationSelectedBanner(violationDigits);}
            else {
                ViolationType chosen=FindType(violationDigits);
                ViolationNote("VIOLATION | #"+violationStudent+" "+violationName+" — code "+violationDigits+(chosen==null?" (no such code)":": "+chosen.Name)+" — press + to record.",false);
                HighlightViolationCode(chosen);
            }
            return;
        }
        if(key==Keys.Subtract){LeaveViolationMode();ViolationNote("Violation cancelled.",false);return;}
        if(key==Keys.Multiply){LeaveViolationMode();UndoLastViolation();return;}
        if(key==Keys.Decimal){violationDigits="";if(violationStep==1)HideViolationBanner();else HighlightViolationCode(null);ViolationNote("VIOLATION | Number cleared; type it again.",false);return;}
        if(key!=Keys.Add)return; // "/" does nothing in violation mode
        if(violationStep==1) {
            int id;
            if(violationDigits=="")id=(int)number.Value; // + alone: the student already selected
            else if(!Int32.TryParse(violationDigits,NumberStyles.None,CultureInfo.InvariantCulture,out id) || id<1 || id>MaxStudent){violationDigits="";ViolationNote("VIOLATION | Type a student number from 1 to "+MaxStudent+", then +.",true);return;}
            string cls,name,problem;
            if(!ResolveStudent(id,out cls,out name,out problem)){violationDigits="";HideViolationBanner();ViolationNote("VIOLATION | "+problem,true);return;}
            violationStep=2;violationStudent=id;violationName=name;violationDigits="";violationChip.Text="VIOLATION: CODE";
            ShowViolationIndicator("Code, then +",true);
            ViolationBanner("VIOLATION",name,"Type the code, then +","#"+id+"  ·  "+cls+"  ·  − cancels",ViolationAmber);
            var codes=new List<string>();foreach(ViolationType t in violationsView.Types)codes.Add(t.Code+" "+t.Name);
            ViolationNote("VIOLATION | #"+id+" "+name+" — type the code, then +.   "+String.Join("  ·  ",codes.ToArray()),false);
            return;
        }
        ViolationType type=FindType(violationDigits);
        if(type==null){violationDigits="";HighlightViolationCode(null);ViolationNote("VIOLATION | That code is not in the list; type the code again, then +.",true);return;}
        int student=violationStudent;
        LeaveViolationMode();
        RecordViolation(student,type);
    }

    // ── The Violations page ────────────────────────────────────────────────────────
    readonly Chip violationChip=new Chip();
    readonly ToggleSwitch violationBanners=new ToggleSwitch();
    readonly Chip violationsWaiting=new Chip();
    readonly NumericUpDown violationNumber=new NumericUpDown();
    readonly ComboBox violationTypeBox=new ComboBox();
    readonly ComboBox violationFilter=new ComboBox();
    readonly DataGridView violationGrid=new DataGridView();
    readonly ListBox violationAlerts=new ListBox();
    readonly ListBox violationTypeList=new ListBox();
    readonly NumericUpDown alertCount=new NumericUpDown(),alertDays=new NumericUpDown();
    readonly Label alertTitle=new Label();
    readonly List<List<Violation>> alertGroups=new List<List<Violation>>();
    bool violationFilling;

    void BuildViolationsPage(TableLayoutPanel page) {
        violationChip.Tone=Red;violationChip.Visible=false;violationChip.Anchor=AnchorStyles.Right;violationChip.Margin=new Padding(0,0,Theme.S(12),0);
        violationsWaiting.Visible=false;violationsWaiting.MaxWidth=300;violationsWaiting.Anchor=AnchorStyles.Right;violationsWaiting.Margin=Padding.Empty;
        violationTimeout.Interval=20000;
        violationTimeout.Tick+=delegate{if(violationStep>0){LeaveViolationMode();ViolationNote("Violation entry stopped after 20 seconds without a key.",false);}};
        violationsRetry.Interval=20000;
        violationsRetry.Tick+=delegate{if(violationsPending.Count>0)FlushViolations();else violationsRetry.Stop();};

        var record=Card(page);
        Heading(record,"Record a violation","Saved to its own file, never to the points workbook. No sound plays.");
        violationBanners.Text="Show violation banners on the classroom screen";violationBanners.Margin=new Padding(0,Theme.S(4),0,Theme.S(6));
        violationBanners.Checked=settings.GetBool("violation-banners",true);
        violationBanners.CheckedChanged+=delegate {
            try{settings.SetBool("violation-banners",violationBanners.Checked);}catch(Exception e){Report("This option was not saved: "+e.Message);}
            if(!violationBanners.Checked){HideViolationBanner();HideViolationIndicator();}
            else if(violationStep>0)ShowViolationIndicator(violationStep==1?"Student number, then +":"Code, then +",violationStep==2);
        };
        record.Controls.Add(violationBanners);
        var row=Flow();
        violationNumber.Minimum=1;violationNumber.Maximum=MaxStudent;violationNumber.Width=Theme.S(70);
        number.ValueChanged+=delegate{if(number.Value>=1 && number.Value<=MaxStudent)violationNumber.Value=number.Value;};
        Field(row,"Student",violationNumber);
        violationTypeBox.DropDownStyle=ComboBoxStyle.DropDownList;violationTypeBox.Width=Theme.S(330);violationTypeBox.RightToLeft=RightToLeft.Yes;
        Field(row,"Violation",violationTypeBox);
        row.Controls.Add(Button("Record",delegate{
            var type=violationTypeBox.SelectedItem as ViolationType;
            if(type==null){ViolationNote("Choose a violation first.",true);return;}
            RecordViolation((int)violationNumber.Value,type);
        },true));
        row.Controls.Add(Button("Undo last violation",delegate{UndoLastViolation();},false));
        record.Controls.Add(row);
        Note(record,"On the numpad remote: press . three times, then the student number and +, then the violation code and +. − cancels, * undoes the last violation, . clears what you typed. The step you are on shows in red at the top of this window and, with banners on, on the classroom screen. Entry stops by itself after 20 seconds without a key.");

        var alerts=Card(page);
        alertTitle.AutoSize=true;alertTitle.Font=Theme.Face(12.5f,true);alertTitle.ForeColor=Ink;alertTitle.Margin=new Padding(0,0,0,Theme.S(2));alertTitle.Text="Alerts";
        alerts.Controls.Add(alertTitle);
        var rule=Flow();
        alertCount.Minimum=2;alertCount.Maximum=20;alertCount.Width=Theme.S(56);alertCount.Value=settings.GetInt("violations-alert-count",3,2,20);
        alertDays.Minimum=1;alertDays.Maximum=120;alertDays.Width=Theme.S(64);alertDays.Value=settings.GetInt("violations-alert-days",14,1,120);
        Field(rule,"Suggest contacting the parent after",alertCount);
        Field(rule,"violations of the same type within",alertDays);
        rule.Controls.Add(new Label{Text="days",AutoSize=true,Margin=new Padding(0,Theme.S(9),0,0)});
        EventHandler saveRule=delegate {
            try{settings.Set("violations-alert-count",((int)alertCount.Value).ToString(CultureInfo.InvariantCulture));settings.Set("violations-alert-days",((int)alertDays.Value).ToString(CultureInfo.InvariantCulture));}
            catch(Exception e){Report("This option was not saved: "+e.Message);}
            RefreshAlerts();
        };
        alertCount.ValueChanged+=saveRule;alertDays.ValueChanged+=saveRule;
        alerts.Controls.Add(rule);
        violationAlerts.Dock=DockStyle.Top;violationAlerts.Height=Theme.S(96);violationAlerts.IntegralHeight=false;violationAlerts.BorderStyle=BorderStyle.FixedSingle;
        violationAlerts.BackColor=Theme.Well;violationAlerts.ForeColor=Ink;violationAlerts.Font=Theme.Face(10f,false);violationAlerts.Margin=new Padding(0,Theme.S(6),0,Theme.S(8));
        alerts.Controls.Add(violationAlerts);
        EmptyHint(violationAlerts,"No alerts. A student who reaches the number above is listed here.");
        var alertRow=Flow();
        alertRow.Controls.Add(Button("Mark selected: parent contacted",delegate{MarkContacted();},false));
        alerts.Controls.Add(alertRow);
        Note(alerts,"Only students for whom no action has been entered yet are listed. Marking sets the action to “"+ParentContact+"” on those violations.");

        var log=Card(page);
        Heading(log,"Record","Newest first. Choose an action and type a note after the lesson; changes are saved to violations.xlsx.");
        var filterRow=Flow();
        violationFilter.DropDownStyle=ComboBoxStyle.DropDownList;violationFilter.Width=Theme.S(200);
        violationFilter.Items.AddRange(new object[]{"The selected class","All classes"});violationFilter.SelectedIndex=0;
        violationFilter.SelectedIndexChanged+=delegate{RefreshViolationGrid();};
        Field(filterRow,"Show",violationFilter);
        filterRow.Controls.Add(Button("Reload from the file",delegate{FlushViolations();ViolationNote("Violations reloaded from violations.xlsx.",false);},false));
        filterRow.Controls.Add(Button("Open violations.xlsx",delegate{OpenViolationFile();},false));
        filterRow.Controls.Add(Button("Remove selected violation…",delegate{RemoveSelectedViolation();},false));
        log.Controls.Add(filterRow);
        BuildViolationGrid();
        log.Controls.Add(violationGrid);

        var types=Card(page);
        Heading(types,"Violation types and codes","Edit them in violations.xlsx, sheet الأنواع (code, violation, degree: بسيطة / متوسطة / جسيمة), then click Reload from the file.");
        violationTypeList.Dock=DockStyle.Top;violationTypeList.Height=Theme.S(130);violationTypeList.IntegralHeight=true; // whole lines onlyviolationTypeList.BorderStyle=BorderStyle.FixedSingle;
        violationTypeList.SelectionMode=SelectionMode.None;violationTypeList.BackColor=Theme.Well;violationTypeList.ForeColor=Ink;violationTypeList.Font=Theme.Face(10f,false);violationTypeList.RightToLeft=RightToLeft.Yes;
        violationTypeList.Margin=new Padding(0,Theme.S(6),0,Theme.S(4));
        types.Controls.Add(violationTypeList);

        LoadPending();
        FlushViolations(); // creates violations.xlsx with the starting types if it does not exist yet
        if(violationsPending.Count>0)ViolationNote((violationsPending.Count==1?"1 violation is":violationsPending.Count+" violations are")+" waiting to be saved; violations.xlsx is open in Excel.",false);
    }
    void OpenViolationFile() {
        try {
            if(!File.Exists(ViolationPath))FlushViolations();
            System.Diagnostics.Process.Start(ViolationPath);
            ViolationNote("While violations.xlsx is open in Excel, new violations wait and are saved once you close it.",false);
        } catch(Exception e){ViolationNote("violations.xlsx could not be opened: "+e.Message,true);}
    }
    void BuildViolationGrid() {
        DataGridView g=violationGrid;
        g.Dock=DockStyle.Top;g.Height=Theme.S(260);g.Margin=new Padding(0,Theme.S(8),0,Theme.S(4));
        g.BackgroundColor=Theme.Surface;g.BorderStyle=BorderStyle.FixedSingle;g.GridColor=Theme.Line;g.CellBorderStyle=DataGridViewCellBorderStyle.SingleHorizontal;
        g.RowHeadersVisible=false;g.AllowUserToAddRows=false;g.AllowUserToDeleteRows=false;g.AllowUserToResizeRows=false;g.AllowUserToOrderColumns=false;
        g.MultiSelect=false;g.SelectionMode=DataGridViewSelectionMode.CellSelect;g.EditMode=DataGridViewEditMode.EditOnEnter;g.RightToLeft=RightToLeft.Yes;
        g.EnableHeadersVisualStyles=false;g.ColumnHeadersBorderStyle=DataGridViewHeaderBorderStyle.None;
        g.ColumnHeadersHeightSizeMode=DataGridViewColumnHeadersHeightSizeMode.DisableResizing;g.ColumnHeadersHeight=Theme.S(30);
        g.ColumnHeadersDefaultCellStyle.BackColor=Theme.Soft;g.ColumnHeadersDefaultCellStyle.ForeColor=Ink;g.ColumnHeadersDefaultCellStyle.Font=Theme.Face(9.5f,true);
        g.ColumnHeadersDefaultCellStyle.SelectionBackColor=Theme.Soft;g.ColumnHeadersDefaultCellStyle.SelectionForeColor=Ink;
        g.DefaultCellStyle.Font=Theme.Face(9.5f,false);g.DefaultCellStyle.ForeColor=Ink;g.DefaultCellStyle.BackColor=Theme.Surface;
        g.DefaultCellStyle.SelectionBackColor=Theme.Mix(Green,Color.White,0.86);g.DefaultCellStyle.SelectionForeColor=Ink;
        g.RowTemplate.Height=Theme.S(28);
        string[] names={"date","time","class","number","name","type","degree"};
        string[] titles={"التاريخ","الوقت","الفصل","الرقم","الاسم","المخالفة","الدرجة"};
        int[] widths={84,46,46,40,0,0,58}; // 0: shares the free width
        for(int i=0;i<names.Length;i++) {
            var c=new DataGridViewTextBoxColumn{Name=names[i],HeaderText=titles[i],ReadOnly=true,SortMode=DataGridViewColumnSortMode.NotSortable};
            if(widths[i]>0)c.Width=Theme.S(widths[i]);else{c.AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill;c.MinimumWidth=Theme.S(90);c.FillWeight=names[i]=="type"?170:100;}
            g.Columns.Add(c);
        }
        var action=new DataGridViewComboBoxColumn{Name="action",HeaderText="الإجراء",Width=Theme.S(126),FlatStyle=FlatStyle.Flat,SortMode=DataGridViewColumnSortMode.NotSortable};
        action.Items.Add("");action.Items.AddRange(ViolationActions);
        g.Columns.Add(action);
        // The violation gets the most room; the note, usually empty, the least (its full text shows while editing).
        g.Columns.Add(new DataGridViewTextBoxColumn{Name="note",HeaderText="ملاحظة",AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill,FillWeight=60,MinimumWidth=Theme.S(56),SortMode=DataGridViewColumnSortMode.NotSortable});
        g.DataError+=delegate(object s,DataGridViewDataErrorEventArgs e){e.ThrowException=false;};
        // The action list in a row: the wheel does not change the action by accident either.
        g.EditingControlShowing+=delegate(object s,DataGridViewEditingControlShowingEventArgs e){
            var box=e.Control as ComboBox;
            if(box!=null){box.MouseWheel-=QuietWheel;box.MouseWheel+=QuietWheel;}
        };
        // A choice in the action list counts at once, without leaving the cell.
        g.CurrentCellDirtyStateChanged+=delegate{if(g.IsCurrentCellDirty && g.CurrentCell!=null && g.CurrentCell.OwningColumn.Name=="action")g.CommitEdit(DataGridViewDataErrorContexts.Commit);};
        g.CellValueChanged+=delegate(object s,DataGridViewCellEventArgs e) {
            if(violationFilling || e.RowIndex<0)return;
            string col=g.Columns[e.ColumnIndex].Name;if(col!="action" && col!="note")return;
            var v=g.Rows[e.RowIndex].Tag as Violation;if(v==null)return;
            var changed=v.Copy();
            changed.Action=Convert.ToString(g.Rows[e.RowIndex].Cells["action"].Value)??"";
            changed.Note=(Convert.ToString(g.Rows[e.RowIndex].Cells["note"].Value)??"").Replace('\t',' ').Replace('\r',' ').Replace('\n',' ').Trim();
            if(changed.Action==v.Action && changed.Note==v.Note)return;
            BeginInvoke((MethodInvoker)delegate{Commit(new ViolationOp{Kind="update",Row=changed});ViolationNote("Saved: "+changed.Name+" — "+changed.Type+(changed.Action==""?"":" — "+changed.Action),false);});
        };
    }
    void RefreshViolationPage() {
        if(violationTypeBox.IsDisposed)return;
        object selected=violationTypeBox.SelectedItem;string selectedCode=selected is ViolationType?((ViolationType)selected).Code:null;
        violationTypeBox.BeginUpdate();violationTypeBox.Items.Clear();violationTypeList.BeginUpdate();violationTypeList.Items.Clear();
        foreach(ViolationType t in violationsView.Types) {
            violationTypeBox.Items.Add(t);violationTypeList.Items.Add(t.Code+"   "+t.Name+(t.Degree==""?"":"   ("+t.Degree+")"));
            if(t.Code==selectedCode)violationTypeBox.SelectedItem=t;
        }
        if(violationTypeBox.SelectedIndex<0 && violationTypeBox.Items.Count>0)violationTypeBox.SelectedIndex=0;
        violationTypeBox.EndUpdate();violationTypeList.EndUpdate();
        RefreshViolationGrid();RefreshAlerts();
        if(violationStep==2)ShowViolationIndicator("Code, then +",true); // the list follows a reload of الأنواع
    }
    bool violationGridRetry;
    void RefreshViolationGrid() {
        if(IsDisposed || violationGrid.IsDisposed || violationGrid.IsCurrentCellInEditMode)return;
        var action=violationGrid.Columns["action"] as DataGridViewComboBoxColumn;
        if(action==null)return;
        violationFilling=true;
        try {
            violationGrid.Rows.Clear();
            bool all=violationFilter.SelectedIndex==1;string cls=classPicker.SelectedItem==null?"":Normal(classPicker.SelectedItem);
            var rows=new List<Violation>(violationsView.Rows);
            rows.Sort(delegate(Violation a,Violation b){int c=b.When.CompareTo(a.When);return c!=0?c:b.Id.CompareTo(a.Id);});
            foreach(Violation v in rows) {
                if(!all && cls!="" && Normal(v.Class)!=cls)continue;
                if(v.Action!="" && !action.Items.Contains(v.Action))action.Items.Add(v.Action); // an action typed in Excel
                int i=violationGrid.Rows.Add(v.When==DateTime.MinValue?"":v.When.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture),v.When==DateTime.MinValue?"":v.When.ToString("HH:mm",CultureInfo.InvariantCulture),
                    v.Class,v.Number>0?v.Number.ToString(CultureInfo.InvariantCulture):"",v.Name,v.Type,v.Degree,v.Action,v.Note);
                violationGrid.Rows[i].Tag=v;
            }
            violationGridRetry=false;
        } catch(InvalidOperationException) {
            // DataGridView cannot clear rows mid-focus/edit transition; retry once on the next UI tick.
            if(!violationGridRetry && !IsDisposed && IsHandleCreated) {
                violationGridRetry=true;
                try{BeginInvoke((MethodInvoker)delegate{violationGridRetry=false;RefreshViolationGrid();});}catch{}
            }
        } finally {violationFilling=false;}
    }
    // Groups of violations of one type by one student inside the period, with no action entered yet.
    void RefreshAlerts() {
        alertGroups.Clear();
        int need=(int)alertCount.Value;DateTime from=DateTime.Today.AddDays(-((int)alertDays.Value-1));
        var groups=new Dictionary<string,List<Violation>>(StringComparer.Ordinal);
        foreach(Violation v in violationsView.Rows) {
            if(v.When<from)continue;
            string key=Normal(v.Class)+"\u0001"+Normal(v.Name)+"\u0001"+(v.Code!=""?v.Code:Normal(v.Type));
            List<Violation> list;if(!groups.TryGetValue(key,out list)){list=new List<Violation>();groups[key]=list;}
            list.Add(v);
        }
        foreach(List<Violation> list in groups.Values) {
            if(list.Count<need)continue;
            bool acted=false;foreach(Violation v in list)if(v.Action!="")acted=true;
            if(!acted)alertGroups.Add(list);
        }
        alertGroups.Sort(delegate(List<Violation> a,List<Violation> b){return b.Count.CompareTo(a.Count);});
        violationAlerts.BeginUpdate();violationAlerts.Items.Clear();
        foreach(List<Violation> list in alertGroups) {
            DateTime last=DateTime.MinValue;foreach(Violation v in list)if(v.When>last)last=v.When;
            Violation f=list[0];
            violationAlerts.Items.Add(Bidi(f.Class+"   #"+f.Number+" "+f.Name+"   —   "+f.Type+" × "+list.Count+"   (last "+last.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)+")   →   "+ParentContact));
        }
        violationAlerts.EndUpdate();
        ShowEmptyHint(violationAlerts);
        alertTitle.Text=alertGroups.Count==0?"Alerts — none":"Alerts — "+alertGroups.Count;
        alertTitle.ForeColor=alertGroups.Count==0?Ink:Red;
    }
    void MarkContacted() {
        int index=violationAlerts.SelectedIndex;
        if(index<0 || index>=alertGroups.Count){ViolationNote("Select a student in the alert list first.",false);return;}
        List<Violation> list=alertGroups[index];
        foreach(Violation v in list) {
            if(v.Action!="")continue;
            var changed=v.Copy();changed.Action=ParentContact;
            violationsPending.Add(new ViolationOp{Kind="update",Row=changed});
        }
        SavePending();FlushViolations();
        ViolationNote("Marked “"+ParentContact+"”: "+list[0].Name+" — "+list[0].Type,false);
    }
}

// Sign in the bottom-right corner of the classroom screen while violation entry is on. While the student number is
// typed it is a small pill; at the code step it grows upwards into the list of violation types (from الأنواع, so it
// follows any type added, removed or renamed there), each code in a ring coloured by its degree. Like the banners it
// never takes focus and lets clicks through; it stays on top of a slideshow by asking again every second.
public sealed class ViolationIndicator : Form {
    [DllImport("user32.dll",SetLastError=true)] static extern bool SetWindowPos(IntPtr window,IntPtr after,int x,int y,int width,int height,uint flags);
    readonly Timer pulse=new Timer();
    readonly System.Diagnostics.Stopwatch clock=new System.Diagnostics.Stopwatch();
    string step="";int lastTop;
    List<ViolationType> types; // null: the small pill
    float designHeight=64;
    const float DesignWidth=360,Head=64,Row=34;
    static readonly Color Accent=Color.FromArgb(255,107,107);
    public ViolationIndicator() {
        FormBorderStyle=FormBorderStyle.None;ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;
        AutoScaleMode=AutoScaleMode.None;BackColor=Color.FromArgb(10,21,36);DoubleBuffered=true;
        Opacity=0;TopMost=true;
        pulse.Interval=50;
        pulse.Tick+=delegate {
            try {
                long ms=clock.ElapsedMilliseconds;
                if(Opacity<0.96)Opacity=Math.Min(0.96,ms/180.0*0.96);
                Invalidate(new Rectangle(0,0,ClientSize.Width,(int)(Head*ClientSize.Width/DesignWidth))); // only the dot moves
                if(ms/1000!=lastTop){lastTop=(int)(ms/1000);SetWindowPos(Handle,new IntPtr(-1),0,0,0,0,0x0001|0x0002|0x0010);} // stay on top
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
    // list: the violation types to show (code step), or null for the small pill (student step).
    public void Present(string stepText,Screen screen,List<ViolationType> list=null) {
        step=stepText??"";
        if(types==null || list==null)highlight=null; // a new list starts with nothing chosen; a reloaded one keeps the choice
        types=list==null || list.Count==0?null:new List<ViolationType>(list);
        Rectangle area=screen.Bounds;
        int width,height;
        if(types==null) {
            designHeight=64;
            width=Math.Max(220,Math.Min(340,(int)(area.Width*0.15)));height=(int)(width*64.0/300.0);
        } else {
            designHeight=Head+10+types.Count*Row+12;
            float k=Math.Max(240,Math.Min(460,area.Width*0.19f))/DesignWidth;
            float tallest=(area.Height-36)*0.85f;                 // a long list shrinks to fit the screen
            if(designHeight*k>tallest)k=tallest/designHeight;
            width=(int)(DesignWidth*k);height=(int)(designHeight*k);
        }
        var bounds=new Rectangle(area.Right-18-width,area.Bottom-18-height,width,height);
        if(Bounds!=bounds || Region==null) {
            Bounds=bounds;
            float radius=types==null?height/2f:22*width/DesignWidth;
            using(var shape=PointBanner.Rounded(new RectangleF(0,0,width,height),radius)){Region old=Region;Region=new Region(shape);if(old!=null)old.Dispose();}
        }
        if(!Visible){Opacity=0;clock.Restart();lastTop=-1;Show();}
        if(!SetWindowPos(Handle,new IntPtr(-1),Left,Top,Width,Height,0x0010|0x0040)){Hide();throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());}
        pulse.Start();Invalidate();
    }
    public void Dismiss(){pulse.Stop();clock.Reset();Hide();}
    string highlight; // the code typed so far, shown as chosen in the list
    public string Highlighted{get{return highlight;}}
    public void Highlight(string code,string stepText) {
        highlight=code;if(stepText!=null)step=stepText;
        if(Visible)Invalidate();
    }
    static Color DegreeColor(string degree) {
        return degree=="جسيمة"?Color.FromArgb(255,107,107):degree=="متوسطة"?Color.FromArgb(255,170,80):Color.FromArgb(255,214,120);
    }
    protected override void OnPaint(PaintEventArgs e) {
        base.OnPaint(e);Graphics g=e.Graphics;
        float designWidth=types==null?300:DesignWidth;
        float scale=ClientSize.Width/designWidth;
        var state=g.Save();g.ScaleTransform(scale,scale);g.SmoothingMode=SmoothingMode.AntiAlias;
        using(var fill=new LinearGradientBrush(new RectangleF(0,-1,designWidth,designHeight+2),Color.FromArgb(40,22,32),Color.FromArgb(12,16,30),90f))g.FillRectangle(fill,0,0,designWidth,designHeight);
        using(var shape=PointBanner.Rounded(new RectangleF(2,2,designWidth-4,designHeight-4),types==null?30:22))using(var pen=new Pen(Accent,2.5f))g.DrawPath(pen,shape);
        // A recording-style dot that breathes once a second.
        double t=(clock.ElapsedMilliseconds%1200)/1200.0;float glow=(float)(0.5+0.5*Math.Cos(t*2*Math.PI));
        using(var halo=new SolidBrush(Color.FromArgb((int)(40+70*glow),Accent)))g.FillEllipse(halo,14,14,36,36);
        using(var dot=new SolidBrush(Color.FromArgb((int)(170+85*glow),Accent)))g.FillEllipse(dot,22,22,20,20);
        if(types!=null) {
            using(var line=new Pen(Color.FromArgb(60,Accent),1))g.DrawLine(line,18,Head+2,designWidth-18,Head+2);
            for(int i=0;i<types.Count;i++) {
                float y=Head+12+i*Row;Color c=DegreeColor(types[i].Degree);
                bool chosen=types[i].Code==highlight;
                if(chosen) {
                    using(var row=PointBanner.Rounded(new RectangleF(10,y-2,designWidth-20,Row-1),9)) {
                        using(var fill=new SolidBrush(Color.FromArgb(70,c)))g.FillPath(fill,row);
                        using(var edge=new Pen(c,2))g.DrawPath(edge,row);
                    }
                }
                using(var b=new SolidBrush(chosen?c:Color.FromArgb(40,c)))g.FillEllipse(b,designWidth-46,y+2,26,26);
                using(var p=new Pen(c,1.5f))g.DrawEllipse(p,designWidth-46,y+2,26,26);
            }
        }
        g.Restore(state);
        PointBanner.Draw(g,"VIOLATION MODE",16,Color.FromArgb(255,214,214),new RectangleF(62,7,designWidth-76,28),scale,false,TextFormatFlags.Left);
        PointBanner.Draw(g,step,12f,Color.FromArgb(170,190,210),new RectangleF(62,35,designWidth-76,22),scale,false,TextFormatFlags.Left);
        if(types==null)return;
        for(int i=0;i<types.Count;i++) {
            float y=Head+12+i*Row;
            bool chosen=types[i].Code==highlight;
            PointBanner.Draw(g,types[i].Code,types[i].Code.Length>2?10:13,chosen?Color.FromArgb(40,16,16):Color.White,new RectangleF(designWidth-46,y+2,26,26),scale,false);
            PointBanner.Draw(g,types[i].Name,chosen?14:13,chosen?Color.White:(highlight!=null?Color.FromArgb(150,165,182):Color.FromArgb(232,238,246)),new RectangleF(18,y,designWidth-74,30),scale,false,TextFormatFlags.Right|TextFormatFlags.RightToLeft);
        }
    }
    protected override void Dispose(bool disposing){if(disposing){pulse.Dispose();}base.Dispose(disposing);}
}
}
