namespace ClassroomScan {
using System;
using System.Collections.Generic;

// One read of the class chosen on the leaderboard, used by the random pick and the rank-change displays.
// Everything here only reads Excel; points are still written by ChangePoints and Undo alone.
public partial class ScanForm {
    sealed class Student {
        public int Id,Row;
        public string Name;
        public double Week,Total;
    }
    // One read of what the leaderboard has selected and of that class's sheet. Scoring, the preview, the
    // random pick, the rank displays and the leaderboard all look at these same cells, so an action reads
    // them once and hands the result to each display instead of every display asking Excel again.
    sealed class ClassRead {
        public string Class;     // leaderboard B4, as text
        public object RawWeek;   // leaderboard F4, as stored
        public object[,] Cells;  // class sheet A9:X69: row 1 is header row 9, rows 2-61 are student rows 10-69; columns 1-24 are A-X
        public object Header(int week){return Cells[1,week+4];}                     // week 1-20, i.e. E9:X9
        public object Cell(int student,int column){return Cells[student+1,column];} // student row 1-60, column 1 = A
    }
    // A read made a moment ago by the action in progress. While it is set, the preview uses it instead of
    // asking Excel again; the action that set it clears it before it returns.
    ClassRead recent;
    // sheet.Range[address], asked for through reflection. Written as sheet.Range["B4"] on a dynamic object, the
    // call depends on how the compiler encodes it: the compiler that builds the .exe produced "Error while
    // invoking Range" where the one used by Start.cmd worked. This form is the same from every compiler.
    static dynamic RangeOf(object sheet,string address) {
        return sheet.GetType().InvokeMember("Range",System.Reflection.BindingFlags.GetProperty|System.Reflection.BindingFlags.InvokeMethod,null,sheet,new object[]{address},System.Globalization.CultureInfo.InvariantCulture);
    }
    // Leaderboard B4 (class) and F4 (week) in one round trip.
    static void ReadChoice(dynamic board,out object cls,out object week) {
        object[,] row=(object[,])RangeOf((object)board,"B4:F4").Value2;
        cls=row[1,1];week=row[1,5];
    }
    ClassRead ReadSheet(string cls,object rawWeek) {
        dynamic sheet=book.Worksheets[cls];
        return new ClassRead{Class=cls,RawWeek=rawWeek,Cells=(object[,])RangeOf((object)sheet,"A9:X69").Value2};
    }
    ClassRead ReadClass() {
        dynamic board=book.Worksheets[BoardSheet];
        object rawClass,rawWeek;ReadChoice(board,out rawClass,out rawWeek);
        string cls=Convert.ToString(rawClass);
        if(String.IsNullOrWhiteSpace(cls))throw new Exception("Choose a class in leaderboard B4.");
        return ReadSheet(cls,rawWeek);
    }
    sealed class Roster {
        public ClassRead Source; // the read this roster was built from
        public string Class="",Week="";
        public int WeekColumn; // sheet column (5-24) of the week selected in the leaderboard; 0 = whole term
        public int Skipped;    // named rows without a usable, unique number
        public readonly List<Student> Students=new List<Student>();
        public double Points(Student s){return WeekColumn>0?s.Week:s.Total;}
    }

    // Numbers, names and all 20 weeks of the class sheet chosen in leaderboard B4.
    // Uses the same rules as scoring: a student needs a name and a unique whole number from 1 to 60.
    // data: a read already made by the action in progress; without one the sheet is read here.
    Roster ReadRoster(ClassRead data=null) {
        if(data==null)data=ReadClass();
        var roster=new Roster{Source=data,Class=data.Class,Week=Normal(data.RawWeek)};
        int matches=0;
        for(int c=1;c<=20;c++)if(roster.Week!="" && Normal(data.Header(c))==roster.Week){roster.WeekColumn=c+4;matches++;}
        if(matches!=1)roster.WeekColumn=0;
        var ids=new int[61];var counts=new int[MaxStudent+1];
        for(int r=1;r<=60;r++) {
            double n;
            if(Numeric(data.Cell(r,1),out n) && n>=1 && n<=MaxStudent && n==Math.Truncate(n)){ids[r]=(int)n;counts[(int)n]++;}
        }
        for(int r=1;r<=60;r++) {
            string name=Convert.ToString(data.Cell(r,2));
            if(String.IsNullOrWhiteSpace(name))continue;
            if(ids[r]==0 || counts[ids[r]]!=1){roster.Skipped++;continue;}
            var student=new Student{Id=ids[r],Row=r+9,Name=name};
            for(int c=5;c<=24;c++) {
                double v;
                if(!Numeric(data.Cell(r,c),out v))continue;
                student.Total+=v;if(c==roster.WeekColumn)student.Week=v;
            }
            roster.Students.Add(student);
        }
        return roster;
    }

    // A point that has just lifted a student into the class top five for the selected week.
    sealed class RankRise {
        public string Badge,Class,Period,Student;
        public double Previous,Next;
        public List<KeyValuePair<string,double>> Others; // every other student's points, in sheet order
    }
    // Read once after a confirmed save; null when the point did not lift the student's rank.
    // Never throws: it runs after the save is confirmed and must not disturb the score.
    RankRise ReadRankRise(string cls,int id,double previous,double next,ClassRead data=null) {
        try {
            if(next<=previous)return null;
            Roster roster=ReadRoster(data);
            if(roster.Class!=cls || roster.WeekColumn==0)return null;
            var others=new List<KeyValuePair<string,double>>();Student mover=null;
            foreach(Student s in roster.Students) {
                if(s.Id==id){mover=s;continue;}
                others.Add(new KeyValuePair<string,double>(s.Name,s.Week));
            }
            if(mover==null || mover.Week!=next)return null;
            var points=new double[others.Count];
            for(int i=0;i<others.Count;i++)points[i]=others[i].Value;
            string badge=ScoringRules.RankBadge(points,previous,next);
            if(badge==null)return null;
            return new RankRise{Badge=badge,Class=cls,Period=roster.Week,Student=mover.Name,Previous=previous,Next=next,Others=others};
        } catch {return null;}
    }
}
}
