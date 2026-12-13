namespace ClassroomScan {
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Windows.Forms;

// Random pick that skips the most recently picked students (default 6; 0 = fully random).
// Version 18 adds "fewest points first".
// Recent picks are kept per class in Data\random-recent.tsv, so they carry over between lessons.
// Students are tracked by name, so renumbering the list does not change who was picked recently.
public partial class ScanForm {
    readonly NumericUpDown recentCount=new NumericUpDown();
    readonly ToggleSwitch fewestFirst=new ToggleSwitch();
    readonly Dictionary<string,List<string>> recentPicks=new Dictionary<string,List<string>>(StringComparer.Ordinal); // newest last
    bool recentLoading;
    string RecentPath {get{return Path.Combine(dataFolder,"random-recent.tsv");}}

    void BuildRecentControls(TableLayoutPanel parent) {
        recentCount.Minimum=0;recentCount.Maximum=MaxStudent-1;recentCount.Width=Theme.S(70);
        LoadRecent();
        var row=Flow();
        row.Margin=new Padding(0,Theme.S(6),0,0);
        Field(row,"Don't repeat the last",recentCount);
        recentCount.Margin=new Padding(0,Theme.S(6),Theme.S(8),Theme.S(4));
        row.Controls.Add(new Label{Text="students picked (0 = fully random)",AutoSize=true,Margin=new Padding(0,Theme.S(9),0,0)});
        recentCount.ValueChanged+=delegate {
            if(recentLoading)return;
            SaveRecent();
            Report(recentCount.Value==0?"Random pick is fully random: repeats are possible.":"Random pick will not repeat the last "+recentCount.Value+" students picked.");
        };
        parent.Controls.Add(row);
        // Fewest points first: gives everyone a turn before anyone gets a second one.
        fewestFirst.Text="Fewest points first";fewestFirst.Margin=new Padding(0,Theme.S(8),0,0);
        fewestFirst.Checked=settings.GetBool("pick-fewest",false);
        fewestFirst.CheckedChanged+=delegate {
            try {settings.SetBool("pick-fewest",fewestFirst.Checked);}
            catch(Exception e) {Report("This option was not saved: "+e.Message);}
            Report(fewestFirst.Checked?"Random pick now chooses among the students with the fewest points for the selected week.":"Random pick chooses among the whole class again.");
        };
        parent.Controls.Add(fewestFirst);
        Note(parent,"Students with the fewest points this week go first, so everyone gets a turn before anyone gets a second one.");
    }
    void LoadRecent() {
        recentLoading=true;
        recentCount.Value=6; // default
        try {
            if(!File.Exists(RecentPath))return;
            string[] lines=File.ReadAllLines(RecentPath,Encoding.UTF8);
            int n;
            if(lines.Length<2 || lines[0]!="classroom-recent-v1" || !lines[1].StartsWith("skip\t",StringComparison.Ordinal) ||
               !Int32.TryParse(lines[1].Substring(5),out n) || n<0 || n>recentCount.Maximum)throw new Exception();
            recentCount.Value=n;
            for(int i=2;i<lines.Length;i++) {
                string[] p=lines[i].Split('\t');
                if(p.Length<1 || p[0]=="")continue;
                var list=new List<string>();
                for(int j=1;j<p.Length;j++)if(p[j]!="")list.Add(p[j]);
                recentPicks[p[0]]=list;
            }
        } catch {recentPicks.Clear();bannerWarning=bannerWarning??"Recent random picks could not be read; they start empty.";}
        finally {recentLoading=false;}
    }
    void SaveRecent() {
        string path=RecentPath,temp=path+".tmp";
        try {
            var lines=new List<string>{"classroom-recent-v1","skip\t"+recentCount.Value};
            foreach(var pair in recentPicks)lines.Add(pair.Key+"\t"+String.Join("\t",pair.Value.ToArray()));
            File.WriteAllLines(temp,lines.ToArray(),new UTF8Encoding(true));
            if(File.Exists(path))File.Replace(temp,path,null);else File.Move(temp,path);
        } catch(Exception e) {Report("Recent random picks could not be saved: "+e.Message);}
        finally {try{if(File.Exists(temp))File.Delete(temp);}catch{}}
    }
    // Returns the index in eligible of the student to pick, and a short note for the Activity log.
    int PickIndex(string cls,List<int> eligible,Dictionary<int,string> names,Dictionary<int,double> points,out string note) {
        List<string> recent;
        if(!recentPicks.TryGetValue(cls,out recent)){recent=new List<string>();recentPicks[cls]=recent;}
        // Skip the last N students still in this class, but always leave at least one to pick from.
        int skip=Math.Min((int)recentCount.Value,eligible.Count-1);
        var inClass=new HashSet<string>(StringComparer.Ordinal);
        foreach(int id in eligible)inClass.Add(Normal(names[id]));
        var skipped=new HashSet<string>(StringComparer.Ordinal);
        for(int i=recent.Count-1;i>=0 && skipped.Count<skip;i--)if(inClass.Contains(recent[i]))skipped.Add(recent[i]);
        var candidates=eligible.FindAll(id=>!skipped.Contains(Normal(names[id])));
        if(candidates.Count==0)candidates=eligible;
        // Optional: among those, keep only the students with the fewest points (below zero counts as zero).
        // The recent-pick rule above still applies, so the same quiet student is not picked again and again.
        bool fewest=fewestFirst.Checked;
        if(fewest) {
            double least=Double.MaxValue;
            foreach(int id in candidates)least=Math.Min(least,Math.Max(0,points[id]));
            double limit=least;
            candidates=candidates.FindAll(id=>Math.Max(0,points[id])<=limit);
        }
        int chosen=candidates[studentRandom.Next(candidates.Count)];
        string key=Normal(names[chosen]);
        recent.Remove(key);recent.Add(key);
        while(recent.Count>MaxStudent)recent.RemoveAt(0);
        SaveRecent(); // history is kept even at 0, so raising the number later takes effect at once
        note=skip>0?"skipped the last "+skipped.Count+" picked":"";
        if(fewest)note+=(note==""?"":", ")+"fewest points first ("+candidates.Count+" in the draw)";
        return eligible.IndexOf(chosen);
    }
}
}
