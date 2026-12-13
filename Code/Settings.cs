namespace ClassroomScan {
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

// Options added in version 18 are kept as key/value lines in Data\settings.tsv.
// The older files (notifications.txt, sounds.tsv, numpad.txt, random-recent.tsv, cards.tsv) are unchanged.
public sealed class HelperSettings {
    readonly string path;
    readonly Dictionary<string,string> values=new Dictionary<string,string>(StringComparer.Ordinal);
    public string LoadWarning {get;private set;}
    public HelperSettings(string dataFolder) {
        path=Path.Combine(dataFolder,"settings.tsv");
        if(!File.Exists(path))return;
        try {
            string[] lines=File.ReadAllLines(path,Encoding.UTF8);
            if(lines.Length==0 || lines[0]!="classroom-settings-v1")throw new Exception("Unrecognized options file.");
            for(int i=1;i<lines.Length;i++) {
                int tab=lines[i].IndexOf('\t');
                if(tab>0)values[lines[i].Substring(0,tab)]=lines[i].Substring(tab+1);
            }
        } catch {values.Clear();LoadWarning="Saved options (settings.tsv) could not be read; the defaults are being used.";}
    }
    public string Get(string key,string fallback) {string value;return values.TryGetValue(key,out value)?value:fallback;}
    public bool GetBool(string key,bool fallback) {string value=Get(key,"");return value=="1"?true:value=="0"?false:fallback;}
    public void SetBool(string key,bool value) {Set(key,value?"1":"0");}
    public int GetInt(string key,int fallback,int min,int max) {
        int value;
        return Int32.TryParse(Get(key,""),System.Globalization.NumberStyles.None,System.Globalization.CultureInfo.InvariantCulture,out value) && value>=min && value<=max?value:fallback;
    }
    // Saves at once. If the file cannot be written the previous value is kept and the error is thrown.
    public void Set(string key,string value) {
        value=(value??"").Replace("\r"," ").Replace("\n"," ");
        string previous;bool existed=values.TryGetValue(key,out previous);
        if(existed && previous==value)return;
        values[key]=value;
        string temp=path+".tmp";
        try {
            var lines=new List<string>();lines.Add("classroom-settings-v1");
            foreach(var pair in values)lines.Add(pair.Key+"\t"+pair.Value);
            File.WriteAllLines(temp,lines.ToArray(),new UTF8Encoding(true));
            if(File.Exists(path))File.Replace(temp,path,null);else File.Move(temp,path);
        } catch {
            if(existed)values[key]=previous;else values.Remove(key);
            throw;
        } finally {try{if(File.Exists(temp))File.Delete(temp);}catch{}}
    }
}
}
