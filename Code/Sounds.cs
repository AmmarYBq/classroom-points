namespace ClassroomScan {
using System;
using System.IO;
using System.Text;
using System.Collections.Generic;
using System.Media;
using System.Drawing;
using System.Windows.Forms;

// Audio errors never propagate into Excel's save/verification transaction.
public partial class ScanForm {
    ClassroomSounds sounds;
    readonly Dictionary<string,Label> soundLabels=new Dictionary<string,Label>();
    void PlayCue(string key) {
        try { sounds.Play(key); }
        catch(Exception e) { try { history.AppendText("Audio unavailable: "+e.Message+Environment.NewLine); } catch {} }
    }
    void BuildSoundSettings(TableLayoutPanel page) {
        var intro=Card(page);
        Heading(intro,"Make it sound like your classroom","Choose a separate sound for each action. Changes are saved automatically.");
        var top=Flow();
        var mute=Switch("Mute all sounds",sounds.Muted);
        mute.CheckedChanged+=delegate {
            if(mute.Checked==sounds.Muted)return;
            try { sounds.SetMuted(mute.Checked); }
            catch(Exception e) { mute.Checked=sounds.Muted;Report("Sound setting was not saved: "+e.Message); }
        };
        top.Controls.Add(mute);
        var stop=Button("Stop sound",delegate{sounds.Stop();},false);stop.Margin=new Padding(Theme.S(6),Theme.S(4),0,Theme.S(4));top.Controls.Add(stop);
        intro.Controls.Add(top);
        Note(intro,"Use PCM WAV files, up to 30 seconds and 10 MB. Short clips work best. Convert MP3 or M4A to PCM WAV first; renaming the extension is not enough.");
        Note(intro,"Preview only plays audio; it does not change points. The newest sound replaces the previous sound. Mute also applies to previews.");

        // One row per action: what it is and its current sound on the left, the four choices on the right.
        var list=Card(page);
        var grid=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=5,Margin=Padding.Empty};
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        for(int c=0;c<4;c++)grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        string[] titles={"Add a point","Deduct a point","Undo a change","Error / failed action","Random pick — spinning tick","Random pick — reveal","Leaderboard appears","Ability won","Ability used","Violation recorded","Violation removed"};
        for(int i=0;i<ClassroomSounds.Keys.Length;i++) {
            string key=ClassroomSounds.Keys[i];
            int line=i*2;
            if(i>0) {
                var rule=new Panel{Height=1,Dock=DockStyle.Top,BackColor=Theme.Line,Margin=new Padding(0,Theme.S(8),0,Theme.S(8))};
                grid.Controls.Add(rule,0,line-1);grid.SetColumnSpan(rule,5);
            }
            var name=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=2,Height=Theme.S(42),Margin=Padding.Empty};
            name.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            name.RowStyles.Add(new RowStyle(SizeType.Percent,50));name.RowStyles.Add(new RowStyle(SizeType.Percent,50));
            name.Controls.Add(new Label{Text=titles[i],Dock=DockStyle.Fill,TextAlign=ContentAlignment.BottomLeft,AutoEllipsis=true,Font=Theme.Face(10.5f,true),ForeColor=Ink,Margin=Padding.Empty},0,0);
            var label=new Label{Text=sounds.Description(key),Dock=DockStyle.Fill,TextAlign=ContentAlignment.TopLeft,AutoEllipsis=true,ForeColor=Muted,Font=Theme.Face(9f,false),Margin=Padding.Empty};
            soundLabels.Add(key,label);name.Controls.Add(label,0,1);
            grid.Controls.Add(name,0,line);
            Control[] choices={Button("Choose WAV…",delegate{ChooseSound(key);},false),Button("Preview",delegate{PlayCue(key);},false),
                              Button("Default",delegate{SetSoundMode(key,"default");},false),Button("Mute",delegate{SetSoundMode(key,"mute");},false)};
            for(int c=0;c<choices.Length;c++) {
                choices[c].Anchor=AnchorStyles.None;choices[c].Margin=new Padding(Theme.S(8),Theme.S(3),0,Theme.S(3));
                grid.Controls.Add(choices[c],c+1,line);
            }
        }
        list.Controls.Add(grid);
        var footer=Card(page);
        Heading(footer,"Good to know",null);
        Note(footer,"Your clips and settings are saved in the Data folder beside Start.cmd. Keep that folder when updating or moving the program. Add, Deduct and Undo sounds play only after Excel confirms the saved change.");
    }
    void ChooseSound(string key) {
        using(var picker=new OpenFileDialog{Title="Choose a sound",Filter="WAV audio (*.wav)|*.wav",CheckFileExists=true,Multiselect=false,RestoreDirectory=true}) {
            if(picker.ShowDialog(this)!=DialogResult.OK)return;
            try { sounds.Import(key,picker.FileName);soundLabels[key].Text=sounds.Description(key);Report("Sound saved. Use Preview to listen."); }
            catch(Exception e) { Report("Sound was not changed: "+e.Message);MessageBox.Show(this,e.Message,"Cannot use this sound",MessageBoxButtons.OK,MessageBoxIcon.Warning); }
        }
    }
    void SetSoundMode(string key,string mode) {
        try { sounds.SetMode(key,mode);soundLabels[key].Text=sounds.Description(key); }
        catch(Exception e) { Report("Sound setting was not saved: "+e.Message); }
    }
}

public sealed class ClassroomSounds : IDisposable {
    public static readonly string[] Keys={"add","deduct","undo","error","tick","pick","board","ability","abilityuse","violation","violationremove"};
    readonly string directory,settingsPath;
    readonly Dictionary<string,Cue> cues=new Dictionary<string,Cue>();
    readonly Dictionary<string,SoundPlayer> defaults=new Dictionary<string,SoundPlayer>();
    SoundPlayer active; // used only while holding playLock
    // Starting a sound can hold the caller for a long time on some Windows sound drivers, mostly when it has to
    // stop a sound that is still playing (more than a second has been measured). So sounds are started and
    // stopped on their own background thread: the program asks for a sound and carries on at once.
    // If several are asked for before the thread gets to them, only the newest is played, as before.
    readonly object playLock=new object(),requestLock=new object();
    readonly System.Threading.AutoResetEvent wake=new System.Threading.AutoResetEvent(false);
    readonly System.Threading.Thread worker;
    SoundPlayer requested;bool stopRequested,closing;
    public bool Muted {get;private set;}
    public string LoadWarning {get;private set;}
    sealed class Cue { public string Mode="default",File="",Name=""; public SoundPlayer Player; }
    public ClassroomSounds(string dataFolder) {
        directory=Path.Combine(dataFolder,"sounds");settingsPath=Path.Combine(dataFolder,"sounds.tsv");
        foreach(string key in Keys) { cues[key]=new Cue();defaults[key]=Player(Tone(key)); }
        worker=new System.Threading.Thread(Work){IsBackground=true,Name="Classroom sounds"};
        worker.Start();
        if(!File.Exists(settingsPath))return;
        try {
            string[] lines=File.ReadAllLines(settingsPath,Encoding.UTF8);
            if(lines.Length==0 || lines[0]!="classroom-sounds-v1")throw new Exception("Unrecognized sound settings.");
            foreach(string line in lines) {
                string[] p=line.Split('\t');
                if(p.Length==2 && p[0]=="muted") {Muted=p[1]=="1";continue;}
                if(p.Length!=4 || !cues.ContainsKey(p[0]))continue;
                try {
                    var cue=new Cue{Mode=p[1],File=p[2],Name=Encoding.UTF8.GetString(Convert.FromBase64String(p[3]))};
                    if(cue.Mode!="default" && cue.Mode!="mute" && cue.Mode!="custom")throw new Exception("Unknown sound mode.");
                    if(cue.Mode=="custom") {
                        if(!System.Text.RegularExpressions.Regex.IsMatch(cue.File,@"^[a-f0-9]{32}\.wav$"))throw new Exception("Invalid sound filename.");
                        byte[] bytes=ReadWav(Path.Combine(directory,cue.File));cue.Player=Player(bytes);
                    } else {cue.File="";cue.Name="";}
                    Release(cues[p[0]].Player);
                    cues[p[0]]=cue;
                } catch {LoadWarning="One or more saved sounds could not be loaded. Default sounds are being used for those actions; choose replacements in Sounds.";}
            }
        } catch {LoadWarning="Saved sound settings could not be read. Check the Sounds tab before class.";}
    }
    static SoundPlayer Player(byte[] bytes) {
        var player=new SoundPlayer(new MemoryStream(bytes,false));
        try { player.Load();return player; } catch {Release(player);throw;}
    }
    static void Release(SoundPlayer player) {if(player==null)return;Stream stream=player.Stream;player.Dispose();if(stream!=null)stream.Dispose();}
    public string Description(string key) {var cue=cues[key];return cue.Mode=="custom"?cue.Name:cue.Mode=="mute"?"Muted for this action":"Built-in sound";}
    public void Play(string key) {
        if(Muted || cues[key].Mode=="mute")return;
        SoundPlayer player=cues[key].Mode=="custom"?cues[key].Player:defaults[key];
        lock(requestLock){requested=player;stopRequested=false;}
        wake.Set();
    }
    public void Stop() {
        lock(requestLock){requested=null;stopRequested=true;}
        wake.Set();
    }
    void Work() {
        while(true) {
            wake.WaitOne();
            SoundPlayer next;bool stop;
            lock(requestLock){if(closing)return;next=requested;stop=stopRequested;requested=null;stopRequested=false;}
            if(next==null && !stop)continue;
            lock(playLock) {
                try {
                    if(active!=null){active.Stop();active=null;}
                    if(next!=null){active=next;next.Play();}
                } catch {active=null;} // a sound problem must never affect scoring
            }
        }
    }
    // Stops at once, waiting for the sound thread; used before a sound is replaced or removed.
    void StopNow() {
        lock(requestLock){requested=null;stopRequested=false;}
        lock(playLock){if(active!=null){try{active.Stop();}catch{}active=null;}}
    }
    public void SetMuted(bool value) {Save(null,null,value);Muted=value;if(value)Stop();}
    public void SetMode(string key,string mode) {
        if(mode!="default" && mode!="mute")throw new ArgumentException("Unknown mode.");
        Replace(key,new Cue{Mode=mode});
    }
    public void Import(string key,string path) {
        byte[] bytes=ReadWav(path);
        var cue=new Cue{Mode="custom",File=Guid.NewGuid().ToString("N")+".wav",Name=Path.GetFileName(path),Player=Player(bytes)};
        bool committed=false;
        try {Directory.CreateDirectory(directory);File.WriteAllBytes(Path.Combine(directory,cue.File),bytes);Replace(key,cue);committed=true;}
        finally {if(!committed){Release(cue.Player);DeleteClip(cue.File);}}
    }
    void Replace(string key,Cue updated) {
        Cue previous=cues[key];Save(key,updated,Muted);StopNow();cues[key]=updated;Release(previous.Player);DeleteClip(previous.File);
    }
    void DeleteClip(string file) {if(file!="")try{File.Delete(Path.Combine(directory,file));}catch{}}
    void Save(string changedKey,Cue updated,bool muted) {
        var lines=new List<string>();lines.Add("classroom-sounds-v1");lines.Add("muted\t"+(muted?"1":"0"));
        foreach(string key in Keys) {
            Cue cue=key==changedKey?updated:cues[key];
            lines.Add(key+"\t"+cue.Mode+"\t"+cue.File+"\t"+Convert.ToBase64String(Encoding.UTF8.GetBytes(cue.Name)));
        }
        string temp=settingsPath+".tmp";
        try {File.WriteAllLines(temp,lines.ToArray(),new UTF8Encoding(true));if(File.Exists(settingsPath))File.Replace(temp,settingsPath,null);else File.Move(temp,settingsPath);}
        finally {try{if(File.Exists(temp))File.Delete(temp);}catch{}}
    }
    static byte[] ReadWav(string path) {
        using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read)) {
            if(stream.Length>10*1024*1024)throw new Exception("Choose a WAV file smaller than 10 MB.");
            byte[] bytes=new byte[(int)stream.Length];int offset=0;
            while(offset<bytes.Length){int read=stream.Read(bytes,offset,bytes.Length-offset);if(read==0)throw new EndOfStreamException();offset+=read;}
            ValidateWav(bytes);return bytes;
        }
    }
    public static void ValidateWav(byte[] bytes) {
        // Validate bounds and PCM encoding before accepting a user-supplied clip.
        if(bytes.Length<44)throw new Exception("This is not a complete WAV file.");
        using(var reader=new BinaryReader(new MemoryStream(bytes,false))) {
            if(new string(reader.ReadChars(4))!="RIFF")throw new Exception("Choose a PCM WAV file.");
            long end=(long)reader.ReadUInt32()+8;
            if(end>bytes.Length || end<44 || new string(reader.ReadChars(4))!="WAVE")throw new Exception("The WAV header is invalid.");
            bool format=false;long data=0;uint rate=0;ushort alignment=0;
            while(reader.BaseStream.Position+8<=end) {
                string chunk=new string(reader.ReadChars(4));uint size=reader.ReadUInt32();long next=reader.BaseStream.Position+size;
                if(next>end)throw new Exception("The WAV file is incomplete.");
                if(chunk=="fmt ") {
                    if(size<16)throw new Exception("The WAV format is incomplete.");
                    ushort codec=reader.ReadUInt16(),channels=reader.ReadUInt16();uint samples=reader.ReadUInt32();rate=reader.ReadUInt32();alignment=reader.ReadUInt16();ushort bits=reader.ReadUInt16();
                    if(codec!=1 || (channels!=1 && channels!=2) || (bits!=8 && bits!=16) || samples<8000 || samples>96000 || alignment!=channels*(bits/8) || rate!=samples*alignment)
                        throw new Exception("Export as PCM WAV: 8-bit or 16-bit, mono or stereo, 8–96 kHz.");
                    format=true;
                } else if(chunk=="data")data+=size;
                reader.BaseStream.Position=next+(size%2);
            }
            if(!format || data==0 || data%alignment!=0)throw new Exception("The WAV file has no valid PCM audio.");
            if((double)data/rate>30)throw new Exception("Choose a clip no longer than 30 seconds.");
        }
    }
    // "Access denied" for a recorded violation: two short, deep, rounded square-wave beeps (123 Hz) with a short gap.
    static byte[] Denied() {
        const int sampleRate=22050;
        int beep=(int)(0.18*sampleRate),gap=(int)(0.07*sampleRate);
        var values=new List<double>();
        for(int b=0;b<2;b++) {
            if(b==1)for(int i=0;i<gap;i++)values.Add(0);
            double phase=0,smooth=0;
            for(int i=0;i<beep;i++) {
                phase+=123.0/sampleRate;
                smooth+=0.25*((phase%1<0.5?1.0:-1.0)-smooth);     // rounds the corners of the square wave
                values.Add(smooth*Math.Min(1,Math.Min(i/60.0,(beep-1-i)/300.0)));
            }
        }
        double peak=0;foreach(double v in values)peak=Math.Max(peak,Math.Abs(v));
        using(var stream=new MemoryStream())using(var writer=new BinaryWriter(stream)) {
            int bytes=values.Count*2;
            writer.Write(Encoding.ASCII.GetBytes("RIFF"));writer.Write(36+bytes);writer.Write(Encoding.ASCII.GetBytes("WAVEfmt "));writer.Write(16);writer.Write((ushort)1);writer.Write((ushort)1);writer.Write(sampleRate);writer.Write(sampleRate*2);writer.Write((ushort)2);writer.Write((ushort)16);writer.Write(Encoding.ASCII.GetBytes("data"));writer.Write(bytes);
            foreach(double v in values)writer.Write((short)(v*9000/peak));
            writer.Flush();return stream.ToArray();
        }
    }
    public static byte[] Tone(string key) {
        if(key=="violation")return Denied();
        int[] notes=key=="add"?new int[]{880,1175}:key=="deduct"?new int[]{660,440}:key=="undo"?new int[]{523,784,523}:
            key=="tick"?new int[]{1400}:key=="pick"?new int[]{784,988,1319}:key=="board"?new int[]{523,659,784,1047}:
            key=="ability"?new int[]{784,988,1175,1568}:key=="abilityuse"?new int[]{1047,784,1047,1319,1568}:
            key=="violationremove"?new int[]{392,587}:new int[]{220,0,220};
        const int sampleRate=22050;
        int count=key=="tick"?440:2646; // The spin tick is 20 ms so rapid ticks stay crisp.
        using(var stream=new MemoryStream())using(var writer=new BinaryWriter(stream)) {
            writer.Write(Encoding.ASCII.GetBytes("RIFF"));writer.Write(36+notes.Length*count*2);writer.Write(Encoding.ASCII.GetBytes("WAVEfmt "));writer.Write(16);writer.Write((ushort)1);writer.Write((ushort)1);writer.Write(sampleRate);writer.Write(sampleRate*2);writer.Write((ushort)2);writer.Write((ushort)16);writer.Write(Encoding.ASCII.GetBytes("data"));writer.Write(notes.Length*count*2);
            foreach(int hz in notes)for(int i=0;i<count;i++) {double envelope=Math.Min(1,Math.Min(i/220.0,(count-1-i)/220.0));writer.Write((short)(Math.Sin(2*Math.PI*hz*i/sampleRate)*5000*envelope));}
            writer.Flush();return stream.ToArray();
        }
    }
    public void Dispose() {
        lock(requestLock){closing=true;}
        wake.Set();
        worker.Join(1500); // a sound being started finishes first; a stuck driver cannot keep the program open
        StopNow();
        lock(playLock){foreach(var cue in cues.Values)Release(cue.Player);foreach(var player in defaults.Values)Release(player);}
    }
}
}
