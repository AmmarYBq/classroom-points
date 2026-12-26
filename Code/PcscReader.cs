namespace ClassroomScan {
using System;
using System.Runtime.InteropServices;

// Windows PC/SC reader. Uses only the read-UID pseudo APDU; never writes to a card.
public sealed class PcscReader : IDisposable {
    [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
    struct ReaderState {
        [MarshalAs(UnmanagedType.LPWStr)] public string Reader;
        public IntPtr UserData;
        public uint CurrentState,EventState,AtrLength;
        [MarshalAs(UnmanagedType.ByValArray,SizeConst=36)] public byte[] Atr;
    }
    [StructLayout(LayoutKind.Sequential)] struct IoRequest { public uint Protocol,Length; }
    [DllImport("winscard.dll")] static extern int SCardEstablishContext(uint scope,IntPtr r1,IntPtr r2,out IntPtr context);
    [DllImport("winscard.dll")] static extern int SCardReleaseContext(IntPtr context);
    [DllImport("winscard.dll",CharSet=CharSet.Unicode,ExactSpelling=true)] static extern int SCardListReadersW(IntPtr context,string groups,IntPtr readers,ref uint length);
    [DllImport("winscard.dll",CharSet=CharSet.Unicode,ExactSpelling=true)] static extern int SCardGetStatusChangeW(IntPtr context,uint timeout,[In,Out] ReaderState[] states,uint count);
    [DllImport("winscard.dll",CharSet=CharSet.Unicode,ExactSpelling=true)] static extern int SCardConnectW(IntPtr context,string reader,uint share,uint protocols,out IntPtr card,out uint activeProtocol);
    [DllImport("winscard.dll")] static extern int SCardDisconnect(IntPtr card,uint disposition);
    [DllImport("winscard.dll")] static extern int SCardTransmit(IntPtr card,ref IoRequest sendPci,byte[] command,uint commandLength,IntPtr receivePci,[Out]byte[] result,ref uint resultLength);
    IntPtr context;
    public string Reader {get;set;}
    public PcscReader(){Check(SCardEstablishContext(0,IntPtr.Zero,IntPtr.Zero,out context),"Start Windows Smart Card service / install the reader driver");}
    public string[] ListReaders(){
        uint length=0;int rc=SCardListReadersW(context,null,IntPtr.Zero,ref length);
        if(unchecked((uint)rc)==0x8010002E)return new string[0];
        Check(rc,"List NFC readers");if(length<2)return new string[0];
        IntPtr buffer=Marshal.AllocHGlobal(checked((int)length*2));
        try{Check(SCardListReadersW(context,null,buffer,ref length),"Read NFC reader list");return Marshal.PtrToStringUni(buffer,(int)length).Split(new char[]{'\0'},StringSplitOptions.RemoveEmptyEntries);}finally{Marshal.FreeHGlobal(buffer);}
    }
    public bool IsPresent(){
        var states=new ReaderState[]{new ReaderState{Reader=Reader,CurrentState=0,Atr=new byte[36]}};
        Check(SCardGetStatusChangeW(context,0,states,1),"Check reader connection");
        uint flags=states[0].EventState;
        if((flags&0x0C)!=0)throw new Exception("Reader unavailable. Check its connection and Windows driver.");
        return (flags&0x20)!=0;
    }
    public string ReadUid(){
        IntPtr card;uint protocol;
        Check(SCardConnectW(context,Reader,2,3,out card,out protocol),"Connect to card");
        try{
            var request=new IoRequest{Protocol=protocol,Length=(uint)Marshal.SizeOf(typeof(IoRequest))};
            byte[] command={0xFF,0xCA,0,0,0};byte[] result=new byte[258];uint length=(uint)result.Length;
            Check(SCardTransmit(card,ref request,command,(uint)command.Length,IntPtr.Zero,result,ref length),"Read card ID");
            return ScoringRules.ParseUid(result,(int)length);
        }finally{SCardDisconnect(card,0);}
    }
    static void Check(int code,string operation){if(code!=0)throw new Exception(operation+" (PC/SC 0x"+unchecked((uint)code).ToString("X8")+").");}
    public void Dispose(){if(context!=IntPtr.Zero){SCardReleaseContext(context);context=IntPtr.Zero;}}
}
// Polls the reader on its own thread (with its own PC/SC context), so a tap is read and queued
// even while the UI thread is busy saving Excel. One read per tap: the card must leave the reader
// before it can count again, and the reader must be seen empty before the first tap.
public sealed class NfcPoller : IDisposable {
    readonly string reader;
    readonly System.Threading.Thread thread;
    readonly System.Collections.Concurrent.ConcurrentQueue<string> taps=new System.Collections.Concurrent.ConcurrentQueue<string>();
    volatile bool stop;
    volatile string error;
    public NfcPoller(string readerName) {
        reader=readerName;
        using(var check=new PcscReader()){check.Reader=reader;check.IsPresent();} // report a bad reader immediately
        thread=new System.Threading.Thread(Run){IsBackground=true,Name="NFC reader"};
        thread.Start();
    }
    public string Error {get{return error;}}
    public bool TryTake(out string uid){return taps.TryDequeue(out uid);}
    void Run() {
        try {
            using(var p=new PcscReader()) {
                p.Reader=reader;
                bool seen=true;
                int failures=0;
                while(!stop) {
                    try {
                        if(!p.IsPresent()){seen=false;failures=0;}
                        else if(!seen){seen=true;taps.Enqueue(p.ReadUid());failures=0;}
                    } catch {
                        // A reader can hiccup for a moment (PC/SC 0x80100017 and similar). Retry the same tap
                        // shortly; only give up after several failures in a row.
                        seen=false;
                        if(++failures>=5)throw;
                        System.Threading.Thread.Sleep(300);
                        continue;
                    }
                    System.Threading.Thread.Sleep(100);
                }
            }
        } catch(Exception e) {error=e.Message;}
    }
    public void Dispose() {stop=true;thread.Join(1000);}
}
public static class ScoringRules {
    public static double NextScore(double current,int delta){
        if(delta!=1 && delta!=-1)throw new ArgumentException("Point change must be +1 or -1.");
        double next=current+delta;
        if(Double.IsNaN(next)||Double.IsInfinity(next)||next>100||next< -100)throw new ArgumentException("This would exceed the workbook's -100 to 100 points limit.");
        return next;
    }
    // School weeks run Sunday to Thursday; Friday and Saturday still belong to the week that has just ended.
    public static DateTime WeekSunday(DateTime day){return day.Date.AddDays(-(int)day.DayOfWeek);}
    // 1 for the week that holds firstWeek, 2 for the next one; 0 or less before it.
    public static int SchoolWeek(DateTime firstWeek,DateTime day){return (WeekSunday(day)-WeekSunday(firstWeek)).Days/7+1;}
    public static string ParseUid(byte[] result,int length){
        if(length<3||length>result.Length||result[length-2]!=0x90||result[length-1]!=0)throw new Exception("Card UID unavailable. Use a supported NFC card and remove/re-tap it.");
        int uidLength=length-2;
        if(uidLength!=4 && uidLength!=7 && uidLength!=8 && uidLength!=10)throw new Exception("Unexpected card UID length.");
        return BitConverter.ToString(result,0,uidLength).Replace("-","");
    }
    // Short badge for a student whose new score lifts them into the top five of the class, otherwise null.
    // others = the points of every other student for the same period. Students with equal points share a rank,
    // and the next score down takes the next rank (1, 1, 1, 2), exactly as on the leaderboard.
    public static string RankBadge(double[] others,double previous,double next){
        if(next<=previous || next<=0)return null;
        double[] sorted=(double[])others.Clone();Array.Sort(sorted);
        int rank=1,oldRank=1,equal=0,oldEqual=0;
        for(int i=0;i<sorted.Length;i++){
            double p=sorted[i];bool first=i==0 || p!=sorted[i-1]; // first time this score is seen
            if(p>next){if(first)rank++;}else if(p==next)equal++;
            if(p>previous){if(first)oldRank++;}else if(p==previous)oldEqual++;
        }
        if(previous<=0)oldRank=0;
        if(rank==1 && equal==0)return oldRank==1 && oldEqual==0?null:"NEW LEADER";
        // A rank shared by more than three students is not announced.
        if(rank>5 || equal>2 || (oldRank!=0 && rank>=oldRank))return null;
        return rank==1?"JOINT 1ST":"RANK "+rank;
    }
    public static void SelfTest(){
        DateTime sunday=new DateTime(2026,8,30);
        if(SchoolWeek(sunday,sunday)!=1 || SchoolWeek(sunday,sunday.AddDays(6))!=1 || SchoolWeek(sunday,sunday.AddDays(7))!=2 || SchoolWeek(sunday,sunday.AddDays(-1))!=0 ||
           SchoolWeek(sunday.AddDays(3),sunday)!=1 || SchoolWeek(sunday,new DateTime(2027,1,3))!=19)throw new Exception("School week checks failed.");
        if(NextScore(0,1)!=1 || NextScore(0,-1)!=-1 || NextScore(7,-1)!=6 || NextScore(-99,-1)!=-100 || NextScore(99,1)!=100)throw new Exception("Score checks failed.");
        bool rejected=false;try{NextScore(-100,-1);}catch(ArgumentException){rejected=true;}if(!rejected)throw new Exception("Lower limit check failed.");
        rejected=false;try{NextScore(100,1);}catch(ArgumentException){rejected=true;}if(!rejected)throw new Exception("Upper limit check failed.");
        rejected=false;try{NextScore(0,0);}catch(ArgumentException){rejected=true;}if(!rejected)throw new Exception("Zero change check failed.");
        rejected=false;try{NextScore(0,2);}catch(ArgumentException){rejected=true;}if(!rejected)throw new Exception("Step size check failed.");
        if(ParseUid(new byte[]{1,2,3,4,0x90,0},6)!="01020304")throw new Exception("Card UID check failed.");
        rejected=false;try{ParseUid(new byte[]{1,2,3,4,0x6A,0x81},6);}catch{rejected=true;}if(!rejected)throw new Exception("Card failure check failed.");
        if(RankBadge(new double[]{3,2,0},3,4)!="NEW LEADER" || RankBadge(new double[]{3,2,0},2,3)!="JOINT 1ST" || RankBadge(new double[]{5,4,2},1,2)!="RANK 3")throw new Exception("Rank badge checks failed.");
        // Three students share first place: the next score is rank 2, not rank 4.
        if(RankBadge(new double[]{5,5,5,3},2,4)!="RANK 2" || RankBadge(new double[]{9,9,9,8,8,7,7,6,6},0,5)!="RANK 5" || RankBadge(new double[]{9,8,7,6,5,1},1,4)!=null)throw new Exception("Rank order checks failed.");
        if(RankBadge(new double[]{3,2,0},4,5)!=null || RankBadge(new double[]{5,4,2},2,3)!=null || RankBadge(new double[]{9,8,7,6,5},0,1)!=null || RankBadge(new double[]{1,1,1,0},0,1)!=null || RankBadge(new double[]{3},2,1)!=null)throw new Exception("Rank badge silence checks failed.");
    }
}
}
