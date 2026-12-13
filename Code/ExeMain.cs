// Entry point of Classroom-Points.exe only. Start.cmd / Start.ps1 compile the other .cs files and do not load this one.
// The .exe is this file plus the same .cs files, compiled ahead of time; it uses the same Data folder beside it.
[assembly: System.Reflection.AssemblyTitle("Classroom Points")]
[assembly: System.Reflection.AssemblyProduct("Classroom Points")]
[assembly: System.Reflection.AssemblyVersion("60.0.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("60.0.0.0")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.5")]

namespace ClassroomScan {
using System;
using System.Windows.Forms;

static class ExeMain {
    [STAThread] static int Main() {
        try {
            ScoringRules.SelfTest();
            Program.Run(AppDomain.CurrentDomain.BaseDirectory);
            return 0;
        } catch(Exception e) {
            MessageBox.Show(e.ToString(),"Classroom Points could not start",MessageBoxButtons.OK,MessageBoxIcon.Error);
            return 1;
        }
    }
}
}
