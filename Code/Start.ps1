$ErrorActionPreference = 'Stop'
# Runs the program straight from the .cs files in this folder. Nothing is written to disk:
# the code is compiled in memory for this run only, and Classroom-Points.exe is never changed.
try {
    $appRoot = Split-Path -Parent $PSScriptRoot
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    $files = 'ClassroomScan.cs', 'Interface.cs', 'PcscReader.cs', 'Sounds.cs', 'Notifications.cs', 'Leaderboard.cs', 'Numpad.cs', 'FairPick.cs', 'Settings.cs', 'Roster.cs', 'Selection.cs', 'MiniRank.cs', 'Theme.cs', 'Abilities.cs', 'Violations.cs', 'Reports.cs', 'Template.cs', 'AutoWeek.cs'
    $source = ($files | ForEach-Object { [IO.File]::ReadAllText((Join-Path $PSScriptRoot $_), [Text.Encoding]::UTF8) }) -join "`n"
    $references = @('System.dll', 'System.Core.dll', 'System.Windows.Forms.dll', 'System.Drawing.dll', 'Microsoft.CSharp.dll', 'System.Xml.dll', 'System.IO.Compression.dll')
    Add-Type -TypeDefinition $source -Language CSharp -ReferencedAssemblies $references
    [ClassroomScan.ScoringRules]::SelfTest()
    [ClassroomScan.Program]::Run($appRoot)
} catch {
    Write-Host $_.Exception.ToString() -ForegroundColor Red
    Read-Host 'Could not start. Copy the error above. Press Enter to close'
    exit 1
}
