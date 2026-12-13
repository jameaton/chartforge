[Setup]
AppId=ChartForge.PowerPoint
AppName=ChartForge
AppVersion={#ChartForgeVersion}
DefaultDirName={localappdata}\ChartForge
DisableDirPage=yes
UsePreviousAppDir=no
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
CloseApplications=yes
UninstallDisplayName=ChartForge PowerPoint Add-in

[Files]
Source: "ChartForge.ppam"; DestDir: "{app}"; Flags: ignoreversion

[Messages]
FinishedLabel=ChartForge has been installed. In PowerPoint, select File > Options > Add-ins, manage PowerPoint Add-ins, then choose Add New and select ChartForge.ppam from the ChartForge folder under Local AppData.
