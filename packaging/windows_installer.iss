[Setup]
AppName=MSME Business & Tax Tracker
AppVersion=1.0.0
AppPublisher=Niranjana Murthy C
DefaultDirName={autopf}\MSMEBusinessTracker
DefaultGroupName=MSME Business & Tax Tracker
OutputDir=..\dist
OutputBaseFilename=MSME_Business_Tracker_Windows_Setup
Compression=lzma2
SolidCompression=yes
PrivilegesRequired=lowest

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "..\dist\MSMEBusinessTracker.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\MSME Business & Tax Tracker"; Filename: "{app}\MSMEBusinessTracker.exe"
Name: "{userdesktop}\MSME Business & Tax Tracker"; Filename: "{app}\MSMEBusinessTracker.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\MSMEBusinessTracker.exe"; Description: "Launch MSME Business & Tax Tracker"; Flags: nowait postinstall skipifsilent
