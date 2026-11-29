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

[Files]
Source: "..\dist\MSMEBusinessTracker.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\MSME Business & Tax Tracker"; Filename: "{app}\MSMEBusinessTracker.exe"
Name: "{commondesktop}\MSME Business & Tax Tracker"; Filename: "{app}\MSMEBusinessTracker.exe"

[Run]
Filename: "{app}\MSMEBusinessTracker.exe"; Description: "Launch MSME Business & Tax Tracker"; Flags: nowait postinstall skipifsilent
