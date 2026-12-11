; YÖK Tez Botu Premium v4.8 - Inno Setup Script
; Yayıncı: muallimun.net

#define MyAppName "YÖK Tez Botu Premium"
#define MyAppVersion "4.8"
#define MyAppPublisher "muallimun.net"
#define MyAppExeName "YOK_Tez_Premium.exe"

[Setup]
; Aynı AppId korunduğu için eski sürümlerin (v3.6 / v4.6) üzerine sorunsuz kurulur.
AppId={{D8A1C3B2-7901-4F4E-9B2F-9C8A1B2C3D4E}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
LicenseFile=E:\python_denemeleri\yok_tez_bot\Lisans_Sozlesmesi.txt

; Programın kurulacağı klasör: C:\Program Files (x86)\muallimun.net\YÖK Tez Botu Premium
DefaultDirName={autopf}\{#MyAppPublisher}\{#MyAppName}
DefaultGroupName={#MyAppPublisher}
AllowNoIcons=yes

; Çıktı klasörü ve dosya adı (GitHub Releases / web sayfası linkiyle tam uyumlu)
OutputDir=E:\python_denemeleri\yok_tez_bot
OutputBaseFilename=YOK_Tez_Bot_Setup

; Setup'ın kendi ikonu
SetupIconFile=E:\python_denemeleri\yok_tez_bot\icon.ico

; LZMA2 Ultra64 Sıkıştırma
Compression=lzma2/ultra64
SolidCompression=yes

; Modern Kurulum Arayüzü
WizardStyle=modern
UninstallDisplayIcon={app}\icon.ico

[Languages]
Name: "turkish"; MessagesFile: "compiler:Languages\Turkish.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
Source: "E:\python_denemeleri\yok_tez_bot\YOK_Tez_Premium\{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion
Source: "E:\python_denemeleri\yok_tez_bot\icon.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "E:\python_denemeleri\yok_tez_bot\YOK_Tez_Premium\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "E:\python_denemeleri\yok_tez_bot\logo.png"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\icon.ico"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon; IconFilename: "{app}\icon.ico"

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent
