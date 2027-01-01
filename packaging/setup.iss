; 安装程序（Inno Setup 6）：iscc /DVersion=1.1.0 packaging\setup.iss
; 所有文件一起用 LZMA 压缩，比 zip 小约一半。装给当前用户，不需要管理员权限。
; 可以选以前放单个 exe / 解压 zip 的文件夹：设置、记住的登录、定时下载都继续使用。
#ifndef Version
  #error Version is missing
#endif

[Setup]
AppId={{3D8C6A51-0B7E-4F2C-9C64-2B1F5E7A9D13}
AppName=FPF数据助手
AppVersion={#Version}
AppVerName=FPF数据助手 {#Version}
AppPublisherURL=https://github.com/tony2015116/yingzi-downloader
DefaultDirName={localappdata}\Programs\FPF数据助手
DisableProgramGroupPage=yes
DisableDirPage=no
DirExistsWarning=no
UsePreviousAppDir=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayIcon={app}\FPF数据助手.exe
SetupIconFile=icon.ico
CloseApplications=yes
Compression=lzma2/ultra64
SolidCompression=yes
LZMANumBlockThreads=1
SourceDir=..
OutputDir=.
OutputBaseFilename=yingzi-downloader-setup
WizardStyle=modern

; Inno Setup 不带中文界面：下面是用到的页面文字
[Messages]
SetupAppTitle=安装
SetupWindowTitle=安装 %1
UninstallAppTitle=卸载
UninstallAppFullTitle=卸载 %1
ConfirmUninstall=要卸载 %1 吗？设置、保存的账号、记住的登录和已下载的数据会保留。
UninstalledAll=%1 已卸载。
UninstallStatusLabel=正在卸载 %1，请稍候。
WizardUninstalling=卸载
StatusUninstalling=正在卸载 %1...
ButtonBack=< 上一步(&B)
ButtonNext=下一步(&N) >
ButtonInstall=安装(&I)
ButtonCancel=取消
ButtonFinish=完成(&F)
ButtonBrowse=浏览(&B)...
ButtonWizardBrowse=浏览(&R)...
ButtonOK=确定
ButtonYes=是(&Y)
ButtonNo=否(&N)
ButtonNewFolder=新建文件夹(&M)
ClickNext=点「下一步」继续，点「取消」退出。
BrowseDialogTitle=选择文件夹
BrowseDialogLabel=选择一个文件夹，然后点「确定」。
WizardSelectDir=安装到哪里
SelectDirDesc=[name] 安装到哪个文件夹？
SelectDirLabel3=以前用过单个 exe 或解压过 zip 的，请选原来的文件夹：设置、记住的登录和定时下载会继续使用。
SelectDirBrowseLabel=点「下一步」继续。要换文件夹，点「浏览」。
DiskSpaceGBLabel=至少需要 [gb] GB 磁盘空间。
DiskSpaceMBLabel=至少需要 [mb] MB 磁盘空间。
WizardSelectTasks=附加任务
SelectTasksDesc=还要做什么？
SelectTasksLabel2=选好后点「下一步」。
WizardReady=准备安装
ReadyLabel1=可以开始把 [name] 安装到这台电脑了。
ReadyLabel2a=点「安装」开始，要修改请点「上一步」。
ReadyLabel2b=点「安装」开始。
ReadyMemoDir=安装到：
ReadyMemoTasks=附加任务：
WizardPreparing=正在准备安装
PreparingDesc=正在准备安装 [name]。
ApplicationsFound=下面的程序正在使用要更新的文件，建议让安装程序关闭它们。
ApplicationsFound2=下面的程序正在使用要更新的文件，建议让安装程序关闭它们，装好后再打开。
CloseApplications=自动关闭这些程序(&A)
DontCloseApplications=不关闭(&D)
WizardInstalling=正在安装
InstallingLabel=正在安装 [name]，请稍候。
StatusExtractFiles=正在解压文件...
StatusCreateIcons=正在创建快捷方式...
FinishedHeadingLabel=[name] 安装完成
FinishedLabelNoIcons=[name] 已经装好。
FinishedLabel=[name] 已经装好，可以从开始菜单打开。
ClickFinish=点「完成」退出。
RunEntryExec=打开 %1
ExitSetupTitle=退出安装
ExitSetupMessage=还没有装完，现在退出就不会安装。要退出吗？

[Tasks]
Name: desktopicon; Description: "在桌面创建快捷方式"

; 旧版本的库和程序代码；用户的设置、日志、登录缓存不在里面
[InstallDelete]
Type: filesandordirs; Name: "{app}\_internal"
Type: filesandordirs; Name: "{app}\app"
; 改名前（影子科技数据下载器）的程序文件和开始菜单 / 桌面快捷方式
Type: files; Name: "{app}\影子科技数据下载器.exe"
Type: files; Name: "{userprograms}\影子科技数据下载器.lnk"
Type: files; Name: "{userdesktop}\影子科技数据下载器.lnk"

[Files]
Source: "dist\yingzi-downloader\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion

[Icons]
Name: "{userprograms}\FPF数据助手"; Filename: "{app}\FPF数据助手.exe"; AppUserModelID: "tony2015116.YingziDownloader"
Name: "{userdesktop}\FPF数据助手"; Filename: "{app}\FPF数据助手.exe"; AppUserModelID: "tony2015116.YingziDownloader"; Tasks: desktopicon

[Run]
; 设过「Windows 计划任务」的：让计划任务指向改名后的程序（没设就什么也不做）
Filename: "{app}\FPF数据助手.exe"; Parameters: "--refresh-schedule"; Flags: runhidden waituntilterminated
Filename: "{app}\FPF数据助手.exe"; Description: "打开 FPF数据助手"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
Type: filesandordirs; Name: "{app}\_internal"
Type: filesandordirs; Name: "{app}\app"
