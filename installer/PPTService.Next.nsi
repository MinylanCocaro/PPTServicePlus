Unicode true

!include "MUI2.nsh"
!include "LogicLib.nsh"
!include "x64.nsh"

!define APPNAME "PPTService+"
!define APPEXE "PPTService+.exe"
!define ADDIN "PPTService+.AddIn.dll"
!define ADDINKEY "Software\Microsoft\Office\PowerPoint\AddIns\PPTService.Next.AddIn"
!define RUNKEY "Software\Microsoft\Windows\CurrentVersion\Run"
!define RUNVALUE "PPTService+"
!define UNINSTKEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\PPTService+"

; 旧版本（内部名 PPTService.Next）用于升级时彻底清理，避免新旧两套程序并存。
!define LEGACY_APPEXE "PPTService.Next.Overlay.exe"
!define LEGACY_ADDIN "PPTService.Next.AddIn.dll"
!define LEGACY_RUNVALUE "PPTService.Next.Overlay"
!define LEGACY_UNINSTKEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\PPTService.Next"
!define LEGACY_APPDIR "$PROGRAMFILES\PPTService.Next"

Name "${APPNAME}"
OutFile "..\release\PPTService+.Setup.exe"
InstallDir "$PROGRAMFILES\PPTService+"
InstallDirRegKey HKLM "${UNINSTKEY}" "InstallLocation"
RequestExecutionLevel admin
SetCompressor /SOLID lzma
SetCompressorDictSize 32
BrandingText "PPTService+"

VIProductVersion "1.6.0.0"
VIAddVersionKey "ProductName" "PPTService+"
VIAddVersionKey "FileDescription" "PPTService+ 安装程序"
VIAddVersionKey "FileVersion" "1.6.0.0"
VIAddVersionKey "LegalCopyright" "Copyright (C) 2026"

Icon "..\assets\app.ico"
UninstallIcon "..\assets\app.ico"

!define MUI_ABORTWARNING
!define MUI_ICON "..\assets\app.ico"
!define MUI_UNICON "..\assets\app.ico"

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_COMPONENTS
!insertmacro MUI_PAGE_INSTFILES

!define MUI_FINISHPAGE_RUN "$INSTDIR\${APPEXE}"
!define MUI_FINISHPAGE_RUN_TEXT "启动托盘程序"
!define MUI_FINISHPAGE_RUN_NOTCHECKED
!insertmacro MUI_PAGE_FINISH

!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

!insertmacro MUI_LANGUAGE "SimpChinese"
!insertmacro MUI_LANGUAGE "English"

Function .onInit
  ${If} ${RunningX64}
    SetRegView 64
  ${EndIf}
FunctionEnd

Function un.onInit
  ${If} ${RunningX64}
    SetRegView 64
  ${EndIf}
FunctionEnd

Function InstallDotNet48
  StrCpy $0 0
  ClearErrors
  ReadRegDWORD $0 HKLM "SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" "Release"
  ${IfNot} ${Errors}
  ${AndIf} $0 >= 528040
    DetailPrint ".NET Framework 4.8 已安装"
    Return
  ${EndIf}

  DetailPrint "正在安装 .NET Framework 4.8，请稍候..."
  SetOutPath "$PLUGINSDIR"
  SetCompress off
  File "runtime\NDP48-x86-x64-AllOS-ENU.exe"
  SetCompress auto

  ExecWait '"$PLUGINSDIR\NDP48-x86-x64-AllOS-ENU.exe" /q /norestart' $1
  ${If} $1 == 3010
  ${OrIf} $1 == 1641
    SetRebootFlag true
    DetailPrint ".NET Framework 4.8 已安装，需要重启后生效。"
  ${ElseIf} $1 != 0
    MessageBox MB_ICONSTOP ".NET Framework 4.8 安装失败（错误码 $1）。$\r$\n请手动安装后重新运行本安装程序。"
    Abort
  ${Else}
    DetailPrint ".NET Framework 4.8 安装完成"
  ${EndIf}
FunctionEnd

Function RegisterCom
  ${If} ${FileExists} "$WINDIR\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"
    DetailPrint "注册 32 位 COM 组件..."
    nsExec::ExecToLog '"$WINDIR\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe" /codebase "$INSTDIR\${ADDIN}"'
    Pop $0
    ${If} $0 != 0
      MessageBox MB_ICONEXCLAMATION "32 位 COM 注册失败（错误码 $0）。"
    ${EndIf}
  ${EndIf}

  ${If} ${FileExists} "$WINDIR\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"
    DetailPrint "注册 64 位 COM 组件..."
    nsExec::ExecToLog '"$WINDIR\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe" /codebase "$INSTDIR\${ADDIN}"'
    Pop $0
    ${If} $0 != 0
      MessageBox MB_ICONEXCLAMATION "64 位 COM 注册失败（错误码 $0）。"
    ${EndIf}
  ${EndIf}
FunctionEnd

Function un.UnregisterCom
  ${If} ${FileExists} "$WINDIR\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"
    nsExec::ExecToLog '"$WINDIR\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe" /unregister "$INSTDIR\${ADDIN}"'
    Pop $0
  ${EndIf}
  ${If} ${FileExists} "$WINDIR\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"
    nsExec::ExecToLog '"$WINDIR\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe" /unregister "$INSTDIR\${ADDIN}"'
    Pop $0
  ${EndIf}
FunctionEnd

Function EnsureHostsClosed
  ${Do}
    StrCpy $3 0

    nsExec::ExecToStack 'cmd /c tasklist /NH /FI "IMAGENAME eq POWERPNT.EXE" | find /I "POWERPNT.EXE"'
    Pop $0
    Pop $1
    ${If} $0 == 0
      StrCpy $3 1
    ${EndIf}

    nsExec::ExecToStack 'cmd /c tasklist /NH /FI "IMAGENAME eq wpp.exe" | find /I "wpp.exe"'
    Pop $0
    Pop $2
    ${If} $0 == 0
      StrCpy $3 1
    ${EndIf}

    ${If} $3 == 0
      ${ExitDo}
    ${EndIf}

    MessageBox MB_OKCANCEL|MB_ICONEXCLAMATION "检测到 PowerPoint / WPS 正在运行。$\r$\n请先保存并关闭所有演示文稿，再点击“确定”继续安装。$\r$\n否则文件被占用会导致加载项加载失败。" IDOK +2
    Abort
  ${Loop}
FunctionEnd

; 旧版本使用内部名 PPTService.Next：升级时旧目录、旧卸载项都必须清掉，
; 避免新旧两套程序并存、任务管理器里残留旧进程。
Function CleanLegacyInstall
  ReadRegStr $2 HKLM "${LEGACY_UNINSTKEY}" "InstallLocation"
  ${If} $2 == ""
    StrCpy $2 "${LEGACY_APPDIR}"
  ${EndIf}

  ; 旧卸载项无论目录是否还在都删掉，避免“应用和功能”里出现两个 PPTService+。
  DeleteRegKey HKLM "${LEGACY_UNINSTKEY}"

  ${If} ${FileExists} "$2\${LEGACY_APPEXE}"
    DetailPrint "清理旧版本：$2"

    ${If} ${FileExists} "$WINDIR\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"
      nsExec::ExecToLog '"$WINDIR\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe" /unregister "$2\${LEGACY_ADDIN}"'
      Pop $3
    ${EndIf}
    ${If} ${FileExists} "$WINDIR\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"
      nsExec::ExecToLog '"$WINDIR\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe" /unregister "$2\${LEGACY_ADDIN}"'
      Pop $3
    ${EndIf}

    ${If} $2 == $INSTDIR
      ; 新版本被装进旧目录：只删旧文件，不能整目录删除。
      Delete "$2\${LEGACY_APPEXE}"
      Delete "$2\PPTService.Next.Overlay.exe.config"
      Delete "$2\PPTService.Next.Overlay.pdb"
      Delete "$2\${LEGACY_ADDIN}"
      Delete "$2\PPTService.Next.AddIn.pdb"
    ${Else}
      RMDir /r "$2"
    ${EndIf}
  ${EndIf}
FunctionEnd

Section "主程序（必需）" SecMain
  SectionIn RO

  ; 安装前确保宿主已关闭，避免覆盖加载项 DLL 时被锁定，造成“有时能加载、有时加载失败”。
  Call EnsureHostsClosed

  ; 无论旧版本装在哪里，都先结束旧进程并清掉旧开机启动项，
  ; 避免旧托盘进程继续占用同名管道。
  nsExec::ExecToLog '"$SYSDIR\taskkill.exe" /IM ${LEGACY_APPEXE} /F'
  Pop $0
  nsExec::ExecToLog '"$SYSDIR\taskkill.exe" /IM ${APPEXE} /F'
  Pop $0
  DeleteRegValue HKCU "${RUNKEY}" "${LEGACY_RUNVALUE}"

  ; 再清理旧安装目录、旧 COM 注册与旧卸载项。
  Call CleanLegacyInstall

  SetOutPath "$INSTDIR"
  File /r "staging\*.*"

  Call InstallDotNet48
  Call RegisterCom

  WriteRegStr HKCU "${ADDINKEY}" "Description" "PPTService+"
  WriteRegStr HKCU "${ADDINKEY}" "FriendlyName" "演示工具"
  WriteRegDWORD HKCU "${ADDINKEY}" "LoadBehavior" 3

  ; 同时写 HKLM 的 64 位与 32 位视图：兼容 32/64 位 Office，
  ; 也避免管理员账户与普通用户 HKCU 不一致导致加载项“有时找不到”。
  SetRegView 64
  WriteRegStr HKLM "${ADDINKEY}" "Description" "PPTService+"
  WriteRegStr HKLM "${ADDINKEY}" "FriendlyName" "演示工具"
  WriteRegDWORD HKLM "${ADDINKEY}" "LoadBehavior" 3

  SetRegView 32
  WriteRegStr HKLM "${ADDINKEY}" "Description" "PPTService+"
  WriteRegStr HKLM "${ADDINKEY}" "FriendlyName" "演示工具"
  WriteRegDWORD HKLM "${ADDINKEY}" "LoadBehavior" 3

  SetRegView 64

  ; 首次加载超时会被 Office 自动禁用（禁用后必须重启 PowerPoint 才能恢复）。
  ; 登记到“不要禁用加载项”名单，装完第一次打开就能用。
  StrCpy $R0 12
  ${Do}
    WriteRegDWORD HKCU "Software\Microsoft\Office\$R0.0\PowerPoint\Resiliency\DoNotDisableAddinList" "PPTService.Next.AddIn" 1
    IntOp $R0 $R0 + 1
  ${LoopUntil} $R0 > 16

  ; 预编译加载项，缩短首次加载时间，降低被杀毒扫描拖到超时的概率。
  ${If} ${FileExists} "$WINDIR\Microsoft.NET\Framework64\v4.0.30319\ngen.exe"
    nsExec::ExecToLog '"$WINDIR\Microsoft.NET\Framework64\v4.0.30319\ngen.exe" install "$INSTDIR\${ADDIN}" /queue:0'
    Pop $0
  ${EndIf}
  ${If} ${FileExists} "$WINDIR\Microsoft.NET\Framework\v4.0.30319\ngen.exe"
    nsExec::ExecToLog '"$WINDIR\Microsoft.NET\Framework\v4.0.30319\ngen.exe" install "$INSTDIR\${ADDIN}" /queue:0'
    Pop $0
  ${EndIf}

  ; Office 预启动会留下没有窗口的后台 POWERPNT.EXE，它会复用旧的加载项列表，
  ; 导致装完第一次打开 PowerPoint 看不到工具。这里只清掉无窗口的实例。
  nsExec::ExecToLog 'powershell -NoProfile -Command "Get-Process POWERPNT,wpp -ErrorAction SilentlyContinue | Where-Object { $$_.MainWindowHandle -eq 0 } | Stop-Process -Force"'
  Pop $0

  WriteUninstaller "$INSTDIR\Uninstall.exe"
  WriteRegStr HKLM "${UNINSTKEY}" "DisplayName" "${APPNAME}"
  WriteRegStr HKLM "${UNINSTKEY}" "DisplayVersion" "1.6.0.0"
  WriteRegStr HKLM "${UNINSTKEY}" "DisplayIcon" "$INSTDIR\${APPEXE}"
  WriteRegStr HKLM "${UNINSTKEY}" "Publisher" "PPTService+"
  WriteRegStr HKLM "${UNINSTKEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKLM "${UNINSTKEY}" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegDWORD HKLM "${UNINSTKEY}" "NoModify" 1
  WriteRegDWORD HKLM "${UNINSTKEY}" "NoRepair" 1
SectionEnd

Section "开机启动（推荐，WPS 演示需要）" SecAutoStart
  WriteRegStr HKCU "${RUNKEY}" "${RUNVALUE}" '"$INSTDIR\${APPEXE}" --watch'
SectionEnd

Section "Uninstall"
  nsExec::ExecToLog '"$SYSDIR\taskkill.exe" /IM ${APPEXE} /F'
  Pop $0

  Call un.UnregisterCom

  DeleteRegKey HKCU "${ADDINKEY}"
  DeleteRegKey HKLM "${ADDINKEY}"

  ; 清掉安装时登记的“不要禁用加载项”名单
  StrCpy $R0 12
  ${Do}
    DeleteRegValue HKCU "Software\Microsoft\Office\$R0.0\PowerPoint\Resiliency\DoNotDisableAddinList" "PPTService.Next.AddIn"
    IntOp $R0 $R0 + 1
  ${LoopUntil} $R0 > 16
  SetRegView 32
  DeleteRegKey HKLM "${ADDINKEY}"
  SetRegView 64
  DeleteRegValue HKCU "${RUNKEY}" "${RUNVALUE}"
  DeleteRegValue HKCU "${RUNKEY}" "${LEGACY_RUNVALUE}"
  DeleteRegKey HKLM "${UNINSTKEY}"

  Delete "$INSTDIR\Uninstall.exe"
  RMDir /r "$INSTDIR"
SectionEnd
