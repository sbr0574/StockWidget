Unicode True
RequestExecutionLevel user
ManifestDPIAware True
ManifestSupportedOS all
SetCompressor /SOLID lzma
Name "StockWidget ${VERSION} (${ARCH})"
OutFile "${DESTINATION}"
InstallDir "$LOCALAPPDATA\Programs\StockWidget"
InstallDirRegKey HKCU "Software\StockWidget" "InstallDir"
VIProductVersion "${PE_VERSION}"
VIAddVersionKey "ProductName" "StockWidget"
VIAddVersionKey "FileDescription" "StockWidget ${ARCH} 安装程序"
VIAddVersionKey "LegalCopyright" "Copyright © 2026 sbr0574"
VIAddVersionKey "FileVersion" "${VERSION}"

!include "MUI2.nsh"
!include "nsDialogs.nsh"
!include "LogicLib.nsh"
!include "FileFunc.nsh"
!include "x64.nsh"
!include "WinVer.nsh"
!define MUI_ICON "${ICON}"
!define MUI_UNICON "${ICON}"
!define UNINSTALL_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\StockWidget"
!define MUI_ABORTWARNING
!insertmacro MUI_PAGE_WELCOME
!define MUI_PAGE_CUSTOMFUNCTION_LEAVE ValidateInstallDirectory
!insertmacro MUI_PAGE_DIRECTORY
Page custom StoragePage StorageLeave
!insertmacro MUI_PAGE_INSTFILES
!define MUI_FINISHPAGE_RUN "$INSTDIR\StockWidget.exe"
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "SimpChinese"

Var ConfigDir
Var CacheDir
Var ConfigField
Var CacheField
Var StorageDialog

Function .onInit
  SetShellVarContext current
  !if "${ARCH}" == "arm64"
    ${IfNot} ${IsNativeARM64}
    ${OrIf} ${AtMostBuild} 21999
      MessageBox MB_OK|MB_ICONSTOP "请在 Windows 11 ARM64 上使用此安装包。" /SD IDOK
      Abort
    ${EndIf}
  !else
    ${IfNot} ${IsNativeAMD64}
    ${OrIf} ${AtMostBuild} 17762
      MessageBox MB_OK|MB_ICONSTOP "请在 Windows 10 1809 或更高版本的 x64 系统上使用此安装包。" /SD IDOK
      Abort
    ${EndIf}
  !endif
  StrCpy $ConfigDir "$APPDATA\StockWidget"
  StrCpy $CacheDir ""
  ${If} ${FileExists} "$INSTDIR\${LOCATION}"
    ReadINIStr $ConfigDir "$INSTDIR\${LOCATION}" "StockWidget" "Configuration"
    ReadINIStr $CacheDir "$INSTDIR\${LOCATION}" "StockWidget" "Cache"
  ${EndIf}
  ${GetParameters} $0
  ClearErrors
  ${GetOptions} $0 "/CONFIG=" $1
  ${IfNot} ${Errors}
    StrCpy $ConfigDir $1
  ${EndIf}
  ClearErrors
  ${GetOptions} $0 "/CACHE=" $1
  ${IfNot} ${Errors}
    StrCpy $CacheDir $1
  ${EndIf}
FunctionEnd

Function StoragePage
  !insertmacro MUI_HEADER_TEXT "配置与行情缓存" "可分别选择保存位置，安装不会清空已有数据。"
  nsDialogs::Create 1018
  Pop $StorageDialog
  ${If} $StorageDialog == error
    Abort
  ${EndIf}
  ${NSD_CreateLabel} 0 3u 100% 12u "配置、自选列表、图标、日志和更新包"
  Pop $0
  ${NSD_CreateDirRequest} 0 19u 78% 14u "$ConfigDir"
  Pop $ConfigField
  ${NSD_CreateBrowseButton} 80% 18u 20% 16u "浏览…"
  Pop $0
  ${NSD_OnClick} $0 BrowseConfig
  ${NSD_CreateLabel} 0 48u 100% 12u "行情缓存（代码列表与图表历史，留空时跟随配置目录）"
  Pop $0
  ${NSD_CreateDirRequest} 0 64u 78% 14u "$CacheDir"
  Pop $CacheField
  ${NSD_CreateBrowseButton} 80% 63u 20% 16u "浏览…"
  Pop $0
  ${NSD_OnClick} $0 BrowseCache
  ${NSD_CreateLabel} 0 95u 100% 38u "可在程序的“设置 → 常规”中迁移已有数据。安装时选择新目录会直接使用该位置，卸载时保留配置和缓存。"
  Pop $0
  nsDialogs::Show
FunctionEnd

!macro BrowseHandler NAME FIELD TITLE
Function ${NAME}
  Pop $0
  ${NSD_GetText} ${FIELD} $1
  nsDialogs::SelectFolderDialog "${TITLE}" "$1"
  Pop $0
  ${If} $0 != error
    ${NSD_SetText} ${FIELD} $0
  ${EndIf}
FunctionEnd
!macroend
!insertmacro BrowseHandler BrowseConfig $ConfigField "选择配置目录"
!insertmacro BrowseHandler BrowseCache $CacheField "选择行情缓存目录"

Function StorageLeave
  ${NSD_GetText} $ConfigField $ConfigDir
  ${NSD_GetText} $CacheField $CacheDir
  Call ValidateStorage
FunctionEnd

Function ValidateStorage
  ${If} $ConfigDir == ""
    MessageBox MB_OK|MB_ICONEXCLAMATION "请选择配置目录。" /SD IDOK
    Abort
  ${EndIf}
  Push $ConfigDir
  Call ValidatePath
  ${If} $CacheDir != ""
    Push $CacheDir
    Call ValidatePath
  ${EndIf}
FunctionEnd

Function ValidatePath
  Pop $0
  System::Call 'shlwapi::PathIsRelativeW(w r0)i.r1'
  StrCpy $2 $0 2
  StrCpy $3 $0 2 1
  ${If} $1 != 0
    MessageBox MB_OK|MB_ICONEXCLAMATION "请选择绝对路径。" /SD IDOK
    Abort
  ${EndIf}
  ${If} $2 != "\\"
  ${AndIf} $3 != ":\"
  ${AndIf} $3 != ":/"
    MessageBox MB_OK|MB_ICONEXCLAMATION "请选择绝对路径。" /SD IDOK
    Abort
  ${EndIf}
  ; 选择位置时只检查现有目录，避免在尚未安装时创建子目录。
  ${If} $StorageDialog != ""
  ${AndIfNot} ${FileExists} "$0\."
    Return
  ${EndIf}
  ClearErrors
  CreateDirectory "$0"
  GetTempFileName $1 "$0"
  ${If} ${Errors}
    MessageBox MB_OK|MB_ICONEXCLAMATION "目录不可写，请选择其他位置。$\r$\n$0" /SD IDOK
    Abort
  ${EndIf}
  Delete "$1"
FunctionEnd

Function ValidateInstallDirectory
  ; 只允许安装到空目录或当前用户已登记的安装目录，防止覆盖同名文件。
  ReadRegStr $0 HKCU "Software\StockWidget" "InstallDir"
  ${If} $0 != $INSTDIR
  ${OrIfNot} ${FileExists} "$INSTDIR\${LOCATION}"
    StrCpy $2 ""
    FindFirst $1 $2 "$INSTDIR\*"
    ${DoWhile} $2 != ""
      ${If} $2 != "."
      ${AndIf} $2 != ".."
        FindClose $1
        MessageBox MB_OK|MB_ICONSTOP "安装目录已有其他文件，请选择空目录。" /SD IDOK
        Abort
      ${EndIf}
      FindNext $1 $2
    ${Loop}
    FindClose $1
  ${EndIf}
FunctionEnd

Section "StockWidget"
  ; 静默与交互安装均先检查程序目录，再创建配置和缓存目录。
  Call ValidateInstallDirectory
  StrCpy $StorageDialog ""
  Call ValidateStorage
  SetOutPath "$INSTDIR"
  File /r "${PAYLOAD}\*"
  ClearErrors
  FileOpen $0 "$INSTDIR\${LOCATION}" w
  FileWriteUTF16LE /BOM $0 "[StockWidget]$\r$\nConfiguration=$ConfigDir$\r$\nCache=$CacheDir$\r$\n"
  FileClose $0
  WriteUninstaller "$INSTDIR\Uninstall.exe"
  ${If} ${Errors}
    MessageBox MB_OK|MB_ICONSTOP "无法写入安装信息，请检查目录权限与剩余空间。" /SD IDOK
    Abort
  ${EndIf}
  WriteRegStr HKCU "Software\StockWidget" "InstallDir" "$INSTDIR"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "DisplayName" "StockWidget (${ARCH})"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "DisplayVersion" "${VERSION}"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "Publisher" "sbr0574"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "DisplayIcon" "$INSTDIR\StockWidget.exe"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegDWORD HKCU "${UNINSTALL_KEY}" "NoModify" 1
  WriteRegDWORD HKCU "${UNINSTALL_KEY}" "NoRepair" 1
  CreateShortcut "$SMPROGRAMS\StockWidget.lnk" "$INSTDIR\StockWidget.exe"
SectionEnd

Section "Uninstall"
  SetShellVarContext current
  ReadRegStr $0 HKCU "Software\StockWidget" "InstallDir"
  ${If} $0 != $INSTDIR
  ${OrIfNot} ${FileExists} "$INSTDIR\${LOCATION}"
    Abort "安装目录与登记信息不一致，已保留文件。"
  ${EndIf}
  !include "${UNINSTALL_FILES}"
  Delete "$INSTDIR\${LOCATION}"
  Delete "$INSTDIR\Uninstall.exe"
  Delete "$SMPROGRAMS\StockWidget.lnk"
  DeleteRegKey HKCU "${UNINSTALL_KEY}"
  DeleteRegValue HKCU "Software\StockWidget" "InstallDir"
  DeleteRegKey /ifempty HKCU "Software\StockWidget"
  RMDir "$INSTDIR"
SectionEnd
