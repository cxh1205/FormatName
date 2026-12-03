; FormatName NSIS 安装钩子。
;
; Tauri 的默认模板会在安装结束时无条件创建桌面与开始菜单快捷方式。
; 这里在 POSTINSTALL 阶段询问用户是否保留它们；选择“否”就删除对应快捷方式，
; 效果等同于安装时选择是否创建。快捷方式名称固定为 productName（FormatName）。

!macro NSIS_HOOK_POSTINSTALL
  MessageBox MB_YESNO|MB_ICONQUESTION "Keep the desktop shortcut? / 是否保留桌面快捷方式？" /SD IDYES IDYES +2
    Delete "$DESKTOP\FormatName.lnk"

  MessageBox MB_YESNO|MB_ICONQUESTION "Keep the Start menu shortcut? / 是否保留开始菜单快捷方式？" /SD IDYES IDYES +2
    Delete "$SMPROGRAMS\FormatName.lnk"
!macroend
