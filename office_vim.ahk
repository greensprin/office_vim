#Requires AutoHotkey v2.0
#SingleInstance Force

; Office Vim
;   Excel・PowerPoint・OneNote の中だけで Vim 風のキー操作をする。
;   それ以外のアプリでは、キー操作を一切変えない。
;
;   - OneNote / PowerPoint : vim_ahk（vendor/vim_ahk）をそのまま使う
;   - Excel                : 表操作レイヤー（lib/excel_vim.ahk）を自作
;
;   一時停止 / 再開 : Ctrl+Alt+Shift+S
;   設定画面        : Ctrl+Alt+Shift+V（vim_ahk の設定。保存先は %AppData%\AutoHotkey\office_vim.ini）

; j などを押しっぱなしにしたときに「ホットキーが多すぎる」警告を出さない
A_MaxHotkeysPerInterval := 1000

; ---- vim_ahk の設定（OneNote / PowerPoint）------------------------------
; 対象アプリは OneNote と PowerPoint だけ（Excel は自作レイヤーが担当）
VimGroup := "ahk_exe ONENOTE.EXE,ahk_exe POWERPNT.EXE"
; 日本語の変換中の Esc / Ctrl+[ は変換を取り消すだけ（ノーマルモードには入らない）
VimEscNormalDirect := 0
VimCtrlBracketNormalDirect := 0
; 挿入モードに戻ったら、前の IME 状態に戻す
VimRestoreIME := 1
; ノーマルモードで割り当ての無い文字キーは何もしない
VimDisableUnused := 2
; モードはトレイアイコンで表示（ツールチップは出さない）
VimVerbose := 1
VimIconCheckInterval := 1000

#Include %A_LineFile%\..\vendor\vim_ahk\lib\vim_ahk.ahk
#Include %A_LineFile%\..\lib\office_vim.ahk
#Include %A_LineFile%\..\lib\excel_vim.ahk

; ---- Office Vim の設定 ----------------------------------------------------
; OneNote / PowerPoint で、文字を編集している欄（キャレットがある）でだけ Vim を効かせる。
; PowerPoint で Vim がまったく効かない場合は false にする。
OfficeVim.RequireCaret := true

; 単体の vim_ahk と設定ファイルを分ける
VimIni.Ini_Default := "office_vim.ini"

OfficeVim.Patch()
Vim := VimAhk(A_LineFile "\..\vendor\vim_ahk\vim.ahk")
OfficeVim.Start()
