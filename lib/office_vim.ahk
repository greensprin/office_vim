; vim_ahk（OneNote / PowerPoint 用）と Excel レイヤーをつなぐ部分
;
; vim_ahk 本体（vendor/vim_ahk）は書き換えず、ここで次の 2 つのメソッドだけ差し替える。
;   - VimAhk.IsVimGroup   : OneNote / PowerPoint では「文字を編集している欄（キャレットがある）」
;                           でだけ Vim を効かせる
;   - VimState.StatusCheck: Excel にいるときは、Excel レイヤーの状態をトレイアイコンに出す

class OfficeVim {
  ; true: OneNote / PowerPoint でキャレットがあるときだけ Vim を効かせる
  ; （PowerPoint で Vim がまったく効かない場合は false にする）
  static RequireCaret := true
  static Version := "2026-12-19 #4"

  static TickInterval := 50
  static LastFg := 0
  static LastTip := ""
  static OrigIsVimGroup := ""

  ; VimAhk(...) を作る前に呼ぶ
  static Patch() {
    this.OrigIsVimGroup := VimAhk.Prototype.GetMethod("IsVimGroup")
    VimAhk.Prototype.DefineProp("IsVimGroup", {Call: OfficeVim_IsVimGroup})
    VimState.Prototype.DefineProp("StatusCheck", {Call: OfficeVim_StatusCheck})
  }

  ; VimAhk(...) を作ったあとに呼ぶ
  static Start() {
    ExcelVim.Start()
    Hotkey("^!+d", OfficeVim_Diagnose)   ; 診断（どのアプリでも）
    SetTimer(OfficeVim_Tick, this.TickInterval)
  }

  ; Ctrl+Alt+Shift+D：今の判定状態を表示する（不具合の調査用）
  ; メッセージボックスの上で Ctrl+C を押すと、表示内容をコピーできる。
  static Diagnose() {
    info := this.GuiThreadInfo()
    root := info.focus ? DllCall("GetAncestor", "Ptr", info.focus, "UInt", 2, "Ptr") : 0
    fg := DllCall("GetForegroundWindow", "Ptr")
    fgClass := this.ClassOf(fg)
    fgElevated := "不明"
    try fgElevated := this.IsElevated(WinGetPID("ahk_id " fg))
    msg := "Office Vim 版: " this.Version
      . "`nAutoHotkey: " A_AhkVersion " (" (A_PtrSize * 8) "bit)、管理者として実行: " (A_IsAdmin ? "はい" : "いいえ")
      . "`n前面アプリが管理者として実行: " fgElevated
      . "`nOffice Vim 有効: " (Vim.Enabled ? "はい" : "いいえ（一時停止中）")
      . "`n前面ウィンドウのクラス: " fgClass
      . "`nフォーカスのクラス: " this.ClassOf(info.focus)
      . "`nフォーカスの最上位ウィンドウ: " this.ClassOf(root)
      . "`nキャレット: " (info.caret ? "あり" : "なし")
      . "`n--- Excel ---"
      . "`n判定: " ExcelVim.FocusKind()
      . "`nVim 操作が効く状態: " (ExcelVim.GridActive() ? "はい" : "いいえ")
      . "`nモード: " ExcelVim.Mode
      . "`nリボン操作中扱いの残り: " Max(0, ExcelVim.BypassUntil - A_TickCount) " ms"
      . "`n最後にリボン操作中になったきっかけ: " ExcelVim.BypassInfo
      . "`n最後に受け取ったキー: " ExcelVim.LastKeyInfo
      . "`n--- vim_ahk（OneNote / PowerPoint）---"
      . "`n対象アプリ: " (this.InVimApp() ? "はい" : "いいえ")
      . "`nモード: " Vim.State.Mode
    MsgBox(msg, "Office Vim 診断")
  }

  ; vim_ahk の対象アプリ（キャレットの有無は見ない）にいるか
  static InVimApp() => this.OrigIsVimGroup.Call(Vim)

  static Tick() {
    fg := DllCall("GetForegroundWindow", "Ptr")
    if (fg != this.LastFg) {
      this.LastFg := fg
      this.OnWindowChanged()
    }
    ExcelVim.Tick()

    tip := Vim.Enabled ? "Office Vim" : "Office Vim（停止中: Ctrl+Alt+Shift+S で再開）"
    if (tip != this.LastTip) {
      this.LastTip := tip
      A_IconTip := tip
      try Vim.State.StatusCheck()
    }
  }

  ; OneNote / PowerPoint に切り替えたら、ノーマルモードから始める
  static OnWindowChanged() {
    try {
      if this.InVimApp() {
        st := Vim.State
        if (st.Mode != "Vim_Normal") {
          if (st.Mode == "Insert")
            st.LastIME := VIM_IME_GET()   ; i で挿入モードに戻ったとき、この状態に戻す
          st.SetMode("Vim_Normal", 0, 0)
        }
        if VIM_IME_GET()
          VIM_IME_SET(0)
      }
      Vim.State.StatusCheck()
    }
  }

  ; そのプロセスが管理者として（昇格して）動いているか。
  ; 管理者で動いているアプリには、普通に起動した AutoHotkey のキー操作が届かない。
  static IsElevated(pid) {
    h := DllCall("OpenProcess", "UInt", 0x1000, "Int", 0, "UInt", pid, "Ptr")  ; PROCESS_QUERY_LIMITED_INFORMATION
    if !h
      return "不明"
    res := "取得できない（管理者として実行中の可能性あり）"
    tok := 0
    if DllCall("advapi32\OpenProcessToken", "Ptr", h, "UInt", 0x0008, "Ptr*", &tok) {  ; TOKEN_QUERY
      buf := Buffer(4, 0)
      ret := 0
      if DllCall("advapi32\GetTokenInformation", "Ptr", tok, "Int", 20, "Ptr", buf, "UInt", 4, "UInt*", &ret)  ; TokenElevation
        res := NumGet(buf, 0, "UInt") ? "はい" : "いいえ"
      DllCall("CloseHandle", "Ptr", tok)
    }
    DllCall("CloseHandle", "Ptr", h)
    return res
  }

  ; 前面のスレッドで、フォーカスのあるウィンドウとキャレットのあるウィンドウ
  static GuiThreadInfo() {
    size := 8 + 6 * A_PtrSize + 16
    buf := Buffer(size, 0)
    NumPut("UInt", size, buf, 0)
    if !DllCall("GetGUIThreadInfo", "UInt", 0, "Ptr", buf)
      return {focus: 0, caret: 0}
    return {focus: NumGet(buf, 8 + A_PtrSize, "Ptr"), caret: NumGet(buf, 8 + 5 * A_PtrSize, "Ptr")}
  }

  static ClassOf(hwnd) {
    if !hwnd
      return ""
    buf := Buffer(512, 0)
    DllCall("GetClassNameW", "Ptr", hwnd, "Ptr", buf, "Int", 256)
    return StrGet(buf, "UTF-16")
  }
}

OfficeVim_Tick() => OfficeVim.Tick()
OfficeVim_Diagnose(*) => OfficeVim.Diagnose()

OfficeVim_IsVimGroup(this) {
  if !OfficeVim.OrigIsVimGroup.Call(this)
    return false
  return !OfficeVim.RequireCaret || OfficeVim.GuiThreadInfo().caret != 0
}

OfficeVim_StatusCheck(this) {
  interval := this.Vim.Conf["VimIconCheckInterval"]["val"]
  if WinActive("ahk_class XLMAIN")
    this.Vim.Icon.SetIcon(ExcelVim.IconMode(), interval)
  else if this.Vim.IsVimGroup()
    this.Vim.Icon.SetIcon(this.Mode, interval)
  else
    this.Vim.Icon.SetIcon("Disabled", interval)
}
