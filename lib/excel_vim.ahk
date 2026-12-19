; Excel の表操作レイヤー（ノーマル／ビジュアルモード）
;
; 方針（docs/adr/0001-autohotkey-only.md）:
;   - 操作はすべて Excel 標準のショートカットキーを送って実現する。
;     マクロを使わないので、元に戻す（Ctrl+Z）の履歴が消えない。
;   - 今どの状態か（表／セル編集中／それ以外）は、フォーカスのあるウィンドウの
;     種類だけで判定する。Excel の COM には触らない（編集中に呼ぶとエラーになり、遅い）。
;       EXCEL7 = シートの表、EXCEL6 = セル内の編集、EXCEL< = 数式バー
;   - セル編集中・ダイアログ・リボン操作中は何もしない（Excel の普段の動き）。

class ExcelVim {
  ; "Normal" / "Visual" / "VisualLine"（表にいるときの状態）
  static Mode := "Normal"
  static Pending := ""        ; 2 文字コマンドの 1 文字目（g / d / y）
  static Count := ""          ; 回数指定（5j の 5）
  static LastIME := 0         ; セル編集を抜けたときの IME 状態（挿入モードに戻るときに復元）
  static GuardUntil := 0      ; i/a/s を押した直後、Excel が編集に入るまで待つ時間
  static BypassUntil := 0     ; Alt / F10 を単独で押したあと（リボンのキーヒント中）、何もしない時間
  static AltAlone := false    ; Alt / F10 が、ほかのキーと組み合わせずに押されているか
  static BypassInfo := "まだ無し"  ; 診断用：最後に「リボン操作中」になったきっかけ
  static LastKeyInfo := "まだ無し" ; 診断用：最後に受け取ったキー
  static LastKind := "none"
  static Linewise := false    ; 直前のヤンクが行単位（yy / V→y）か
  static YankAt := 0
  static Monitor := ""        ; Alt / F10 の監視用 InputHook

  ; ---- 起動 -------------------------------------------------------------

  static Start() {
    HotIf(ExcelVim_GridCond)
    ; キー名はホットキー名（ThisHotkey）からではなく、登録時に渡しておく。
    ; vim_ahk が同じキーを「~j」などの名前で先に登録しているため、
    ; ThisHotkey は「$j」ではなく「~j」になることがある。
    for name in this.KeyNames()
      Hotkey("$" name, ExcelVim_OnKey.Bind(name))
    Hotkey("$Esc", ExcelVim_OnEsc)

    HotIf(ExcelVim_ExcelCond)
    Hotkey("$^[", ExcelVim_OnCtrlBracket)
    HotIf()

    OnClipboardChange(ExcelVim_OnClipboardChange)

    ; Alt / F10 が「単独で」押されたこと（＝リボンのキーヒント）を知るための監視。
    ; キーは一切止めない。Alt+Tab、Alt+` での IME 切り替え、Ctrl+Alt+Shift+D などの
    ; 組み合わせは対象外。
    ih := InputHook("V L0 I")
    ih.NotifyNonText := true
    ih.KeyOpt("{LAlt}{RAlt}{F10}", "N")
    ih.OnKeyDown := ExcelVim_OnMonitorDown
    ih.OnKeyUp := ExcelVim_OnMonitorUp
    ih.Start()
    this.Monitor := ih
  }

  ; ノーマルモードで受け取るキー。ここに無いキー（Ctrl 付き、矢印、Enter、
  ; F キーなど）は Excel にそのまま届く。ここにあって割り当てが無いキーは何もしない。
  static KeyNames() {
    keys := []
    Loop 26 {
      c := Chr(96 + A_Index)
      keys.Push(c, "+" c)
    }
    Loop 10 {
      d := A_Index - 1
      keys.Push(String(d), "+" d, "Numpad" d)
    }
    for k in ["NumpadDot", "NumpadDiv", "NumpadMult", "NumpadSub", "NumpadAdd", "Space"]
      keys.Push(k)
    ; 記号キー（US / JIS どちらの配列でも同じ仮想キー）
    for vk in ["vkBA", "vkBB", "vkBC", "vkBD", "vkBE", "vkBF", "vkC0", "vkDB", "vkDC", "vkDD", "vkDE", "vkE2"]
      keys.Push(vk, "+" vk)
    return keys
  }

  ; キー名（KeyNames の要素）→ コマンド文字。割り当てが無ければ ""。
  static KeyOf(hk) {
    static sym := Map("+4", "$", "+vkDB", "{", "+vkDD", "}", "vkBF", "/")
    hk := LTrim(hk, "$~*")
    if sym.Has(hk)
      return sym[hk]
    if RegExMatch(hk, "^Numpad(\d)$", &m)
      return m[1]
    if RegExMatch(hk, "^[a-z0-9]$")
      return hk
    if RegExMatch(hk, "^\+([a-z])$", &m)
      return StrUpper(m[1])
    return ""
  }

  ; ---- 状態の判定 --------------------------------------------------------

  ; "grid"（表）/ "edit"（セル編集中・数式バー）/ "other"（Excel 内のそれ以外）/ "none"（Excel 以外）
  static FocusKind() {
    focus := OfficeVim.GuiThreadInfo().focus
    if !focus
      return WinActive("ahk_class XLMAIN") ? "other" : "none"
    root := DllCall("GetAncestor", "Ptr", focus, "UInt", 2, "Ptr")  ; GA_ROOT
    if (OfficeVim.ClassOf(root) != "XLMAIN")
      return "none"
    cls := OfficeVim.ClassOf(focus)
    if (cls == "EXCEL7")
      return "grid"
    if (cls == "EXCEL6" || cls == "EXCEL<")
      return "edit"
    return "other"
  }

  static GridActive() {
    if !IsSet(Vim) || !Vim.Enabled
      return false
    now := A_TickCount
    if (now < this.GuardUntil || now < this.BypassUntil)
      return false
    return this.FocusKind() == "grid"
  }

  static ExcelActive() {
    return IsSet(Vim) && Vim.Enabled && WinActive("ahk_class XLMAIN")
  }

  static InVisual() => InStr(this.Mode, "Visual")

  ; トレイアイコン用（vim_ahk のアイコン名）
  static IconMode() {
    if !Vim.Enabled
      return "Disabled"
    kind := this.FocusKind()
    if (kind == "edit")
      return "Insert"
    if (kind != "grid" || A_TickCount < this.BypassUntil)
      return "Disabled"
    return this.InVisual() ? "Visual" : "Normal"
  }

  ; 50ms ごとに呼ばれる。状態が変わった瞬間だけ処理する。
  static Tick() {
    kind := this.FocusKind()
    if (kind == this.LastKind)
      return
    prev := this.LastKind
    this.LastKind := kind
    this.GuardUntil := 0
    this.BypassUntil := 0
    if !Vim.Enabled   ; 一時停止中は IME にも触らない
      return

    if (prev == "edit") {
      ; セル編集を抜けた：そのときの IME 状態を覚えておく
      try this.LastIME := VIM_IME_GET()
    }
    if (kind == "grid") {
      ; 表に戻った（Enter / Esc で編集を抜けた、ダイアログを閉じた、Excel に切り替えた）
      ; → ノーマルモード、IME はオフ
      this.Mode := "Normal"
      this.Reset()
      this.ImeOff()
    } else if (kind == "edit" && prev != "edit") {
      ; セル編集に入った（i / a / s、ダブルクリック、F2 など）→ IME を前の状態に戻す
      this.RestoreIME()
    }
    try Vim.State.StatusCheck()
  }

  ; ---- キー入力 ----------------------------------------------------------

  static OnKey(hk) {
    Critical("On")
    k := this.KeyOf(hk)
    this.LastKeyInfo := hk " → 「" k "」（" FormatTime(, "HH:mm:ss") "）"
    if (k == "") {
      this.Reset()
      return
    }
    this.Dispatch(k)
  }

  static Dispatch(k) {
    ; 回数指定（先頭の 0 は「行の先頭へ」）
    if (this.Pending == "" && IsDigit(k) && !(k == "0" && this.Count == "")) {
      if (StrLen(this.Count) < 3)
        this.Count .= k
      return
    }
    n := (this.Count == "") ? 1 : Integer(this.Count)

    if (this.Pending != "") {
      ; 2 文字コマンド。知らない組み合わせ（gx、dj など）は 2 文字とも捨てる
      ; （2 文字目を単独で実行すると、x などで値を消してしまうため）
      seq := this.Pending k
      this.Reset()
      this.Run(seq, n)
      return
    }

    if (k == "g" || (!this.InVisual() && (k == "d" || k == "y"))) {
      this.Pending := k
      return
    }
    this.Run(k, n)
    this.Count := ""
  }

  ; コマンドを実行する。割り当ての無いものは何もしない（押し間違いで値を上書きしない）。
  static Run(seq, n) {
    v := this.InVisual() ? "+" : ""
    switch seq, true {
      ; ---- 移動（ビジュアル中は範囲を広げる）
      case "h": Send(v "{Left " n "}")
      case "j": Send(v "{Down " n "}")
      case "k": Send(v "{Up " n "}")
      case "l": Send(v "{Right " n "}")
      case "w": Send("^" v "{Right " n "}")
      case "b": Send("^" v "{Left " n "}")
      case "}": Send("^" v "{Down " n "}")
      case "{": Send("^" v "{Up " n "}")
      case "0": Send(v "{Home}")
      case "$": Send("{End}" v "{Right}")
      case "gg": Send("^" v "{Home}")
      case "G": Send("^" v "{End}")

      ; ---- シート
      case "gt":
        this.ExitVisual()
        Send("^{PgDn " n "}")
      case "gT":
        this.ExitVisual()
        Send("^{PgUp " n "}")

      ; ---- 挿入モード（セル編集）へ
      case "i", "a", "A":
        this.EnterInsert("{F2}")
      case "s":
        this.EnterInsert("{BS}")

      ; ---- 行の操作
      case "dd":
        this.SelectRows(n)
        Send("^{NumpadSub}+{BS}")
      case "yy":
        this.SelectRows(n)
        this.Yank(true)
        Send("^c+{BS}")
      case "o":
        Send("{Esc}{Down}")   ; Esc: コピー中の枠を消す（消さないと Excel が「コピーしたセルの挿入」になる）
        this.SelectRows(n)
        Send("^{NumpadAdd}+{BS}")
      case "O":
        Send("{Esc}")
        this.SelectRows(n)
        Send("^{NumpadAdd}+{BS}")

      ; ---- ビジュアルモード
      case "v":
        if (this.Mode == "Visual")
          this.ExitVisual()
        else
          this.SetMode("Visual")
      case "V":
        if (this.Mode == "VisualLine") {
          this.ExitVisual()
        } else {
          this.ImeOff()
          Send("+{Space}")
          this.SetMode("VisualLine")
        }

      ; ---- 削除・コピー・貼り付け
      case "x", "d":
        ; d はビジュアル中にだけここに来る（ノーマルでは dd 待ちになる）
        if (this.Mode == "VisualLine")
          Send("^{NumpadSub}")
        else
          Send("{Delete}")
        this.ExitVisual()
      case "y":
        this.Yank(this.Mode == "VisualLine")
        Send("^c")
        this.ExitVisual()
      case "p", "P":
        if this.InVisual() {
          Send("^v")
          this.ExitVisual()
        } else if this.Linewise {
          ; 行単位でコピーしたもの：下（P は上）に「コピーしたセルの挿入」
          this.ImeOff()
          Send((seq == "p" ? "{Down}" : "") "+{Space}^{NumpadAdd}+{BS}")
        } else {
          Send("^v")
        }

      ; ---- 元に戻す・検索
      case "u":
        Loop n
          Send("^z")
      case "/":
        this.ExitVisual()
        Send("^f")
      case "n": Send("+{F4 " n "}")
      case "N": Send("^+{F4 " n "}")

    }
  }

  static OnEsc() {
    Critical("On")
    if this.InVisual()
      Send("+{BS}")
    this.SetMode("Normal")
    this.Reset()
    Send("{Esc}")   ; コピー中の枠を消すなど、Excel 本来の Esc も効かせる
  }

  ; Ctrl+[ は Esc と同じ扱い（Excel 本来の「参照元のセルを選択」は使わない）
  static OnCtrlBracket() {
    if (this.FocusKind() == "grid" && A_TickCount >= this.BypassUntil)
      this.OnEsc()
    else
      Send("{Esc}")
  }

  ; ---- 補助 --------------------------------------------------------------

  static SetMode(mode) {
    this.Mode := mode
    try Vim.State.StatusCheck()
  }

  static ExitVisual() {
    if this.InVisual() {
      Send("+{BS}")   ; 選択をアクティブセルだけに戻す
      this.SetMode("Normal")
    }
  }

  static Reset() {
    this.Pending := ""
    this.Count := ""
  }

  ; 今の行から n 行を、行全体として選択する
  static SelectRows(n) {
    this.ImeOff()   ; IME がオンだと Shift+Space が全角スペース扱いになることがある
    Send("+{Space}")
    if (n > 1)
      Send("+{Down " (n - 1) "}")
  }

  static EnterInsert(keys) {
    this.Reset()
    this.Mode := "Normal"
    Send(keys)
    this.GuardUntil := A_TickCount + 400  ; Excel が編集に入るまでの打鍵は、そのまま Excel へ
    this.RestoreIME()
  }

  static ImeOff() {
    try {
      if VIM_IME_GET()
        VIM_IME_SET(0)
    }
  }

  static RestoreIME() {
    if (Vim.Conf["VimRestoreIME"]["val"] == 1)
      try VIM_IME_SET(this.LastIME)
  }

  static Yank(linewise) {
    this.Linewise := linewise
    this.YankAt := A_TickCount
  }

  static OnClip() {
    ; 自分のヤンク以外でクリップボードが変わったら、行単位の扱いをやめる
    if (A_TickCount - this.YankAt > 1500)
      this.Linewise := false
  }

  static IsAltOrF10(vk) => (vk == 0x12 || vk == 0xA4 || vk == 0xA5 || vk == 0x79)

  static OnMonitorDown(vk) {
    ; Alt / F10 を押した直後は true。押している間にほかのキーが来たら false。
    this.AltAlone := this.IsAltOrF10(vk)
  }

  static OnMonitorUp(vk) {
    ; ホットキーに使われたキー（Ctrl+Alt+Shift+D の D など）は監視に届かないことがあるので、
    ; 「直前に押されたキーが Alt / F10 自身か」も確かめる。
    if !(this.AltAlone && this.IsAltOrF10(vk) && A_PriorKey ~= "^(LAlt|RAlt|Alt|F10)$")
      return
    this.AltAlone := false
    if !WinActive("ahk_class XLMAIN")
      return
    if (A_TickCount < this.BypassUntil)
      this.BypassUntil := 0                    ; もう一度単独で押した → キーヒントが閉じる
    else {
      this.BypassUntil := A_TickCount + 4000   ; キーヒントが開く
      this.BypassInfo := A_PriorKey " を単独で押した（" FormatTime(, "HH:mm:ss") "）"
    }
  }
}

; Hotkey / HotIf / InputHook から呼ぶための関数
ExcelVim_GridCond(*) => ExcelVim.GridActive()
ExcelVim_ExcelCond(*) => ExcelVim.ExcelActive()
ExcelVim_OnKey(name, *) => ExcelVim.OnKey(name)
ExcelVim_OnEsc(*) => ExcelVim.OnEsc()
ExcelVim_OnCtrlBracket(*) => ExcelVim.OnCtrlBracket()
ExcelVim_OnClipboardChange(*) => ExcelVim.OnClip()
ExcelVim_OnMonitorDown(ih, vk, sc) => ExcelVim.OnMonitorDown(vk)
ExcelVim_OnMonitorUp(ih, vk, sc) => ExcelVim.OnMonitorUp(vk)
