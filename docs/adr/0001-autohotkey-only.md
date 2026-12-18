# Excel を含むすべての対象アプリを AutoHotkey だけで実現する

Excel には Vim 風操作の VBA アドイン（vim.xlam、ExcelLikeVim）が既にあるが、使わない。Office 製品全般で同じ Vim 操作にしたく、1つのソフト（AutoHotkey）でまとめて実現できる方が便利だと判断したため。OneNote・PowerPoint は既存の vim_ahk をそのまま使い、vim_ahk に無い Excel の表操作だけを自作して、同じスクリプトにまとめる。

## Consequences

- Excel の操作は、Excel 標準のショートカットキーを送る形で作る。こうするとマクロで元に戻す履歴が消える問題が起きず、Ctrl+Z がそのまま効く。
- 既製のアドインにある 350 以上のコマンドは使えないので、必要なものを自分で足していく。
