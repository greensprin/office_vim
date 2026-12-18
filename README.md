# Office Vim

Excel・OneNote・PowerPoint の中だけで、Vim 風のキー操作をするための AutoHotkey スクリプトです。
それ以外のアプリでは、キー操作を一切変えません。

- **Excel**：表の操作（セル間の移動・範囲選択・行の操作・コピー／貼り付け）を Vim 風にする。自作部分（`lib/excel_vim.ahk`）。
- **OneNote / PowerPoint**：文字を編集している欄で、Vim 風の文字編集をする。[vim_ahk](https://github.com/rcmdnk/vim_ahk) v0.17.2（MIT ライセンス）をそのまま同梱（`vendor/vim_ahk`）。

用語は [CONTEXT.md](CONTEXT.md)、「なぜ AutoHotkey だけで作るのか」は [docs/adr/0001-autohotkey-only.md](docs/adr/0001-autohotkey-only.md) にあります。

## 使い始める

1. **AutoHotkey v2** を公式サイト（https://www.autohotkey.com/）からインストールする。
   会社の PC では、先に社内のルールで使ってよいか確認してください。
2. このフォルダーを好きな場所に置く（Git で管理する場合は `git clone`）。
3. **最初に文法チェックをする**（PowerShell で、このフォルダーに移動してから）：
   ```powershell
   & "C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe" /ErrorStdOut /Validate office_vim.ahk 2>&1 | Out-String; "exit=$LASTEXITCODE"
   ```
   `exit=0` だけが表示されれば OK。エラーが出たら、その内容を Claude Code に貼ってください。
   （`| Out-String` を付けないと、PowerShell が AutoHotkey の終了を待たずに進み、結果が表示されません）
4. `office_vim.ahk` をダブルクリックして起動する。タスクトレイに Vim のアイコンが出ます。
5. 慣れたら、ログイン時に自動で起動させる：`Win+R` → `shell:startup` で開いたフォルダーに、
   `office_vim.ahk` のショートカットを置く。

## 共通の操作

| キー | 動き |
|---|---|
| Esc / Ctrl+[ | ノーマルモードへ。そのとき日本語入力（IME）はオフになる |
| Ctrl+Alt+Shift+S | 一時停止／再開（3 つのアプリすべて） |
| Ctrl+Alt+Shift+V | 設定画面（vim_ahk のもの。保存先は `%AppData%\AutoHotkey\office_vim.ini`） |
| Ctrl+Alt+Shift+D | 診断（今の判定状態を表示。うまく動かないときに使う） |

- どのアプリも、切り替えたときはノーマルモードから始まります。
- 今のモードは、タスクトレイのアイコンで分かります（ノーマル／挿入／ビジュアル／無効）。
- 挿入モードに戻ると、前回挿入モードを抜けたときの IME 状態（オン／オフ）に戻ります。
- 日本語の変換中に押した Esc は、変換を取り消すだけです（ノーマルモードには入りません）。

## Excel（表にいるとき＝ノーマルモード）

数字を先に押すと回数指定になります（`5j`、`3dd` など）。

| キー | 動き |
|---|---|
| h j k l | 1 セル移動 |
| w / b | 右／左の、データがある端まで（Ctrl+→ / Ctrl+←） |
| } / { | 下／上の、データがある端まで（Ctrl+↓ / Ctrl+↑） |
| 0 / $ | 行の先頭へ／行のデータの末尾へ |
| gg / G | A1 へ／データの最後のセルへ |
| i, a | セル編集に入る（F2）＝挿入モード |
| s | 中身を消して入力を始める |
| x | セルの中身を消す |
| dd / yy | 行を削除／行をコピー |
| o / O | 下／上に空の行を挿入 |
| v / V | ビジュアル選択（hjkl などで範囲を広げる）／行単位のビジュアル選択 |
| y / d（ビジュアル中） | 選択範囲をコピー／中身を消す（行単位のビジュアル中の d は行の削除） |
| p / P | 貼り付け（行単位でコピーしたときは、下／上に行として挿入） |
| u | 元に戻す |
| / , n , N | 検索、次を検索、前を検索 |
| gt / gT | 次のシート／前のシート |

- 割り当てのない文字キーは何もしません（押し間違いでセルの値を上書きしないため）。
- Ctrl 付きのキーは Excel 標準のままです（Ctrl+D、Ctrl+R、Ctrl+Y なども普段どおり）。例外は Ctrl+[ だけで、Excel 本来の「参照元のセルを選択」は使えなくなります（「数式」タブからは使えます）。
- セル編集中、ダイアログ、Alt / F10 のリボン操作中は、Excel の普段の動きです。
  - セル編集中の Esc は、Excel 標準どおり入力を取り消してノーマルモードに戻ります。
  - Enter で確定すると、Excel 標準どおり下のセルへ移動します。
- すべて Excel 標準のショートカットキーを送って動かしているので、Ctrl+Z（`u`）で元に戻せます。

## OneNote / PowerPoint

vim_ahk の操作がそのまま使えます（`i` `a` `o` `hjkl` `w` `b` `dd` `yy` `p` `v` など。一覧は `vendor/vim_ahk/README.md`）。
文字を編集している欄（キャレットがある所）でだけ効きます。スライド一覧やページ一覧では普段どおりです。

## 実機で確かめてほしいこと

ここ（Linux）では AutoHotkey を動かせなかったので、Windows での動作は未確認です。次の順に試してください。

1. **文法チェック**（上の手順 3）が `0` になる。
2. **普段使いに影響しない**：メモ帳やブラウザで `hjkl` がそのまま文字として入る。
3. **Excel の基本**：表で `j` `k` が動く。`i` でセル編集に入り、日本語が普通に打てる。Enter / Esc で表に戻るとアイコンがノーマルになる。
4. **Excel の行操作と元に戻す**：`dd` で行が消え、`u` で戻る。`yy` → `p` で下に行が挿入される。
5. **リボン**：Alt を押してキーヒント（H など）を順に押し、リボンの操作がふつうにできる。
6. **IME**：セル編集中に IME をオンにして確定 → 表で `j` が動く → `i` で入ると IME がオンに戻っている。
7. **PowerPoint / OneNote**：テキストボックスの中で Esc → `hjkl` が動く。スライド一覧ではキーが普段どおり。
   PowerPoint で Vim がまったく効かないときは、`office_vim.ahk` の `OfficeVim.RequireCaret := true` を `false` にする。
8. **一時停止**：Ctrl+Alt+Shift+S で 3 アプリとも普段の動きに戻り、もう一度押すと戻る。

うまく動かないときは、何をしたら何が起きたかを Claude Code に伝えてください。

## 分かっている制限

- Excel のビジュアル中にマウスでクリックしても、ビジュアルのままです（Esc で抜けてください）。マウスの監視は、動作を重くしないためにあえて入れていません。
- 行単位でコピー（`yy`）したあとに Esc を押すか `o` / `O` を使うと、Excel のコピー状態が消えます。そのあとの `p` は、空の行の挿入になります。
- Alt（または F10）を**単独で**押して離してから約 4 秒間は、リボンのキーヒント操作のために Excel 側の Vim 操作を止めます（もう一度 Alt を単独で押すか、フォーカスが動けばすぐ戻ります）。Alt+Tab や Alt+` などの組み合わせでは止まりません。
- `5G`（5 行目へ）、`.`（直前の操作の繰り返し）、`d}` のような「操作＋移動」は未対応です。

## 構成

```
office_vim.ahk          起動するファイル（設定もここ）
lib/office_vim.ahk      vim_ahk と Excel レイヤーをつなぐ部分（vim_ahk 本体は書き換えない）
lib/excel_vim.ahk       Excel の表操作レイヤー
vendor/vim_ahk/         vim_ahk v0.17.2（MIT）
CONTEXT.md              用語集
docs/adr/               判断の記録
```
