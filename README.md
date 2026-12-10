# IguanaTex LuaLaTeX edition (1.65.6)

IguanaTex 1.62.1（no-svg-convert 版）を `iguanatex改善案.jpg` に沿って作り直した PowerPoint アドインです。

## 改善案への対応

| 改善案 | 実装 |
|---|---|
| 1. LuaLaTeX への一本化 | エンジン選択 UI と pdflatex / xelatex / platex / TeX2img / latexmk / Tectonic の分岐・設定を削除しました。 |
| 2. Shape 出力への一本化 | Picture（PNG/EMF）出力、DPI、透過、Convert to Shape/Picture、Insert vector graphics file を削除しました。出力は常に SVG 図形です。 |
| 3. 変換オプションの外部設定化 | lualatex のオプション、Ghostscript のコマンドとオプション、dvisvgm のオプションを Main Settings から変更できます。値はレジストリに保存され、XML でエクスポート／インポートできます。 |
| 4. フォント管理 | 欧文・和文・数式フォントを fontspec / luatexja-fontspec / unicode-math で設定します。ユーザーの TeX コードは書き換えません。 |
| 5. リボン再設計 | 専用タブ「IguanaTeX」を追加しました。グループは LaTeX / Size and color / Fonts / Settings の 4 つで、フォント選択の一覧が 3 つあります（各フォント名をそのフォントで表示）。LaTeX ウィンドウはコード入力欄と Generate / Cancel だけになり、ほかの設定はリボンと Main Settings に移りました（下記）。 |

## LaTeX ウィンドウとリボン

LaTeX ウィンドウ（New / Edit LaTeX display）はコード入力欄と Generate / Cancel だけです。**Ctrl+Enter** でも生成できます。文字の拡大・縮小、外部エディタ、折り返しのボタンは入力欄の上に残っています。ウィンドウの大きさ・文字サイズ・折り返しは閉じたときに保存されます。

ほかの設定は次の場所に移りました。

| 旧ウィンドウの項目 | 移動先 |
|---|---|
| Set size / Reset size、Color | リボンの「Size and color」。図形を選んでいるときはその図形の値を表示し、変更するとその場で選択中の図形を再生成します。選んでいないときは新しい図形の設定です |
| Ribbon fonts | リボンの Fonts（「Apply fonts to selection」で選択中の図形に適用） |
| Read from File | リボンの「From .tex file...」（選んだファイルのコードでウィンドウを開き、図形をそのファイルに紐付けます。そのファイルが「Generate from default .tex file」の既定ファイルになります） |
| Use templates | リボンの「Templates」メニュー（テンプレートから新規作成、選択中の図形のコードを保存、削除） |
| Make Default（コード） | 「Templates」メニューの「Use selected display as default code」/「Reset default code」 |
| Temp folder、Debug | Main Settings |
| About | リボンの About |
| Reset format / Fix size | 「Regenerate selection」（一括編集） |

## 変換の流れ

```
lualatex（PDF） → Ghostscript eps2write -dNoOutputFonts（EPS、文字はアウトライン化） → dvisvgm --eps（SVG） → PowerPoint に SVG として挿入
```

`dvisvgm --pdf` は使っていません。理由は次の 2 点です。

- unicode-math の数式フォント（CID フォント）を含む PDF を変換すると、中身が空の SVG になりました（mutool 1.27 使用時）。
- TeX Live 2026 に同梱の Ghostscript 10.07 には対応していません。

また LuaTeX-ja は DVI 出力に対応していないため、DVI を経由する方法も使えません。

分数の横棒・`\sqrt` や `\overline` の線・`\rule`・表の罫線は、この流れでは SVG の「線（stroke）」になり、PowerPoint の画面に表示されないことがあります。そのため挿入前に、水平・垂直の線を同じ太さの塗りつぶし長方形に置き換えています（`Utils.bas` の `ConvertSvgStrokesToFills`）。

### 既定のコマンドライン（Main Settings で変更可）

- `lualatex -shell-escape -interaction=batchmode -halt-on-error`
- `rungs -q -dSAFER -dNoOutputFonts -dBATCH -dNOPAUSE -sDEVICE=eps2write ...`
  - `rungs` は TeX Live 同梱の Ghostscript です。MiKTeX では `mgs`、Mac では `gs` かフルパスを指定してください。
- `dvisvgm --eps --no-fonts=1 ...`
  - 余白が必要なときは `--bbox=1pt` などを追加します。

## フォント設定

リボンの Fonts グループで 3 種類のフォントを一覧から選びます。`(default)` のときは、そのフォントを設定しません。

- 一覧は Office のフォント一覧と同じく、**各フォント名をそのフォント自体で表示** します。
  - 日本語名を持つフォントは日本語名で並びます（例: MS Mincho → ＭＳ 明朝、Yu Gothic → 游ゴシック）。LuaLaTeX に渡す名前は英語名のままで、項目にマウスを乗せると表示されます。
  - 記号フォント（Wingdings など）と TeX Live 同梱の欧文・和文フォントは、名前を普通の書体で表示します。
- Math の一覧では、名前の右に **そのフォントで描いた数式の見本**（∫𝑓(𝑥)d𝑥 = 𝛼 + ∞）も表示します。TeX Live 同梱の数式フォント（Latin Modern Math、TeX Gyre Termes Math など）は、TeX Live のフォントファイルを PowerPoint の中だけで一時的に読み込んで描きます（Windows にはインストールしません）。
- 一覧にない名前や、オプション付きの指定は、一覧の一番下の「Type a font name...」から入力します。
- Mac では一覧の画像を作れないため、項目が空白になります。

### 候補一覧（PC のフォント）

- 候補には **この PC にインストールされているフォント** が並び、その後に TeX Live 同梱のフォント（TeX Gyre、原ノ味、IPAex など）が続きます。
  - Japanese: 日本語用のフォント（OS/2 テーブルに JIS コードページがあるもの）だけを表示します。
  - Math: 数式用のフォント（MATH テーブルを持つもの。例: Cambria Math）だけを表示します。
- 表示するのは LuaLaTeX（luaotfload）が名前で見つけられるフォントだけです。見つからない名前を指定すると、LuaLaTeX が毎回フォント一覧を作り直して遅くなるためです。
- 一覧は初回に `texlua` で作られ、`%APPDATA%\IguanaTex\fontlist3.txt`（UTF-16。表示名、Windows の書体名、TeX Live 数式フォントのファイルも含む）に保存されます。フォントを追加したら「Refresh font list」を押してください。新しいフォントが出ないときは、先に `luaotfload-tool -u` を実行して LuaLaTeX 側のフォント一覧を更新してください。
- 一覧作成のスクリプトは `resources\fontlist.lua` にあります。変更したら `python tools\gen_fontlist_module.py` で `src\FontListScript.bas` を作り直してください。

| 種類 | 挿入される命令 |
|---|---|
| Main | `\usepackage{fontspec}` `\setmainfont{…}` |
| Japanese | `\usepackage{luatexja-fontspec}` `\setmainjfont{…}` |
| Math | `\usepackage{unicode-math}` `\setmathfont{…}` |

- `[Scale=0.95]TeX Gyre Termes` のように、先頭に fontspec のオプションを付けられます。
- Japanese には自動で `Scale=1` が付きます（例: `\setmainjfont[Scale=1]{MS Gothic}`）。
  - LuaTeX-ja は和文フォントを小さめに組むのが標準です（ltjsarticle は欧文の 0.924715 倍、その他のクラスは約 0.962 倍）。そのままだと、20pt の表示で和文が約 18.5pt になり、PowerPoint の 20pt のテキストボックスより小さくなります。
  - `[Scale=0.95]MS Gothic` のように自分で `Scale` を書いた場合は、その値を使います。
  - TeX コードの中で自分で `\setmainjfont` している場合は対象外です。必要ならコード側で `[Scale=1]` を付けてください。
- Math を設定したときは unicode-math に `mathrm=sym` を渡します。`\mathrm`（siunitx の単位など）が本文のフォントではなく数式フォントの立体になります。本文のフォントに戻すには、コードのプリアンブルに `\PassOptionsToPackage{mathrm=text}{unicode-math}` を書いてください。
- 設定は `IguanaTex_tmp_wrapper.tex` の `\AddToHook{begindocument/before}` から差し込みます。プリアンブルの最後（amsmath などの後）で読み込まれ、ログの行番号も元のコードと一致します。
- 使ったフォントは図形のタグ（FONTMAIN / FONTJA / FONTMATH）に保存されます。
  - 再生成するときは、その図形自身のフォントを使います。
  - リボンのフォントに切り替えるには「Apply fonts to selection」を使います。
- 「Apply fonts to selection」を押すと、選択中の図形をリボンのフォントでまとめて再生成します。

## 外部エディタ（Windows）

Main Settings で外部エディタを「Use as default」にすると、New / Edit LaTeX display でコードを外部エディタで開きます。

- 押した後すぐにリボンへ戻るので、エディタを開いたままでも続けて使えます。プロジェクトフォルダ（下記）がないときは、押すたびに temp フォルダに別のファイルを作ります。
- エディタでファイルを保存すると、そのコードで LaTeX ウィンドウが自動で開きます（旧「Reload modified code」）。生成した後にもう一度保存すると、同じ図形を再生成します。
- LaTeX ウィンドウの外部エディタのボタンから開いた場合は、保存するたびにそのウィンドウのコードが更新されます。
- 保存先（上から順に判定）:
  1. pptx と同じフォルダの `<pptx名>_iguanatex`
  2. Main Settings の「Create "<pptx name>_iguanatex" …」がオンなら、`<pptx名>_iguanatex` を作成
  3. それ以外は temp フォルダ（2 日たったファイルは削除）

  プロジェクトフォルダとして使うのは pptx と同じ名前のフォルダだけです（別名で保存した pptx が元の pptx のフォルダを共有しないように）。pptx は使っていたフォルダ名を覚えているので、名前が変わったときは次のように確認します（Windows）。
  - **pptx の名前を変えた**（元の名前の pptx がもうない）: 「フォルダの名前も変えますか？」→ はい で `<新しい名前>_iguanatex` に変更し、紐付けはそのまま使えます。
  - **別名で保存した**（元の pptx が残っている）: 「フォルダをコピーしますか？」→ はい で `<新しい名前>_iguanatex` にコピーし、それぞれ別のファイルを持ちます。
  - いいえ と答えるとそのフォルダは使わず、同じフォルダについては二度と聞きません。
- OneDrive の自動保存中の pptx でも、同期しているローカルフォルダを探します。
- LaTeX ウィンドウの外部エディタのボタンから開いたファイルは、常に temp フォルダに作ります。

## プロジェクトフォルダの .tex ファイルとの紐付け（Windows）

プロジェクトフォルダ（上の 1〜2）があるプレゼンでは、各図形が 1 つの .tex ファイルに紐付きます。**コードは PowerPoint（図形）が正**で、.tex ファイルはアドインが書き出す写しです（git で差分や履歴を見るのに向きます）。サイズ・色・フォントは図形にだけ保存されます。

- **紐付け**: 図形のタグ（IGUANATEXID）とファイル先頭の `% IguanaTeX-ID: …` の行で結び付けます。この行はコードには含まれません。ファイル名を変えても ID で見つけます。
- **ファイル名**: 新しい図形は `slide03_eq01.tex` のように自動で付きます（作成時のスライド番号と連番。並べ替えてもずれは気にしなくて大丈夫です）。
- **書き出すタイミング**: 図形を生成・再生成・Edit したとき、プレゼンを保存したとき、同期したとき。以前に作った図形は Edit したときに ID とファイルができます。
- **Ctrl+Z**: 図形を元に戻すと、次の保存か同期でファイルも戻ったコードになります。
- **PowerPoint の外でファイルを変えた場合**（エディタで直接編集、git で戻すなど）: 上書きはしません。
  - プレゼンを開いたときと、リボンの「Sync with .tex folder」で、ファイルから再生成する / PowerPoint のコードで上書きする / そのままにする を選べます。
  - その図形を Edit したときも、ファイルとPowerPointのどちらのコードを使うか聞きます。
  - 保存のときは何も聞かずに、そのファイルだけ残します。
  - 判定には、アドインが最後に書き出したコードのハッシュ（`<フォルダ>/.iguanatex/written.tsv`）を使います。このフォルダには `.gitignore` があり、git には入りません。
- **コピーした図形**: 同じ ID の図形が 2 つあると、コピーした側の図形に次の Edit・保存・同期で新しい ID とファイルを付けます。元の図形はタグ IGUANATEXOWNER（紐付けたときのスライドと図形の番号）で見分けます（見分けられないとき、例えば旧バージョンで紐付けた図形では、スライド順で前の図形を元とみなします）。
- **ファイルを消した場合**: 次の Edit・保存・同期で図形のコードから作り直します。
- **フォルダの整理**: リボンの「Clean up .tex folder」で、プレゼンのどの図形にも使われていないファイル（図形を削除した後に残ったもの、エクスプローラーで複製したものなど）を、確認してからフォルダ内の `_unused` に移動します。図形はスライド・ノート・スライドマスター／レイアウトから探します。ID の行がないファイルと、外部エディタで編集中のファイルは移動しません。
- **ID のないファイル**: 無視します。「From .tex file...」や「Generate from default .tex file」でプロジェクトフォルダのファイルから生成すると、そのファイルに ID の行を加えて紐付けます。
- PowerPoint を開いたまま紐付いたファイルを保存したときの動き（LaTeX ウィンドウが開く）は、上の外部エディタと同じです。LaTeX ウィンドウを生成せずに閉じた場合、そのファイルは「PowerPoint の外で変えたファイル」として扱われ、上書きされません。

## 必要なもの

- Windows 版 PowerPoint（Microsoft 365 で確認しました）
- TeX Live（lualatex、dvisvgm、rungs、luatexja、unicode-math）
  - 確認した環境は TeX Live 2026 です。
- 初回は luatexja のフォントキャッシュを作るため 20 秒ほどかかります。既定のタイムアウトは 120 秒です。

## インストール

1. 元の IguanaTex アドインを無効にします。両方を有効にするとタブが 2 つ並びます。設定（`HKCU\Software\IguanaTex`）は共有されます。
2. `dist\IguanaTex_LuaLaTeX.ppam` を PowerPoint の［ファイル］→［オプション］→［アドイン］→［PowerPoint アドイン］から追加します。

## ビルド

```powershell
powershell -ExecutionPolicy Bypass -File build\build.ps1
```

- `src\` と `customUI\` から `dist\IguanaTex_LuaLaTeX.pptm`（VBA 編集用）と `.ppam` を生成します。
- 「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にしておく必要があります。

### 開発用ツール（tools\）

| ファイル | 内容 |
|---|---|
| `compile_check.ps1` | VBA のコンパイルチェック |
| `gen_fontlist_module.py` | `resources\fontlist.lua` を VBA モジュールに埋め込む |
| `selftest.ps1` + `SelfTest.bas` | PowerPoint 上での E2E テスト（新規作成、フォント・色、再生成、フォント適用、一括編集、旧 PNG 図形の再生成）。`-Only TestLink` で .tex ファイルとの紐付け、`-Only TestRibbon` でリボンのサイズ・色・テンプレート、`-Only TestExtEditPres` で外部エディタと複数のプレゼン、`-Only TestStaleForm` で LaTeX ウィンドウの閉じ忘れのテスト |
| `uishots.ps1` | リボンとダイアログのスクリーンショット |
| `migrate_forms.ps1` / `set_form_code.py` | フォームのデザイナー移行（作業済み） |

## 互換性

- 元の 1.62 で作った図形（PNG、EMF、SVG、どのエンジンでも）は、再生成すると LuaLaTeX の SVG 図形になります。表示サイズは保たれます。
- このアドインで作った図形には `LATEXENGINEID=3`（lualatex）と `BitmapVector=1`（Shape）が付くので、元のアドインでも開けます。

## 既知の制限

- Mac 用のコードは残していますが、動作は確認していません。
- UI の文言は英語のままです。
- 数式フォント（リボンの Math）を指定すると、プリアンブルで読み込んだ `bm` の `\bm{...}` と amsmath の `\boldsymbol{...}` の中身が出力されず消えます（ログに `Missing character: There is no 𝑒 (U+1D452) in font cmbx10!`）。unicode-math がユーザーのプリアンブルより後（`begindocument/before`）に読み込まれ、`bm` が従来の太字数式フォントを前提に定義済みのためです。数式フォントを「(default)」にするか、`\symbfit{...}`（太字斜体）・`\symbf{...}`（太字立体）を使ってください。
