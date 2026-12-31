# UiPath 変換の指標: 変換し終えた単位の数

道具: `uv run python -W ignore -m tools.uipath_todo_rank <corpus>/uipath`（約 3 秒）。

- **単位**: `project.json` があり `main` のファイルが実在するディレクトリは、プロジェクト 1 つ
  （`generate_project_from_json`。Invoke Workflow File を結線するので、1 ファイル変換で出る
  「unresolved Invoke Workflow File」は結線できなかった呼び出し先だけが残る）。どの main からも
  辿れない .xaml（プロジェクトの外、main が欠けたか拒否されたプロジェクトの中、main から
  呼ばれない部品）は、ファイル 1 つ（`generate_project_python` をそのファイルから呼ぶ）。
  部品の TODO は、それを呼ぶ単位にも数えられる。
- **変換し終えた**: 生成コードに `# TODO:` の行が無く、拒否（例外）もしない。
  `# WARNING` の行（意味の一部が落ちることがある）は数えない。
- **TODO の種類**: `tools.uipath_todo_rank.todo_kind` が、値（引用・数・括弧の中身・名前空間・
  引数名・unknown activity の表示名・Invoke Workflow File の呼び出し先）を除いて作る。
  属性名だけの並び（`[DelayBefore]`、`(ContinueOnError)`）は残す。拒否は
  `refused: <例外>: <文>` という種類になる。`refused: unsupported chained member access: .Rows`
  のように、VB のメンバー名・式ごとには割れたまま（メンバーごとに実装が要るため）。
- **優先順位**: 種類ごとに「その種類だけが残る単位の数」、次に「その種類を含む単位の数」の降順。
- **「だけ」は上限**: TODO や拒否が先のコードを隠すもの（`refused:`、unresolved Invoke
  Workflow File、本体を出さない unknown activity の While/Flowchart など、TryCatch 全体の TODO）は、
  直すと隠れていた TODO が出てくる。その種類の「だけ」の数は、直すと変換し終わる数の上限で
  しかない。末端の TODO（Log Message の Level など）は、「だけ」がそのまま変換し終わる数になる。

## 2026-12-19 の値（feat/uipath-codegen-systemic、e835349 の生成器）

単位 1000（プロジェクト 90・ファイル 910）、変換し終えた 131（うち 29 に `# WARNING`）、
拒否 101、TODO が残る 768。プロジェクトの中の .xaml 738 のうち、どの main からも辿れない
ためにファイルの単位になったのは 613（1035 − 910 = 125 がプロジェクトの単位に含まれる。
main が読めずに拒否されたプロジェクトでは main だけが含まれる）。

その後の変更（2026-12-19、ラウンド 2）: 確かめた変換の無い .NET の型の静的メンバー
（`Environment.NewLine`・`String.Empty` など）を素通しせず TODO にしたため、変換し終えた 128・
拒否 102・TODO 770 になった。減った 3 単位は、実行すると NameError で落ちるコードを出していた。
実機 probe の比較（tests/test_uipath_probe_runs.py）で見つけた。

続けて（ラウンド 3）: 宣言型が DataTable の変数・引数のメンバー（`.Rows`・`.Columns`、`.Count` の
連鎖も。コーパスには .NET の DataTable に無い `.RowCount` もある）を素通しせず TODO
（種類は `unsupported chained member access: .Rows` など）にしたため、変換し終えた 124・拒否 120・TODO 756 になった。
生成コードの DataTable はどの活動でも `.Rows` を持たない（辞書行のリストなど）ので、素通しは
実行時の AttributeError だった。減った 4 単位はそのコードを出していた。拒否の増えた 18 単位は
If・ForEach などの条件・反復の対象に DataTable のメンバーがあるもの（条件式は設計どおり変換全体を
拒否）。1 ファイル変換で例外になるファイルは 99 → 118。

続けて（ラウンド 4）: DataTable の `.Rows.Count`・`.Columns.Count` を辞書行のリストを数える実行時ヘルパーに、
Output Data Table を実機で測った形にし、TableInfo にデータ行のある Build Data Table を TODO にした（知見 332）
ため、変換し終えた 123・拒否 109・TODO 768 になった。拒否から外れた 11 単位の多くは別の TODO が残る。
減った 2 単位は、Build Data Table の行を捨てた（行数が黙って違う）コードを出していた。
1 ファイル変換で例外になるファイルは 118 → 107。

上位（e835349 の生成器での値。その後の変更で少しずれている。だけが残る数 / 含む数。「だけ」が上限のものは †）:

| だけ | 含む | 種類 |
|---:|---:|---|
| 65† | 217 | unresolved Invoke Workflow File |
| 45† | 45 | refused: State Machine のルート（v1 の範囲外） |
| 29 | 233 | argument(…) … are Out/InOutArgument（ByRef の書き戻し） |
| 17 | 108 | Log Message with unconfirmed Level |
| 12† | 12 | refused: unsupported chained member access: .Rows |
| 9 | 18 | unknown activity: AnchorBase |

「unresolved Invoke Workflow File」の多くは、呼び出し先が `\` 区切りのパス
（`Framework\InitAllSettings.xaml`）であることによる。`_discover_workflow_files`・
`_build_invoke_resolver` は `path.parent / inv.workflow_file` をそのまま使うので、Linux では
`\` を区切りとして扱わない。例: `miyaichi__BatchJobController/_Test.xaml` はプロジェクトの直下に
あり、`Framework/InitAllSettings.xaml` も実在するのに解決されない。独立レビューがコーパスの
WorkflowFileName を数えた結果（正規表現による概算）: そのまま解決 127、`\` を `/` にすれば
呼ぶ側から解決 192、`\` を `/` にすればプロジェクトの直下から解決 490、`/` でプロジェクトの
直下からなら解決 90、どちらでも見つからない 200。大文字と小文字の違いもある
（`framework/` と `Framework\`）。呼ぶ側から見るか、プロジェクトの直下から見るかの
UiPath の規則は未確認。

共通の属性（ContinueOnError・DelayBefore/After・Timeout・DelayMS。TimeoutScope は除く）の
TODO を含む単位は 18、「それだけが残る」単位は 1（KonduitAI…/Close_Notepad.exe.xaml の
CloseWindow の ContinueOnError）。ほかの 17 は 1〜13 種類の別の TODO も残る。共通の属性の
扱いを広げても、この指標はほとんど動かない。共通化（A-1）の価値は生成器の重複を減らす
ことにある。

## C の判断: UiPath の照合規則を JS の照合器で実装するか（2026-12-19、ラウンド 5、6f756fc の生成器）

結論: **作らない**。セレクタに由来する TODO は少なく、残るものの多くは照合器を書いても直らない種類。
直せる 1 種類（id などの `?`・途中の `*`）は、既存のカスタムエンジンの経路に回せば足りる。

- 指標（`tools.uipath_todo_rank`、単位 1000）で、セレクタに由来する TODO の種類
  （`… Web selector: …` と `… selector had no mappable attributes`）を含む単位は 14（種類ごとの延べ 24）。
  セレクタ由来の種類だけが残る単位は 3（spritlesoftware…/datascraping.xaml、mehmetbesli…/ImdbTop250Movie/、
  upenbendre…/System1_Update_Work_Items.xaml）。延べ 24 の内訳:
  - Internet Explorer の htmlwindowname 5（単位 2）。Edge では UiPath 自体が iexplore.exe を探して失敗する（知見 310）。
  - 空白で囲まれた aaname のワイルドカード 5（単位 4。知見 334）。照合の前後の空白の扱いが未測定。
  - `selector had no mappable attributes` 7: Classic の `Selector="[…]"` が VB の式（連結・変数）の Web セレクタ 4
    （`is_web_selector` が偽になり、デスクトップの経路に落ちる）、`<html app=…/>` だけの CloseWindow 1、
    デスクトップの `<wnd ctrlid=…/>` 2。動的なセレクタの組み立ての問題で、照合器では直らない。
  - 変数の記法（`{{…}}`）・動的な属性・未対応のノード・ワイルドカード・外側が Attach Browser でない部分セレクタ・
    webctrl の無いセレクタ 各 1、Extract Structured Data の次ページのリンクが `html` で始まらない（UIA の
    `<ctrl role='document'/>`）1。
- 「selector が取れていない」（`… with no selector captured`、含む単位 42・だけ 6）は、XAML にセレクタが無い
  （変数・Target の UiElement）ものと、Scope の無い Modern の部分セレクタ（`FullSelectorArgument` に
  リテラルがあるのに、囲む Use Application/Browser から Scope を補っていない。grep の概算で 11 単位）。
  どちらも照合器では直らない。後者は Scope を補う変換を足せば進む候補。
- 実機 probe（tests/test_uipath_probe_runs.py、33 run）の生成コードの TODO の行（Catch の `.GetType` を除く 76 行）のうち、
  セレクタ由来は 10 行。どれも results.txt に実機の結果がある:
  - 実機でもエラーになった形（idx0、改行を含む値、htmlwindowname 2、`matching:innertext='exact'`）5 行。
    照合器とは関係なく、「同じく例外にする変換」にできるかの問題。
  - 実測が 1 点だけで、許可するには足りない形（TEXTAREA の Get Text、値が `*` だけの innertext、css-selector の
    `:not`、webctrl の無い Extract Structured Data）4 行。照合の規則ではなく、値の読み方・構文の許可リストの問題。
  - run 1 の `id-wild`（`id` の `?`）1 行: 知見 305 で `?` は 1 文字のワイルドカードと測ってあり、実機は一致した。
    拒否しているのは `_css_web_attribute` が CSS で書けないとき None を返し、class だけをエンジンの条件
    （`("attr", key, value)`）に回して id・name・aria-label は拒否しているため。新しい照合器は要らず、同じ経路に
    回せば直る（コーパスへの影響 0、probe 1 行。shadow root・idx の母集団への影響は未検証）。
- 照合の規則はすでに Playwright のカスタムエンジン（`_web_parent_selector`。ワイルドカード・regex・aaname・
  innertext・idx・tableRow/Col・parentid など）で実機の測定どおりに実装している。残りの障害は、未測定の形・
  動的なセレクタの組み立て・実機でもエラーになる形で、照合器を新しく書いても変わらない。
- 見直す条件: コーパスが増えて、セレクタ由来の種類が「それだけが残る」単位の上位（10 以上）に入ったとき。

## A の残り（共通の包みと確認済みの組み合わせの表）の見送り（2026-12-19、ラウンド 6、cd8b4c5 の生成器）

結論: **入れない**。重複は A の第一歩（719b981、`_unconfirmed_attr_todo`）で文の重複を除いた分で止める。

- 規模: 生成器で `node.continue_on_error` 67 か所・`delay_before` 21・`delay_after` 8・`timeout_ms` 20・`delay_ms` 12。
  確認していない属性の TODO は 34 か所（`_unconfirmed_attr_todo`）で、どれも活動ごとの別の検査（CursorPosition・
  AlterIfDisabled・Output など）と交互に並ぶ。共通の包みで先に検査すると、1 単位に TODO が複数ある活動で
  出る TODO の文が変わり、「生成コードが変わらないことをコーパスの差分で確かめる」原則で検証できない。
- DelayBefore の `time.sleep` は活動ごとに WARNING の行との順序・Web 経路（`_web_action_options`）と
  デスクトップ経路で書く位置が違い、包みにまとめると個別の例外が増えるだけで行は減らない。
- 指標への効果: 共通の属性の TODO を含む単位 18、それだけが残る単位 1（上の節）。表で値ごとに許可しても、
  確かめた（活動・属性・値）が無いので TODO は減らない。
- 見直す条件: VM で ContinueOnError・DelayMS の意味を測り、許可できる組み合わせができたとき。そのときは
  表 `_UNCONFIRMED_ATTR_REASON` を（活動・属性）→ 根拠の知見番号の表に広げる。

## Scope の無い Modern の部分セレクタを囲む Card から補うか(2026-12-19、見送り)

`ScopeSelectorArgument` が無く `FullSelectorArgument` が部分セレクタ(`<webctrl …/>`)の TargetAnchorable は、
コーパス全体で marcelocruzrpa__uipath-ai-skills の 3 ファイル 5 か所だけだった(生成器のスナップショットと lint 用の例で、
Studio が保存したものではない)。囲む Use Application/Browser があるのは ui_automation_login.xaml の 1 ファイルだけ。
効果が高々 1 単位で、Studio の出力でない形の意味を決める根拠も無いので入れない。「no selector captured」の
残りは、セレクタが変数・式・Classic の活動のもの。

## Web の Find Element の WaitVisible="True" を変換するか(2026-12-19、ラウンド 9、見送り)

probe の生成コードの TODO の行で残りが多い(run 24・25 の 8 行)が、入れない。知見321 で測ったのは、
全体が画面に見える要素はすぐ通り、display:none・visibility:hidden・空の div・画面外・一部だけ画面外(左に 50px)・
スクロールが要る要素は時間切れ、後から表示される要素は表示された時点で通る、まで。ほかの要素に覆われた要素、
opacity:0、下端・右端の 1px のはみ出し、overflow で切られた要素などの境界は測っていないので、Playwright の
可視の判定や画面内の判定で近似すると推測の規則になる。見直す条件: VM でこれらの境界を測ったとき。コーパスでは
WaitVisible="True" の Find Element は 1 ファイル 2 か所だけで、効果も小さい。

## Web の Get Attribute の outerHTML を変換するか(2026-12-19、ラウンド 10、見送り)

probe の生成コードの TODO は run 12 の 3 行だけ。ロボットの値(results.txt の `## run 12` の
`SEL placeholder`・`isleaf0`・`isleaf1`)は p12.html の元の文字列と一字一句同じだった。ただし p12.html はもともと
ブラウザの直列化と同じ形(小文字のタグ・二重引用符・属性は書いた順・スクリプトで変えていない要素)なので、
「DOM の outerHTML を返す」のか「元の HTML の文字列を返す」のかを区別できない。区別する測定(単引用符や引用符の無い属性、
`&amp;` などの実体参照、スクリプトで変えた属性、入力後の INPUT、ブール属性)が無いので入れない。コーパスでは
1 ファイル(Uipathtutorials__Usecases/Beginners/FindChildren.xaml)の綴り `outerHtml` だけで、この綴りも測っていない
(属性名は綴りの完全一致で照合する)。その活動のセレクタは `{x:Null}`(Element で指定)なので、変換しても効果は 0。見直す条件: VM で上の区別する測定をしたとき。

## ループのゴールから A を外す(2026-12-20、ユーザーの決定)

A(共通の属性の包み)は上の「入れない」判断の記録をもって、ループのゴールから外して完了とする。D・B・C と合わせてゴールは達成。
見直す条件は上の節のまま(VM で ContinueOnError・DelayMS の意味を測ったとき)。

## outerHTML・WaitVisible を VM で測り直した(2026-12-20、知見340)

outerHTML は DOM の直列化だと分かったので変換した(上の「見送り」を置き換える)。WaitVisible は境界を測ったが、
覆い方・切られ方・大きさの組み合わせを 1 つの規則で説明できず、引き続き変換しない。ContinueOnError は
「要素が見つからないとき」だけ測ったので変換していない。DelayMS は Web の Click・Type Into で「操作の後に待つ時間」と
分かったので変換した(生成コードの TODO の行が 38 行減った。デスクトップ・Send Hotkey などは TODO のまま)。上の A の
節の見直しの条件のうち DelayMS は満たしたが、A の共通化はゴールから外したので行わない。

## Invoke Workflow File をプロジェクトの直下から解決する(2026-12-20、知見341)

呼び出し先を、呼ぶ側のフォルダではなくプロジェクトの直下から探す(`\` と `/` は同じ、大文字小文字は完全一致、
`.`・`..`・空の区切り・絶対パスは解決しない)。`project.json` が無い単位は直下が分からないので解決しない。
呼び出しを探す走査も入れ物の種類を並べるのをやめた(ForEachFileX などの中を見落としていた)。

指標: 単位 1000→976(呼ばれていると分かったファイルがプロジェクトの単位に入った)、変換し終えた 127→126、
拒否 109→147、TODO 764→703。「unresolved Invoke Workflow File」は含む 214→89・だけ 65→13。
拒否が増えたのは、呼び出し先まで届くようになり、その先の State Machine や未対応の式でプロジェクト全体を
拒否するようになったため(呼び出し先の拒否を単位の拒否にする扱いは前からのもの)。
変換し終えた単位の減り 2 件: 1 件はプロジェクトの単位に吸収、1 件(Stoplights - main.xaml)は project.json が無いため。

残りの未解決(91 種の文字列): ファイルが無い 41、`Framework\\X.xaml` のように `\` が 2 つ続く 74 か所(27 単位、
実機で未測定なので解決しない)、式で指定 13、project.json が無い 26、大文字小文字の違い 4。

## Log Message の Level を logging に対応させる(2026-12-20、知見341)

Trace→debug、Info→info、Warn→warning、Error→error、Fatal→critical。実機の実行ログでは Warn が Warning、
Fatal が Fatal(最も重い)で記録され、Trace は既定では記録されなかったので、Fatal は最も重い critical、
Trace は INFO 以上を記録する設定では出ない debug にした。

指標: 変換し終えた 126→144、TODO 703→685(単位 976・拒否 147 は同じ)。「Log Message with unconfirmed Level」は
含む 133・だけ 18 → 0。

## Out/InOutArgument を書き戻す(2026-12-20、知見341・342)

呼び出し先の関数は Out・InOut の値を辞書で返す(本体の最後と Return で)。呼ぶ側は `_invoke_out = F(...)` の後で
束ねた変数へ代入する。例外で終わると代入の行に進まないので書き戻さない(知見341)。Out は呼ぶ側の値を受け取らず
型の既定値から始まり、代入しなければ既定値が書き戻される(知見342、run 37)ので、仮引数にせず既定値で初期化する。
空白だけの束ね先(束ねていない)は書き戻さない。代入できない束ね先は書き戻さず TODO を残す。

指標: 変換し終えた 144→183、TODO 685→646(単位 976・拒否 147 は同じ)。「argument(s) … are Out/InOutArgument」は
含む 275・だけ 39 → 0。コーパスの生成コードに構文エラー・新しい例外は無い。書き戻す呼び出しは 155 か所。
`Return` が Finally のある TryCatch の中(または Finally の中)にあると、Python では Finally での Out への代入が
戻らない・例外を握りつぶすので TODO にした(コーパスに `ui:Return` は 0 か所)。

## Type Into で空白・タブ・改行を落とさない(2026-12-20、知見343)

pywinauto の `type_keys()` は既定で空白・タブ・`\n` を捨てていた。実機の Type Into(run 38)と同じく、空白→Space、
タブ→Tab、vbCr→Enter、vbLf→Ctrl+Enter を送る(`_pywinauto_type_keys_escape` で `{SPACE}`・`{TAB}`・`{ENTER}`・
`^{ENTER}` に変える)。TODO の数は変わらないので指標は同じ(変換し終えた 183・拒否 147・TODO 646)。

## 条件・反復対象の式を変換できないとき、拒否せず TODO にする(2026-12-20、知見344)

拒否 147→58(残りは State Machine 57・outputType 1)、TODO 646→735、変換し終えた 183 は同じ。拒否に隠れていた
TODO が数えられるようになり、「だけ」の数は下がった(例: `.Rows` の拒否 17/17 は、ほかの TODO と同じ単位に入る)。
コーパスの生成コードに構文エラーは無い。測り直した上位(だけ/含む、~/tmp/rank-r3.txt): State Machine 57/57、
GetRobotAsset 33/78、unresolved Invoke 18/119、AnchorBase 9/18、`.ToString(…)` 7/55、Log Message の Message 無し 6/88、
InvokeCode 6/34、GetQueueItem 6/14、Extract Structured Data(Web 以外)6/12。

## `Now`・`Today` の `.ToString(書式)`(2026-12-20、知見345)

カルチャに依らない指定子だけ変換した。変換し終えた 183→185、TODO 735→733(拒否 58 は同じ)。
「unsupported chained method call: .ToString(…)」は 含む 55・だけ 7 → 含む 9・だけ 1(受け手の型が分からないもの)。
新しい種類「DateTime.ToString specifier … depends on the culture」は 含む 19・だけ 4(`/`・`:`・`tt` など)。
コーパスの生成コードに構文エラーは無い。

## `# TODO:` の文面の見直し(2026-12-20、知見346)

単位 976、変換し終えた 185→184、拒否 58、TODO 733→734。減った 1 は If の条件をパーサーが読めず、黙って偽に
進んでいた単位(条件が無いときは止めるようにした)。C# の説明の行は種類に数えない。新しい種類「expression not
captured」含む 40・だけ 1(C# 以外は合成サンプル 3 単位)。TODO 行の長さの 90 パーセンタイル 483→260 字、
デザイナーの配置の属性を含む行 942→0。コーパスの生成コードに構文エラーは無い。

## Web の probe の範囲(2026-12-20、知見347)

変換は変えていない(単位 976、変換し終えた 184、拒否 58、TODO 734 は知見346 のまま)。Web を使う単位 122
(変換し終えた 40)の生成コードが呼ぶ Web ヘルパー 21 種のうち、probe のラベルを書く try の中で一度も動いていないもの
3→0(`_web_browser_page` 5 単位・`_web_close_page` 3 単位・`_web_close_tab` 8 単位を run 39 で比べた)。

## Catch の型(2026-12-20、知見348)

単位 976、変換し終えた 184、拒否 58、TODO 734(どれも変わらない)。知見76 の衝突の TODO は 含む 18・だけ 3 → 0。
新しい種類「TryCatch mixes a catch of System.Exception with …」含む 13・だけ 2、「Catch of <型> not converted」は型ごとに
分かれ WebException 含む 8、ExcelException 6、FileNotFoundException 4 など(だけ はどれも 0)。BusinessRuleException を
Exception より前に出す変更は数に表れない(前から TODO の無い出力だった)。コーパスの生成コードに構文エラーは無い。

## 日時の文字列化(2026-12-20、知見349)

単位 976、変換し終えた 184→188、拒否 58、TODO 734→730。「DateTime.ToString specifier … depends on the culture」は
含む 19・だけ 4 → 含む 2・だけ 0(ja-JP の `/`・`:`・`tt` を変換)。`"a" & Now`・`CStr`・`.ToString`・補間の日時は
前から TODO が付かなかったので数に表れない(出力の値が ja-JP の形に変わった)。コーパスの生成コードに構文エラーは無い。

## 引数と変数の既定値(2026-12-20、知見350)

単位 976、変換し終えた 188→183、拒否 58、TODO 730→735。減った 5 単位は既定値が C# の式の引数(新しい種類
「default value of argument … is not a VB expression」11 種、含む 23)。前は既定値を捨てて変換し終えた扱いだった。
変数の既定値の式を変換するようになり「VB expression failed to parse: New List(…)」など 20 種ほどが増えた(前は式を
文字列やリストにして黙って進んでいた。だけ はほぼ 0)。コーパスの生成コードに構文エラーは無い。
レビュー対応の後も同じ数(変換し終えた 183・TODO 735)。新しい種類「default value of variable … refers to a variable
declared at or after it」47 種、含む 52・だけ 0。

## 残りのずれと再レビュー(2026-12-20、知見351)

単位 976、変換し終えた 183、拒否 58、TODO 735(変わらない)。新しい種類はどれも、ほかの TODO もある単位にだけ出た:
「default value of variable … not read」(C# の既定値)16 種・含む 48、「Invoke Workflow File passes argument …, which …
does not declare」6 種・含む 12。「… refers to a variable declared at or after it」は消えた(先に型の既定値で初期化する)。
Catch の TODO の文面が「any exception in the Try stops the run instead」に変わった。コーパスの生成コードに構文エラーは無い。
レビュー対応の後も同じ数(変換し終えた 183・TODO 735)。

## 変数のスコープと Now・Today(2026-12-20、知見352)

単位 976、変換し終えた 183、拒否 58、TODO 735(変わらない)。コーパスの生成コードに構文エラーは無い。

## Date と文字列の比較(2026-12-20、知見353)

単位 976、変換し終えた 183、拒否 58、TODO 735(変わらない)。構文エラーは無い。

## 本体を包む Sequence の変数(2026-12-20、知見354)

単位 976、変換し終えた 183、拒否 58、TODO 735(数は同じ。種類の内訳は ~/tmp/r5/rank-d354.txt)。構文エラーは無い。

## 研修のサンプルの .NET の式(2026-12-23、知見355)

単位 976、変換し終えた 186、拒否 58、TODO 732(内訳は ~/tmp/r5/rank-d355.txt)。構文エラーは無い。

## 素通しを TODO にする(2026-12-23、知見356)

単位 976、変換し終えた 168、拒否 58、TODO 750(内訳は ~/tmp/r5/rank-356.txt)。構文エラーは無い。
以前の「変換し終えた」には、VB のメンバーをそのまま書いて実行すると AttributeError になる単位が含まれていた。

## アセットと資格情報のローカル読み取り(2026-12-27)

単位 976、変換し終えた 189 → 226、拒否 58、TODO 729 → 692。
unknown activity の「だけ / 含む」は GetRobotAsset が 31 / 78 → 0 / 0、
GetRobotCredential が 5 / 24 → 0 / 0。

## SQLite のキュー（2026-12-27）

単位 976、変換し終えた 226 → 235、拒否 58、TODO 692 → 683。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| unknown activity の AddQueueItem | 4 / 8 | 0 / 0 |
| unknown activity の GetQueueItem | 6 / 14 | 0 / 0 |
| unknown activity の SetTransactionStatus | 0 / 10 | 0 / 0 |
| unsupported chained method call の `.SpecificContent(…)` | 1 / 17 | 0 / 1 |
| unsupported member access の `.Reference` | 2 / 7 | 0 / 0 |
| unsupported chained member access の `.Reference` | 0 / 6 | 0 / 6 |
| unsupported member access の `.SpecificContent` | 0 / 3 | 0 / 3 |
| AddQueueItem with ItemInformation | 0 / 0 | 2 / 2 |
| GetQueueItem without QueueType | 0 / 0 | 1 / 1 |
| SetTransactionStatus with Details | 0 / 0 | 0 / 4 |
| SetTransactionStatus with ContinueOnError | 0 / 0 | 0 / 1 |
| SetTransactionStatus without TransactionItem | 0 / 0 | 0 / 1 |

## SQLite のキューの進み具合と一覧取得（2026-12-27）

単位 976、変換し終えた 235 → 238、拒否 58、TODO 683 → 680。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| unknown activity の SetTransactionProgress | 2 / 8 | 0 / 0 |
| unknown activity の GetQueueItems | 1 / 4 | 0 / 0 |
| SetTransactionProgress without TransactionItem | 0 / 0 | 0 / 2 |

## 入れ子の Flowchart（2026-12-27）

単位 976、変換し終えた 238 → 238、拒否 58、TODO 680 → 680。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| unknown activity の Flowchart | 5 / 14 | 0 / 0 |

以前は Flowchart だけが残っていた 5 単位すべてで、中の AnchorBase、OrchestratorHttpRequest や未対応の VB 式などが新たに TODO になった。

## Send Outlook Mail の添付（2026-12-27）

単位 976、変換し終えた 238 → 240、拒否 58、TODO 680 → 678。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `unsupported in v… codegen: SendOutlookMailNode (…)` | 5 / 8 | 4 / 10 |

Files（知見382）と AttachmentsCollection を添付するようにした。一方で、`Account`・`MailMessage` に値がある Send Outlook Mail は
今まで黙って既定のアカウントで送るコードになっていた（レビューで発見）ので TODO にした。残る 4 単位はすべて `Account` を持つ
（TestGit221994 の 3 つは ContinueOnError="True" も）。`MalikaRPA…/17.Envoie_Mail_Client.xaml` は Files に値の無い
`<InArgument x:TypeArguments="x:String" />` があり、実機での扱いが分からないので TODO のまま。

## MailMessage の件名（2026-12-27）

単位 976、変換し終えた 240 → 245、拒否 58、TODO 678 → 673。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `unresolved VB expression: unsupported member access: .Subject` | 5 / 9 | 0 / 2 |

MailMessage の `.Subject`（知見383）に対応し、cameronmcnz__uipath-tutorials の 4 単位と
spritlesoftware__Uipath-RPA-AutomationProjects の Email Automation が変換し終わった。

## System.Activities の While・DoWhile（2026-12-27）

単位 976 → 974、変換し終えた 245 → 248、拒否 58、TODO 673 → 668。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `unknown activity: While` | 3 / 15 | 0 / 0 |
| `unknown activity: DoWhile` | 1 / 4 | 0 / 0 |
| `Do While with no Condition set — intent unclear` | 2 / 3 | 2 / 3 |
| `expression not captured (…)` | 1 / 40 | 0 / 39 |

知見384の対応で、manoj-vkumar__Draw_An_Image_In_MSPaint の Draw_Coordinates.xaml と Pick_Color_RGB.xaml が
プロジェクトから辿れるようになり、単独の集計から外れた。

本体を読んで新たに出た TODO は 8 種類。System.AggregateException の Catch、ブラウザーの外の Click の部分 Web セレクター、
Click の既定と異なる CursorPosition、VB 式の `New Random(…).Next(…)`・`.GetPixel(…)`・
`.A`・`.ColumnName`・`.R`。

ループの Variables を開始前に一度だけ初期化し、Condition 要素直下の角括弧式も読むようにした。
これで Do While の条件未設定の誤判定が 2 単位で解消し、共通の読み取り処理を使う
marcelocruzrpa__uipath-ai-skills の if_else_control_flow.xaml も変換し終わった。
Consolidate table.xaml は AppendRange だけが残る。

## Workbook の Append Range（2026-12-27）

単位 974、変換し終えた 248 → 253、拒否 58、TODO 668 → 663。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `unknown activity: AppendRange` | 5 / 17 | 0 / 0 |

知見385の対応で、Silamir-RPA__PerformerProjet1LRE の AppendErreur.xaml、
IncrementerFixeValue.xaml、setFixValue.xaml、setValue.xaml と、
upenbendre__UiPath-projects の Consolidate table.xaml の変換が完了した。
新たに出た TODO の種類はない。

## VB の `Date.Now`（2026-12-27）

単位 974、変換し終えた 253、拒否 58、TODO 663（変わらない。Append Range（PR #27）の後に測った値）。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `unsupported static member: Date.Now` | 2 / 3 | 0 / 0 |
| `unsupported chained method call: .Format(…)` | 0 / 19 | 2 / 22 |

知見386。miyaichi__BatchJobController の 2 単位は、書式文字列が変数（`in_Config(…).ToString`）の
`String.Format` が次に残る。

## 書式が変数の String.Format（2026-12-28）

単位 974、変換し終えた 253 → 255、拒否 58、TODO 663 → 661。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `unsupported chained method call: .Format(…)` | 2 / 22 | 0 / 0 |
| `unsupported chained method call: .Select(…)` | 3 / 6 | 4 / 6 |

知見387。miyaichi__BatchJobController の InitProcess.xaml と Framework/GetTransactionData.xaml の
変換が完了した。EndProcess.xaml は `.Select` だけが残る。新たに出た TODO の種類はない。

## WF の AddToCollection・ClearCollection（2026-12-28）

単位 974、変換し終えた 255 → 257、拒否 58、TODO 661 → 659。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `unknown activity: AddToCollection` | 2 / 29 | 0 / 0 |
| `unknown activity: ClearCollection` | 0 / 1 | 0 / 0 |
| `unsupported call of a call result: (…)(…)` | 2 / 41 | 2 / 48 |
| `unsupported member access: .Value` | 1 / 10 | 1 / 13 |
| `unsupported chained member access: .Text` | 0 / 9 | 0 / 11 |
| `unsupported function call (…): Package(…)` | 0 / 0 | 0 / 4 |
| `unsupported function call (…): OUData(…)` | 0 / 0 | 0 / 2 |

知見388。Uipathtutorials__Usecases の Beginners/ExceptionHandlingSequenceChild.xaml と
List.xaml の変換が完了した。新たに出た TODO は `Package(…)` と `OUData(…)` の 2 種類。

## Microsoft.Activities の BuildDictionary（2026-12-28）

単位 974、変換し終えた 257 → 260、拒否 58、TODO 659 → 656。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `unknown activity: BuildDictionary` | 3 / 9 | 0 / 0 |

知見389。AndreiBarbuOz__uipath-doc-manipulation の framework/InitAllSettings.xaml と
framework/tests/ の test_InitAllApplications.xaml、test_InitAllSettings.xaml の変換が完了した。
新たに出た TODO の種類はない。

## WF の InvokeMethod（2026-12-28）

単位 974、変換し終えた 260 → 261、拒否 58、TODO 656 → 655。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `unknown activity: InvokeMethod` | 2 / 20 | 1 / 8 |
| `InvokeMethod Merge on njl:JObject` | 0 / 0 | 0 / 3 |
| `InvokeMethod Remove on njl:JObject` | 0 / 0 | 0 / 3 |
| `InvokeMethod Enqueue on scg:Queue(…)` | 0 / 0 | 0 / 2 |
| `InvokeMethod ShowDialog on swf:FolderBrowserDialog` | 0 / 0 | 0 / 1 |
| `InvokeMethod Sort on scg:List(…)` | 0 / 0 | 0 / 1 |

知見390。List の Add が変換でき、upenbendre__UiPath-projects の
`Assignments/Lesson 3 - Data Manipulation - Workflows/Array & List.xaml` の変換が完了した。
未知の InvokeMethod だけが残るのは `bad_ui_invoke_method.xaml`（ここにあるのは ui: 名前空間の別の活動 `ui:InvokeMethod`）。

## Text のない WriteLine（2026-12-28）

単位 974、変換し終えた 261 → 265、拒否 58、TODO 655 → 651。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `Write Line with no Text captured` | 4 / 14 | 0 / 0 |
| `Write Line with a TextWriter` | 0 / 0 | 0 / 0 |
| `Invoke Workflow File passes argument '…', which GetTransactionData does not declare (…); UiPath refuses to publish this` | 0 / 4 | 1 / 4 |

知見391。空行を `print()` に変換でき、次の 4 ファイルの変換が完了した。

- `Silamir-RPA__PerformerProjet1LRE/Process/Rapports/AppendRejet.xaml`
- `Silamir-RPA__PerformerProjet1LRE/Process/utilities/IncrementerValue.xaml`
- `Silamir-RPA__PerformerProjet1LRE/Process/utilities/getIntValue.xaml`
- `TestGit221994__RPA---HR_GreetingCardsProcess/Framework/GetTransactionData.xaml`

新設した TextWriter の TODO はコーパスには出なかった。
同じ HR_GreetingCardsProcess の `Tests/GetTransactionDataTestCase.xaml` では、
既存の GetTransactionData の引数不一致だけが残った。新しく出現した種類はない。

## DataTable の `.RowCount`（2026-12-28）

単位 974、変換し終えた 265 → 268、拒否 58、TODO 651 → 648（Text のない WriteLine の後）。

| TODO の種類 | 変更前（だけ / 含む） | 変更後（だけ / 含む） |
|---|---:|---:|
| `unresolved VB expression: unsupported chained member access: .RowCount` | 3 / 21 | 0 / 0 |

知見392。次の 3 ファイルの変換が完了した。

- `Janabank-RPA-Team__LCR-Automation/Cash in hand.xaml`
- `Silamir-RPA__PerformerProjet1LRE/Process/Rapports/addToReport.xaml`
- `Uipathtutorials__Usecases/Beginners/DataScrapping.xaml`

新しく出た TODO の種類はない。ほかの 18 単位のうち、残る TODO が 1 種類になったのは
`io_dt_TransactionData(…)` の関数呼び出しが 2 単位、`.Select(…)`、`ExcelProcessScopeX`、
既存の DB 接続を取得できない Execute Query が各 1 単位。

## Modern Excel のプロセスと既存ブックの読み込み（知見393、2026-12-28）

`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で測定。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 268 | 58 | 648 |
| 変更後 | 974 | 269 | 58 | 647 |

`unknown activity: ExcelProcessScopeX` は「だけ」5 /「含む」17 から 0 / 0 になった。
初回の対応後に 4 / 16 残った `unknown activity: ExcelApplicationCard` も 0 / 0 になった。
テンプレート指定の TODO（`Use Excel File with TemplatePath set`）は 0 / 7。
カードの子活動も判定対象に含まれ、完了単位数は 1 増えた。

レビュー対応後に同じコマンドで再計測した。変更後の値は表のとおりで、前回の 269 完了から変化なし。
未対応の子を含むスコープ全体にも TODO が付くため、同じ単位で子と親の理由が集計される。
例えば ClearRangeX による ExcelApplicationCard の停止は「だけ」0 /「含む」4。
ファイル欠落や非表示ヘッダーは実行時に判定するため、この指標では検出しない。

先に main へ入った知見394（done 269）を取り込んだ後に測り直すと units 974、done 269、refused 58、todo 647 で、この PR による done の増加は 0 になった（上の表は main 268 からの単独の値）。増えた 1 単位を知見394 も完了にしていたと見られる。

## VB の呼び出し結果への添字と List の構築（2026-12-28）

知見394。`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で再集計した。

| 時点 | units | done | refused | todo | call of a call result だけ / 含む |
| --- | ---: | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 268 | 58 | 648 | 2 / 48 |
| 変更後 | 974 | 269 | 58 | 647 | 1 / 42 |

## Label の無い Input Dialog（2026-12-28）

知見396。`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で再集計した。

| 時点 | units | done | refused | todo | no Label だけ / 含む | Options captured だけ / 含む |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 269 | 58 | 647 | 2 / 3 | 1 / 3 |
| Label だけ直した時点 | 974 | 271 | 58 | 645 | 0 / 0 | 1 / 3 |
| 変更後（OptionsString も TODO） | 974 | 268 | 58 | 648 | 0 / 0 | 4 / 13 |

Label の修正で 2 単位増え、`OptionsString` で選択肢を指定したダイアログを素の `input()` に変換していた
3 単位（sarincr__Fundamentals-of-RPA-with-UiPath の 09.IfSearch・10.SearchYTGL・11.Switch）を TODO に戻した
（誤った変換を止めた）ので、差し引きで 1 減る。

## VB 式の全角の二重引用符（2026-12-28）

知見395。`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で再集計した。

| 時点 | units | done | refused | todo | `Cint(…)` の構文解析失敗 / 配列の `{“…”}` だけ |
| --- | ---: | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 269 | 58 | 647 | 2 / 2 |
| 変更後 | 974 | 273 | 58 | 643 | 0 / 0 |

この指標は codegen の TODO を数える。flow でも、同じ 3 ファイルの変数の既定値（`{“apples”, …}` など）は
`VB expression not parsed` にならなくなったことを個別に確かめた。

先に main へ入った知見396（done 268）を取り込んだ後に測り直すと units 974、done 272、refused 58、todo 644 で、
この PR による増加は 4 のまま（上の表は main 269 からの単独の値）。

## 知見397 Check App State の Exists 出力

`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で再計測。
出現待ちで分岐が無効のとき、待機の成否を単純な変数に代入できるようになり、4 単位で TODO がなくなった（分岐があるものは TODO のまま）。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 272 | 58 | 644 |
| 変更後 | 974 | 276 | 58 | 640 |

## 知見398 RetryScope の RetryInterval

`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で再計測。
リテラルの RetryInterval を試行の間の待機に変換し、「RetryScope with RetryInterval set」を含む単位が 9 から 4 に減った
（残りは `TimeSpan.FromSeconds(…)` などの式）。それだけが残っていた 2 単位（GSA__AP-Email-Notifications の
0001・0007）は、SecureConnection と `Environment.UserName` の TODO が残るので done は増えない。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 276 | 58 | 640 |
| 変更後 | 974 | 276 | 58 | 640 |

## 知見399 Environment.UserName

`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で再計測（知見398 の PR #41 を取り込んだ後）。
`Environment.UserName` だけが残っていた GSA__AP-Email-Notifications の 2 単位（`test.xaml` は単独で、
`0007 Move Log File.xaml` は知見398 の RetryInterval と合わせて）が変換し終わった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 276 | 58 | 640 |
| 変更後 | 974 | 278 | 58 | 638 |

## 知見400 RetryScope の式の RetryInterval

`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で再計測。
式の RetryInterval を持つ 3 件のうち、Api_FetchInvoices.xaml と OrchestratorManager の DownloadQueueItemsRequest.xaml を含む
2 単位から RetryInterval の TODO が消えた（jeandrad1__Bill_Dispatcher の Open_Log_in_Acme.xaml は Condition が空でないので
前から Condition の TODO が先に出る）。
どの単位にもほかの TODO が残るので done は変わらない。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 278 | 58 | 638 |
| 変更後 | 974 | 278 | 58 | 638 |

## 知見401 Kill Process・Close Application の ContinueOnError

`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で再計測（知見400 の PR #43 を取り込んだ後）。
KillProcess の ContinueOnError だけが残っていた Silamir-RPA__PerformerProjet1LRE の 2 単位
（Framework/KillAllProcesses.xaml・Tests/TestVerificationSante.xaml）が変換し終わった。CloseApplication の 2 単位は WARNING の付いたセレクターなので TODO のまま。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 278 | 58 | 638 |
| 変更後 | 974 | 280 | 58 | 636 |

## 知見402 Copy File・Move File の ContinueOnError

`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で再計測（知見401 の PR #44 を取り込んだ後）。
MoveFile の ContinueOnError だけが残っていた `Silamir-RPA__PerformerProjet1LRE/Process/TraitementdesBE.xaml` が変換し終わった。
Copy File の ContinueOnError を含む 1 単位はほかの TODO も残る。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 280 | 58 | 636 |
| 変更後 | 974 | 281 | 58 | 635 |

## ContinueOnError True の本体が TODO だけのときの注記

本体が TODO だけで `try` に包まないとき、ContinueOnError True を 1 行の TODO で残すようにした（KillProcess・CloseApplication・Copy File・MoveFile）。
TODO を足すだけなので数は変わらない。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 281 | 58 | 635 |
| 変更後 | 974 | 281 | 58 | 635 |

## 知見403 RetryScope の省略時の既定値

`uv run python -W ignore -m tools.uipath_todo_rank ~/flowir-corpus/uipath` で再計測。
「RetryScope with no NumberOfRetries captured」を含んでいた 11 単位のうち 9 単位からその TODO が消えた。残る 2 単位（ShonHarsh の GetTransactionData・SetTransactionStatus）は NumberOfRetries を C# の要素の形で書いており、「RetryScope with NumberOfRetries set in a form that could not be read」に変わった。消えた単位のうち、それだけが残っていた
`UiPath-Services__Prebuilts_AddBookmarksToPdf/PDF/ConvertPdf_ToHtml.xaml` は、本体が生成されるようになって
中の OnUiElementAppear が TODO として出るので、数は変わらない。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 281 | 58 | 635 |
| 変更後 | 974 | 281 | 58 | 635 |

## 知見404 Lookup Range の調べ

調べただけで変換は変えていない（知見404。Excel の Find の保存された設定に依存するので TODO のまま）。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 281 | 58 | 635 |
| 変更後 | 974 | 281 | 58 | 635 |

## 知見405 Send Outlook Mail の Account

IsDraft=False の Account を、DisplayName を大文字小文字無視で探して SendUsingAccount に入れるようにした（知見405）。UiPath.Mail.Activities 1.9.3 以前のプロジェクト（Rotomator の 1.3.0）は TODO のまま。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 281 | 58 | 635 |
| 変更後 | 974 | 284 | 58 | 632 |

## 知見406 Input Dialog の選択肢

Options・OptionsString のある Input Dialog を `_ui_input_dialog` に変換した（知見406）。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 284 | 58 | 632 |
| 変更後 | 974 | 287 | 58 | 629 |

## Send Outlook Mail の知らない属性

知らない属性（SentOnBehalfOfName など）・`ContinueOnError="True"`・値のある TimeoutMS・要素の形のプロパティ（Files を除く）を
黙って捨てずに TODO にした。DisplayName と `ContinueOnError="False"` は今までどおり無視する。`ContinueOnError="True"` の 1 件と
`TimeoutMS="200000"` の 2 件が TODO に戻った。flow IR（uipath2flow）の側は extra_attrs を見ないので、まだ黙って近似する。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 287 | 58 | 629 |
| 変更後 | 974 | 284 | 58 | 632 |

## 知見407 Modern の Use Application の CloseMode

デスクトップのカードの CloseMode=Always を try/finally の `.close()` にし、起動しないカードの IfOpenedByAppBrowser を TODO から外した（知見407）。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 284 | 58 | 632 |
| 変更後 | 974 | 286 | 58 | 630 |

## 知見408 Modern Excel の WriteRangeX の Append と ClearRangeX

Append=True の WriteRangeX（ヘッダーも書く）とシートの ClearRangeX を変換した（知見408）。コーパスの 5 単位（Silamir-RPA）はどれも
AutoFitX・ForEachSheetX などが残るので、done は変わらない。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 286 | 58 | 630 |
| 変更後 | 974 | 286 | 58 | 630 |

## 知見409 Input Dialog の Result が Int32

Result が Int32 の Input Dialog を Int32Converter と同じ規則で変換した（選択肢の有無によらない）。String・GenericValue・Object・Int32
以外の型は、選択肢が無くても TODO にした。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 286 | 58 | 630 |
| 変更後 | 974 | 287 | 58 | 629 |

## 知見410 Send Outlook Mail の ContinueOnError と TimeoutMS

Send Outlook Mail の ContinueOnError="True"（1.23.1〜1.24.2）とリテラルの TimeoutMS（0 か 30000 以上）を TODO から外した（知見410）。
TestGit221994 の SendSMTPMailMessage・OnSuccess・OnFailure の 3 単位が通る。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 287 | 58 | 629 |
| 変更後 | 974 | 290 | 58 | 626 |

## 知見412 Verify Expression (with Operator) の OutputMessageFormat

UiPath.Testing.Activities `[1.4.6]` の VerifyExpressionWithOperator・VerifyExpression の OutputMessageFormat（`{Operator}`・
`{Expression}` を含まないリテラル）を TODO から外した（知見412）。UiBankTestSuiteDemo の Loan Result Approved・Denied・
UiBank Version・Loan Result Rate LoanID の 4 単位が通る。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 290 | 58 | 626 |
| 変更後 | 974 | 294 | 58 | 622 |

## 知見413 Move IMAP Mail Message

UiPath.Mail.Activities 1.24.2〜1.24.11 の MoveIMAPMailMessageToFolder を TODO から外した（知見413）。
rpapub/PurposefulPromethium の MoveSingleMailMessage・MoveSingleMailMessageImapByMessageid の 2 単位が通る。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 294 | 58 | 622 |
| 変更後 | 974 | 296 | 58 | 620 |

## 知見414 デスクトップのセレクターのワイルドカード

wnd・ctrl の title・name・cls の `*`・`?` を、文字どおりの完全一致から値全体の正規表現（`title_re`・`class_name_re`）に直した
（知見414）。TODO の数は変えない修正なので指標は動かない。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 296 | 58 | 620 |
| 変更後 | 974 | 296 | 58 | 620 |

## 知見414 追記：automationid のワイルドカードの Element Exists・Check App State

automationid の `*`・`?`（pywinauto では文字どおりの照合になる）を持つ Element Exists・Check App State を TODO にした。
コーパスの automationid の `*` は Click などにしか無いので指標は動かない（974 / 296 / 58 / 620）。

## 知見415 Target の無い Modern の Keyboard Shortcuts

窓を捕まえたデスクトップの Use Application の中の、Target の無い Keyboard Shortcuts をその窓への `type_keys` にした（知見415）。
MalikaRPA の Close_SAP・CloseAllApplications の 2 単位が通る。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 296 | 58 | 620 |
| 変更後 | 974 | 298 | 58 | 618 |

## 知見416 LINQ のクエリ構文の Regex.Matches

`(From m In Regex.Matches(s, "…") Select m.Value).ToList()` を `re.finditer` の一致の文字列のリストにした（知見416）。
Silamir-RPA の VerifierExistenceNumero・VerifierMultiNumSocietaires の 2 単位が通る。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 298 | 58 | 618 |
| 変更後 | 974 | 300 | 58 | 616 |

## 知見417 Regex.Replace の置換文字列

置換文字列を `_vb_regex_replacement` で関数にして渡す（\ を文字どおりに、$ の置換は止める）。TODO は増減しないので指標は
動かない（974 / 300 / 58 / 616 のまま）。

## 知見418 Read CSV の表の Filter Data Table

Read CSV の出力の表への Filter Data Table（列名の EQ・EMPTY）を変換した。cameronmcnz の ReadWriteCSV/Main が通る。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 300 | 58 | 616 |
| 変更後 | 974 | 301 | 58 | 615 |

## 知見419 空の CSV ファイルの Read CSV

空のファイルで Read CSV を止める（実行時の検査だけ）。TODO は増減しないので指標は動かない（974 / 301 / 58 / 615 のまま）。

## 知見420 BuildDataTable の表の Filter Data Table の GTE

数値の列と分かる GTE だけを変換し、ほかは TODO にした。コーパスに BuildDataTable の表への GTE は無いので指標は動かない
（974 / 301 / 58 / 615 のまま）。

## 知見421 Extract Structured Data の表の Filter Data Table

Extract Structured Data の出力の表への Filter Data Table（列名の EQ・EMPTY）を変換した。Uipathtutorials の
DsTablesUsecase が通る。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 301 | 58 | 615 |
| 変更後 | 974 | 302 | 58 | 614 |

## 知見422 String の列の Enumerable.Concat

`String の列.Concat({文字列}).ToArray()` などを変換した。Silamir の ExtraireNumeroSocietaire と、それを呼ぶ Test1・
WorkflowTestCaseTemplate が通る。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 302 | 58 | 614 |
| 変更後 | 974 | 305 | 58 | 611 |

## 知見423 Excel Read Range の表の Remove Duplicate Rows

Classic の Excel Read Range の表への RemoveDuplicateRows を変換した。cameronmcnz の DedupeExcel・Xample01 が通る。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 305 | 58 | 611 |
| 変更後 | 974 | 307 | 58 | 609 |

## 知見424 Excel Read Range の PreserveFormat・UseFilter と見出しの重複

Read Range の PreserveFormat・UseFilter を TODO にし、見出しの重複を実行時に止めた。該当する単位はどれも別の TODO があり、
指標は動かない。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 307 | 58 | 609 |
| 変更後 | 974 | 307 | 58 | 609 |

## 知見425 Read Cell・Read Column・Read Row の PreserveFormat

PreserveFormat が True のものを TODO にした。コーパスには無く、指標は動かない（974/307/58/609）。

## 知見426 Read Range の空の見出し

見出しの行に空のセルがあれば実行時に止めるようにした。実行時の点検だけで、指標は動かない（974/307/58/609）。

## 知見427 `ui:Delete`

`ui:Delete` を、逆コンパイルで確かめた版（UiPath.System.Activities 19.4.0・19.10.1・22.4.5・25.12.2）だけ変換した。
UiPath-Services__Prebuilts_AddBookmarksToPdf/Common/DeleteHTML.xaml（19.10.1）が done になった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 307 | 58 | 609 |
| 変更後 | 974 | 308 | 58 | 608 |

## 知見428 `maes:AddToDictionary`

`maes:AddToDictionary`（Microsoft.Activities.Extensions 2.0.6.9）を変換した。allenlooplee__RPABook/src/Demo1/ClickNums.xaml
が done になった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 308 | 58 | 608 |
| 変更後 | 974 | 309 | 58 | 607 |

## 知見429 `maes:GetFromDictionary`

`maes:GetFromDictionary`（Microsoft.Activities.Extensions 2.0.6.9）を変換した。Rotomator__email-automation/Dictionary2DT.xaml
が done になった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 309 | 58 | 607 |
| 変更後 | 974 | 310 | 58 | 606 |

## 知見430 `New Random().Next(min, max)`

引数の無い `New X()` を読めるようにし、種の無い `New Random().Next(a, b)` を `_vb_random_next` に変換した。
mehmetbesli__UiPathExamples/GuesssingGame2 と HarshadRanganathan__uipath-learning の Ifs_And_Loops.xaml が done になった。
ほかの `New JObject()`・`New WebClient()` などは「failed to parse」から「not a confirmed-safe」の TODO に変わった（数は同じ）。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 310 | 58 | 606 |
| 変更後 | 974 | 312 | 58 | 604 |

## 知見431 `Int32.Parse(s)`・`Integer.Parse(s)`

引数 1 個の `Int32.Parse`・`Integer.Parse` を `_net_int32_parse` に変換した。HarshadRanganathan__uipath-learning の
Excel_Sum_Data_Table.xaml が done になった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 312 | 58 | 604 |
| 変更後 | 974 | 313 | 58 | 603 |

## 知見432 `Int64.Parse(s)`・`Int16.Parse(s)`

`Long.Parse`・`Int64.Parse`・`Short.Parse`・`Int16.Parse`（引数 1 個）を `_net_int_parse(s, bits)` に変換し、
Convert.ToInt32(String) も同じ規則にした。該当する単位にはほかの TODO が残るので指標は動かない（下の表で確かめる）。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 313 | 58 | 603 |
| 変更後 | 974 | 313 | 58 | 603 |

## 知見433 `Int32.TryParse(s, Nothing)`

結果を捨てる整数の `TryParse(s, Nothing)` を `_net_int_parse(s, bits, try_parse=True)` に変換した。
「unsupported chained method call: .TryParse(…)」は 9 箇所から 3 箇所（DateTime.TryParse・TryParseExact）に減ったが、
該当する単位にはほかの TODO が残るので指標は動かない。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 313 | 58 | 603 |
| 変更後 | 974 | 313 | 58 | 603 |

## 知見434 `ui:DeleteFileX`・`ui:DeleteFolderX` の版

逆コンパイルで Execute を確かめた UiPath.System.Activities の 8 つの版だけを変換し、ほかは TODO にした。無いファイルの
DeleteFileX を黙って飛ばすように直した。新しく TODO になった単位にはどれもほかの TODO が残るので指標は動かない。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 313 | 58 | 603 |
| 変更後 | 974 | 313 | 58 | 603 |

## 知見435 引数 1 個の `Path.Combine(p)`

引数 1 個の `Path.Combine` を `os.path.join(p)` に変換した。TestGit221994__RPA---HR_GreetingCardsProcess の CreateLog.xaml が
done になった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 313 | 58 | 603 |
| 変更後 | 974 | 314 | 58 | 602 |

## 知見436 空の括弧の `DateTime.Now.ToString()`

`DateTime.Now.ToString()`・`DateTime.Today.ToString()` を括弧の無い形と同じ `_vb_cstr(…, g=True)` に変換した。
allenlooplee__RPABook の Demo2/Subprocesses/FileSystemProcess.xaml が done になった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 314 | 58 | 602 |
| 変更後 | 974 | 315 | 58 | 601 |

## 知見437 `String.Split(x.ToCharArray)`

`s.Split(x.ToCharArray)` を `_vb_split(s, _vb_char_array(x), False)` に変換した。
Uipathtutorials__Usecases の GetEachCharCountFromString.xaml が done になった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 315 | 58 | 601 |
| 変更後 | 974 | 316 | 58 | 600 |

## 知見438 普通の文字列リテラルの中の `$"`

補間文字列の前処理が `"$"` を補間文字列の始まりと読み違えていたのを直した。
upenbendre__UiPath-projects の Password decoder.xaml が done になった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 316 | 58 | 600 |
| 変更後 | 974 | 317 | 58 | 599 |

## 知見439 宣言の型と同じ型への TryCast・DirectCast

型の位置の総称型の名前（`Dictionary(Of String,String)`）を読み、宣言の型と同じ型への TryCast・DirectCast を値そのものにした。
Uipathtutorials__Usecases の TryCast.xaml が done になった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 317 | 58 | 599 |
| 変更後 | 974 | 318 | 58 | 598 |

## 知見440 結果を捨てる DateTime.TryParseExact

ParseExact の部品に try_parse を足し、`DateTime.TryParseExact(s, 書式, InvariantCulture, DateTimeStyles.None, Nothing)` を bool に変換した。
Uipathtutorials__Usecases の TryParseExact.xaml が done になった。

| 時点 | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 318 | 58 | 598 |
| 変更後 | 974 | 319 | 58 | 597 |

## 知見441 Stopwatch.StartNew と Elapsed のカスタム書式

allenlooplee__RPABook の Demo2/Framework/AppendTextEnd.xaml が done になった。

| | units | done | refused | todo |
| --- | ---: | ---: | ---: | ---: |
| 変更前 | 974 | 319 | 58 | 597 |
| 変更後 | 974 | 320 | 58 | 596 |

## 知見442 全角の二重引用符 U+FF02

コーパスに U+FF02 の例は無いので、指標は変わらない（974 / 320 / 58 / 596）。

## 知見443 組み込みの型への CType

`CType(x, Integer)` などを CInt などと同じ変換にし、既知の参照型のほかへの CType を TODO にした。指標は変わらない（974 / 320 / 58 / 596）。

## 知見444 スコープのパスの `[式]`

ExcelApplicationScope などのパスの `[式]` が角括弧ごとの固定の文字列になっていた誤変換を直した。指標は変わらない（974 / 320 / 58 / 596）。

## 知見445 スコープの中の Excel の活動の SheetName の `[式]`

スコープの中の Excel の活動の SheetName の `[式]` が角括弧ごとのシート名になっていた誤変換を直した（flow も同じ）。指標は変わらない（974 / 320 / 58 / 596）。flow では式を読めない 17 件の呼び出しが approximated から unsupported になった。

## 知見446 ExcelApplicationScope の直下でない Excel の活動

スコープの中の If・For Each などの中の Excel の活動もスコープのブックで描く。974 / 321 / 58 / 595（done +1）。

## 知見447 スコープの中の Write Range の StartingCell が範囲

MalikaRPA__MGMotors_Process_Cars_and_Cables の PROCESSUS/EXCEL/12.Création_Facture_Cable.xaml が done になった。974 / 322 / 58 / 594（done +1）。

## 知見448 スコープの中の Excel の活動のシートの探し方と作り方

スコープの中の Write Cell・Write Range・Append Range で無いシートを作る（これまでは KeyError）。誤変換の修正で、指標は変わらない（974 / 322 / 58 / 594）。

## 知見449 Math.Round

`Math.Round(x)`・`Math.Round(x, digits)` を変換した。Uipathtutorials__Usecases の PercentageOfDataMatched.xaml と MalikaRPA__MGMotors_Process_Cars_and_Cables の PROCESSUS/WEB/7.Enregistrer_factures_sur_serveur.xaml が done になった。974 / 324 / 58 / 592（done +2）。

## 知見450 MailMessage の `.Body`

Outlook の MailMessage の `.Body` を変換した。cameronmcnz__uipath-tutorials の GetOutlookEmailBody/Main.xaml と GetOutlookMessageBody/Main.xaml が done になった。974 / 326 / 58 / 590（done +2）。

## 知見451 Get Outlook Mail Messages の OnlyUnreadMessages

未読だけの Get Outlook Mail Messages を変換した。cameronmcnz__uipath-tutorials の Xample02/Main.xaml が done になった。974 / 327 / 58 / 589（done +1）。

## 知見452 For Each の KeyValuePair

KeyValuePair の For Each（`.Key`・`.Value`）を変換した。allenlooplee__RPABook の Demo2/Framework/GetLongestTestFileNameLength.xaml が done になった。974 / 328 / 58 / 588（done +1）。

## 知見453 Nothing 以外との Is・IsNot

片側が Nothing でない `Is`・`IsNot` と、DataRow のセルと Nothing の比較を TODO にした（参照の比較は Python の `is` と一致しない。空のセルは DBNull）。既に TODO の 3 単位だけに影響し、974 / 328 / 58 / 588（増減なし）。

## 知見454 CreateFile の Path だけ・Name だけ・ContinueOnError True

名指しの版で、Path・Name の片方だけの CreateFile と ContinueOnError True を変換した。allenlooplee__RPABook の Demo2/Framework/CreateLogFile.xaml が done になった。974 / 329 / 58 / 587（done +1）。

## 知見455 DataRow のセルを渡す IsNothing・String.IsNullOrEmpty

セルを直接渡す IsNothing・String.IsNullOrEmpty・String.IsNullOrWhiteSpace を TODO にした（空のセルは DBNull で、生成コードの None と取り違える）。コーパスに当たる単位は無く、974 / 329 / 58 / 587（増減なし）。

## 知見456 String の列の変数.Append(String の値).ToArray

String[]・List(Of String) の変数に String の値を 1 個足す Append を、ToArray・ToList が直後に来る形だけ変換した。Silamir-RPA__PerformerProjet1LRE の Process/Initialisation/VerifierDossiers.xaml が done になった。974 / 330 / 58 / 586（done +1）。

## 知見457 String と分からない値を渡す String.IsNullOrEmpty

String.IsNullOrEmpty・String.IsNullOrWhiteSpace は、引数が String と式の木で分かる形だけ変換し、ほかを TODO にした（暗黙の CStr で 0 は "0" だが、生成コードの `not 0` は True）。Uipathtutorials__Usecases の PercentageOfDataMatched.xaml（Char の For Each の項目を渡す）が todo に戻った。974 / 329 / 58 / 587（done −1）。

## 知見458 コレクションの CStr と ToString

ランタイムの `_vb_cstr` で list・tuple・dict・set・bytes・bytearray を止めた（CStr・`&` は TypeError、`.ToString` は UnresolvedVbExpression。要素がすべて 1 文字の str の list・tuple は Char() と String() を見分けられないので、どちらも UnresolvedVbExpression）。コード生成は変えていないので 974 / 329 / 58 / 587（増減なし）。

## 知見459 String・Char の For Each の項目を渡す String.IsNullOrEmpty

宣言型が String・Char だけの For Each の項目を String と分かる値として受け付けた。Uipathtutorials__Usecases の PercentageOfDataMatched.xaml が done に戻った。974 / 330 / 58 / 586（done +1）。

## 知見460 LookupDataTable の文字列の比較と TargetColumn の無い形

LookupDataTable の比較をセルの ToString と LookupValue の文字列の比較にし、TargetColumnName の無い形（RowIndex だけを使う）を変換した。MalikaRPA__MGMotors_Process_Cars_and_Cables の PROCESSUS/EXCEL/11.Ecritures_dans_9010.xaml が done になった。974 / 331 / 58 / 585（done +1）。

## 知見461 GetLastDownloadedFile の File の無い形と DownloadMonitor の版

File の無い GetLastDownloadedFile を変換し、待ち方を逆コンパイルの DownloadMonitor に合わせた。DownloadFolder の既定値 `Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)` も変換した。jeandrad1__Bill_Dispatcher の Download_Excel.xaml が done になった。974 / 332 / 58 / 584（done +1）。

## 知見462 FlowDecision.Condition・FlowSwitch.Expression の要素の形

子要素の VisualBasicValue で書いた FlowDecision.Condition・FlowSwitch.Expression を読むようにした。spritlesoftware__Uipath-RPA-AutomationProjects の FirstProcess/FlowchartExample.xaml が done になった。974 / 333 / 58 / 583（done +1）。

## 知見463 New ExcelException(String)

Throw の `New ExcelException(メッセージ)` を変換した。Silamir-RPA__PerformerProjet1LRE の Process/Rapports/SupprimerRapport.xaml が done になった。974 / 334 / 58 / 582（done +1）。

## 知見464 旧版の IfElseIf

`ui:IfElseIf`（ConditionBlocks に If・ElseIf・Else のブロックを並べる旧版）を変換した。Else 以外の条件を先にすべて評価してから分ける。rpapub__PurposefulPromethium の Process/DetermineEmailFormat.xaml が done になった。974 / 335 / 58 / 581（done +1）。

## 知見465 Convert.ToInt64・Convert.ToInt16

`Convert.ToInt64`・`Convert.ToInt16` を Int32 と同じ規則（範囲だけ違う）で変換した。UiPath-Services__OrchestratorManager の Entities/Users/ConfirmUserData.xaml が done になった。974 / 336 / 58 / 580（done +1）。

## 知見466 FilterRowsMode の無い Filter Data Table

`FilterRowsMode` の無い Filter Data Table を Keep として変換した（逆コンパイルで確認）。mehmetbesli__UiPathExamples の DataScraping/Main.xaml が done になった。974 / 337 / 58 / 579（done +1）。

## 知見467 セルを型つきの変数へ入れる Assign

セルをそのまま String 以外の型（と型の分からない変数）へ入れる Assign を TODO に、String へは DBNull で止まる形にした。コーパスに該当が無く 974 / 337 / 58 / 579（変わらず）。

## 知見468 DataTable の dt(i)

`dt(i)` を ElementAtOrDefault として変換した（VB でコンパイルして確認）。REFramework の GetTransactionData.xaml など 5 単位が done になった。974 / 342 / 58 / 574（done +5）。

## 知見469 データ行のある Build Data Table

TableInfo にデータ行のある Build Data Table を、列の型（String・Int32・Int64・Int16・Boolean・Double）の値の辞書行にした（逆コンパイルの DataTable.ReadXml を pwsh で確かめた）。列名の `_x0020_` などを XmlConvert.DecodeName と同じに戻すようにした。cameronmcnz__uipath-tutorials の AddAppendDataTableCreateExcel/Main.xaml・marcelocruzrpa__uipath-ai-skills の uipath-core/assets/simple-sequence/Main.xaml が done になった。974 / 344 / 58 / 572（done +2）。

## 知見470 Filter Data Table の EQ の DBNull と Boolean

BuildDataTable の表への EQ を、列の型と Operand の型で UiPath の EqualsOperation に合わせ、型の違う値は実行時に止めるようにした。974 / 344 / 58 / 572（変わらず）。

## 知見471 AddDataRow の値を列の型に

BuildDataTable の表（確かめた形のもの、コーパスの 58 のうち 48）への AddDataRow の値を、Rows.Add と同じに列の型へ変換するようにした（pwsh で確かめた）。974 / 344 / 58 / 572（変わらず。simple-sequence/Main.xaml は実行時の TypeError で止まらなくなった）。

## 知見472 SetAsset

`unknown activity: SetAsset` を assets.json の値の書き換えに変換した（逆コンパイルの型の規則どおり）。974 / 345 / 58 / 571（done +1）。

## 知見473 Switch・FlowSwitch の比較

Switch・FlowSwitch の case の比較を、VB の `=` の類推から CoreWF の辞書の検索（式を T にした値の等価比較）に直し、`x:Key=""` を既定の分岐と取り違えないようにした。974 / 345 / 58 / 571（変わらず）。

## 知見474 Read CSV の表の DataTable.Select

Read CSV の表への `dt.Select("…")` を、DataTable の式の一部（列と文字列の比較・AND・OR・NOT・括弧）と索引の順を
写したランタイムに変換した（表ごとに Select は 1 か所、式の形は毎回同じときだけ）（pwsh で確かめた）。HarshadRanganathan__uipath-learning の CSV_Data_Table_Filtering.xaml、
upenbendre__UiPath-projects の DataTableSelect.xaml・Data Table Filtering.xaml が done になった。974 / 348 / 58 / 568（done +3）。

## 知見475 For Each Row の項目の Rows.IndexOf

For Each Row の項目を同じ表の `dt.Rows.IndexOf(row)` で引く形を、表の中の同じ行の位置に変換した（pwsh で確かめた）。
HarshadRanganathan__uipath-learning の Excel_Sum_For_Each.xaml（とそのディレクトリ）、upenbendre__UiPath-projects の
Catch Exceptions.xaml・Sum A.xaml が done になった。974 / 352 / 58 / 564（done +4）。

## 知見476 String()・List(Of String) の ElementAt

String()・List(Of String) の変数への `.ElementAt(i)` を、範囲の外で例外を出す `_vb_element_at` に変換した（pwsh で確かめた）。
Uipathtutorials__Usecases の ReadUnstructuredDataAndCpnvertToDataTable.xaml が done になった。974 / 353 / 58 / 563（done +1）。

## 知見477 String.IsNumeric

String の変数への `.IsNumeric`（UiPath.Core.Activities の拡張メソッド）を、Long.TryParse・Double.TryParse の書式を写した
`_ui_string_is_numeric` に変換した（逆コンパイルと pwsh で確かめた）。Silamir-RPA__PerformerProjet1LRE の
VerifierPerimetre.xaml が done になった。974 / 354 / 58 / 562（done +1）。

## 知見478 DataTable.Clone

DataTable と宣言された変数の `.Clone`・`.Clone()` を、行の無い表を返す `_vb_dt_clone` に変換した（pwsh で確かめた）。辞書行の空の表は列が分からないので、
空の表を見出しつきで書く Write Range・Write CSV は止めるようにした（これまでは何も書かなかった）。emanueldogaruUiPath__REFramework の
REFrameworkWithDataTable/Framework/InitTransactionData.xaml が done になった。974 / 355 / 58 / 561（done +1）。

## 知見479 Double の Enumerable.Sum

`.Sum(Function(x) CDbl(…))`・`.Sum(Function(x) Convert.ToDouble(…))` を、左から順に足す `_vb_sum_double` に変換した（pwsh で確かめた）。
Janabank-RPA-Team__LCR-Automation の Undrawn_Report.xaml が done になった。974 / 356 / 58 / 560（done +1、知見478 と合わせた値）。

## 知見480 Python Scope・Load Python Script・Invoke Python Method・Get Python Object

UiPath.Python.Activities 1.1.6863.33404 の逆コンパイルで確かめた意味論で、Python Scope の中の 3 つの活動を直接の Python に変換した（Version が Python_33〜36 のスコープだけ）。
Rotomator__email-automation の FaceAuthentication.xaml・FaceAuthenticationSetup.xaml が done になった。974 / 358 / 58 / 558（done +2）。

## 知見481 x:Name の無いフローノード

入れ子の x:Name の無い FlowStep・FlowDecision・FlowSwitch をその場で組み立て、空のフローチャートにしないようにした。コーパスには入れ子の無名ノードが無いので数は変わらない。974 / 358 / 58 / 558。

## 知見482 解決できないフローノード

StartNode が無いのに Nodes がある Flowchart・存在しない名前への x:Reference・フローノードでない子要素を、フローの終わりにせず TODO（flow は unsupported）にした。コーパスに該当が無いので数は変わらない。974 / 358 / 58 / 558。

## 知見483 Classic の Set Text（ui:SetValue）

Classic の `ui:SetValue` を Modern の NSetText と同じ `set_edit_text`（UIA ValuePattern）に変換した。既定でない設定（AlterIfDisabled・ContinueOnError・DelayBefore・DelayAfter・Target の Element・ClippingRegion・TimeoutMS・WaitForReady・未知の属性）は TODO（flow は unsupported）。
Uipathtutorials__Usecases の PDF_SplitText.xaml が done になった。974 / 359 / 58 / 557（done +1）。

## 知見484 デスクトップのコンテナの中の部分セレクタ

Attach Window・Window Scope・Open Application の中の部分セレクタを、最上位の窓としてでなくコンテナの窓の子孫として探すようにした（生成コードの誤りの修正）。子の部分の段に写せないもの（ctrlid・role だけの段など）がある活動は、コンテナの窓そのものを操作しないよう TODO にした。
upenbendre__UiPath-projects の Desktop Recorder.xaml（`<wnd cls='Edit'/><ctrl role='editable text'/>` を最上位の窓として探していた）が todo になった。974 / 358 / 58 / 558（done −1）。

## 知見485 Web のスコープの中のデスクトップの部分セレクタ

Attach Browser・Open Browser・html セレクタの Attach Window の中のデスクトップの部分セレクタを、最上位の窓として探さず TODO にした。コーパスに該当が無いので数は変わらない。974 / 358 / 58 / 558。

## 知見486 デスクトップのセレクタの写せない最後の段と式のセレクタ

写せない最後の段を省いて親の要素を操作していたもの、式のセレクタの連結を文字どおりの値にしていたものを TODO にした（生成コードの誤りの修正）。
upenbendre__UiPath-projects の Lesson 4 Notepad.xaml・Lesson 6 Basic Recorder.xaml、spritlesoftware__Uipath-RPA-AutomationProjects の ApplicationAutomation/Main.xaml、allenlooplee__RPABook の Demo1/ClickNums.xaml が todo になった。974 / 354 / 58 / 562（done −4）。

## 知見487 既定値 New DataTable の列の無い空の表

For Each Row・Merge Data Table・Output Data Table・見出しを書く書き出しにしか渡さない表の既定値 `New DataTable` を、列の無い空の表 `[]` にした。Merge Data Table は、列の違う辞書行を足すときに止めるようにした。
HarshadRanganathan__uipath-learning の Excel & Data Tables/Excel_Merge_Sheets_Approach_2.xaml が done になった。974 / 355 / 58 / 561（done +1）。

## 知見488 C# のプロジェクトの Log Message の文字列と LogLevel

C# の式のプロジェクトの Log Message で、逃がしの無い文字列の Message と LogLevel の列挙の Level を読むようにした。子要素の Level を黙って Info にしていたのも直した。
ShonHarsh__UiPath-REFramework-TabularData の Framework/CloseAllApplications.xaml・InitAllApplications.xaml・KillAllProcesses.xaml、yashbrahmbhatt__LazyFramework の CloseApplications.xaml・InitializeApplications.xaml・REFramework/Framework/Process.xaml が done になった。974 / 361 / 58 / 555（done +6）。

## 知見486 の続き：セレクタの途中の wnd・ctrl 以外の段

デスクトップのセレクタの途中に java・uia などの段があるとき、その段を省いて後ろの段を探すのをやめ、素の Desktop（呼び出し側で TODO）にした。コーパスに該当するセレクタは無く、974 / 361 / 58 / 555（変化なし）。

## 知見446 の続き：Name の無い・入れ子の旧来の Excel のスコープ（#159 の Minor）

Body の引数に Name の無いスコープ（パーサーが既定の名前を入れたもの）の子は、直下でも変換しない。同じ変数のスコープ・カードの入れ子は内側を丸ごと TODO にした（外のブックを内側のブックで保存していた）。
型の解析（_excel_scope_reads）を生成と同じ条件にそろえた（入れ子のスコープは直下の Read Range だけ数える）。コーパスのスコープ 197 個はどれも Name="ExcelWorkbookScope" で、974 / 361 / 58 / 555（変化なし）。

## 知見489 要素形の Condition の Boolean の Literal

`<X.Condition><Literal x:TypeArguments="x:Boolean" Value="True" /></X.Condition>` を読むようにした。
cameronmcnz__uipath-tutorials の IfNumberGuesserGame/Main.xaml・TheNumberGuessingGame/Main.xaml が done になった。974 / 363 / 58 / 553（done +2）。

## 知見497 Invoke Workflow File の引数の子要素の式

引数の子要素の Literal・VisualBasicValue・VisualBasicReference を読むようにした。前は Int32 の In に 0 を渡し、ほかの In・Out を落としていた。
生成コードが変わる単位は 30（引数を渡す・書き戻すようになった。読めない式は TODO）。974 / 363 / 58 / 553（変化なし）。

## 知見503 String の ToUpper・ToLower の単純な対応

`ToUpper`・`ToLower`（Invariant も）を Python の `upper()`・`lower()`（完全な対応で `ß` が `SS` になる）でなく、1 文字ずつ写して .NET と違う文字で止める `_vb_case` にした。
生成コードが変わるだけで、974 / 363 / 58 / 553（変化なし）。

## 知見504 Regex の IgnoreCase の同一視

`re.IGNORECASE` を使う 5 つの活動で、.NET の IgnoreCase と同一視が違いうる文字が入力・パターンにあれば実行時に止める（`_vb_re_args`・`_vb_re_ignorecase`）。
生成コードが変わるだけで、done の数は変わらない（未測定）。

## 知見514 AddDataColumn の String の列の MaxLength

String の列で MaxLength が `-1` 以外なら TODO（後の代入で長すぎる値を .NET は例外にする）。新しい TODO は 4 単位で、どれもほかの TODO が残るので done は変わらない（未測定、単位ごとに確認）。

## 知見515 ui:ForEach・ForEachRow の CurrentIndex

CurrentIndex の変数に 0 始まりの添字を入れるようにした（前は読み捨て）。MaxIterations は知見513 と同じ規則、Condition は TODO。新しい TODO は Condition の 1 件だけで、その単位はほかの TODO が残るので done は変わらない（未測定、単位ごとに確認）。

## 知見516 String を Char で回す ui:ForEach

String の変数を Char で回すものは UTF-16 の単位で回す部品（BMP の外の文字なら止める）を通すようにした。コーパスの 2 件の生成コードが変わるだけで、TODO は増えないので done は変わらない（未測定）。

## 知見517 Parallel の CompletionCondition

CompletionCondition のある Parallel・ParallelForEach を TODO にした（前は全部の枝を順に実行）。コーパスで新しい TODO は Parallel の 2 件。どちらの単位も前からほかの TODO があった（Test_Parallel は枝の中の Anchor Base の TODO が Parallel ごと隠れる）ので done は変わらない（未測定、単位ごとに確認）。

## 知見518 Classic の Excel のスコープの AutoSave

AutoSave=False の読むだけのスコープは末尾で保存しなくなった（3 件）。読む活動のほかの Excel の活動（別のファイルへの Copy Sheet など）のある 2 件は TODO（01_Process.xaml、前からほかの TODO がある単位）。done は変わらない（未測定、単位ごとに確認）。

## 知見519 Windows のプロジェクトの ForEachFile の Filter

Filter のある ForEachFileX の 5 件（Silamir-RPA__PerformerProjet1LRE）が変換に。uipath_todo_rank の done は 360 → 363（units 974・refused 58 は変わらず）。
