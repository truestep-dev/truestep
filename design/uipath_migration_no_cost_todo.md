# UiPath→Python 移行: 追加のソフトウェア費用をかけずにできること（TODO）

2026-12-20 作成。数字は `tools.uipath_todo_rank` を 0d00d34 の生成器で測り直した値
（単位 1000、変換し終えた 127・拒否 109・TODO 764。「含む / だけ」は単位の数、† は「だけ」が上限）。
使うのは変換器・Python と無料のライブラリ・Windows に既にある機能だけ。

## 1. 変換し終える単位を増やす（効果が大きい順）

- [x] Invoke Workflow File の呼び出し先を、知見341 の規則で解決する（含む 214・だけ 65† → 含む 89・だけ 13）。
      済み（2026-12-20）。`project.json` の無い単位は解決しない。`Framework\\X.xaml`（`\` が 2 つ続く、74 か所）は
      実機で未測定のため TODO のまま（VM で測ると進む）。詳しくは design/uipath_todo_metric.md。
      規則（Windows プロジェクトで実測）: `\` と `/` は同じ、基準は呼ぶ側に関係なくプロジェクトの直下、
      大文字小文字は完全に一致、`.\`・`..`・絶対パスは不可。直下から完全に一致したものだけを解決し、
      それ以外は今までどおり TODO にする（Legacy は未確認のため、大文字小文字の違いを許さない）。
      今の `_discover_workflow_files`・`_build_invoke_resolver` は呼ぶ側のフォルダを基準にしているので、
      呼ぶ側の隣のファイルに解決しているもの（実機と違う）も直す。
- [x] Out/InOutArgument の書き戻し（含む 229・だけ 29 → 0）。済み（2026-12-20）: 呼び出し先は Out・InOut を
      辞書で返し（最後と Return で）、呼ぶ側が束ねた変数へ代入する。例外なら返らないので書き戻さない（知見341）。
      Out は仮引数にせず型の既定値から始める（知見342、代入しなければ既定値を書き戻す）。変換し終えた 144→183。
- [x] Log Message の Level（含む 108・だけ 18 → 0）。済み（2026-12-20）: Trace→debug、Info→info、Warn→warning、
      Error→error、Fatal→critical。変換し終えた単位 126→144。実機の記録（知見341）: Warn→Warning、Fatal→Fatal、
      Trace は既定では記録されない。Python の logging への対応（Warn→warning、Fatal→critical、Trace→debug
      など）を決めて変換する。コーパスの Level は Info 636・Trace 149・Error 129・Warn 104・Fatal 97 か所。
- [x] type_keys が改行・空白を落とす既存の問題 (b) を直す。済み（2026-12-20、知見343）: UiPath の Type Into と同じく
      空白→Space、タブ→Tab、vbCr→Enter、vbLf→Ctrl+Enter のキーを送る（エスケープの関数で変換）。指標は変わらない。
- [x] 上記の後に指標を測り直し、次の上位を選ぶ（`tools.uipath_todo_rank`）。済み（2026-12-20）: 拒否のうち 89 単位は
      条件・反復対象の式 1 か所でプロジェクト全体が止まり、ほかの TODO を隠していたので、先にそれを TODO にした
      （知見344、拒否 147→58）。測り直した上位（だけ/含む）: State Machine 57/57（範囲外）、GetRobotAsset 33/78（節 3）、
      unresolved Invoke 18/119（VM で測ると進む）、AnchorBase 9/18、`.ToString(…)` 7/55、Message の無い Log Message 6/88。
- [x] `.ToString(書式)`（含む 55・だけ 7）。済み（2026-12-20、知見345）: 受け手が `Now`・`Today` で、カルチャに依らない
      指定子だけの書式を変換した（変換し終えた 183→185）。`/`・`:`・`tt`・月や曜日の名前を含む書式（含む 19・だけ 4）は
      ロボットのカルチャが要るので TODO のまま（カルチャを決めれば進む。ユーザーの判断）。受け手の型が分からないもの
      （数値の `"D2"` など、含む 9）も TODO のまま。

## 2. TODO が残る単位を「人が仕上げる下書き」として使える形にする

- [x] `# TODO:` の行が、何が足りないかを人が読んで分かる文になっているか見直す。済み（2026-12-20、知見346）:
      変換できない VB 式に元の式を添える、未知の活動の属性からデザイナーの配置を外す、解決できない Invoke に理由を書く、
      C# 式のワークフローに「C# は読まない」と書く。

## 3. Orchestrator の機能を無料のものに置き換える

| Orchestrator | 置き換え先 |
|---|---|
| スケジュール | Windows のタスク スケジューラ |
| アセット（GetRobotAsset） | ローカルの JSON ファイル（実装済み） |
| 資格情報（GetRobotCredential） | Windows の資格情報マネージャー（win32cred、実装済み） |
| ログ | `logging` でファイルへ |
| キュー | SQLite（実装済み） |

コーパスでの使用（ファイル / プロジェクト）: Get Robot Asset 32 / 17、Get Robot Credential 26 / 12、
Add Queue Item 11 / 6、Get Queue Item 11 / 7、Set Transaction Status 11 / 6。

- [x] 置き換え先を決める（2026-12-20、ユーザーの決定）。
- [x] GetRobotAsset は環境変数 `TRUESTEP_ASSETS_FILE` が指すファイルを読む。未設定なら実行時の
      カレントディレクトリの `assets.json` を読む。UTF-8 の JSON オブジェクトで、キーはアセット名。
      例 `{"Site": "example.com", "Retries": 3, "Enabled": true}`。ファイルやキーがなければ例外になる。
      アセット名の大文字と小文字は区別する。
- [x] SetAsset は同じファイルの値を書き換える（知見472）。アセットの型は JSON の値の型（文字列は Text、真偽値は Bool、
      整数は Integer。ほかは書けない）で、値の型が合わなければ例外。ファイルは indent=2 で書き直す（ほかのアセットの
      値は保つが、書き方は変わる）。ロックはしないので、同時に書くと片方の更新が失われうる。
- [x] GetRobotCredential はアセット名をターゲット名にして Windows の汎用資格情報を読む。
      見つからなければ例外になる。どちらもフォルダーを区別せず、FolderPath があれば生成コードに警告を残す。
- [x] AddQueueItem・GetQueueItem・GetQueueItems・SetTransactionProgress・SetTransactionStatus は SQLite を使う。環境変数 `TRUESTEP_QUEUE_DB` で
      DB ファイルを指定する。未設定なら実行時のカレントディレクトリの `queues.db`。フォルダーは区別しない。
      初回に `queue_items` 表を作る。1 件が 1 行で、列は `id`（自動採番）、`queue`、`reference`、`priority`、
      `specific_content`（JSON）、`status`、`reason`、`error_type`、`output`（JSON）、`created`、`started`、`ended`（時刻は UTC）。
      同じキューの New を High → Normal → Low、同順位なら古い順に 1 件取り、同じトランザクションで
      InProgress にする。空なら Nothing（Python の None）。InProgress の項目だけ Successful または Failed にできる。
      SetTransactionProgress は InProgress の項目の進み具合を `progress`（TEXT）に保存する。旧版の DB を開くときに
      この列を自動で追加する。未設定の値は NULL。QueueItem からは `.Progress` で読める。
      GetQueueItems は状態を変えず、QueueItemStates と Reference（完全一致または大文字小文字を区別した前方一致）で
      絞り込む（Orchestrator が大文字小文字を区別するかは未確認なので、生成コードに WARNING を出す）。`created`、`id` の昇順で Skip 件を飛ばし、最大 Top 件を返す（負の値は例外。Top 未指定なら全件で、UiPath の 1 回あたりの上限は未確認）。Orchestrator の並び順は未確認。
      Abandoned・Retried・Deleted に該当する行はない。Priority・From・To・Duration の指定は TODO にする。
      再現しないもの: Orchestrator の自動の再試行（Application の Failed を New に戻す。REFramework の MaxRetryNumber=0
      はこれに頼る）、24 時間 InProgress のままの項目の放棄、ErrorType の既定値（未指定は NULL のまま）、GetQueueItem の
      Reference による絞り込みと AddQueueItem の DeferDate・DueDate（値があれば TODO）。日時の値は ISO 8601 の文字列で入る。
      DB の場所はカレントディレクトリに依るので、入れる側と取り出す側を別のフォルダーで動かすときは環境変数で揃える。
      DB は WAL で使うので、ローカルのディスクに置く（別の PC から SMB の共有で同じファイルを使うと壊れることがある）。

ロボットのカルチャ（2026-12-20、ユーザーの決定）: ja-JP を前提にする。日付の書式の `/`・`:`・`tt` を含むもの
（知見345 で TODO にしたもの、含む 19 単位）は ja-JP の形で変換してよい。未実装。

## 4. Windows なしで挙動を確かめる

- [x] Web の活動は、ロボットの出力と生成コードを Linux の headless Chromium で比べる
      仕組み（tests/test_uipath_probe_runs.py）を引き続き使う。
      済みの基準: 実コーパスの生成コードが呼ぶ Web ヘルパー（`_web_*`）がどれも、probe のどれかの run で、
      ロボットの出力とラベルごとに比べる try の中で一度は動いている（`uv run python -W ignore -m
      tools.uipath_web_probe_coverage <corpus>/uipath` が 0 で終わる）。引数の組み合わせまでは見ない。
      2026-12-20、残っていた 3 種（UiBrowser 変数の経路と、スコープの中の Close Tab）を run 39 で測り、0 にした（知見347）。
      変換で新しい Web ヘルパーを足したら、このツールで確かめ、出たら run を足す。
- [x] 実業務で切り替えるときは、UiPath と Python を同じ入力で並行して動かし、結果を比べる
      （手順書だけ。道具はまだ作らない）。済み（2026-12-20）: design/uipath_parallel_run_procedure.md。

## Windows VM で測ると進むもの（効果の大きい順）

1〜3（Invoke のパス・Log の Level・例外時の書き戻し）は 2026-12-20 に測った（知見341）。残りは
   Legacy プロジェクトで同じか（大文字小文字・`.\`）。
4. 小さいもの: Type Into の EmptyField（含む 8・だけ 5）、Check App State の Exists（5 / 3）、
   Web ページ以外の Extract Structured Data（12 / 6）、Target の無い Send Hotkey（25 / 2）。
   Modern の NTypeInto（デスクトップ）が空白・改行で送るキー（Classic の知見343 をそのまま当てている）。
5. 前のループから残っているもの（効果は小さい）: WaitVisible の境界、ContinueOnError の要素が無い場合
   以外の失敗、Append Line の既定の文字コード（Legacy 時代のプロジェクトは測っていない）。

測っても進まないもの: State Machine のルート（拒否 45。v1 の範囲外という設計の判断）、
DataTable の `.Rows` など（実装の問題。知見344 で拒否ではなく TODO になった）。

## 5. ライセンスを段階的に減らす（運用側の判断）

- 変換し終えた単位から移し、TODO が残る単位は人が仕上げてから移す。

## 注意

- Excel・Outlook を Windows の自動化で操作するコードは Office が要る（既に持っていれば追加費用なし）。
  データの読み書きだけなら無料のライブラリで済む。
- GCP の VM は動かしている間だけ費用がかかる（ソフトウェアではなくインフラの費用）。起動・停止はユーザーが決める。
- UiPath Community 版を測定に使う条件（企業の規模など）は未確認。
- 「変換し終えた 127」は TODO が無いことを数えた値で、実環境で動かしてはいない。
