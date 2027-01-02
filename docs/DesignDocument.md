# 設計書

- 対象: AWS CloudWatch Logs Analysis Tool 1.0.0
- 関連文書: [CSV 形式の仕様](CsvFormatSpecification.md) / [利用ガイド](UserGuide.md) / [試験仕様と結果](TestSpecification.md) / [トラブルシューティング](Troubleshooting.md)

## 1. 目的と方針

CloudWatch Logs からダウンロードした CSV を、オフラインの Windows で分析し、証跡・報告資料として使える Excel を作成する。

| 優先 | 方針 |
|---|---|
| 1 | **正確さ**: レコードを黙って捨てない。件数の内訳が必ず合う。算出できない値は「算出不可」とする |
| 2 | **再現性・追跡性**: 同じ入力と条件なら同じ結果になる。資料の値から元の CSV のファイル名とレコード番号まで戻れる |
| 3 | **安全性**: 入力を変更しない。外部と通信しない。ログの内容をコマンドとして実行しない |
| 4 | **使いやすさ**: 自動判定した内容を必ず表示し、利用者が修正できる |
| 5 | **大量データ**: 100 万件を超えるログを、一般的な PC のメモリで処理する |

## 2. AWS 仕様の調査結果

調査日: 2026-12-26

### 公式ドキュメントで確認できたこと

| 内容 | 出典 |
|---|---|
| Logs Insights の結果は「Export results」から出力形式を選んで取得できる。**出力の列名・日時の書式・タイムゾーン・ファイル名・上限の記載はない** | [Export query results](https://docs.aws.amazon.com/AmazonCloudWatch/latest/logs/CWL_ExportQueryResults.html) |
| `@timestamp` `@message` `@logStream` `@log` `@ingestionTime` などのシステムフィールド。`@log` の形は `account-id:log-group-name`。JSON は 1 件あたり最大 200 項目を検出 | [Supported logs and discovered fields](https://docs.aws.amazon.com/AmazonCloudWatch/latest/logs/CWL_AnalyzeLogData-discoverable-fields.html) |
| クエリ結果の上限は 10,000 件から 100,000 件に拡大 (2026-05-15) | [What's New](https://aws.amazon.com/about-aws/whats-new/2026/05/cloudwatch-logs-query-results/) |
| StartQuery の期間は両端を含む (「The range is inclusive」)。単位は Epoch 秒 | [StartQuery](https://docs.aws.amazon.com/AmazonCloudWatchLogs/latest/APIReference/API_StartQuery.html) |
| GetQueryResults は field と value の組の配列。`@ptr` がレコードを識別する | [GetQueryResults](https://docs.aws.amazon.com/AmazonCloudWatchLogs/latest/APIReference/API_GetQueryResults.html) |
| FilterLogEvents の項目は `eventId` `ingestionTime` `logStreamName` `message` `timestamp` (Epoch ミリ秒)。開始より前と終了より後のイベントは返さない (= 両端を含む) | [FilterLogEvents](https://docs.aws.amazon.com/AmazonCloudWatchLogs/latest/APIReference/API_FilterLogEvents.html) |
| S3 へのエクスポートは gzip 形式で、**CSV ではない**。ファイル内の時刻順は保証されない。利用可能になるまで最大 12 時間かかる | [Exporting log data to Amazon S3](https://docs.aws.amazon.com/AmazonCloudWatch/latest/logs/S3Export.html) |
| 1 イベントの上限は 1 MB | [CloudWatch Logs quotas](https://docs.aws.amazon.com/AmazonCloudWatch/latest/logs/cloudwatch_limits_cwl.html) |
| awslogs ドライバーのストリーム名は `prefix-name/container-name/ecs-task-id`。既定の送信方式 (non-blocking) ではログが失われることがある | [LogConfiguration](https://docs.aws.amazon.com/AmazonECS/latest/APIReference/API_LogConfiguration.html) |
| Office の無人・サーバー側での自動操作はサポート対象外 | [Considerations for server-side Automation of Office](https://support.microsoft.com/en-us/topic/considerations-for-server-side-automation-of-office-48bcfe93-8a89-47f1-0bce-017433ad79e2) |

### 公式には確認できず、実例から判断したこと

次の内容は AWS が保証するものではなく、変更される可能性がある。

| 内容 | 根拠 |
|---|---|
| コンソールの「ログイベント」画面の CSV は `timestamp,message` で、日時は Epoch ミリ秒 | 第三者の記事 ([DevelopersIO, 2024-01-19](https://dev.classmethod.jp/articles/download-logs-from-cloudwatch-logs/)) と、公開されている 45 ファイル |
| Logs Insights の CSV は、BOM なし UTF-8、LF、末尾の改行なし、`yyyy-MM-dd HH:mm:ss.fff` | 公開されている 60 ファイルの構造。うち 59 が LF、40 が降順、3 が昇順、34 が複数行のメッセージを含む |
| 同じ時刻のログは、ファイルの行の順が自然な順序 | 公開ファイル中の同一時刻の 811 組すべてで一致 |

- 公開ファイルは構造だけを調べ、内容は本リポジトリに含めていない。
- Logs Insights の CSV の `@timestamp` がどのタイムゾーンかは、公式の記載を見つけられなかった。このため、自動で確定せず、仮定したことを明示する設計とした。
- repost.aws と docs.redhat.com は自動取得を拒否したため、確認していない。

### AWS 以外の確認事項

- JBoss EAP / WildFly のメッセージコード (UT010067、WFLYSRV0025、IJ000453、ARJUNA012117 など) は、各プロジェクトの公開ソースコードで意味とログレベルを確認した。ARJUNA012170 は INFO のため、異常として扱わない。
- Excel の制限は、[公式の仕様](https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3) に加えて実機で確認した (次章の「実験で分かった Excel の動作」)。

## 3. 全体構成

```
Start.bat / Start-CLI.bat      PowerShell 5.1 を STA で起動し、終了コードを返す
        │
     Main.ps1                  環境の確認、引数 → 設定への変換
     ┌──┴──────────┐
 Gui             Cli            画面 / 無人実行
     └──┬──────────┘
 AnalysisSession                読み込み → 検索 → 分析。GUI と CLI で共通
        │        ├─ ConfigManager    設定の読み込み・検証・変換
        │        ├─ EvidenceManager  実行ログ、実行記録、条件の表記
        │        ├─ Findings         観測事項の文章
        │        └─ ExcelExporter ─ ExcelDesigner   シートの内容 / 見た目と COM
        ▼
 CwlCore.cs / CwlCoreGui.cs     分析エンジン (起動時にコンパイル)
```

`src` のソースは次の 4 ファイルにまとめている。ファイルの中は、上の図と次の表に示す処理のまとまりごとに `#region` で区切っている。

| ファイル | 内容 | 分けている理由 |
|---|---|---|
| `src/CwlAnalysis.psm1` | 画面以外の PowerShell の処理すべて (CwlCore、ConfigManager、AnalysisSession、EvidenceManager、Findings、ExcelDesigner、ExcelExporter、Cli) | CLI と、画面のワーカーから使う。Windows Forms の画面には依存しない |
| `src/Gui.psm1` | 画面 | 画面を使うときにだけ読み込む |
| `src/Core/CwlCore.cs` | 分析エンジンの本体 | PowerShell 7 での互換性確認でも読み込む |
| `src/Core/CwlCoreGui.cs` | System.Drawing と Windows Forms を使う部品 (FontMetrics、LogGridView) | PowerShell 7 では読み込まない |

`CwlAnalysis.psm1` は読み込み時に分析エンジンをコンパイルする。Windows API の定義 (`CwlNative`) は、Excel を使うときにだけコンパイルする。

### PowerShell と C# の分担

純粋な PowerShell では、1 行ごとの処理に数十マイクロ秒かかり、100 万件の処理が現実的な時間で終わらない。このため、1 件ごとに行う処理を C# で書き、PowerShell の `Add-Type` で起動時にコンパイルする。

- 追加の実行環境は不要。Windows 11 に含まれる .NET Framework だけを使う。
- 配布物にバイナリを含めないため、処理内容をすべてソースで確認できる。
- Windows PowerShell 5.1 のコンパイラに合わせ、C# 5 の構文だけを使う。
- 初回起動時にコンパイル時間 (2～3 秒) がかかる。コンパイル結果は一時フォルダー (`%TEMP%\CwlAnalysisTool\cache`) へキャッシュし、2 回目以降の起動を高速化する (キャッシュが使えない環境ではインメモリコンパイルへ自動フォールバックする)。
- キャッシュの名前は `CwlCore_<ソースのハッシュ>_<DLL のハッシュ>.dll` とする。読み込む前に DLL のハッシュを確かめ、壊れていれば作り直す。作り直したものは別の名前になるため、同時に起動したほかのプロセスが使っている DLL を置き換えることはない。30 日を過ぎたものは、CSV を読み込むときに消す (使用中のものは Windows が削除を拒否するため残る)。
- Windows PowerShell 5.1 のコンパイラ (`csc.exe`) は、環境変数 `TMP`・`TEMP` のパスを Windows の既定の文字コード (ANSI) で読む。表せない文字がある場合は、同じ一時フォルダーの短い名前を取得し、ANSI で表せればコンパイル中だけそのパスを使う。短い名前を使えない場合は `%LOCALAPPDATA%\Temp`、`%SystemRoot%\Temp`、`%ProgramData%` の順に利用者専用のフォルダーを作れる場所を探す。コンパイル後は環境変数を元に戻し、新たに作成した専用フォルダーだけを削除する。キャッシュの場所は変えない。

### 推奨構成との対応

仕様で推奨されたモジュールの責務を、次の処理のまとまり (`#region`) で実装している。

| 推奨 | 実装 |
|---|---|
| CsvReader / CsvFormatDetector / TimestampParser | `CwlCore.cs` の CsvReader、CsvFormatDetector、TimestampParser、Loader |
| JsonLogParser / LogNormalizer | `CwlCore.cs` の JsonLogParser、LogNormalizer、RecordEnricher |
| SearchEngine / FilterEngine | `CwlCore.cs` の SearchEngine、FilterEngine、Rules |
| AnalysisEngine / ErrorAnalyzer / TimeSeriesAnalyzer | `CwlCore.cs` の AnalysisEngine、ExceptionAnalyzer、TimeSeriesAnalyzer |
| PerformanceAnalyzer / CorrelationAnalyzer / AnomalyDetector | `CwlCore.cs` の PerformanceAnalyzer、CorrelationAnalyzer、AnomalyDetector、Statistics |
| ExcelExporter / ExcelDesigner | `CwlAnalysis.psm1` の ExcelExporter、ExcelDesigner、`CwlCore.cs` の SheetData、AnalysisTables、ExcelCom、`CwlCoreGui.cs` の FontMetrics |
| SecurityManager / EvidenceManager / ConfigManager | `CwlCore.cs` の SecurityManager、`CwlAnalysis.psm1` の EvidenceManager、ConfigManager |
| GUI / CLI | `Gui.psm1`、`CwlCoreGui.cs` の LogGridView、`CwlAnalysis.psm1` の Cli |

## 4. 処理の流れ

### 4.1 読み込み

1. ファイル全体を 1 回読み、SHA-256、文字コード、改行コードを調べる。
2. 先頭の最大 500 レコードから、区切り文字、ヘッダー、形式、列の役割を判定する。
3. 1 つのスレッドで CSV を解析し、レコードの組を複数のスレッドに渡して、日時・レベル・識別子・例外・測定値を取り出す。
4. 本文を一時ファイルへ、1 件あたり約 56 バイトの索引をメモリへ保存する。

並列に処理しても、結果は元の順序で受け取る。並列数を変えても結果が同じになることをテストで確認している。

時刻順の索引を作るときは、昇順の入力をそのまま使う。降順の入力は同時刻のまとまりごとに順序を反転する。順序が混在する場合だけ全件をソートする。どの場合も、同時刻のログは読み込み順を保ち、日時不明のログは末尾に置く。

独自の CSV パーサーを使う理由: .NET 標準の `TextFieldParser` は、引用符の中の空行を失う。`Import-Csv` は、不正なレコードの位置と理由を取得できない。

### 4.2 検索と除外

適用順は「重複の除外 → 日時範囲 → 検索 → 除外」。各レコードは次のどれか 1 つに分類され、合計は有効件数と必ず一致する。実行のたびに検査し、一致しなければ処理を中断する。

```
有効 = 重複除外 + 日時範囲外 + 日時不明 + 検索不一致 + 除外 + 最終表示
```

重複判定では、同じ種類・値の識別子と出所が一致するレコードを先に照合する。残ったレコードは出所・時刻・本文が一致する組ごとに調べる。別ファイル間の重複を除く場合は、識別子のあるレコードをすべて残し、ファイルごとの最多件数に足りない分だけ、最多のファイルから識別子のないレコードを残す。

検索・除外の条件がレベル、出所、ファイル名、HTTP ステータス、レコード番号など索引から取得できる項目だけなら、一時ファイルからの本文の読み出しを省く。それ以外は、一時ファイルから読み出したデータのうち、検索と除外のいずれかで使う列だけを文字列に戻す。列の位置はファイル別に決める。全列検索の場合や、メッセージ列がなく複数の列をつないで本文を作る場合は、全列を復元する。

検索条件は独自の構文解析で処理する。`Invoke-Expression` などによる評価は行わない。

### 4.3 集計の対象

エラー率などの集計は、**検索条件で絞り込む前**のログを対象とする (日時範囲内で、除外条件に該当しないもの)。「ERROR」を検索したときに、エラー率が 100% と表示されることを防ぐためである。検索結果だけを集計する設定も用意した。

### 4.4 PowerShell 5.1 で注意した動作

開発中に確認した、エラーにならずに誤った結果になる動作。いずれも対策し、テストで検査している。

| 動作 | 対策 |
|---|---|
| `[Math]::Min(250, 8.43)` は整数版と解釈され、8 になる。長整数では桁あふれになる | 最初の引数に型を付ける (`[double]250`) |
| `$a = if (…) { 2 次元配列 }` は 1 次元に崩れる | 代入を `if` の中に書き、書き込みの前に次元を検査する |
| 配列の中で `'a' + 'b', 'c'` と書くと、`,` が優先されて列がずれる | 文字列の埋め込みを使い、列数を検査する |
| `@($list)` は `List[object]` で失敗する | `.ToArray()` を使う |
| COM のプロパティは、最初に代入した型が記憶される | C# の補助関数を通して代入する |

### 4.5 スレッド

| スレッド | 役割 |
|---|---|
| 画面 (STA) | 表示と入力。0.12 秒ごとに進捗を確認する |
| ワーカー (STA、1 本を使い回す) | 読み込み・検索・分析・Excel 出力。**Excel の COM オブジェクトは、このスレッドの中だけで生成・使用・解放する** |
| 分析用 (最大 8 本) | 1 件ごとの処理。論理プロセッサ数 - 1 を上限とする |

ワーカーの実行中は条件の変更を受け付けないため、結果が同時に書き換わることはない。キャンセルは共有の状態に印を付け、各処理が定期的に確認する。

### 4.6 Excel 出力

| 課題 | 対応 |
|---|---|
| 終了しない Excel が残る | 専用のプロセスとして起動し、プロセス ID と開始時刻を記録する。解放後も残った場合に限り、自分が起動したものだけを終了する |
| COM の呼び出しが遅い (1 回 1.5～4 ミリ秒) | 値は 2 次元配列でまとめて書く。書式は名前付きスタイル (初回使用時に作成) と表スタイルにまとめる。印刷設定はひな形のシートを複製し、`PrintCommunication` の一括確定でプリンター通信を抑える |
| 日本語環境で書式の指定に失敗する | 処理中だけ、スレッドのカルチャを en-US にする |
| 保存の途中で失敗したファイルが残る | 一時的な名前で保存し、完了後に正式な名前へ変更する |
| 表を並べ替えるとグラフが変わる | グラフは、非表示のシート `90_グラフデータ` の写しを参照する |

#### 実験で分かった Excel の動作

- セルに入る文字数は 32,767 文字。COM で超過分を書き込むと、**エラーにならずに切り捨てられる**。このため事前に長さを調べ、全文を別シートへ分割する。
- `=` で始まる約 8,000 文字を超える文字列は、書式が文字列のセルでも書き込みに失敗する。先頭に `'` を付けると、原文のまま保存できる。
- 改ページ線を表示していると、行の高さの設定が約 6 倍遅くなる。非表示にして、出力時間を約 40 秒から約 25 秒に短縮した (4,000 件)。

## 5. 既定値と理由

| 項目 | 既定 | 理由 |
|---|---|---|
| 表示タイムゾーン | JST | 主な利用者が日本国内であるため |
| 記載のない入力タイムゾーン | UTC と仮定し、明記する | CloudWatch Logs の内部時刻は UTC。ただし CSV の表記は公式に記載がないため、断定しない |
| 終了時刻 | 含む | CloudWatch Logs の API と同じ |
| 大文字・小文字 | 区別しない | 見落としを防ぐため |
| 重複 | 検出のみ | 同じ内容のログが正当に繰り返されることがある。証跡を黙って減らさない |
| パーセンタイル | 線形補間 (PERCENTILE.INC) | Excel で検算できる |
| 標準偏差 | 標本標準偏差 (STDEV.S) | 同上 |
| 集計間隔 | 期間に応じて自動 (最大 200 区間程度) | グラフを読み取れる密度に保つため |
| 正規表現の制限時間 | 1 回の照合につき 1 秒、20 回で中断 | 応答が止まることを防ぐ。中断せずに続ける場合も件数を明示する |
| 1 冊の行数 | 200,000 件 | Excel の上限は約 104 万行だが、開く時間とメモリの使用量を抑えるため |
| 列数の不一致 | 解析不能として記録 | 誤った列の値で集計することを防ぐため |
| マスキング | 無効 | 調査では原文が必要。提出用の資料を作るときに有効にする |

異常候補の基準 (`config/default.json` の `anomaly`): 件数の急増は、1 区間 10 件以上を対象に、直前 5 区間の平均の 3 倍以上、Z スコアが 3 を超える、第 3 四分位数に四分位範囲の 1.5 倍を加えた値を超える、の各条件で判定する。一般的な外れ値の基準を採用しており、システムに応じて変更できる。いずれも**候補**であり、異常とは断定しない。標本が 10 区間に満たない場合は判定せず、その旨を示す。

## 6. ログの解釈

| 項目 | 規則 |
|---|---|
| ログレベル | 列 → JSON の項目 → 書式 (JBoss EAP、Spring Boot、Logback、Tomcat、java.util.logging、Python、Lambda、MySQL など) → `level=` の表記の順。該当しなければ `UNKNOWN`。本文に ERROR という語があるだけでは ERROR としない |
| コンテナ・タスク | 列、または `プレフィックス/コンテナ名/タスク ID` の形のストリーム名。根拠を資料に示す |
| 例外 | クラス名、メッセージ、Caused by と Suppressed の連鎖、省略されたフレーム数。最も下層の Caused by は、根本原因ではなく「連鎖の末端」として示す |
| 分割されたスタックトレース | 1 行ごとに別のイベントになったログは、時刻の近さと行の形から「続きの可能性」を高・中・低で示す。件数は変えない |
| 正規化 | 日時・ID・IP アドレス・数値などを置き換えて、同じ種類のエラーをまとめる。HTTP ステータス、SQLState、JBoss EAP のコードは置き換えない。原文の例を必ず併記する |
| 測定値 | `duration=123ms`、`completed in 0.5 s` などから取り出し、単位をそろえる。単位の記載がない値は、仮定した件数を示す |
| 関連付け | Trace ID などの一致、または指定時刻の前後。因果関係は主張しない |

## 7. 安全対策

| 脅威 | 対策 | 実装 |
|---|---|---|
| ログの外部送信 | 通信を行う機能を使わない。テストでソースを検査する | 全体 |
| 数式インジェクション | `=` `+` `-` `@` `'` で始まる値を、必ず文字列として書き込む (Excel・CSV) | SheetData |
| 正規表現による停止 | すべての照合に制限時間を設ける | SearchEngine、FilterEngine |
| 入力の改変 | 読み取り専用で開く。前後のハッシュが同じことをテストで確認する | CsvReader |
| 意図しない上書き | CSV・実行記録・Excel は同じ出力先の一時ファイルに書き込み、完了後に正式名に変更する。分割したブックも含め、Excel の上書きは明示した場合だけ行う | SheetData、EvidenceManager、ExcelExporter |
| 一時ファイルからの漏えい | 利用者の一時フォルダーに置き、閉じると OS が削除する (`DeleteOnClose`)。異常終了で残ったものは、1 日を過ぎた後に CSV を読み込むときに削除する。使用中のものは、開いたままの時間にかかわらず残す | LogStore、`Clear-CwlTempDirectory` |
| 実行ログからの漏えい | ログ本文を書かない。マスキングが有効なら実行ログにも適用する | EvidenceManager |
| 提出資料からの漏えい | 出力するすべての文字列に適用する。項目名と値が別の列にある場合は項目名から判断する。検索条件に指定した値が機密に当たるかは、実際のログで確かめる。照合が終わらない場合は全体を伏せる | SecurityManager |
| 利用者名・保存先の埋め込み | Excel が自動で書き込む Office の利用者名と保存先のフォルダーを、保存したファイルから取り除く | ExcelExporter |
| 実行ポリシーの回避 | プロセスに限り `RemoteSigned` を指定する。`Bypass` は使わない。グループポリシーが優先される | `Start.bat` |

マスキングは出力だけに適用する。氏名のように形から判断できない情報は対象外であり、完全な匿名化を保証しない。 集計済み CSV では、数値や日時への変換前に列名と値の両方を調べる。値が変わった行だけを複製し、出力用の表から再集計値とグラフを作成する。

## 8. 性能

### 目標

| 段階 | 目標 |
|---|---|
| 画面での形式判定 | ファイルの大きさによらず 1 秒以内 |
| 読み込み～分析 | 100 万件を 60 秒以内、メモリ 1 GB 以内 |
| Excel 出力 | 10 万件を 2 分以内 |

### 測定結果

測定日: 2026-12-26 / 環境: AMD Ryzen 5 7535HS (12 スレッド)、メモリ 15 GB (測定開始時の空き約 2.4 GB)、Windows 11 Home 10.0.26300、Windows PowerShell 5.1、Excel 16.0

| 件数 | CSV の大きさ | 形式判定 | 読み込み | 検索・除外 | 分析 | 起動から終了まで | 最大メモリ |
|--:|--:|--:|--:|--:|--:|--:|--:|
| 10,000 | 2.7 MB | 0.08 秒 | 1.3 秒 | 0.1 秒 | 0.5 秒 | **6.0 秒** | 206 MB |
| 100,000 | 27.1 MB | 0.02 秒 | 2.5 秒 | 0.3 秒 | 0.8 秒 | **7.9 秒** | 322 MB |
| 500,000 | 132.4 MB | 0.04 秒 | 6.1 秒 | 0.9 秒 | 1.3 秒 | **12.2 秒** | 451 MB |
| 1,000,000 | 263.9 MB | 0.03 秒 | 11.3 秒 | 1.7 秒 | 1.8 秒 | **18.8 秒** | 543 MB |
| 4,000,000 | 1,056.7 MB | 0.04 秒 | 39.8 秒 | 7.1 秒 | 4.9 秒 | **56.0 秒** | 1,026 MB |

Excel 出力 (全シート) を含む場合:

| 件数 | 起動から終了まで | 最大メモリ (Excel を除く) | 出力 |
|--:|--:|--:|---|
| 10,000 | **32.3 秒** | 217 MB | 1 ファイル、計 1.5 MB |
| 100,000 | **43.3 秒** | 335 MB | 1 ファイル、計 13.4 MB |
| 500,000 | **85.4 秒** | 471 MB | 3 ファイル、計 65.0 MB |

いずれも目標を満たした。

- 測定方法: `tests/Performance/Measure-Performance.ps1`。ログ生成ツールで作成した ECS / Java を模したログ (1 件平均約 280 バイト) を使い、正規表現の検索と除外を行う。件数が生成時の既知の値と一致することを確認している。
- 測定した環境だけの値であり、他の環境での性能を保証するものではない。
- 画面で 100 万件を扱った場合の測定では、読み込みと分析 14.4 秒、正規表現による再検索 3.4 秒、並べ替え 3.5 秒、最大メモリ 845 MB。画面が応答しない時間は最長 1.2 秒 (結果の一覧を表示する瞬間) だった。

## 9. 制約

[README](../README.md) の「制約」に記載している。
