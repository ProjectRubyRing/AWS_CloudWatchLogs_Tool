# AWS CloudWatch Logs Analysis Tool

CloudWatch Logs からダウンロードした CSV を Windows 上で分析し、証跡・報告資料として使える Excel を作成するツールです。AWS への接続、認証情報、インターネット接続、追加のソフトウェアは不要です。

![Excel のサマリー](docs/images/excel-summary.png)

## できること

| 分類 | 内容 |
|---|---|
| 読み込み | Logs Insights の結果、ログイベント画面の CSV、API の結果を変換した CSV、JSON 構造化ログ、集計結果、任意の列の CSV。文字コード・区切り文字・列の役割を自動で判定し、画面で修正できる |
| 検索 | 条件の組み合わせ (AND / OR / NOT)、正規表現、列の指定、除外、日時・時刻の範囲、ログレベル、ログストリーム |
| 分析 | 時系列、エラー・例外の分類、ECS タスク別の偏り、処理時間のパーセンタイル、Trace ID などによる関連付け、急増・途絶の候補、複数の試験の比較 |
| 出力 | モノトーンの Excel (17 種類の標準シートとグラフ)、CSV、実行記録 (JSON)。提出用のマスキング |

特定のログ形式には依存しません。JBoss EAP・Spring Boot・Tomcat などの Java、JSON ログ、Lambda、アクセスログの書式を判別し、判別できない場合は無理に決めつけずに「不明」と表示します。

## 動作環境

| 項目 | 要件 |
|---|---|
| OS | Windows 11 |
| PowerShell | Windows PowerShell 5.1 (Windows に標準で含まれるもの) |
| .NET Framework | 4.7.2 以降 (Windows 11 に標準で含まれるもの) |
| Excel | デスクトップ版。Excel 資料を作成する場合だけ必要 |
| 権限 | 管理者権限は不要 |

## インストール

1. このフォルダー一式を、書き込みできる場所に置きます。日本語や空白を含むパスでも動作します。
2. ZIP ファイルで入手した場合は、展開する前にプロパティを開き、入手元を確認したうえで「許可する」にチェックを入れます。

インストーラーはありません。削除するときはフォルダーごと消してください。レジストリや実行ポリシーは変更しません。

## 起動

| 目的 | 操作 |
|---|---|
| 画面で使う | `Start.bat` をダブルクリック。CSV を `Start.bat` にドロップしても開ける |
| コマンドで使う | `.\Start-CLI.bat -InputPath <CSV またはフォルダー>` |

組織のポリシーでスクリプトの実行が禁止されている環境では起動できません。その場合の対処は [トラブルシューティング](docs/Troubleshooting.md) を参照してください。

## CSV の準備

Logs Insights では、次のようにストリーム名を含めて取得すると、タスク別の集計ができます。

```
fields @timestamp, @message, @logStream, @log
| sort @timestamp asc
| limit 100000
```

- 取得した CSV は、**Excel で開いて上書き保存しないでください**。日時や長い数字の ID が変化します。
- Logs Insights の CSV の日時には、タイムゾーンの記載がありません。指定がない場合は UTC と仮定し、そのことを画面と資料に表示します。
- S3 へのエクスポート (`.gz`) は CSV ではないため、対象外です。

対応する形式の詳細は [CSV 形式の仕様](docs/CsvFormatSpecification.md) にあります。`samples` フォルダーの架空のログで試すこともできます。

## 画面での操作

1. CSV またはフォルダーを画面にドロップします。
2. 検索・除外・日時の条件を指定し、F5 で分析します。
3. Ctrl + E で Excel 資料を作成します。

![検索画面](docs/images/gui-search.png)

条件の書き方と、10 の利用場面ごとの手順は [利用ガイド](docs/UserGuide.md) にあります。

## コマンドでの操作

```
.\Start-CLI.bat -InputPath samples\LogsInsights -SearchPattern "ERROR|Exception|Timeout" -Regex -ExcludePattern "HealthCheck" -StartTime "2026-12-26 10:00:00" -EndTime "2026-12-26 11:00:00" -IntervalMinutes 5
```

これはコマンドプロンプトでの例です。PowerShell では、`|` を含む値を `'"ERROR|Exception|Timeout"'` のように二重に囲みます。

ダイアログや入力待ちは発生しません。`-InputPath` を省略すると `input` フォルダーを、`-OutputPath` を省略すると `output` フォルダーを使います。

| 引数 | 内容 |
|---|---|
| `-InputPath` | CSV ファイルまたはフォルダー。複数の場合はカンマで区切る |
| `-OutputPath` | 出力先のフォルダー。なければ作成する |
| `-ConfigPath` | 条件ファイル (JSON)。画面の「条件を保存」で作成したものも使える |
| `-Recurse` | サブフォルダーも対象にする |
| `-Encoding` | `utf-8` / `cp932` / `utf-16le` / `utf-16be`。省略時は自動判定 |
| `-InputTimeZone` | タイムゾーンの記載がない日時の解釈。`JST`、`UTC`、`+09:00` など |
| `-TimestampFormat` | 日時の書式。例: `MM/dd/yyyy HH:mm:ss` |
| `-SearchExpression` | 条件式。例: `"(ERROR OR FATAL) AND Timeout"` |
| `-SearchPattern` | 検索する文字列 |
| `-Regex` | `-SearchPattern` を正規表現として扱う |
| `-CaseSensitive` | 大文字・小文字を区別する |
| `-SearchField` | `-SearchPattern` の対象列。省略時は全列。指定した列がどの入力ファイルにも存在せず、派生項目でもない場合はエラー |
| `-ExcludePattern` | 除外する文字列 |
| `-ExcludeRegex` | `-ExcludePattern` を正規表現として扱う |
| `-ExcludeLevel` | 除外するログレベル。例: `DEBUG,TRACE` |
| `-ExcludeStream` | 除外するログストリーム名 |
| `-StartTime` / `-EndTime` | 日時範囲。両端を含む。日付だけの終了はその日の終わりまで |
| `-TimeOfDayStart` / `-TimeOfDayEnd` | 毎日の時間帯。`22:00` ～ `06:00` のような日またぎも指定できる |
| `-TimeZone` | 表示のタイムゾーン。既定は `JST` |
| `-IntervalMinutes` / `-IntervalSeconds` | 集計間隔。省略時は期間に応じて自動 |
| `-ThresholdMs` | 処理時間の閾値 (ミリ秒)。超過した件数と割合を算出する |
| `-Target` | `population` (既定。検索条件で絞り込む前のログを集計) / `displayed` (検索結果だけを集計) |
| `-Dedup` | `none` (既定。検出のみ) / `byId` / `acrossFiles` / `all` |
| `-CorrelationId` | 関連ログを抽出する Trace ID など |
| `-AroundTime` / `-WindowSeconds` | 指定時刻と、その前後の秒数 |
| `-Title` / `-FileName` | 資料の名称 / Excel のファイル名 |
| `-Mask` | マスキングを適用する |
| `-NoExcel` | Excel を作成しない |
| `-CheckExcel` | Excel の起動と空のブックの作成・終了を診断する。CSV の読み込みやファイルの保存は行わない。[診断結果の見方](docs/Troubleshooting.md#excel-の起動診断) |
| `-Csv` | 検索結果を CSV でも出力する |
| `-Overwrite` | 同じ名前の Excel を上書きする |
| `-Quiet` | 標準出力に何も表示しない |
| `-Version` | バージョンを表示する |

指定の優先順位は、引数 > 条件ファイル > 既定値 (`config/default.json`) です。

### 終了コード

| コード | 意味 |
|---|---|
| 0 | 正常終了 |
| 1 | 想定外のエラー。実行ポリシーで起動できない場合も 1 |
| 2 | 入力ファイル・引数・条件・設定の誤り |
| 3 | 部分成功。読めないファイル、解析できないレコード、制限時間を超えた正規表現の照合がある。出力は作成される |
| 4 | Excel を作成できない。通常の分析では実行記録と、出力を指定した CSV は保存される。`-CheckExcel` では起動診断の失敗を表す |
| 5 | キャンセル |
| 6 | 実行環境が要件を満たさない |

### 条件ファイル

`config/default.json` と同じ構造の JSON に、変更する項目だけを書きます。

```json
{
  "input": { "timeZone": "JST" },
  "search": { "expression": "level >= ERROR AND NOT HealthCheck" },
  "exclude": { "rules": [ { "name": "サイドカー", "field": "container", "type": "regex", "value": "cwagent|adot" } ] },
  "time": { "start": "2026-12-26 10:00:00", "end": "2026-12-26 12:00:00" },
  "excel": { "sheets": { "all": "omit" } },
  "masking": { "enabled": true, "customPatterns": [ "社員番号\\s*(?<v>\\d+)" ] }
}
```

## Excel 資料

![時系列分析](docs/images/excel-timeseries.png)

`samples/SampleReport.xlsx` に出力例があります。シートごとに表示・非表示・出力しないを選べます。入力ファイルの SHA-256、条件、件数の内訳、解析できなかったレコードを必ず記録します。

## 設定

| ファイル | 内容 |
|---|---|
| `config/default.json` | 条件・分析・出力の既定値 |
| `config/analysis-presets.json` | 検出する事象 (タイムアウト、接続プールの枯渇など)、識別子、測定値の定義 |
| `config/log-level-rules.json` | ログレベルを判定する独自の書式 |
| `config/normalization-rules.json` | 同じ種類のエラーをまとめるための置き換え |
| `config/masking-rules.json` | マスキングの対象 |
| `config/excel-design.json` | 色、フォント、行の高さ、印刷設定 |

## 性能の目安

| 件数 | CSV | 分析まで | 最大メモリ | Excel 出力を含む |
|--:|--:|--:|--:|--:|
| 10,000 | 3 MB | 6 秒 | 206 MB | 32 秒 |
| 100,000 | 27 MB | 8 秒 | 322 MB | 43 秒 |
| 500,000 | 132 MB | 12 秒 | 451 MB | 85 秒 |
| 1,000,000 | 264 MB | 19 秒 | 543 MB | 未測定 |
| 4,000,000 | 1,057 MB | 56 秒 | 1,026 MB | 未測定 |

一般的な PC で測定した値です。測定環境と方法は [設計書](docs/DesignDocument.md) の「8. 性能」にあります。

## 制約

- Excel の資料を作成するには、デスクトップ版の Excel とログオン中のセッションが必要です。Microsoft は、サーバーなど無人環境での Office の自動操作をサポートしていません。
- Logs Insights の CSV の列名・日時の書式・タイムゾーンは、公式ドキュメントに記載がありません。実際のファイルの構造をもとに対応しているため、AWS の変更によって判定できなくなる可能性があります。その場合は、列の割り当てで対応できます。
- 1 行ごとに分割されたスタックトレースは自動では結合せず、「続きの可能性」として示します。
- 異常・関連ログは候補です。原因の特定や因果関係の証明は行いません。
- マスキングは、形から判断できる情報だけが対象です。完全な匿名化を保証しません。
- SHA-256 は、同じファイルかどうかを確かめるための値です。ログが改ざんされていないことは証明しません。
- 画面と Excel 出力は、Windows PowerShell 5.1 だけに対応しています。

## 困ったとき

[トラブルシューティング](docs/Troubleshooting.md) を参照してください。

## フォルダー構成

```
├─ Start.bat / Start-CLI.bat   起動用
├─ Main.ps1                    起動スクリプト
├─ config/                     設定
├─ src/
│  ├─ CwlAnalysis.psm1         設定・分析の流れ・Excel 出力・CLI (PowerShell)
│  ├─ Gui.psm1                 画面 (PowerShell)
│  └─ Core/                    分析エンジン (C#。起動時にコンパイル)
│     ├─ CwlCore.cs            本体
│     └─ CwlCoreGui.cs         画面とフォントの部品
├─ samples/                    架空のログと Excel の出力例
├─ tests/                      テスト、測定、サンプルの生成
├─ docs/                       文書
├─ input/ output/ logs/        入力・出力・実行ログ (内容は Git の対象外)
└─ .github/workflows/          CI
```

## テスト

```
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File tests\Run-Tests.ps1
```

外部モジュールは不要です。`-Suite Unit` のように種類を選べます。Excel がない環境では、Excel のテストを「未実施」と表示し、成功には数えません。内容と結果は [試験仕様と結果](docs/TestSpecification.md) にあります。

## 文書

- [利用ガイド](docs/UserGuide.md)
- [CSV 形式の仕様](docs/CsvFormatSpecification.md)
- [設計書](docs/DesignDocument.md)
- [試験仕様と結果](docs/TestSpecification.md)
- [トラブルシューティング](docs/Troubleshooting.md)
- [変更履歴](CHANGELOG.md)
