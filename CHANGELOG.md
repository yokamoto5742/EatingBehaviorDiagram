# 変更履歴

## [1.2.2] - 2025-09-12

### 機能拡張
- **環境変数対応強化**: OutputDirectoryで任意の環境変数を使用可能に
  - App.configで `%TEMP%`, `%USERPROFILE%`, `%USERPROFILE%\Documents` 等の環境変数を指定可能
  - Environment.ExpandEnvironmentVariables() による自動展開機能追加

### 技術仕様更新
- GetExpandedOutputDirectory() メソッド追加
- App.config OutputDirectory 設定値をデフォルト `%TEMP%` に変更
- 設定が空の場合は自動的に TEMP フォルダを使用

## [1.2.1] - 2025-09-10

### 変更
- **pat.csv不在時の正常終了**: CSVファイルが存在しない場合、エラーではなく正常終了するように変更
- **一時ファイル保存先の設定化**: OUTPUT_DIRを環境変数TEMP（デフォルト）とし、App.configで変更可能に

### 技術仕様更新
- App.config 設定項目追加:
  - `OutputDirectory`: 一時ファイル保存先（デフォルト: 環境変数TEMP）
- ReadCsvFirstRow メソッド: FileNotFoundException の代わりに空配列を返すように変更
- Main メソッド: CSV読み込み結果が空の場合の正常終了処理を追加

## [1.2.0] - 2025-09-09

### 追加
- **設定ファイル対応**: App.config でドキュメント番号とログ保持日数を設定可能
- **ログ自動クリーンアップ機能**: 指定日数経過後の古いログファイルを自動削除
- **日付別ログ統合**: 1日分のログを1つのファイルにまとめて管理
- **ユニットテスト環境**: Visual Studio 2022 対応のテスト環境を構築

### 変更
- ログファイル名を日付ベース（`process_yyyyMMdd.log`）に変更
- エラーログも日付ベース（`error_yyyyMMdd.log`）に変更
- エラーログ出力を追記モードに変更（複数エラー対応）
- DOCUMENT_NUMBER を設定ファイル対応に変更

### 技術仕様更新
- App.config 設定項目:
  - `DocumentNumber`: ドキュメント番号（デフォルト: 36411）
  - `LogRetentionDays`: ログ保持日数（デフォルト: 14）
- テストフレームワーク: MSTest 2.2.10
- テストプロジェクト: EatingBehaviorDiagram.Tests

## [1.0.0] - 2025-09-06

### 追加
- 初回実装完了
- Windows Forms UI作成
- CSV患者データ読み込み機能（Shift-JIS対応）
- Excelテンプレート処理機能
- 患者ID・診療科コード自動埋め込み
- タイムスタンプ付きファイル名生成
- Excel COM Interop実装
- エラーハンドリング機能
- 処理状況表示機能

### 技術仕様
- .NET Framework 4.7.2
- Microsoft.Office.Interop.Excel
- 固定パス構成:
  - CSV入力: `C:\InnoKarte\pat.csv`
  - Excelテンプレート: `C:\Shinseikai\EatingBehaviorDiagram\食行動ダイアグラム.xlsm`
  - 出力先: `C:\Shinseikai\EatingBehaviorDiagram\temp`

### ファイル構成
- Program.cs: エントリーポイント
- Form1.cs: メインロジック
- Form1.Designer.cs: UI定義
- EatingBehaviorDiagram.csproj: プロジェクト設定