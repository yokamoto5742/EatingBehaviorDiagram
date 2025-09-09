# 変更履歴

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