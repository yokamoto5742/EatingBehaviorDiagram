# 変更履歴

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