# EatingBehaviorDiagram

食行動ダイアグラム処理システム - 医療機関向けExcel処理自動化ツール

## 概要

このアプリケーションは、医療機関での食行動ダイアグラム作成を自動化するWindowsアプリケーションです。患者情報が記録されたCSVファイルを読み込み、Excelテンプレートに自動的にデータを転記して、医師が使用可能な食行動ダイアグラムファイルを生成します。

## 主な機能

- 🔄 **自動データ転記**: CSVファイルから患者データを読み込み、Excelテンプレートに自動転記
- 📊 **Excel処理**: 食行動ダイアグラムテンプレートの複製と編集
- 🏥 **医療機関対応**: 患者ID、診療科コード、医師IDに基づく自動ファイル命名
- 📝 **ログ機能**: 処理状況の詳細記録（日付別統合ログ）
- 🗑️ **自動クリーンアップ**: 古いログファイルの自動削除
- ⚙️ **設定ファイル対応**: App.configによる柔軟な設定管理
- 🚀 **サイレント実行**: バックグラウンドでの自動処理

## システム要件

- **OS**: Windows 10/11
- **.NET Framework**: 4.7.2 以上
- **Microsoft Excel**: Excel 2016 以上（COM Interop対応）
- **必要な権限**: ファイル読み書き権限

## インストール方法

1. リリースページから最新版をダウンロード
2. 任意のフォルダに解凍
3. `EatingBehaviorDiagram.exe` をダブルクリックで実行

## 使用方法

### 1. ファイル配置

以下のファイル・フォルダを事前に準備してください：

```
C:\InnoKarte\
└── pat.csv                    # 患者データCSVファイル

C:\Shinseikai\EatingBehaviorDiagram\
├── 食行動ダイアグラム.xlsm      # Excelテンプレートファイル
├── temp\                      # 出力先フォルダ（自動作成）
└── logs\                      # ログフォルダ（自動作成）
```

### 2. CSVファイル形式

`C:\InnoKarte\pat.csv` は以下の形式で作成してください：

```csv
フィールド1,フィールド2,患者ID,フィールド4,...,フィールド10,医師ID,...,フィールド14,診療科コード,...
```

**重要な項目:**
- **3番目のフィールド**: 患者ID
- **10番目のフィールド**: 医師ID  
- **14番目のフィールド**: 診療科コード

### 3. 実行

1. `EatingBehaviorDiagram.exe` をダブルクリック
2. アプリケーションは自動的にバックグラウンドで実行
3. 処理完了後、Excel ファイルが自動的に開く
4. 生成されたファイルは `C:\Shinseikai\EatingBehaviorDiagram\temp\` に保存

### 4. 生成ファイル

出力ファイル名の形式：
```
[9桁患者ID][ドキュメント番号][3桁診療科コード][5桁医師ID][タイムスタンプ].xlsm
```

例: `000012345364110001000012025090915243０.xlsm`

## 設定ファイル (App.config)

`App.config` で以下の設定を変更できます：

```xml
<appSettings>
    <add key="DocumentNumber" value="36411" />      <!-- ドキュメント番号 -->
    <add key="LogRetentionDays" value="14" />       <!-- ログ保持日数 -->
</appSettings>
```

### 設定項目

| 項目 | デフォルト値 | 説明 |
|-----|------------|-----|
| `DocumentNumber` | 36411 | 生成ファイル名に含まれるドキュメント番号 |
| `LogRetentionDays` | 14 | ログファイルの保持日数（この日数を超えたログは自動削除） |

## ログ機能

### ログファイルの場所
```
C:\Shinseikai\EatingBehaviorDiagram\logs\
├── process_20250909.log      # 正常処理ログ（日付別）
└── error_20250909.log        # エラーログ（日付別）
```

### ログの種類

- **正常処理ログ** (`process_yyyyMMdd.log`): 
  - アプリケーションの正常な動作記録
  - CSV読み込み、Excel処理、ファイル生成の詳細
  
- **エラーログ** (`error_yyyyMMdd.log`):
  - エラー発生時の詳細情報
  - スタックトレース情報

## トラブルシューティング

### よくある問題

#### 1. CSVファイルが見つからない
```
エラー: CSVファイルが見つかりません: C:\InnoKarte\pat.csv
```
**解決方法**: `C:\InnoKarte\pat.csv` が存在することを確認

#### 2. Excelテンプレートが見つからない
```
エラー: 元のExcelファイルが見つかりません
```
**解決方法**: `C:\Shinseikai\EatingBehaviorDiagram\食行動ダイアグラム.xlsm` が存在することを確認

#### 3. 共通情報シートが見つからない
```
エラー: 共通情報シートが見つかりません
```
**解決方法**: Excelテンプレートに「共通情報」という名前のシートがあることを確認

#### 4. アクセス権限エラー
**解決方法**: 
- 管理者権限でアプリケーションを実行
- ファイル・フォルダの読み書き権限を確認

### ログの確認

問題が発生した場合は、以下のログファイルを確認してください：
- `C:\Shinseikai\EatingBehaviorDiagram\logs\error_yyyyMMdd.log`
- `C:\Shinseikai\EatingBehaviorDiagram\logs\process_yyyyMMdd.log`

## 開発者情報

### 開発環境

- **言語**: C# (.NET Framework 4.7.2)
- **IDE**: Visual Studio 2022
- **主要ライブラリ**:
  - Microsoft.Office.Interop.Excel (Excel操作)
  - System.Configuration (設定ファイル)
- **テストフレームワーク**: MSTest

### プロジェクト構成

```
EatingBehaviorDiagram/
├── Program.cs                          # メインロジック
├── App.config                          # 設定ファイル
├── Properties/
│   └── AssemblyInfo.cs                 # アセンブリ情報
├── EatingBehaviorDiagram.Tests/        # テストプロジェクト
│   ├── ProgramTests.cs                 # ユニットテスト
│   ├── MockProgram.cs                  # テスト用実装
│   └── Properties/AssemblyInfo.cs      # テスト用アセンブリ情報
├── README.md                           # このファイル
├── CHANGELOG.md                        # 変更履歴
└── PROGRESS.md                         # 進捗管理
```

### ビルド方法

```bash
# Visual Studio Developer Command Prompt で実行
msbuild EatingBehaviorDiagram.sln /p:Configuration=Release
```

### テスト実行

Visual Studio のテストエクスプローラーから実行、または：

```bash
dotnet test EatingBehaviorDiagram.Tests
```

### 実装されているテスト

- ファイル名生成機能のテスト
- ログ出力機能のテスト  
- CSV読み込み機能のテスト
- エラーハンドリングのテスト

## ライセンス

このプロジェクトは社内利用目的で開発されています。

## 更新履歴

詳細な変更履歴は [CHANGELOG.md](CHANGELOG.md) をご確認ください。

## サポート

技術的な問題や機能要望については、開発チームまでお問い合わせください。

---

**最終更新**: 2025-09-09  
**バージョン**: 1.2.0