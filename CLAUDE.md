# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## House Rules:
- 文章ではなくパッチの差分を返すこと。Return patch diffs, not prose.
- 不明な点がある場合は、トレードオフを明記した2つの選択肢を提案すること（80語以内）。
- 変更範囲は最小限に抑えること

## Automatic Notifications (Hooks)
自動通知は`.claude/settings.local.json` で設定済：

- **Stop Hook**: ユーザーがClaude Codeを停止した時に「作業が完了しました」と通知
- **SessionEnd Hook**: セッション終了時に「Claude Code セッションが終了しました」と通知

## Project Overview
This is a .NET Framework 4.7.2 Windows Forms application (EatingBehaviorDiagram) for processing eating behavior diagrams in Excel format. The application reads patient data from CSV files, processes Excel templates, and generates customized Excel workbooks for medical documentation.

## Build and Development Commands

### Build the application:
```
msbuild EatingBehaviorDiagram.sln
```
Or using Visual Studio Developer Command Prompt:
```
msbuild EatingBehaviorDiagram.sln /p:Configuration=Debug
msbuild EatingBehaviorDiagram.sln /p:Configuration=Release
```

### Run the application:
```
bin\Debug\EatingBehaviorDiagram.exe
```

## Architecture and Key Components

### Main Application Structure
- **Program.cs**: Entry point, initializes Windows Forms application
- **Form1.cs**: Main form containing business logic for Excel processing
- **Form1.Designer.cs**: Auto-generated UI layout code

### Core Functionality
The application performs a workflow that:
1. Reads patient ID from CSV file at `C:\InnoKarte\pat.csv` (Shift-JIS encoding)
2. Takes user input for department code and doctor ID
3. Copies and modifies Excel template from `C:\Shinseikai\EatingBehaviorDiagram\食行動ダイアグラム.xlsm`
4. Updates the "共通情報" (common information) sheet with patient data
5. Generates timestamped filename and saves to `C:\Shinseikai\EatingBehaviorDiagram\temp`
6. Opens the processed Excel file

### Key Dependencies
- **Microsoft.Office.Interop.Excel**: Used for Excel file manipulation
- **System.Windows.Forms**: UI framework
- **System.IO**: File operations with CSV and Excel files

### File Naming Convention
Generated files follow the pattern:
`[9-digit-padded-patient-id][document-number][3-digit-dept-code][5-digit-doctor-id][timestamp]`
Where document number is fixed as "364110"

### Error Handling
The application includes comprehensive error handling for:
- Missing CSV/Excel files
- Invalid CSV format
- Excel COM object cleanup
- Directory creation for output files