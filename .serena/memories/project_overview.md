# EatingBehaviorDiagram Project Overview

## Project Purpose
This is a .NET Framework 4.7.2 Windows Forms application designed for processing eating behavior diagrams in Excel format for medical documentation. The application reads patient data from CSV files, processes Excel templates, and generates customized Excel workbooks with patient-specific information.

## Tech Stack
- **.NET Framework 4.7.2**: Target framework
- **Windows Forms**: UI framework for desktop application
- **Microsoft.Office.Interop.Excel**: For Excel file manipulation and COM interop
- **System Libraries**: Standard .NET libraries for file I/O, data processing
- **C#**: Primary programming language

## Architecture
- **Program.cs**: Entry point that initializes the Windows Forms application
- **Form1.cs**: Main form containing the core business logic for Excel processing
- **Form1.Designer.cs**: Auto-generated UI layout code
- **Properties/**: Standard .NET project properties and resources

## Core Workflow
1. Reads patient ID from CSV file at `C:\InnoKarte\pat.csv` (Shift-JIS encoding)
2. Takes user input for department code and doctor ID through Windows Forms UI
3. Copies Excel template from `C:\Shinseikai\EatingBehaviorDiagram\食行動ダイアグラム.xlsm`
4. Updates the "共通情報" (common information) sheet with patient data
5. Generates timestamped filename following specific pattern
6. Saves processed file to `C:\Shinseikai\EatingBehaviorDiagram\temp`
7. Opens the processed Excel file automatically

## Key Constants and Paths
- CSV_PATH: `C:\InnoKarte\pat.csv`
- EXCEL_SOURCE_PATH: `C:\Shinseikai\EatingBehaviorDiagram\食行動ダイアグラム.xlsm`
- OUTPUT_DIR: `C:\Shinseikai\EatingBehaviorDiagram\temp`
- DOCUMENT_NUMBER: "364110" (fixed document identifier)

## File Naming Convention
Generated files follow pattern: `[9-digit-padded-patient-id][document-number][3-digit-dept-code][5-digit-doctor-id][timestamp]`