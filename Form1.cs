using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace EatingBehaviorDiagram
{
    public partial class Form1 : Form
    {
        private const string CSV_PATH = @"C:\InnoKarte\pat.csv";
        private const string EXCEL_SOURCE_PATH = @"C:\Shinseikai\EatingBehaviorDiagram\食行動ダイアグラム.xlsm";
        private const string OUTPUT_DIR = @"C:\Shinseikai\EatingBehaviorDiagram\temp";
        private const string DOCUMENT_NUMBER = "36411";

        public Form1()
        {
            InitializeComponent();
        }

        private void btnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                UpdateStatus("処理を開始します...");

                string[] csvData = ReadCsvFirstRow();  // 全データを取得
                string patientId = csvData[2];
                string doctorId = csvData[9];
                string departmentcode = csvData[13];
                string fileName = GenerateFileName(patientId, doctorId, departmentcode);
                string outputPath = Path.Combine(OUTPUT_DIR, fileName + ".xlsm");

                ProcessExcelFile(csvData, outputPath);
                OpenExcelFile(outputPath);

                UpdateStatus("処理が正常に完了しました。");
                MessageBox.Show("処理が完了しました。", "完了", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                UpdateStatus($"エラー: {ex.Message}");
                MessageBox.Show($"エラーが発生しました: {ex.Message}", "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private string[] ReadCsvFirstRow()
        {
            UpdateStatus("CSVファイルを読み込み中...");
            
            if (!File.Exists(CSV_PATH))
            {
                throw new FileNotFoundException($"CSVファイルが見つかりません: {CSV_PATH}");
            }

            string line = File.ReadLines(CSV_PATH, Encoding.GetEncoding("shift_jis")).First();
            UpdateStatus($"読み込んだ行: {line}");
            
            // カンマ区切りで分割（必要に応じてタブやセミコロンも対応）
            string[] fields = line.Split(',');
            
            // 各フィールドの前後の空白と引用符を除去
            for (int i = 0; i < fields.Length; i++)
            {
                fields[i] = fields[i].Trim().Trim('"', '\'');
            }
            
            UpdateStatus($"CSVから {fields.Length} 個のフィールドを取得しました。");
            
            return fields;  // 全フィールドを返す
        }

        private string GenerateFileName(string patientId , string doctorId, string departmentCode)
        {
            string paddedPatientId = patientId.PadLeft(9, '0');
            string paddedDepartmentCode = departmentCode.PadLeft(3, '0');
            string paddedDoctorId = doctorId.PadLeft(5, '0');
            string dateTime = DateTime.Now.ToString("yyyyMMddHHmmss");

            string fileName = paddedPatientId + DOCUMENT_NUMBER + paddedDepartmentCode + paddedDoctorId + dateTime;
            UpdateStatus($"生成されたファイル名: {fileName}");
            
            return fileName;
        }

        private void ProcessExcelFile(string[] csvData, string outputPath)
        {
            UpdateStatus("Excelファイルを処理中...");
            
            Excel.Application excelApp = null;
            Excel.Workbook workbook = null;

            try
            {
                excelApp = new Excel.Application();
                excelApp.Visible = false;
                excelApp.DisplayAlerts = false;

                if (!File.Exists(EXCEL_SOURCE_PATH))
                {
                    throw new FileNotFoundException($"元のExcelファイルが見つかりません: {EXCEL_SOURCE_PATH}");
                }

                workbook = excelApp.Workbooks.Open(EXCEL_SOURCE_PATH);
                Excel.Worksheet commonSheet = null;

                foreach (Excel.Worksheet sheet in workbook.Worksheets)
                {
                    if (sheet.Name.Contains("共通情報"))
                    {
                        commonSheet = sheet;
                        break;
                    }
                }

                if (commonSheet == null)
                {
                    throw new Exception("共通情報シートが見つかりません。");
                }

                // CSVの全データを1行目に書き込む
                for (int i = 0; i < csvData.Length; i++)
                {
                    commonSheet.Cells[1, i + 1] = csvData[i];  // Excelは1ベースインデックス
                }

                if (!Directory.Exists(OUTPUT_DIR))
                {
                    Directory.CreateDirectory(OUTPUT_DIR);
                }

                workbook.SaveAs(outputPath);
                UpdateStatus("Excelファイルを保存しました。");
            }
            finally
            {
                if (workbook != null)
                {
                    workbook.Close();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
                }
                if (excelApp != null)
                {
                    excelApp.Quit();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);
                }
            }
        }

        private void OpenExcelFile(string filePath)
        {
            UpdateStatus("Excelファイルを開いています...");
            System.Diagnostics.Process.Start(filePath);
        }

        private void UpdateStatus(string message)
        {
            lblStatus.Text = message;
            lblStatus.Refresh();
        }
    }
}
