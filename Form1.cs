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
        private const string DOCUMENT_NUMBER = "364110";

        public Form1()
        {
            InitializeComponent();
        }

        private void btnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                UpdateStatus("処理を開始します...");

                string patientId = ReadPatientIdFromCsv();
                string fileName = GenerateFileName(patientId);
                string outputPath = Path.Combine(OUTPUT_DIR, fileName + ".xlsm");

                ProcessExcelFile(patientId, outputPath);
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

        private string ReadPatientIdFromCsv()
        {
            UpdateStatus("CSVファイルを読み込み中...");
            
            if (!File.Exists(CSV_PATH))
            {
                throw new FileNotFoundException($"CSVファイルが見つかりません: {CSV_PATH}");
            }

            string line = File.ReadLines(CSV_PATH, Encoding.GetEncoding("shift_jis")).First();
            
            // デバッグ用: 読み込んだ行の内容を確認
            UpdateStatus($"読み込んだ行: {line}");
            
            // カンマ、タブ、セミコロンなど複数の区切り文字に対応
            string[] separators = { ",", "\t", ";" };
            string[] fields = null;
            
            foreach (string separator in separators)
            {
                var testFields = line.Split(new string[] { separator }, StringSplitOptions.None);
                if (testFields.Length >= 3)
                {
                    fields = testFields;
                    break;
                }
            }
            
            if (fields == null || fields.Length < 3)
            {
                throw new InvalidDataException($"CSVファイルの形式が正しくありません。フィールド数: {fields?.Length ?? 0}");
            }

            // フィールドの前後の空白を除去し、引用符も除去
            for (int i = 0; i < fields.Length; i++)
            {
                fields[i] = fields[i].Trim().Trim('"', '\'');
            }
            
            string patientId = fields[2];
            
            // 患者IDが空の場合のチェック
            if (string.IsNullOrWhiteSpace(patientId))
            {
                throw new InvalidDataException("患者IDが空です。");
            }
            
            UpdateStatus($"患者ID: {patientId} を取得しました。");
            
            return patientId;
        }

        private string GenerateFileName(string patientId)
        {
            string paddedPatientId = patientId.PadLeft(9, '0');
            string paddedDepartmentCode = txtDepartmentCode.Text.PadLeft(3, '0');
            string paddedDoctorId = txtDoctorId.Text.PadLeft(5, '0');
            string dateTime = DateTime.Now.ToString("yyyyMMddHHmmss");

            string fileName = paddedPatientId + DOCUMENT_NUMBER + paddedDepartmentCode + paddedDoctorId + dateTime;
            UpdateStatus($"生成されたファイル名: {fileName}");
            
            return fileName;
        }

        private void ProcessExcelFile(string patientId, string outputPath)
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

                commonSheet.Cells[1, 3] = patientId;
                commonSheet.Cells[1, 10] = txtDepartmentCode.Text;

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
