using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace EatingBehaviorDiagram
{
using System.Configuration;

    internal static class Program
    {
        private const string CSV_PATH = @"C:\InnoKarte\pat.csv";
        private const string EXCEL_SOURCE_PATH = @"C:\Shinseikai\EatingBehaviorDiagram\食行動ダイアグラム.xlsm";
        private static readonly string OUTPUT_DIR = GetExpandedOutputDirectory();
        private static readonly string DOCUMENT_NUMBER = ConfigurationManager.AppSettings["DocumentNumber"] ?? "36411";
        private const string LOG_DIR = @"C:\Shinseikai\EatingBehaviorDiagram\logs";

        private static string GetExpandedOutputDirectory()
        {
            string outputDir = ConfigurationManager.AppSettings["OutputDirectory"];
            
            if (string.IsNullOrEmpty(outputDir))
            {
                // 設定が空の場合はデフォルトでTEMPフォルダを使用
                return Environment.GetEnvironmentVariable("TEMP");
            }
            
            // 環境変数を展開 (%TEMP%などが実際のパスに変換される)
            return Environment.ExpandEnvironmentVariables(outputDir);
        }

        /// <summary>
        /// アプリケーションのメイン エントリ ポイントです。
        /// </summary>
        [STAThread]
        static void Main()
        {
            try
            {
                // ログディレクトリの作成
                if (!Directory.Exists(LOG_DIR))
                {
                    Directory.CreateDirectory(LOG_DIR);
                }

                string logPath = Path.Combine(LOG_DIR, $"process_{DateTime.Now:yyyyMMdd}.log");
                
                WriteLog(logPath, "処理を開始します...");
                
                // 古いログファイルの削除
                CleanupOldLogFiles(logPath);

                // CSVデータの読み込み
                string[] csvData = ReadCsvFirstRow(logPath);
                if (csvData.Length == 0)
                {
                    WriteLog(logPath, "CSVファイルが存在しないため、処理を終了します");
                    return;
                }
                string patientId = csvData[2];
                string doctorId = csvData[9];
                string departmentCode = csvData[13];
                
                // ファイル名の生成
                string fileName = GenerateFileName(patientId, doctorId, departmentCode, logPath);
                string outputPath = Path.Combine(OUTPUT_DIR, fileName + ".xlsm");

                // Excelファイルの処理
                ProcessExcelFile(csvData, outputPath, logPath);
                
                // Excelファイルを開く
                OpenExcelFile(outputPath, logPath);

                WriteLog(logPath, "処理が正常に完了しました。");
            }
            catch (Exception ex)
            {
                // エラーログをファイルに出力
                string errorLogPath = Path.Combine(LOG_DIR, $"error_{DateTime.Now:yyyyMMdd}.log");
                
                try
                {
                    if (!Directory.Exists(LOG_DIR))
                    {
                        Directory.CreateDirectory(LOG_DIR);
                    }
                    
                    string errorMessage = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] エラー: {ex.Message}{Environment.NewLine}{ex.StackTrace}{Environment.NewLine}";
                    File.AppendAllText(errorLogPath, errorMessage);
                }
                catch
                {
                    // ログ書き込みに失敗した場合は、メッセージボックスで通知
                    MessageBox.Show($"エラーが発生しました: {ex.Message}", "エラー", 
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        internal static void WriteLog(string logPath, string message)
        {
            try
            {
                string logMessage = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}";
                File.AppendAllText(logPath, logMessage + Environment.NewLine);
            }
            catch
            {
                // ログ書き込みに失敗しても処理は継続
            }
        }

        internal static void CleanupOldLogFiles(string logPath)
        {
            try
            {
                WriteLog(logPath, "古いログファイルのクリーンアップを開始します...");
                
                if (!Directory.Exists(LOG_DIR))
                {
                    return;
                }

                string retentionDaysStr = ConfigurationManager.AppSettings["LogRetentionDays"] ?? "14";
                if (!int.TryParse(retentionDaysStr, out int retentionDays))
                {
                    retentionDays = 14;
                }

                DateTime cutoffDate = DateTime.Now.AddDays(-retentionDays);
                WriteLog(logPath, $"保持期限: {cutoffDate:yyyy-MM-dd}");

                string[] logFiles = Directory.GetFiles(LOG_DIR, "*.log");
                int deletedCount = 0;

                foreach (string logFile in logFiles)
                {
                    FileInfo fileInfo = new FileInfo(logFile);
                    if (fileInfo.CreationTime < cutoffDate)
                    {
                        try
                        {
                            File.Delete(logFile);
                            deletedCount++;
                            WriteLog(logPath, $"削除しました: {Path.GetFileName(logFile)}");
                        }
                        catch (Exception ex)
                        {
                            WriteLog(logPath, $"ログファイル削除エラー {Path.GetFileName(logFile)}: {ex.Message}");
                        }
                    }
                }

                WriteLog(logPath, $"ログクリーンアップ完了: {deletedCount}個のファイルを削除しました");
            }
            catch (Exception ex)
            {
                WriteLog(logPath, $"ログクリーンアップエラー: {ex.Message}");
            }
        }

        internal static string[] ReadCsvFirstRow(string logPath)
        {
            WriteLog(logPath, "CSVファイルを読み込み中...");
            
            if (!File.Exists(CSV_PATH))
            {
                WriteLog(logPath, $"CSVファイルが見つかりません: {CSV_PATH} - 正常終了します");
                return new string[0];
            }

            string line = File.ReadLines(CSV_PATH, Encoding.GetEncoding("shift_jis")).First();
            WriteLog(logPath, $"読み込んだ行: {line}");
            
            // カンマ区切りで分割
            string[] fields = line.Split(',');
            
            // 各フィールドの前後の空白と引用符を除去
            for (int i = 0; i < fields.Length; i++)
            {
                fields[i] = fields[i].Trim().Trim('"', '\'');
            }
            
            WriteLog(logPath, $"CSVから {fields.Length} 個のフィールドを取得しました。");
            
            return fields;
        }

        internal static string GenerateFileName(string patientId, string doctorId, string departmentCode, string logPath)
        {
            string paddedPatientId = patientId.PadLeft(9, '0');
            string paddedDepartmentCode = departmentCode.PadLeft(3, '0');
            string paddedDoctorId = doctorId.PadLeft(5, '0');
            string dateTime = DateTime.Now.ToString("yyyyMMddHHmmss");

            string fileName = paddedPatientId + DOCUMENT_NUMBER + paddedDepartmentCode + paddedDoctorId + dateTime;
            WriteLog(logPath, $"生成されたファイル名: {fileName}");
            
            return fileName;
        }

        private static void ProcessExcelFile(string[] csvData, string outputPath, string logPath)
        {
            WriteLog(logPath, "Excelファイルを処理中...");
            
            Excel.Application excelApp = null;
            Excel.Workbook workbook = null;
            Excel.Worksheet commonSheet = null;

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
                    commonSheet.Cells[1, i + 1] = csvData[i];
                }

                // 出力ディレクトリが存在しない場合は作成
                if (!Directory.Exists(OUTPUT_DIR))
                {
                    Directory.CreateDirectory(OUTPUT_DIR);
                }

                workbook.SaveAs(outputPath);
                WriteLog(logPath, $"Excelファイルを保存しました: {outputPath}");
            }
            finally
            {
                // COMオブジェクトの適切な解放
                if (commonSheet != null)
                {
                    Marshal.ReleaseComObject(commonSheet);
                    commonSheet = null;
                }
                
                if (workbook != null)
                {
                    workbook.Close(false);
                    Marshal.ReleaseComObject(workbook);
                    workbook = null;
                }
                
                if (excelApp != null)
                {
                    excelApp.Quit();
                    Marshal.ReleaseComObject(excelApp);
                    excelApp = null;
                }
                
                // ガベージコレクションを強制実行
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
            }
        }

        private static void OpenExcelFile(string filePath, string logPath)
        {
            WriteLog(logPath, "Excelファイルを開いています...");
            System.Diagnostics.Process.Start(filePath);
        }
    }
}