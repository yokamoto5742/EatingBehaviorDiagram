using System;
using System.Configuration;
using System.IO;
using System.Linq;

namespace EatingBehaviorDiagram.Tests
{
    // テスト用の単純化されたProgram実装
    public static class MockProgram
    {
        public static string GenerateFileName(string patientId, string doctorId, string departmentCode)
        {
            string documentNumber = ConfigurationManager.AppSettings["DocumentNumber"] ?? "36411";
            string paddedPatientId = patientId.PadLeft(9, '0');
            string paddedDepartmentCode = departmentCode.PadLeft(3, '0');
            string paddedDoctorId = doctorId.PadLeft(5, '0');
            string dateTime = DateTime.Now.ToString("yyyyMMddHHmmss");

            return paddedPatientId + documentNumber + paddedDepartmentCode + paddedDoctorId + dateTime;
        }

        public static void WriteLog(string logPath, string message)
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

        public static string[] ReadCsvFirstRow(string csvPath, string logPath)
        {
            WriteLog(logPath, "CSVファイルを読み込み中...");
            
            if (!File.Exists(csvPath))
            {
                throw new FileNotFoundException($"CSVファイルが見つかりません: {csvPath}");
            }

            string line = File.ReadLines(csvPath, System.Text.Encoding.GetEncoding("shift_jis")).First();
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
    }
}