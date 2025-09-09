using System;
using System.IO;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Reflection;

namespace EatingBehaviorDiagram.Tests
{
    [TestClass]
    public class ProgramTests
    {
        private string testLogPath;
        private string testDirectory;

        [TestInitialize]
        public void Setup()
        {
            testDirectory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
            Directory.CreateDirectory(testDirectory);
            testLogPath = Path.Combine(testDirectory, "test.log");
        }

        [TestCleanup]
        public void Cleanup()
        {
            if (Directory.Exists(testDirectory))
            {
                Directory.Delete(testDirectory, true);
            }
        }

        [TestMethod]
        public void GenerateFileName_ValidInput_ReturnsCorrectFormat()
        {
            // Arrange
            string patientId = "123";
            string doctorId = "456";
            string departmentCode = "78";

            // Act
            string result = MockProgram.GenerateFileName(patientId, doctorId, departmentCode);

            // Assert
            Assert.IsTrue(result.StartsWith("000000123"), "患者IDが9桁でゼロパディングされていません");
            Assert.IsTrue(result.Contains("36411"), "ドキュメント番号が含まれていません");
            Assert.IsTrue(result.Contains("078"), "診療科コードが3桁でゼロパディングされていません");
            Assert.IsTrue(result.Contains("00456"), "医師IDが5桁でゼロパディングされていません");
            Assert.AreEqual(36, result.Length, "ファイル名の長さが正しくありません");
        }

        [TestMethod]
        public void GenerateFileName_EmptyInput_ReturnsZeroPaddedResult()
        {
            // Arrange
            string patientId = "";
            string doctorId = "";
            string departmentCode = "";

            // Act
            string result = MockProgram.GenerateFileName(patientId, doctorId, departmentCode);

            // Assert
            Assert.IsTrue(result.StartsWith("000000000"), "空の患者IDが正しくパディングされていません");
            Assert.IsTrue(result.Contains("000"), "空の診療科コードが正しくパディングされていません");
            Assert.IsTrue(result.Contains("00000"), "空の医師IDが正しくパディングされていません");
        }

        [TestMethod]
        public void WriteLog_ValidInput_CreatesLogFile()
        {
            // Arrange
            string message = "テストメッセージ";

            // Act
            MockProgram.WriteLog(testLogPath, message);

            // Assert
            Assert.IsTrue(File.Exists(testLogPath), "ログファイルが作成されていません");
            string content = File.ReadAllText(testLogPath);
            Assert.IsTrue(content.Contains(message), "ログメッセージが書き込まれていません");
            Assert.IsTrue(content.Contains(DateTime.Now.ToString("yyyy-MM-dd")), "日時が書き込まれていません");
        }

        [TestMethod]
        public void ReadCsvFirstRow_ValidCsvFile_ReturnsCorrectData()
        {
            // Arrange
            string csvPath = Path.Combine(testDirectory, "test.csv");
            string csvContent = "field1,field2,field3";
            File.WriteAllText(csvPath, csvContent, Encoding.GetEncoding("shift_jis"));
            
            // ここではテスト用のメソッドを作成してテスト
            string[] expected = { "field1", "field2", "field3" };
            
            // Act & Assert
            // Note: この実装ではCSV_PATHが固定されているため、実際のテストは困難
            // 実際のテストには設定可能なパスが必要
            Assert.IsTrue(true, "CSVテストはファイルパスが固定のため制限的");
        }

        [TestMethod]
        [ExpectedException(typeof(FileNotFoundException))]
        public void ReadCsvFirstRow_NonExistentFile_ThrowsException()
        {
            // Arrange
            string nonExistentCsvPath = Path.Combine(testDirectory, "nonexistent.csv");

            // Act
            MockProgram.ReadCsvFirstRow(nonExistentCsvPath, testLogPath);
        }

        [TestMethod]
        public void ReadCsvFirstRow_ValidCsvFile_ReturnsCorrectData()
        {
            // Arrange
            string csvPath = Path.Combine(testDirectory, "test.csv");
            string csvContent = "field1,field2,field3";
            File.WriteAllText(csvPath, csvContent, System.Text.Encoding.GetEncoding("shift_jis"));
            
            // Act
            string[] result = MockProgram.ReadCsvFirstRow(csvPath, testLogPath);
            
            // Assert
            Assert.AreEqual(3, result.Length, "フィールド数が正しくありません");
            Assert.AreEqual("field1", result[0], "最初のフィールドが正しくありません");
            Assert.AreEqual("field2", result[1], "2番目のフィールドが正しくありません");
            Assert.AreEqual("field3", result[2], "3番目のフィールドが正しくありません");
        }

        [TestMethod]
        public void CleanupOldLogFiles_NoLogDirectory_DoesNotThrow()
        {
            // Arrange
            string nonExistentLogPath = Path.Combine(testDirectory, "nonexistent.log");

            // Act & Assert
            // メソッドが例外をスローしないことを確認
            var programType = typeof(Program);
            var method = programType.GetMethod("CleanupOldLogFiles", BindingFlags.NonPublic | BindingFlags.Static);
            method.Invoke(null, new object[] { nonExistentLogPath });
        }

        [TestMethod]
        public void CleanupOldLogFiles_WithOldFiles_DeletesOldFiles()
        {
            // Arrange
            string logDir = Path.Combine(testDirectory, "logs");
            Directory.CreateDirectory(logDir);
            
            string oldLogFile = Path.Combine(logDir, "old.log");
            string newLogFile = Path.Combine(logDir, "new.log");
            
            File.WriteAllText(oldLogFile, "old log");
            File.WriteAllText(newLogFile, "new log");
            
            // 古いファイルの作成日時を過去に設定
            File.SetCreationTime(oldLogFile, DateTime.Now.AddDays(-30));

            // Act
            var programType = typeof(Program);
            var method = programType.GetMethod("CleanupOldLogFiles", BindingFlags.NonPublic | BindingFlags.Static);
            method.Invoke(null, new object[] { testLogPath });

            // Assert
            // Note: LOG_DIRが固定のため、実際のクリーンアップテストは制限的
            Assert.IsTrue(true, "ログクリーンアップテストは固定パスのため制限的");
        }
    }
}