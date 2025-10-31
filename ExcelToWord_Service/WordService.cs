using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using Word = Microsoft.Office.Interop.Word;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelToWord_Configuration;

namespace ExcelToWord_Service
{
    public class WordService : IWordService
    {
        private readonly Word.Application _wordApp;
        private readonly ExportSettings _settings;

        public WordService(ExportSettings settings)
        {
            _settings = settings;

            _wordApp = new Word.Application
            {
                Visible = false,
                DisplayAlerts = Word.WdAlertLevel.wdAlertsNone
            };
        }

        public Word.Document OpenOrCreate(string wordPath)
        {
            return File.Exists(wordPath)
                ? _wordApp.Documents.Open(wordPath)
                : _wordApp.Documents.Add();
        }

        public void InsertRangeTable(Word.Document doc, string sheetName, Excel.Range range)
        {
            int maxRetries = 4;
            int currentRetry = 1;

            while (currentRetry < maxRetries)
            {
                try
                {
                    range.Copy();
                    doc.Activate();
                    _wordApp.Selection.EndKey(Word.WdUnits.wdStory);

                    // 🔹 先嘗試 HTML 模式貼上
                    try
                    {
                        _wordApp.Selection.PasteSpecial(
                            Link: false,
                            DataType: Word.WdPasteDataType.wdPasteHTML,
                            Placement: Word.WdOLEPlacement.wdInLine,
                            DisplayAsIcon: false
                        );
                    }
                    catch
                    {
                        // 🔹 備援：用 PasteExcelTable()
                        _wordApp.Selection.PasteExcelTable(false, true, false);
                    }

                    _wordApp.Selection.TypeParagraph();
                    Thread.Sleep(_settings.DelayMs);

                    Console.ForegroundColor = ConsoleColor.Green;
                    Console.WriteLine($"成功貼上表格：{sheetName}");
                    Console.ResetColor();

                    break; // ✅ 成功就跳出 while
                }
                catch (Exception ex)
                {
                    currentRetry++;

                    if (currentRetry > maxRetries)
                    {
                        Console.ForegroundColor = ConsoleColor.Red;
                        Console.WriteLine($"貼上表格失敗：{sheetName}，{ex.Message}");
                        Console.ResetColor();
                    }
                    else
                    {
                        Console.WriteLine($"第 {currentRetry} 次貼上失敗，重試中...");
                        Thread.Sleep(300);
                    }
                }
            }
        }

        public void SaveAndClose(Word.Document doc, string wordPath)
        {
            try
            {
                doc.SaveAs2(wordPath);
                doc.Close(false);
            }
            finally
            {
                if (doc != null) Marshal.FinalReleaseComObject(doc);
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        public void Close()
        {
            _wordApp.Quit();
            Marshal.FinalReleaseComObject(_wordApp);
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }
}
