using ExcelToWord_Configuration;
using ExcelToWord_Service;
using System;

namespace ExcelToWord_Table
{
    public class Program
    {
        [STAThread]
        static void Main()
        {
            Console.WriteLine("===============================");
            Console.WriteLine(" ExcelToWord_Table 匯出系統啟動");
            Console.WriteLine("===============================\n");

            try
            {
                ExportSettings settings = new ExportSettings();

                Console.WriteLine($"Excel 檔案：{settings.ExcelPath}");
                Console.WriteLine($"輸出資料夾：{settings.OutputFolder}");
                Console.WriteLine($"匯出範圍：{string.Join(", ", settings.TargetNames)}\n");

                IExcelService excelService = new ExcelService(settings.ExcelPath);
                IWordService wordService = new WordService(settings);

                ExportCoordinator coordinator = new ExportCoordinator(settings, excelService, wordService);
                coordinator.Run();

                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine("\n所有作業完成！");
                Console.ResetColor();
            }
            catch (Exception ex)
            {
                Console.ForegroundColor = ConsoleColor.Red;
                Console.WriteLine($"發生錯誤：{ex.Message}\n{ex.StackTrace}");
                Console.ResetColor();
            }

            Console.WriteLine("\n按任意鍵結束...");
            Console.ReadKey();
        }
    }
}
