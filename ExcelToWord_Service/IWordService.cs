using Excel = Microsoft.Office.Interop.Excel;
using Word = Microsoft.Office.Interop.Word;

namespace ExcelToWord_Service
{
    public interface IWordService
    {
        Word.Document OpenOrCreate(string wordPath);

        void InsertRangeTable(Word.Document doc, string sheetName, Excel.Range range);

        void SaveAndClose(Word.Document doc, string wordPath);

        void Close();
    }
}
