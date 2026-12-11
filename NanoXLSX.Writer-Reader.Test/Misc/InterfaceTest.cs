using NanoXLSX.Internal.Structures;
using NanoXLSX.Test.Writer_Reader.Utils;
using Xunit;

namespace NanoXLSX.Test.Writer_Reader.MiscTest
{
    public class InterfaceTest
    {
        [Fact(DisplayName = "Test of the accurate handling of strings if a PlainText was passed as cell value")]
        public void InvokePlainTextValueTest()
        {
            Workbook workbook = new Workbook("worksheet");
            PlainText plainText = new PlainText("test1");
            workbook.CurrentWorksheet.AddCell(plainText, "A1");
            Workbook givenWorkbook = TestUtils.WriteAndReadWorkbook(workbook);
            Assert.Equal(Cell.CellType.String, givenWorkbook.CurrentWorksheet.Cells["A1"].DataType);
            Assert.Equal("test1", givenWorkbook.CurrentWorksheet.Cells["A1"].Value.ToString());
        }
    }
}
