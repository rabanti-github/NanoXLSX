using NanoXLSX.Exceptions;
using NanoXLSX.Internal.Structures;
using NanoXLSX.Internal.Writers;
using NanoXLSX.Styles;
using Xunit;

namespace NanoXLSX.Test.Writer_Reader.Writer
{
    public class CompatibilityProcessorTest
    {
        [Fact(DisplayName = "Test that an external formula added through the worksheet API is rejected")]
        public void Formulas_AddedExternalLinkCompatibilityCheckFailTest()
        {
            Workbook workbook = new Workbook("sheet1");
            workbook.CurrentWorksheet.AddCellFormula("[1]ExternalSheet!A1", "A1");

            CompatibilityProcessor processor = new CompatibilityProcessor();
            processor.Init(CreateWriterWithProcessingData(workbook), null);

            Assert.Throws<NotSupportedContentException>(() => processor.Execute());
        }

        [Fact(DisplayName = "Test that an external formula in a copied worksheet is rejected")]
        public void Formulas_CopiedWorksheetExternalLinkCompatibilityCheckFailTest()
        {
            Workbook source = new Workbook("source");
            source.CurrentWorksheet.AddCellFormula("[1]ExternalSheet!A1", "A1");
            Workbook target = new Workbook("target");
            Workbook.CopyWorksheetTo(source.CurrentWorksheet, "copy", target);

            CompatibilityProcessor processor = new CompatibilityProcessor();
            processor.Init(CreateWriterWithProcessingData(target), null);

            Assert.Throws<NotSupportedContentException>(() => processor.Execute());
        }

        [Fact(DisplayName = "Test that an external formula in a copied cell is rejected")]
        public void Formulas_CopiedCellExternalLinkCompatibilityCheckFailTest()
        {
            Workbook source = new Workbook("source");
            source.CurrentWorksheet.AddCellFormula("[1]ExternalSheet!A1", "A1");
            Workbook target = new Workbook("target");
            target.CurrentWorksheet.AddCell(source.CurrentWorksheet.Cells["A1"].Copy(), "B2");

            CompatibilityProcessor processor = new CompatibilityProcessor();
            processor.Init(CreateWriterWithProcessingData(target), null);

            Assert.Throws<NotSupportedContentException>(() => processor.Execute());
        }

        [Fact(DisplayName = "Test that an external formula stored as a raw cell value is rejected")]
        public void Formulas_RawCellExternalLinkCompatibilityCheckFailTest()
        {
            Workbook workbook = new Workbook("sheet1");
            Cell cell = new Cell("local value", Cell.CellType.String);
            workbook.CurrentWorksheet.AddCell(cell, "A1");
            cell.DataType = Cell.CellType.Formula;
            cell.Value = "[1]ExternalSheet!A1";
            Assert.NotNull(workbook.CurrentWorksheet.Cells["A1"].Formula);

            CompatibilityProcessor processor = new CompatibilityProcessor();
            processor.Init(CreateWriterWithProcessingData(workbook), null);

            Assert.Throws<NotSupportedContentException>(() => processor.Execute());
        }

        [Fact(DisplayName = "Test that a compatible raw formula cell passes external link validation")]
        public void Formulas_RawCellCompatibleExpressionTest()
        {
            Workbook workbook = new Workbook("sheet1");
            workbook.CurrentWorksheet.AddCell(new Cell("Table1[Column]", Cell.CellType.Formula), "A1");
            XlsxWriter writer = CreateWriterWithProcessingData(workbook);
            CompatibilityProcessor processor = new CompatibilityProcessor();
            processor.Init(writer, null);

            processor.Execute();

            Assert.False(workbook.Features.ContainsExternalLinks);
        }

        [Fact(DisplayName = "Test that an external formula stored as a raw non-string value is rejected")]
        public void Formulas_RawObjectExternalLinkCompatibilityCheckFailTest()
        {
            Workbook workbook = new Workbook("sheet1");
            workbook.CurrentWorksheet.AddCell(new Cell(new System.Text.StringBuilder("[1]ExternalSheet!A1"), Cell.CellType.Formula), "A1");
            CompatibilityProcessor processor = new CompatibilityProcessor();
            processor.Init(CreateWriterWithProcessingData(workbook), null);

            Assert.Throws<NotSupportedContentException>(() => processor.Execute());
        }

        [Fact(DisplayName = "Test that a null raw formula value passes validation without processing data")]
        public void Formulas_RawNullCompatibleExpressionTest()
        {
            Workbook workbook = new Workbook("sheet1");
            workbook.CurrentWorksheet.AddCell(new Cell(null, Cell.CellType.Formula), "A1");
            CompatibilityProcessor processor = new CompatibilityProcessor();
            processor.Init(new XlsxWriter(workbook), null);

            processor.Execute();
        }

        [Theory(DisplayName = "Test that compatible formula expressions pass external link validation")]
        [InlineData("SUM(A1:A2)")]
        [InlineData("Table1[Column]")]
        [InlineData("Table1[1]")]
        [InlineData("R[1]C[1]")]
        [InlineData("INDIRECT(\"[1]Sheet1!A1\")")]
        public void Formulas_CompatibleExpressionTest(string expression)
        {
            Workbook workbook = new Workbook("sheet1");
            workbook.CurrentWorksheet.AddCellFormula(expression, "A1");
            XlsxWriter writer = CreateWriterWithProcessingData(workbook);
            CompatibilityProcessor processor = new CompatibilityProcessor();
            processor.Init(writer, null);

            processor.Execute();
            Assert.False(workbook.Features.ContainsExternalLinks);
        }

        private static XlsxWriter CreateWriterWithProcessingData(Workbook workbook)
        {
            return new XlsxWriter(workbook)
            {
                WriterProcessingData = new WriterProcessingData(workbook, StyleRepository.Instance)
            };
        }
    }
}
