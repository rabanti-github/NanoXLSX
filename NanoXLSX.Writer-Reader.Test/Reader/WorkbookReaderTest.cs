using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using NanoXLSX.Internal.Readers;
using NanoXLSX.Registry;
using Xunit;

namespace NanoXLSX.Test.Writer_Reader.Reader
{
    public class WorkbookReaderTest
    {
        
        [Fact(DisplayName = "Test of DefinedNameDefinition properties")]
        public void DefinedNames_DefinitionPropertiesTest()
        {
            // Hypothetical scenario (Is normally only created by a Reader plug-in)
            DefinedNameDefinition definition = new DefinedNameDefinition
            {
                Name = "Name",
                Reference = "1",
                LocalSheetId = 2,
                Comment = "comment"
            };
            Assert.Equal("Name", definition.Name);
            Assert.Equal("1", definition.Reference);
            Assert.Equal(2, definition.LocalSheetId);
            Assert.Equal("comment", definition.Comment);
        }

        [Fact(DisplayName = "Test that FinalizingProcessor defers until all worksheets are available")]
        public void DefinedNames_FinalizingProcessorDeferredTest()
        {
            Workbook workbook = new Workbook("sheet1");
            workbook.AuxiliaryData.SetData(PlugInUUID.WorkbookReader, PlugInUUID.WorksheetDefinitionEntity, 0, new WorksheetDefinition(1, "sheet1", "rId1"));
            workbook.AuxiliaryData.SetData(PlugInUUID.WorkbookReader, PlugInUUID.WorksheetDefinitionEntity, 1, new WorksheetDefinition(2, "sheet2", "rId2"));
            bool invoked = false;
            FinalizingProcessor processor = new FinalizingProcessor();
            processor.Init(workbook, null, (w, id, options, index) => invoked = id == PlugInUUID.FinalizingInlineProcessor);
            processor.Execute();
            Assert.Empty(workbook.GetDefinedNames());
            Assert.True(invoked);
            Assert.Same(workbook, processor.Workbook);
            Assert.Null(processor.Options);
            Assert.NotNull(processor.InlinePluginHandler);
        }

        [Fact(DisplayName = "Test that FinalizingProcessor handles invalid local sheet IDs")]
        public void DefinedNames_FinalizingProcessorInvalidScopeTest()
        {
            Workbook workbook = new Workbook("sheet1");
            workbook.AuxiliaryData.SetData(PlugInUUID.WorkbookReader, PlugInUUID.DefinedNameEntity, 0,
                new DefinedNameDefinition { Name = "Name", Reference = "1", LocalSheetId = 99 });
            FinalizingProcessor processor = new FinalizingProcessor();
            processor.Init(workbook, null, null);
            processor.Execute();
            Assert.Null(workbook.GetDefinedName("Name").LocalSheet);
        }

        [Fact(DisplayName = "Test that FinalizingProcessor skips formula cells consumed by an array")]
        public void DefinedNames_FinalizingProcessorOverlappingArrayTest()
        {
            Workbook workbook = new Workbook("sheet1");
            workbook.CurrentWorksheet.AddCellFormula("RangeName", "D4");
            workbook.CurrentWorksheet.AddCellFormula("RangeName", "E4");
            workbook.AuxiliaryData.SetData(PlugInUUID.WorkbookReader, PlugInUUID.DefinedNameEntity, 0,
                new DefinedNameDefinition { Name = "RangeName", Reference = "'sheet1'!$A$1:$B$1" });
            FinalizingProcessor processor = new FinalizingProcessor();
            processor.Init(workbook, null, null);
            processor.Execute();
            Assert.Equal("D4", workbook.CurrentWorksheet.Cells["E4"].Formula.MasterCellAddress);
        }

        [Fact(DisplayName = "Test that ReadDefinedNameReference returns empty string for a self-closing definedName element")]
        public void DefinedNames_ReadReference_SelfClosing()
        {
            const string xml = "<definedName name=\"X\"/>";
            using (System.IO.StringReader sr = new System.IO.StringReader(xml))
            using (System.Xml.XmlReader reader = System.Xml.XmlReader.Create(sr))
            {
                reader.MoveToContent();
                string result = WorkbookReader.ReadDefinedNameReference(reader);
                Assert.Equal(string.Empty, result);
            }
        }

        [Theory(DisplayName = "Test that ReadDefinedNameReference returns supported text content")]
        [InlineData("<definedName name=\"X\">sheet1!$A$1</definedName>", "sheet1!$A$1")]
        [InlineData("<definedName name=\"X\"><![CDATA[A&B]]></definedName>", "A&B")]
        [InlineData("<definedName name=\"X\" xml:space=\"preserve\">  </definedName>", "  ")]
        public void DefinedNames_ReadReference_TextContent(string xml, string expected)
        {
            using (System.IO.StringReader sr = new System.IO.StringReader(xml))
            using (System.Xml.XmlReader reader = System.Xml.XmlReader.Create(sr))
            {
                reader.MoveToContent();
                string result = WorkbookReader.ReadDefinedNameReference(reader);
                Assert.Equal(expected, result);
            }
        }
    }
}
