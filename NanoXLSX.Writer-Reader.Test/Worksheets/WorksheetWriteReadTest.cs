using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using NanoXLSX.Extensions;
using NanoXLSX.Styles;
using NanoXLSX.Test.Writer_Reader.Utils;
using NanoXLSX.Utils;
using Xunit;
using static NanoXLSX.Styles.CellXf;

namespace NanoXLSX.Test.Writer_Reader.WorksheetTest
{
    public class WorksheetWriteReadTest
    {
        [Fact(DisplayName = "Test of name property of worksheets when loading a workbook")]
        public void WorksheetNameTest()
        {
            Workbook workbook = new Workbook();
            workbook.AddWorksheet("test1");
            workbook.AddWorksheet("test2");
            workbook.AddWorksheet("test3");

            MemoryStream stream = new MemoryStream();
            workbook.SaveAsStream(stream, true);
            stream.Position = 0;
            Workbook givenWorkbook = WorkbookReader.Load(stream);

            Assert.Equal(3, givenWorkbook.Worksheets.Count);
            Assert.Equal("test1", givenWorkbook.Worksheets[0].SheetName);
            Assert.Equal("test2", givenWorkbook.Worksheets[1].SheetName);
            Assert.Equal("test3", givenWorkbook.Worksheets[2].SheetName);
        }

        [Fact(DisplayName = "Test of hidden property of worksheets when loading a workbook")]
        public void WorksheetHiddenTest()
        {
            Workbook workbook = new Workbook();
            workbook.AddWorksheet("test1");
            workbook.AddWorksheet("test2");
            workbook.AddWorksheet("test3");
            workbook.SetSelectedWorksheet(1);
            workbook.Worksheets[0].Hidden = true;
            workbook.Worksheets[2].Hidden = true;

            MemoryStream stream = new MemoryStream();
            workbook.SaveAsStream(stream, true);
            stream.Position = 0;
            Workbook givenWorkbook = WorkbookReader.Load(stream);

            Assert.Equal(3, givenWorkbook.Worksheets.Count);
            Assert.True(givenWorkbook.Worksheets[0].Hidden);
            Assert.False(givenWorkbook.Worksheets[1].Hidden);
            Assert.True(givenWorkbook.Worksheets[2].Hidden);
        }

        [Theory(DisplayName = "Test of the 'AutoFilterRange' property when writing and reading a worksheet")]
        [InlineData(null, 0)]
        [InlineData("A1:A1", 0)]
        [InlineData("A1:C1", 0)]
        [InlineData("B1:D1", 0)]
        [InlineData(null, 1)]
        [InlineData("A1:A1", 1)]
        [InlineData("A1:C1", 2)]
        [InlineData("B1:D1", 3)]
        public void AutoFilterRangeWriteReadTest(string autoFilterRange, int sheetIndex)
        {
            Workbook workbook = PrepareWorkbook(4, "test");
            Range? range = null;
            if (autoFilterRange != null)
            {
                range = new Range(autoFilterRange);
                for (int i = 0; i <= sheetIndex; i++)
                {
                    if (sheetIndex == i)
                    {
                        workbook.SetCurrentWorksheet(i);
                        workbook.CurrentWorksheet.SetAutoFilter(range.Value.StartAddress.Column, range.Value.EndAddress.Column);
                    }
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            if (autoFilterRange == null)
            {
                Assert.Null(givenWorksheet.AutoFilterRange);
            }
            else
            {
                Assert.Equal(range, givenWorksheet.AutoFilterRange.Value);
            }
        }

        [Theory(DisplayName = "Test of the 'Columns' property when writing and reading a worksheet")]
        [InlineData("", 0, true, false, false)]
        [InlineData("0", 0, true, false, true)]
        [InlineData("0,1,2", 0, true, false, false)]
        [InlineData("1,3,5", 0, true, false, true)]
        [InlineData("", 1, true, false, false)]
        [InlineData("0", 1, true, false, true)]
        [InlineData("0,1,2", 2, true, false, false)]
        [InlineData("1,3,5", 3, true, false, true)]
        [InlineData("", 0, false, true, false)]
        [InlineData("0", 0, false, true, true)]
        [InlineData("0,1,2", 0, false, true, false)]
        [InlineData("1,3,5", 0, false, true, true)]
        [InlineData("", 1, false, true, false)]
        [InlineData("0", 1, false, true, false)]
        [InlineData("0,1,2", 2, false, true, true)]
        [InlineData("1,3,5", 3, false, true, false)]
        public void ColumnsWriteReadTest(string columnDefinitions, int sheetIndex, bool setWidth, bool setHidden, bool setStyle)
        {
            string[] tokens = columnDefinitions.Split(',');
            List<int> columnIndices = new List<int>();
            foreach (string token in tokens)
            {
                if (token != "")
                {
                    columnIndices.Add(int.Parse(token));
                }
            }
            Style defaultStyle = null;
            Style expectedStyle = null;
            if (setStyle)
            {
                defaultStyle = BasicStyles.BoldItalic.Append(BasicStyles.Font("Arial", 13));
            }
            Workbook workbook = PrepareWorkbook(4, "test");
            for (int i = 0; i <= sheetIndex; i++)
            {
                if (sheetIndex == i)
                {
                    workbook.SetCurrentWorksheet(i);
                    foreach (int index in columnIndices)
                    {
                        if (setWidth)
                        {
                            workbook.CurrentWorksheet.SetColumnWidth(index, 99);
                        }
                        if (setHidden)
                        {
                            workbook.CurrentWorksheet.AddHiddenColumn(index);
                        }
                        expectedStyle = workbook.CurrentWorksheet.SetColumnDefaultStyle(index, defaultStyle);
                    }
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            Assert.Equal(columnIndices.Count, givenWorksheet.Columns.Count);
            foreach (KeyValuePair<int, Column> column in givenWorksheet.Columns)
            {
                Assert.Contains(columnIndices, x => x == column.Value.Number);
                if (setWidth)
                {

                    Assert.True(Math.Abs(column.Value.Width - DataUtils.GetInternalColumnWidth(99)) < 0.001);
                }
                if (setHidden)
                {
                    Assert.True(column.Value.IsHidden);
                }
                if (setStyle)
                {
                    Assert.Equal(expectedStyle.GetHashCode(), column.Value.DefaultColumnStyle.GetHashCode());
                }
                else
                {
                    Assert.Null(column.Value.DefaultColumnStyle);
                }
            }
        }

        [Theory(DisplayName = "Test of the 'DefaultColumnWidth' property when writing and reading a worksheet")]
        [InlineData(1f, 0)]
        [InlineData(11f, 0)]
        [InlineData(55.55f, 0)]
        [InlineData(1f, 1)]
        [InlineData(11f, 2)]
        [InlineData(55.55f, 3)]
        public void DefaultColumnWidthWriteReadTest(float width, int sheetIndex)
        {
            Workbook workbook = PrepareWorkbook(4, "test");
            for (int i = 0; i <= sheetIndex; i++)
            {
                if (sheetIndex == i)
                {
                    workbook.SetCurrentWorksheet(i);
                    workbook.CurrentWorksheet.DefaultColumnWidth = width;
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            Assert.True(Math.Abs(givenWorksheet.DefaultColumnWidth - width) < 0.001);
        }

        [Theory(DisplayName = "Test of the 'DefaultColumnStyle' property when writing and reading a worksheet")]
        [InlineData(0)]
        [InlineData(1)]
        [InlineData(2)]
        public void DefaultColumnStyleTest(int sheetIndex)
        {
            Workbook workbook = PrepareWorkbook(4, "test");
            for (int i = 0; i <= sheetIndex; i++)
            {
                if (sheetIndex == i)
                {

                    workbook.SetCurrentWorksheet(i);
                    workbook.CurrentWorksheet.SetColumnWidth(0, 22.5f); // to get column defined
                    workbook.CurrentWorksheet.SetColumnDefaultStyle(1, BasicStyles.BoldItalic);
                    workbook.CurrentWorksheet.SetColumnDefaultStyle("C", BasicStyles.BorderFrame);
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            Assert.Null(givenWorksheet.Columns[0].DefaultColumnStyle);
            Assert.Equal(givenWorksheet.Columns[1].DefaultColumnStyle.GetHashCode(), BasicStyles.BoldItalic.GetHashCode());
            Assert.True(BasicStyles.BorderFrame.Equals(givenWorksheet.Columns[2].DefaultColumnStyle));
        }

        [Theory(DisplayName = "Test of the 'DefaultRowHeight' property when writing and reading a worksheet")]
        [InlineData(1f, 0)]
        [InlineData(11f, 0)]
        [InlineData(55.55f, 0)]
        [InlineData(1f, 1)]
        [InlineData(11f, 2)]
        [InlineData(55.55f, 3)]
        public void DefaultRowHeightWriteReadTest(float height, int sheetIndex)
        {
            Workbook workbook = PrepareWorkbook(4, "test");
            for (int i = 0; i <= sheetIndex; i++)
            {
                if (sheetIndex == i)
                {
                    workbook.SetCurrentWorksheet(i);
                    workbook.CurrentWorksheet.DefaultRowHeight = height;
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            Assert.True(Math.Abs(givenWorksheet.DefaultRowHeight - height) < 0.001);
        }

        [Theory(DisplayName = "Test of the 'HiddenRows' property when writing and reading a worksheet")]
        [InlineData("", 0)]
        [InlineData("0", 0)]
        [InlineData("0,1,2", 0)]
        [InlineData("1,3,5", 0)]
        [InlineData("", 1)]
        [InlineData("0", 1)]
        [InlineData("0,1,2", 2)]
        [InlineData("1,3,5", 3)]
        public void HiddenRowsWriteReadTest(string rowDefinitions, int sheetIndex)
        {
            string[] tokens = rowDefinitions.Split(',');
            List<int> rowIndices = new List<int>();
            foreach (string token in tokens)
            {
                if (token != "")
                {
                    rowIndices.Add(int.Parse(token));
                }
            }
            Workbook workbook = PrepareWorkbook(4, "test");
            for (int i = 0; i <= sheetIndex; i++)
            {
                if (sheetIndex == i)
                {
                    workbook.SetCurrentWorksheet(i);
                    foreach (int index in rowIndices)
                    {
                        workbook.CurrentWorksheet.AddHiddenRow(index);
                    }
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            Assert.Equal(rowIndices.Count, givenWorksheet.HiddenRows.Count);
            foreach (KeyValuePair<int, bool> hiddenRow in givenWorksheet.HiddenRows)
            {
                Assert.Contains(rowIndices, x => x == hiddenRow.Key);
                Assert.True(hiddenRow.Value);
            }
        }

        [Theory(DisplayName = "Test of the 'RowHeight' property when writing and reading a worksheet")]
        [InlineData("", "", 0)]
        [InlineData("0", "17", 0)]
        [InlineData("0,1,2", "11,12,13.5", 0)]
        [InlineData("1,3,5", "55.5,1.111,5.587", 0)]
        [InlineData("", "", 1)]
        [InlineData("0", "17.2", 1)]
        [InlineData("0,1,2", "11.05,12.1,13.55", 2)]
        [InlineData("1,3,5", "55.5,1.111,5.587", 3)]
        public void RowHeightsWriteReadTest(string rowDefinitions, string heightDefinitions, int sheetIndex)
        {
            string[] tokens = rowDefinitions.Split(',');
            string[] heightTokens = heightDefinitions.Split(',');
            Dictionary<int, float> rows = new Dictionary<int, float>();
            for (int i = 0; i < tokens.Length; i++)
            {
                if (tokens[i] != "")
                {
                    rows.Add(int.Parse(tokens[i]), float.Parse(heightTokens[i], CultureInfo.InvariantCulture));
                }
            }
            Workbook workbook = PrepareWorkbook(4, "test");
            for (int i = 0; i <= sheetIndex; i++)
            {
                if (sheetIndex == i)
                {
                    workbook.SetCurrentWorksheet(i);
                    foreach (KeyValuePair<int, float> row in rows)
                    {
                        workbook.CurrentWorksheet.SetRowHeight(row.Key, row.Value);
                    }
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            Assert.Equal(rows.Count, givenWorksheet.RowHeights.Count);
            foreach (KeyValuePair<int, float> rowHeight in givenWorksheet.RowHeights)
            {
                Assert.Contains(rows.Keys, x => x == rowHeight.Key);
                float expectedHeight = DataUtils.GetInternalRowHeight(rows[rowHeight.Key]);
                Assert.Equal(expectedHeight, rowHeight.Value);
            }
        }

        [Fact(DisplayName = "Test of the 'RowHeight' property when writing and reading a worksheet, if a row already exists")]
        public void RowHeightsWriteReadTest2()
        {
            Workbook workbook = new Workbook("worksheet1");
            workbook.CurrentWorksheet.AddCell(42, "C2");
            workbook.CurrentWorksheet.SetRowHeight(2, 22.55f);
            workbook.CurrentWorksheet.AddHiddenRow(2);
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, 0);
            Assert.Equal(DataUtils.GetInternalRowHeight(22.55f), givenWorksheet.RowHeights[2]);
            Assert.True(givenWorksheet.HiddenRows[2]);
        }


        [Theory(DisplayName = "Test of the 'MergedCells' property when writing and reading a worksheet")]
        [InlineData(null, 0)]
        [InlineData("A1:A1", 0)]
        [InlineData("A1:C1", 0)]
        [InlineData("B1:D1", 0)]
        [InlineData("B1:D1,E5:E7", 0)]
        [InlineData(null, 1)]
        [InlineData("A1:A1", 1)]
        [InlineData("A1:C1", 2)]
        [InlineData("B1:D1", 3)]
        [InlineData("B1:D1,E5:E7", 3)]
        public void MergedCellsWriteReadTest(string mergedCellsRanges, int sheetIndex)
        {
            Workbook workbook = PrepareWorkbook(4, "test");
            List<Range> ranges = new List<Range>();
            if (mergedCellsRanges != null)
            {
                string[] split = mergedCellsRanges.Split(",");
                foreach (string range in split)
                {
                    ranges.Add(new Range(range));
                }
                for (int i = 0; i <= sheetIndex; i++)
                {
                    if (sheetIndex == i)
                    {
                        workbook.SetCurrentWorksheet(i);
                        foreach (Range range in ranges)
                        {
                            workbook.CurrentWorksheet.MergeCells(range);
                        }
                    }
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            if (mergedCellsRanges == null)
            {
                Assert.Empty(givenWorksheet.MergedCells);
            }
            else
            {
                foreach (Range range in ranges)
                {
                    Assert.Equal(range, givenWorksheet.MergedCells[range.ToString()]);
                }
            }
        }

        [Theory(DisplayName = "Test of the 'SelectedCells' property when writing and reading a worksheet")]
        [InlineData(null, 0)]
        [InlineData("A1:A1", 0)]
        [InlineData("A1:C1", 0)]
        [InlineData("B1:D1", 0)]
        [InlineData(null, 1)]
        [InlineData("A1:A1", 1)]
        [InlineData("A1:C1", 2)]
        [InlineData("B1:D1", 3)]
        public void SelectedCellsWriteReadTest(string selectedCellsRange, int sheetIndex)
        {
            Workbook workbook = PrepareWorkbook(4, "test");
            Range? range = null;
            if (selectedCellsRange != null)
            {
                range = new Range(selectedCellsRange);
                for (int i = 0; i <= sheetIndex; i++)
                {
                    if (sheetIndex == i)
                    {
                        workbook.SetCurrentWorksheet(i);
                        workbook.CurrentWorksheet.AddSelectedCells(range.Value);
                    }
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            if (selectedCellsRange == null)
            {
                Assert.Empty(givenWorksheet.SelectedCells);
            }
            else
            {
                Assert.Contains(range.Value, givenWorksheet.SelectedCells);
            }
        }

        [Fact(DisplayName = "Test of the 'SelectedCells' property when writing and reading a worksheet with multiple ranges of selected cells")]
        public void SelectedCellsWriteReadTest2()
        {
            Workbook workbook = PrepareWorkbook(4, "test");
            Range range1 = new Range("A1:C1");
            Range range2 = new Range("F3:I4");
            for (int i = 0; i <= 2; i++)
            {
                if (i == 2)
                {
                    workbook.SetCurrentWorksheet(i);
                    workbook.CurrentWorksheet.AddSelectedCells(range1);
                    workbook.CurrentWorksheet.AddSelectedCells(range2);
                }
            }

            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, 2);
            Assert.Contains(range1, givenWorksheet.SelectedCells);
            Assert.Contains(range2, givenWorksheet.SelectedCells);

        }

        [Fact(DisplayName = "Test of the 'SheetID'  property when writing and reading a worksheet")]
        public void SheetIDWriteReadTest()
        {
            Workbook workbook = new Workbook();
            string sheetName1 = "sheet_a";
            string sheetName2 = "sheet_b";
            string sheetName3 = "sheet_c";
            string sheetName4 = "sheet_d";
            int id1, id2, id3, id4;
            workbook.AddWorksheet(sheetName1);
            id1 = workbook.CurrentWorksheet.SheetID;
            workbook.AddWorksheet(sheetName2);
            id2 = workbook.CurrentWorksheet.SheetID;
            workbook.AddWorksheet(sheetName3);
            id3 = workbook.CurrentWorksheet.SheetID;
            workbook.AddWorksheet(sheetName4);
            id4 = workbook.CurrentWorksheet.SheetID;
            Workbook givenWorkbook = null;
            using (MemoryStream stream = new MemoryStream())
            {
                workbook.SaveAsStream(stream, true);
                stream.Position = 0;
                givenWorkbook = WorkbookReader.Load(stream);
            }
            Assert.Equal(id1, givenWorkbook.Worksheets.First(w => w.SheetName == sheetName1).SheetID);
            Assert.Equal(id2, givenWorkbook.Worksheets.First(w => w.SheetName == sheetName2).SheetID);
            Assert.Equal(id3, givenWorkbook.Worksheets.First(w => w.SheetName == sheetName3).SheetID);
            Assert.Equal(id4, givenWorkbook.Worksheets.First(w => w.SheetName == sheetName4).SheetID);
        }

        [Fact(DisplayName = "Test of the 'SheetName'  property when writing and reading a worksheet")]
        public void SheetNameWriteReadTest()
        {
            Workbook workbook = new Workbook();
            string sheetName1 = "sheet_a";
            string sheetName2 = "sheet_b";
            string sheetName3 = "sheet_c";
            string sheetName4 = "sheet_d";
            int id1, id2, id3, id4;
            workbook.AddWorksheet(sheetName1);
            id1 = workbook.CurrentWorksheet.SheetID;
            workbook.AddWorksheet(sheetName2);
            id2 = workbook.CurrentWorksheet.SheetID;
            workbook.AddWorksheet(sheetName3);
            id3 = workbook.CurrentWorksheet.SheetID;
            workbook.AddWorksheet(sheetName4);
            id4 = workbook.CurrentWorksheet.SheetID;
            Workbook givenWorkbook = null;
            using (MemoryStream stream = new MemoryStream())
            {
                workbook.SaveAsStream(stream, true);
                stream.Position = 0;
                givenWorkbook = WorkbookReader.Load(stream);
            }
            Assert.Equal(sheetName1, givenWorkbook.Worksheets.First(w => w.SheetID == id1).SheetName);
            Assert.Equal(sheetName3, givenWorkbook.Worksheets.First(w => w.SheetID == id3).SheetName);
            Assert.Equal(sheetName4, givenWorkbook.Worksheets.First(w => w.SheetID == id4).SheetName);
            Assert.Equal(sheetName2, givenWorkbook.Worksheets.First(w => w.SheetID == id2).SheetName);
        }

        [Theory(DisplayName = "Test of the 'SheetProtectionValues'  and 'UseSheetProtection' property when writing and reading a worksheet")]
        [InlineData(false, "", "", 0)]
        [InlineData(false, "AutoFilter:0,Sort:0", "", 0)]
        [InlineData(true, "", "Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "SelectLockedCells:1,SelectUnlockedCells:0", "Objects:1,Scenarios:1", 0)] // Special case: only locked cells selectable is not possible, therefore none
        [InlineData(true, "AutoFilter:0", "AutoFilter:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "PivotTables:0", "PivotTables:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "Sort:0", "Sort:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "DeleteRows:0", "DeleteRows:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "DeleteColumns:0", "DeleteColumns:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "InsertHyperlinks:0", "InsertHyperlinks:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "InsertRows:0", "InsertRows:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "InsertColumns:0", "InsertColumns:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "FormatRows:0", "FormatRows:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "FormatColumns:0", "FormatColumns:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "FormatCells:0", "FormatCells:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "Objects:0", "Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "Scenarios:0", "Objects:1,SelectLockedCells:1,SelectUnlockedCells:1", 0)]
        [InlineData(true, "SelectLockedCells:0", "Objects:1,Scenarios:1", 0)]
        [InlineData(true, "SelectUnlockedCells:0", "Objects:1,Scenarios:1,SelectLockedCells:1", 0)]
        [InlineData(false, "", "", 1)]
        [InlineData(false, "AutoFilter:0", "", 2)]
        [InlineData(true, "", "Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 3)]
        [InlineData(true, "AutoFilter:0", "AutoFilter:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 1)]
        [InlineData(true, "PivotTables:0,Sort:0", "PivotTables:0,Sort:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 2)]
        [InlineData(true, "Sort:0,DeleteColumns:0,FormatCells:0", "Sort:0,DeleteColumns:0,FormatCells:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 3)]
        [InlineData(true, "DeleteRows:0,FormatCells:0", "DeleteRows:0,FormatCells:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 1)]
        [InlineData(true, "DeleteColumns:0,FormatColumns:0,FormatRows:0", "DeleteColumns:0,FormatColumns:0,FormatRows:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 2)]
        [InlineData(true, "InsertHyperlinks:0,FormatCells:0", "InsertHyperlinks:0,FormatCells:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 3)]
        [InlineData(true, "InsertRows:0,FormatRows:0", "InsertRows:0,FormatRows:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 1)]
        [InlineData(true, "InsertColumns:0,FormatColumns:0", "InsertColumns:0,FormatColumns:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 2)]
        [InlineData(true, "FormatRows:0,FormatColumns:0", "FormatRows:0,FormatColumns:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 3)]
        [InlineData(true, "FormatColumns:0,FormatCells:0", "FormatColumns:0,FormatCells:0,Objects:1,Scenarios:1,SelectLockedCells:1,SelectUnlockedCells:1", 1)]

        public void SheetProtectionWriteReadTest(bool useSheetProtection, string givenProtectionValues, string expectedProtectionValues, int sheetIndex)
        {
            Dictionary<Worksheet.SheetProtectionValue, bool> expectedProtection = PrepareSheetProtectionValues(expectedProtectionValues);
            Dictionary<Worksheet.SheetProtectionValue, bool> givenProtection = PrepareSheetProtectionValues(givenProtectionValues);
            Workbook workbook = PrepareWorkbook(4, "test");
            for (int i = 0; i <= sheetIndex; i++)
            {
                if (sheetIndex == i)
                {
                    workbook.SetCurrentWorksheet(i);
                    foreach (KeyValuePair<Worksheet.SheetProtectionValue, bool> item in givenProtection)
                    {
                        workbook.CurrentWorksheet.AddAllowedActionOnSheetProtection(item.Key);
                    }
                    // adding values will enable sheet protection in any case, can be deactivated afterwards
                    workbook.CurrentWorksheet.UseSheetProtection = useSheetProtection;
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            Assert.Equal(expectedProtection.Count, givenWorksheet.SheetProtectionValues.Count);
            Assert.Equal(useSheetProtection, givenWorksheet.UseSheetProtection);
            foreach (KeyValuePair<Worksheet.SheetProtectionValue, bool> item in expectedProtection)
            {
                if (item.Value)
                {
                    Assert.Contains(item.Key, givenWorksheet.SheetProtectionValues);
                }
            }
        }

        [Fact(DisplayName = "Test of the 'SheetProtectionValues' when setting selectLockedCells alone (causes auto-fix)")]
        public void SheetProtectionWriteReadTest2()
        {
            int sheetIndex = 0;
            Workbook workbook = PrepareWorkbook(4, "test");
            for (int i = 0; i <= sheetIndex; i++)
            {
                if (sheetIndex == i)
                {
                    workbook.SetCurrentWorksheet(i);
                    workbook.CurrentWorksheet.AddAllowedActionOnSheetProtection(Worksheet.SheetProtectionValue.SelectUnlockedCells);
                    workbook.CurrentWorksheet.AddAllowedActionOnSheetProtection(Worksheet.SheetProtectionValue.SelectLockedCells);
                    // Override default (technically invalid)
                    workbook.CurrentWorksheet.RemoveAllowedActionOnSheetProtection(Worksheet.SheetProtectionValue.SelectUnlockedCells);
                    workbook.CurrentWorksheet.UseSheetProtection = true;
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            Assert.Equal(2, givenWorksheet.SheetProtectionValues.Count);
            Assert.True(givenWorksheet.UseSheetProtection);
            Assert.Contains(Worksheet.SheetProtectionValue.Objects, givenWorksheet.SheetProtectionValues);
            Assert.Contains(Worksheet.SheetProtectionValue.Scenarios, givenWorksheet.SheetProtectionValues);
            Assert.DoesNotContain(Worksheet.SheetProtectionValue.SelectLockedCells, givenWorksheet.SheetProtectionValues);
            Assert.DoesNotContain(Worksheet.SheetProtectionValue.SelectUnlockedCells, givenWorksheet.SheetProtectionValues);
        }

        [Theory(DisplayName = "Test of the 'SheetProtectionPasswordHash' property when writing and reading a worksheet")]
        [InlineData("x", 0)]
        [InlineData("@test-1,23", 0)]
        [InlineData("", 0)]
        [InlineData(null, 0)]
        [InlineData("x", 1)]
        [InlineData("@test-1,23", 2)]
        [InlineData("", 3)]
        [InlineData(null, 4)]
        public void SheetProtectionPasswordHashWriteReadTest(string givenPassword, int sheetIndex)
        {
            string hash = null;
            Workbook workbook = PrepareWorkbook(5, "test");
            for (int i = 0; i <= sheetIndex; i++)
            {
                if (sheetIndex == i)
                {
                    workbook.SetCurrentWorksheet(i);
                    workbook.CurrentWorksheet.AddAllowedActionOnSheetProtection(Worksheet.SheetProtectionValue.DeleteRows);
                    workbook.CurrentWorksheet.SetSheetProtectionPassword(givenPassword);
                    hash = workbook.CurrentWorksheet.SheetProtectionPassword.PasswordHash;
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            Assert.Equal(hash, givenWorksheet.SheetProtectionPassword.PasswordHash);
        }

        [Theory(DisplayName = "Test of the 'Hidden' property when writing and reading a worksheet")]
        [InlineData(false, 0)]
        [InlineData(true, 0)]
        [InlineData(false, 1)]
        [InlineData(true, 1)]
        [InlineData(false, 2)]
        [InlineData(true, 2)]
        public void HiddenWriteReadTest(bool hidden, int sheetIndex)
        {
            Workbook workbook = PrepareWorkbook(4, "test");
            for (int i = 0; i <= sheetIndex; i++)
            {
                if (i == 0 && i == sheetIndex)
                {
                    // Prevents setting selected worksheet as hidden
                    workbook.SetSelectedWorksheet(1);
                }
                if (sheetIndex == i)
                {
                    workbook.SetCurrentWorksheet(i);
                    workbook.CurrentWorksheet.Hidden = hidden;
                }
            }
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, sheetIndex);
            Assert.Equal(hidden, givenWorksheet.Hidden);
        }

        [Fact(DisplayName = "Test of the replacement of the CellXF style part, applied on merged cells, when saving a workbook")]
        public void MixedCellsCellXfTest()
        {
            Workbook workbook = new Workbook("Sheet1");
            Style xfStyle = new Style();
            xfStyle.CurrentCellXf.Alignment = TextBreakValue.ShrinkToFit;
            Style style = BasicStyles.Bold.Append(xfStyle);
            workbook.CurrentWorksheet.AddCell("", "A1", style);
            workbook.CurrentWorksheet.AddCell("B", "A2", style);
            workbook.CurrentWorksheet.AddCell("", "A3", style);
            workbook.CurrentWorksheet.MergeCells(new Range("A1:A3"));
            Assert.False(workbook.CurrentWorksheet.Cells["A1"].CellStyle.CurrentCellXf.ForceApplyAlignment);
            Assert.False(workbook.CurrentWorksheet.Cells["A2"].CellStyle.CurrentCellXf.ForceApplyAlignment);
            Assert.False(workbook.CurrentWorksheet.Cells["A3"].CellStyle.CurrentCellXf.ForceApplyAlignment);
            Worksheet givenWorksheet = WriteAndReadWorksheet(workbook, 0);
            Assert.True(givenWorksheet.Cells["A1"].CellStyle.CurrentCellXf.ForceApplyAlignment);
            Assert.Equal(TextBreakValue.ShrinkToFit, givenWorksheet.Cells["A1"].CellStyle.CurrentCellXf.Alignment);
            Assert.True(givenWorksheet.Cells["A2"].CellStyle.CurrentCellXf.ForceApplyAlignment);
            Assert.Equal(TextBreakValue.ShrinkToFit, givenWorksheet.Cells["A2"].CellStyle.CurrentCellXf.Alignment);
            Assert.True(givenWorksheet.Cells["A3"].CellStyle.CurrentCellXf.ForceApplyAlignment);
            Assert.Equal(TextBreakValue.ShrinkToFit, givenWorksheet.Cells["A3"].CellStyle.CurrentCellXf.Alignment);
        }

        [Fact(DisplayName = "Test of the correct reading order of worksheets if the worksheets were manually reordered in Excel (WS1 is on pos 2 and WS2 is on pos 1")]
        public void ReadSwappedWorksheetsTest()
        {
            // The file has two worksheets: "Table 2" at index 0 and "Table 1" as index 1
            Stream stream = TestUtils.GetResource("swapped_worksheets.xlsx");
            Workbook workbook = WorkbookReader.Load(stream);
            Assert.Equal("Table 2", workbook.Worksheets[0].SheetName);
            Assert.Equal("Table 1", workbook.Worksheets[1].SheetName);
            Assert.Equal(2, workbook.Worksheets.Count);
        }

        [Fact(DisplayName = "Test of the RemoveMergedCells function after resolution of merged cells (on save)")]
        public void RemoveMergedCellsTest2()
        {
            Workbook workbook = new Workbook(true);
            Worksheet worksheet = workbook.CurrentWorksheet;
            worksheet.AddCell("test", "B2");
            worksheet.AddCell(22, "B3");
            worksheet.MergeCells("B1:B4");
            Assert.True(worksheet.MergedCells.ContainsKey("B1:B4"));
            workbook.SaveAsStream(new MemoryStream()); // Dummy call to invoke recalculation
            worksheet.RemoveMergedCells("B1:B4");
            Assert.Empty(worksheet.MergedCells);
            Assert.False(BasicStyles.MergeCellStyle.Equals(worksheet.Cells["B2"].CellStyle));
            Assert.False(BasicStyles.MergeCellStyle.Equals(worksheet.Cells["B3"].CellStyle));
            Assert.Equal("test", worksheet.Cells["B2"].Value);
            Assert.Equal(22, worksheet.Cells["B3"].Value);
        }

        private static Dictionary<Worksheet.SheetProtectionValue, bool> PrepareSheetProtectionValues(string tokenString)
        {
            Dictionary<Worksheet.SheetProtectionValue, bool> dictionary = new Dictionary<Worksheet.SheetProtectionValue, bool>();
            string[] tokens = tokenString.Split(",");
            foreach (string token in tokens)
            {
                if (token == "")
                {
                    continue;
                }
                string[] subTokens = token.Split(":");
                Worksheet.SheetProtectionValue value = (Worksheet.SheetProtectionValue)Enum.Parse(typeof(Worksheet.SheetProtectionValue), subTokens[0]);
                if (subTokens[1] == "1")
                {
                    dictionary.Add(value, true);
                }
                else
                {
                    dictionary.Add(value, false);
                }
            }
            return dictionary;
        }

        private static Workbook PrepareWorkbook(int numberOfWorksheets, object a1Data)
        {
            Workbook workbook = new Workbook();
            for (int i = 0; i < numberOfWorksheets; i++)
            {
                workbook.AddWorksheet("worksheet" + (i + 1).ToString());
                workbook.CurrentWorksheet.AddCell(a1Data, "A1");
            }
            return workbook;
        }

        private static Worksheet WriteAndReadWorksheet(Workbook workbook, int worksheetIndex)
        {
            using (MemoryStream stream = new MemoryStream())
            {
                workbook.SaveAsStream(stream, true);
                stream.Position = 0;
                Workbook readWorkbook = WorkbookReader.Load(stream);
                return readWorkbook.Worksheets[worksheetIndex];
            }
        }

    }
}
