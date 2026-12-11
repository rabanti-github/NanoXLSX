using System;
using System.Collections.Generic;
using System.Linq;
using NanoXLSX.Exceptions;
using NanoXLSX.Styles;
using NanoXLSX.Test.Core.Cells.Types;
using NanoXLSX.Test.Core.Utils;
using Xunit;
using static NanoXLSX.Cell;
using static NanoXLSX.Styles.CellXf;

namespace NanoXLSX.Test.Core.CellTest
{
    // Ensure that these tests are executed sequentially, since static repository methods may be called 
    [Collection(nameof(SequentialCollection))]
    public class CellTest
    {
        private Cell cell;
        private Type cellType;
        private object cellValue;
        private Address cellAddress;
        private CellTypeUtils utils;


        public CellTest()
        {

            this.utils = new CellTypeUtils();
            this.cellType = typeof(string);
            this.cellValue = "value";
            this.cellAddress = this.utils.CellAddress;
            this.cell = this.utils.CreateVariantCell(this.cellValue as string, this.cellAddress, BasicStyles.BoldItalic);
        }


        [Fact(DisplayName = "Test of the default constructor")]
        public void CellConstructorTest()
        {
            Cell cell = new Cell();
            Assert.Equal(CellType.Default, cell.DataType);
            Assert.Null(cell.Value);
            Assert.Null(cell.CellStyle);
            Assert.Equal("A1", cell.CellAddress); // The address comes from initial row and column of 0
        }

        [Theory(DisplayName = "Test of the constructor with value and type")]
        [InlineData("string", "string", CellType.String, CellType.String)]
        [InlineData(true, true, CellType.Bool, CellType.Bool)]
        [InlineData(false, false, CellType.Bool, CellType.Bool)]
        [InlineData(22, 22, CellType.Number, CellType.Number)]
        [InlineData(22.1f, 22.1f, CellType.Number, CellType.Number)]
        [InlineData("=B1", "=B1", CellType.Formula, CellType.Formula)]
        [InlineData("", "", CellType.Default, CellType.String)]
        [InlineData(null, null, CellType.Default, CellType.Empty)]
        [InlineData("", null, CellType.Empty, CellType.Empty)]
        [InlineData(11, null, CellType.Empty, CellType.Empty)]
        public void CellConstructorTest2(object givenValue, object expectedValue, CellType givenType, CellType expectedType)
        {
            Cell cell = new Cell(givenValue, givenType);
            Assert.Equal(expectedType, cell.DataType);
            Assert.Equal(expectedValue, cell.Value);
            Assert.Null(cell.CellStyle);
            Assert.Equal("A1", cell.CellAddress); // The address comes from initial row and column of 0
        }

        [Fact(DisplayName = "Test of the constructor with value and type with a date as value")]
        public void CellConstructorTest2b()
        {
            DateTime date = DateTime.Now;
            Cell cell = new Cell(date, CellType.Default);
            Assert.Equal(CellType.Date, cell.DataType);
            Assert.Equal(date, cell.Value);
            Assert.NotNull(cell.CellStyle);
            Assert.True(BasicStyles.DateFormat.Equals(cell.CellStyle));
        }

        [Theory(DisplayName = "Test of the constructor with value, type and address string")]
        [InlineData("string", "string", CellType.String, CellType.String, "C$7", "C$7")]
        [InlineData(true, true, CellType.Bool, CellType.Bool, "D100", "D100")]
        [InlineData(false, false, CellType.Bool, CellType.Bool, "$A$2", "$A$2")]
        [InlineData(22, 22, CellType.Number, CellType.Number, "$B5", "$B5")]
        [InlineData(22.1f, 22.1f, CellType.Number, CellType.Number, "AA10", "AA10")]
        [InlineData("=B1", "=B1", CellType.Formula, CellType.Formula, "$A$15", "$A$15")]
        [InlineData("", "", CellType.Default, CellType.String, "r1", "R1")]
        [InlineData(null, null, CellType.Default, CellType.Empty, "$ab$999", "$AB$999")]
        [InlineData("", null, CellType.Empty, CellType.Empty, "c$90000", "C$90000")]
        [InlineData(11, null, CellType.Empty, CellType.Empty, "a17", "A17")]
        public void CellConstructorTest3(object givenValue, object expectedValue, CellType givenType, CellType expectedType, string givenAddress, string expectedAddress)
        {
            Cell cell = new Cell(givenValue, givenType, givenAddress);
            Assert.Equal(expectedType, cell.DataType);
            Assert.Equal(expectedValue, cell.Value);
            Assert.Null(cell.CellStyle);
            Assert.Equal(expectedAddress, cell.CellAddress);
        }

        [Theory(DisplayName = "Test of the constructor with value, type and address object or row and column")]
        [InlineData("string", "string", CellType.String, CellType.String, 2, 6, "C7")]
        [InlineData(true, true, CellType.Bool, CellType.Bool, 3, 99, "D100")]
        [InlineData(false, false, CellType.Bool, CellType.Bool, 0, 1, "A2")]
        [InlineData(22, 22, CellType.Number, CellType.Number, 1, 4, "B5")]
        [InlineData(22.1f, 22.1f, CellType.Number, CellType.Number, 26, 9, "AA10")]
        [InlineData("=B1", "=B1", CellType.Formula, CellType.Formula, 0, 14, "A15")]
        [InlineData("", "", CellType.Default, CellType.String, 17, 0, "R1")]
        [InlineData(null, null, CellType.Default, CellType.Empty, 27, 998, "AB999")]
        [InlineData("", null, CellType.Empty, CellType.Empty, 2, 89999, "C90000")]
        [InlineData(11, null, CellType.Empty, CellType.Empty, 0, 16, "A17")]
        public void CellConstructorTest4(object givenValue, object expectedValue, CellType givenType, CellType expectedType, int givenColumn, int givenRow, string expectedAddress)
        {
            Address address = new Address(givenColumn, givenRow);
            Cell cell = new Cell(givenValue, givenType, address);
            Cell cell2 = new Cell(givenValue, givenType, givenColumn, givenRow);
            Assert.Equal(expectedType, cell.DataType);
            Assert.Equal(expectedValue, cell.Value);
            Assert.Null(cell.CellStyle);
            Assert.Equal(expectedAddress, cell.CellAddress);
            Assert.Equal(expectedType, cell2.DataType);
            Assert.Equal(expectedValue, cell2.Value);
            Assert.Null(cell2.CellStyle);
            Assert.Equal(expectedAddress, cell2.CellAddress);
        }

        [Theory(DisplayName = "Test of the set function of the CellAdrdess property")]
        [InlineData("A1", 0, 0, AddressType.Default)]
        [InlineData("J100", 9, 99, AddressType.Default)]
        [InlineData("$B2", 1, 1, AddressType.FixedColumn)]
        [InlineData("B$2", 1, 1, AddressType.FixedRow)]
        [InlineData("$B$2", 1, 1, AddressType.FixedRowAndColumn)]
        public void SetAddressStringPropertyTest(string givenAddress, int expectedColumn, int expectedRow, Cell.AddressType expectedType)
        {
            this.cell.CellAddress = givenAddress;
            Assert.Equal(this.cell.CellAddress2.Column, expectedColumn);
            Assert.Equal(this.cell.CellAddress2.Row, expectedRow);
            Assert.Equal(this.cell.CellAddress2.Type, expectedType);
        }

        [Theory(DisplayName = "Test of the get function of the CellAddressString property")]
        [InlineData(0, 0, AddressType.Default, "A1")]
        [InlineData(9, 99, AddressType.Default, "J100")]
        [InlineData(1, 1, AddressType.FixedColumn, "$B2")]
        [InlineData(1, 1, AddressType.FixedRow, "B$2")]
        [InlineData(1, 1, AddressType.FixedRowAndColumn, "$B$2")]
        public void GetAddressStringPropertyTest(int givenColumn, int givenRow, Cell.AddressType givenTyp, string expectedAddress)
        {
            this.cell.CellAddressType = givenTyp;
            this.cell.ColumnNumber = givenColumn;
            this.cell.RowNumber = givenRow;
            Assert.Equal(this.cell.CellAddress, expectedAddress);
        }

        [Theory(DisplayName = "Test of the set function of the CellAddress property, as well as get functions of columnNumber, RowNumber and AddressType")]
        [InlineData("A1", 0, 0, AddressType.Default)]
        [InlineData("XFD1048576", 16383, 1048575, AddressType.Default)]
        [InlineData("$B2", 1, 1, AddressType.FixedColumn)]
        [InlineData("B$2", 1, 1, AddressType.FixedRow)]
        [InlineData("$B$2", 1, 1, AddressType.FixedRowAndColumn)]
        public void SetAddressPropertyTest(string givenAddress, int expectedColumn, int expectedRow, Cell.AddressType expectedType)
        {
            Address given = new Address(givenAddress);
            this.cell.CellAddress2 = given;
            Assert.Equal(this.cell.ColumnNumber, expectedColumn);
            Assert.Equal(this.cell.RowNumber, expectedRow);
            Assert.Equal(this.cell.CellAddressType, expectedType);
        }

        [Theory(DisplayName = "Test of the get function of the CellAddress property, as well as set functions of columnNumber, RowNumber and AddressType")]
        [InlineData(0, 0, AddressType.Default, "A1")]
        [InlineData(16383, 1048575, AddressType.Default, "XFD1048576")]
        [InlineData(1, 1, AddressType.FixedColumn, "$B2")]
        [InlineData(1, 1, AddressType.FixedRow, "B$2")]
        [InlineData(1, 1, AddressType.FixedRowAndColumn, "$B$2")]
        public void GetAddressPropertyTest(int givenColumn, int givenRow, Cell.AddressType givenTyp, string expectedAddress)
        {
            this.cell.ColumnNumber = givenColumn;
            this.cell.RowNumber = givenRow;
            this.cell.CellAddressType = givenTyp;
            Address expected = new Address(expectedAddress);
            Assert.Equal(this.cell.CellAddress2, expected);
        }

        [Fact(DisplayName = "Test of the get function of the Style property")]
        public void CellStyleTest()
        {
            DateTime givenDate = new DateTime(2020, 11, 1, 12, 30, 22);
            Cell cell = utils.CreateVariantCell<DateTime>(givenDate, this.cellAddress);
            Style expectedStyle = BasicStyles.DateFormat;
            Assert.True(expectedStyle.Equals(cell.CellStyle)); // Note: Assert.Equals fails here because of object reference comparison 
        }

        [Fact(DisplayName = "Test of the get function of the Style property, when no style was assigned")]
        public void CellStyleTest2()
        {
            Cell cell = new Cell(42, CellType.Number, this.cellAddress);
            Assert.Null(cell.CellStyle);
        }

        [Fact(DisplayName = "Test of the set function of the Style property")]
        public void CellStyleTest3()
        {
            Cell cell = utils.CreateVariantCell<int>(42, this.cellAddress);
            Assert.Null(cell.CellStyle);
            Style style = BasicStyles.BoldItalic;
            Style returnedStyle = cell.SetStyle(style);
            Assert.NotNull(cell.CellStyle);
            // Note: Assert.Equals fails here because of object reference comparison 
            Assert.True(style.Equals(cell.CellStyle));
            Assert.True(style.Equals(returnedStyle));
            Assert.NotEmpty(StyleRepository.Instance.Styles);
        }

        [Fact(DisplayName = "Test of the obsolete set function of the Style property")]
        public void CellSetStyleObsoleteTest()
        {
            Cell cell = utils.CreateVariantCell<int>(42, this.cellAddress);
            int styleCount = StyleRepository.Instance.Styles.Count;
            Style style = BasicStyles.BoldItalic;
            cell.SetStyle(style, true);
            Assert.Equal(styleCount, StyleRepository.Instance.Styles.Count);
        }

        [Fact(DisplayName = "Test of the set function of the Style property where the style repository is unmanaged")]
        public void CellStyleTest3b()
        {
            Cell cell = utils.CreateVariantCell<int>(42, this.cellAddress);
            Assert.Null(cell.CellStyle);
            StyleRepository.Instance.FlushStyles();
            Assert.Empty(StyleRepository.Instance.Styles);
            Style style = BasicStyles.BoldItalic;
            cell.SetStyleInternal(style, true);
            // Note: Assert.Equals fails here because of object reference comparison 
            Assert.True(style.Equals(cell.CellStyle));
            Assert.Empty(StyleRepository.Instance.Styles);
        }

        [Fact(DisplayName = "Test of the failing set function of the Style property, when the style is null")]
        public void CellStyleFailTest()
        {
            Cell intCell = new Cell(42, CellType.Number, this.cellAddress);
            Style style = null;
            Exception ex = Assert.Throws<StyleException>(() => intCell.SetStyle(style));
            Assert.Equal(typeof(StyleException), ex.GetType());
        }

        [Theory(DisplayName = "Test of the set function of the Value property on changing the data type of the cell")]
        [InlineData(0, Cell.CellType.Number, "test", CellType.String)]
        [InlineData(true, Cell.CellType.Bool, 1, CellType.Number)]
        [InlineData(22.5f, Cell.CellType.Number, 22, CellType.Number)]
        [InlineData("True", Cell.CellType.String, true, CellType.Bool)]
        [InlineData(null, Cell.CellType.Empty, 22, CellType.Number)]
        [InlineData("test", Cell.CellType.String, null, CellType.Empty)]
        public void SetValuePropertyTest(object initialValue, Cell.CellType initialType, object givenValue, Cell.CellType expectedType)
        {
            Cell cell2 = new Cell(initialValue, initialType);
            Assert.Equal(cell2.DataType, initialType);
            cell2.Value = givenValue;
            Assert.Equal(expectedType, cell2.DataType);
        }


        [Fact(DisplayName = "Test of the RemoveStyle method")]
        public void RemoveStyleTest()
        {
            Style style = BasicStyles.Bold;
            Cell floatCell = utils.CreateVariantCell<float>(11.11f, this.cellAddress, style);
            Assert.True(style.Equals(floatCell.CellStyle)); // Note: Assert.Equals fails here because of object reference comparison 
            floatCell.RemoveStyle();
            Assert.Null(floatCell.CellStyle);

        }

        [Theory(DisplayName = "Test of the CompareTo method (simplified use cases)")]
        [InlineData("A1", "A1", 0)]
        [InlineData("A1", "A2", -1)]
        [InlineData("A1", "B1", -1)]
        [InlineData("A2", "A1", 1)]
        [InlineData("B1", "A1", 1)]
        [InlineData("A1", null, -1)]
        public void CompareToTest(string cell1Address, string cell2Address, int expectedResult)
        {
            Cell cell1 = new Cell("Test", CellType.Default, cell1Address);
            Cell cell2 = null;
            if (cell2Address != null)
            {
                cell2 = new Cell("Test", CellType.Default, cell2Address);
            }
            Assert.Equal(expectedResult, cell1.CompareTo(cell2));
        }

        [Fact(DisplayName = "Test of the Equals method (simplified use cases)")]
        public void EqualsTest()
        {
            TestUtils.AssertEquals<object>(null, null, "Data", this.cellAddress);
            TestUtils.AssertEquals<int>(27, 27, 28, this.cellAddress);
            TestUtils.AssertEquals<float>(0.27778f, 0.27778f, 0.27777f, this.cellAddress);
            TestUtils.AssertEquals<string>("ABC", "ABC", "abc", this.cellAddress);
            TestUtils.AssertEquals<string>("", "", " ", this.cellAddress);
            TestUtils.AssertEquals<bool>(true, true, false, this.cellAddress);
            TestUtils.AssertEquals<bool>(false, false, true, this.cellAddress);
            TestUtils.AssertEquals<DateTime>(new DateTime(2020, 10, 9, 8, 7, 6), new DateTime(2020, 10, 9, 8, 7, 6), new DateTime(2020, 10, 9, 8, 7, 5), this.cellAddress);
        }

        [Fact(DisplayName = "Test of the Equals method on a formula cell")]
        public void EqualsFormulaTest()
        {
            Cell cell1 = new Cell("expression", Cell.CellType.Formula, 1, 1);
            cell1.Formula = new FormulaData("expression");
            Cell cell2 = new Cell("expression", Cell.CellType.Formula, 1, 1);
            cell2.Formula = new FormulaData("expression");
            Cell cell3 = new Cell("expression2", Cell.CellType.Formula, 1, 1);
            cell3.Formula = new FormulaData("expression2");
            Assert.True(cell1.Equals(cell2));
            Assert.False(cell1.Equals(cell3));
        }

        [Fact(DisplayName = "Test failing of the Equals method, when other cell is null (simplified use cases)")]
        public void EqualsFailTest()
        {
            Cell cell1 = utils.CreateVariantCell<string>("test", this.cellAddress, BasicStyles.BoldItalic);
            Cell cell2 = null;
            Assert.False(cell1.Equals(cell2));
        }

        [Fact(DisplayName = "Test failing of the Equals method, when the address of the other cell is different (simplified use cases)")]
        public void EqualsFailTest2()
        {
            Cell cell1 = utils.CreateVariantCell<string>("test", this.cellAddress, BasicStyles.BoldItalic);
            Cell cell2 = utils.CreateVariantCell<string>("test", new Address(99, 99), BasicStyles.BoldItalic);
            Assert.False(cell1.Equals(cell2));
        }

        [Fact(DisplayName = "Test failing of the Equals method, when the style of the other cell is different (simplified use cases)")]
        public void EqualsFailTest3()
        {
            Cell cell1 = utils.CreateVariantCell<string>("test", this.cellAddress, BasicStyles.BoldItalic);
            Cell cell2 = utils.CreateVariantCell<string>("test", this.cellAddress, BasicStyles.Italic);
            Assert.False(cell1.Equals(cell2));
        }

        [Fact(DisplayName = "Test of the Equals method, when two identical cells occur in different workbooks and worksheets (simplified use cases)")]
        public void EqualsFailTest4()
        {
            Workbook workbook1 = new Workbook(true);
            Workbook workbook2 = new Workbook(true);
            Cell cell1 = utils.CreateVariantCell<string>("test", this.cellAddress, BasicStyles.BoldItalic);
            workbook1.CurrentWorksheet.AddCell(cell1, this.cellAddress.GetAddress());
            Cell cell2 = utils.CreateVariantCell<string>("test", this.cellAddress, BasicStyles.BoldItalic);
            workbook2.CurrentWorksheet.AddCell(cell2, this.cellAddress.GetAddress());
            Cell cell3 = utils.CreateVariantCell<string>("test", this.cellAddress, BasicStyles.BoldItalic);
            workbook2.AddWorksheet("2nd");
            workbook2.Worksheets[1].AddCell(cell3, this.cellAddress.GetAddress());
            Assert.True(cell1.Equals(cell2));
            Assert.True(cell2.Equals(cell3));
        }

        [Theory(DisplayName = "Test of the CompareTo method (simplified use cases)")]
        [InlineData("string", CellType.Number, CellType.String)]
        [InlineData(12, CellType.String, CellType.Number)]
        [InlineData(-12.12d, CellType.String, CellType.Number)]
        [InlineData(true, CellType.String, CellType.Bool)]
        [InlineData(false, CellType.String, CellType.Bool)]
        [InlineData("=A2", CellType.Formula, CellType.Formula)]
        [InlineData(null, CellType.String, CellType.Empty)]
        [InlineData("Actually not empty", CellType.Empty, CellType.Empty)]
        [InlineData("string", CellType.Default, CellType.String)]
        [InlineData(0, CellType.Default, CellType.Number)]
        [InlineData(-12.12f, CellType.Default, CellType.Number)]
        [InlineData(true, CellType.Default, CellType.Bool)]
        [InlineData(false, CellType.Default, CellType.Bool)]
        [InlineData("=A2", CellType.Default, CellType.String)]
        [InlineData("", CellType.Default, CellType.String)]
        [InlineData(null, CellType.Default, CellType.Empty)]
        public void ResolveCellTypeTest(object givenValue, CellType givenCellType, CellType expectedCellType)
        {
            Cell cell = new Cell(givenValue, givenCellType, this.cellAddress);
            cell.ResolveCellType();
            Assert.Equal(expectedCellType, cell.DataType);
        }

        [Fact(DisplayName = "Test of the CompareTo method for dates and times")]
        public void ResolveCellTypeTest2()
        {
            Cell dateCell = new Cell(DateTime.Now, CellType.Number, this.cellAddress);
            dateCell.ResolveCellType();
            Assert.Equal(CellType.Date, dateCell.DataType);
            dateCell = new Cell(DateTime.Now, CellType.Default, this.cellAddress);
            dateCell.ResolveCellType();
            Assert.Equal(CellType.Date, dateCell.DataType);
            Cell timeCell = new Cell(TimeSpan.FromMinutes(60), CellType.Number, this.cellAddress);
            timeCell.ResolveCellType();
            Assert.Equal(CellType.Time, timeCell.DataType);
            timeCell = new Cell(TimeSpan.FromMinutes(60), CellType.Default, this.cellAddress);
            dateCell.ResolveCellType();
            Assert.Equal(CellType.Time, timeCell.DataType);
        }

        [Theory(DisplayName = "Test of the SetCellLockedState method")]
        [InlineData(true, true)]
        [InlineData(true, false)]
        [InlineData(false, true)]
        [InlineData(false, false)]
        public void SetCellLockedStateTest(bool isLocked, bool isHidden)
        {
            Cell cell = utils.CreateVariantCell<string>("test", this.cellAddress);
            cell.SetCellLockedState(isLocked, isHidden);
            Assert.Equal(isLocked, cell.CellStyle.CurrentCellXf.Locked);
            Assert.Equal(isHidden, cell.CellStyle.CurrentCellXf.Hidden);
        }

        [Theory(DisplayName = "Test of the SetCellLockedState method when a cell style already exists")]
        [InlineData(true, true)]
        [InlineData(true, false)]
        [InlineData(false, true)]
        [InlineData(false, false)]
        public void SetCellLockedStateTest2(bool isLocked, bool isHidden)
        {
            Style style = new Style();
            style.CurrentFont.Italic = true;
            style.CurrentCellXf.HorizontalAlign = HorizontalAlignValue.Justify;
            Cell cell = utils.CreateVariantCell<string>("test", this.cellAddress, style);
            cell.SetCellLockedState(isLocked, isHidden);
            Assert.Equal(isLocked, cell.CellStyle.CurrentCellXf.Locked);
            Assert.Equal(isHidden, cell.CellStyle.CurrentCellXf.Hidden);
            Assert.True(cell.CellStyle.CurrentFont.Italic);
            Assert.Equal(HorizontalAlignValue.Justify, cell.CellStyle.CurrentCellXf.HorizontalAlign);
        }

        [Theory(DisplayName = "Test of the GetCellRange method with string as range")]
        [InlineData("A1:A1", "A1")]
        [InlineData("A1:A4", "A1,A2,A3,A4")]
        [InlineData("A1:B3", "A1,A2,A3,B1,B2,B3")]
        [InlineData("B3:A2", "A2,A3,B2,B3")]
        public void GetCellRangeTest(string range, string expectedAddresses)
        {
            List<Address> addresses = Cell.GetCellRange(range).ToList();
            TestUtils.AssertCellRange(expectedAddresses, addresses);
        }

        [Theory(DisplayName = "Test of the GetCellRange method with start and end address objects or strings as range")]
        [InlineData("A1", "A1", "A1")]
        [InlineData("A1", "A4", "A1,A2,A3,A4")]
        [InlineData("A1", "B3", "A1,A2,A3,B1,B2,B3")]
        [InlineData("B3", "A2", "A2,A3,B2,B3")]
        public void GetCellRangeTest2(string startAddress, string endAddress, string expectedAddresses)
        {
            Address start = new Address(startAddress);
            Address end = new Address(endAddress);
            List<Address> addresses = Cell.GetCellRange(startAddress, endAddress).ToList();
            TestUtils.AssertCellRange(expectedAddresses, addresses);
            addresses = Cell.GetCellRange(start, end).ToList();
            TestUtils.AssertCellRange(expectedAddresses, addresses);
        }

        [Theory(DisplayName = "Test of the GetCellRange method with start/end row and column numbers as range")]
        [InlineData(0, 0, 0, 0, "A1")]
        [InlineData(0, 0, 0, 3, "A1,A2,A3,A4")]
        [InlineData(0, 0, 1, 2, "A1,A2,A3,B1,B2,B3")]
        [InlineData(1, 2, 0, 1, "A2,A3,B2,B3")]
        public void GetCellRangeTest3(int startColumn, int startRow, int endColumn, int endRow, string expectedAddresses)
        {
            List<Address> addresses = Cell.GetCellRange(startColumn, startRow, endColumn, endRow).ToList();
            TestUtils.AssertCellRange(expectedAddresses, addresses);
        }

        [Theory(DisplayName = "Test of the ResolveCellAddress method")]
        [InlineData(0, 0, AddressType.Default, "A1")]
        [InlineData(0, 0, AddressType.FixedColumn, "$A1")]
        [InlineData(0, 0, AddressType.FixedRow, "A$1")]
        [InlineData(0, 0, AddressType.FixedRowAndColumn, "$A$1")]
        [InlineData(5, 99, AddressType.Default, "F100")]
        [InlineData(5, 99, AddressType.FixedColumn, "$F100")]
        [InlineData(5, 99, AddressType.FixedRow, "F$100")]
        [InlineData(5, 99, AddressType.FixedRowAndColumn, "$F$100")]
        [InlineData(16383, 1048575, AddressType.Default, "XFD1048576")]
        [InlineData(16383, 1048575, AddressType.FixedColumn, "$XFD1048576")]
        [InlineData(16383, 1048575, AddressType.FixedRow, "XFD$1048576")]
        [InlineData(16383, 1048575, AddressType.FixedRowAndColumn, "$XFD$1048576")]
        public void ResolveCellAddressTest(int column, int row, AddressType type, string expectedAddress)
        {
            string address = Cell.ResolveCellAddress(column, row, type);
            Assert.Equal(expectedAddress, address);
        }

        [Theory(DisplayName = "Test of the  ResolveCellCoordinate method with string as parameter")]
        [InlineData("A1", 0, 0, AddressType.Default)]
        [InlineData("$A1", 0, 0, AddressType.FixedColumn)]
        [InlineData("A$1", 0, 0, AddressType.FixedRow)]
        [InlineData("$A$1", 0, 0, AddressType.FixedRowAndColumn)]
        [InlineData("F100", 5, 99, AddressType.Default)]
        [InlineData("$F100", 5, 99, AddressType.FixedColumn)]
        [InlineData("F$100", 5, 99, AddressType.FixedRow)]
        [InlineData("$F$100", 5, 99, AddressType.FixedRowAndColumn)]
        [InlineData("XFD1048576", 16383, 1048575, AddressType.Default)]
        [InlineData("$XFD1048576", 16383, 1048575, AddressType.FixedColumn)]
        [InlineData("XFD$1048576", 16383, 1048575, AddressType.FixedRow)]
        [InlineData("$XFD$1048576", 16383, 1048575, AddressType.FixedRowAndColumn)]
        public void ResolveCellCoordinateTest(string addressString, int expectedColumn, int expectedRow, AddressType expectedType)
        {
            Address address = Cell.ResolveCellCoordinate(addressString);
            Assert.Equal(expectedColumn, address.Column);
            Assert.Equal(expectedRow, address.Row);
            Assert.Equal(expectedType, address.Type);
        }

        [Theory(DisplayName = "Test of the  ResolveCellCoordinate method with string as parameter and out parameters")]
        [InlineData("A1", 0, 0, AddressType.Default)]
        [InlineData("$A1", 0, 0, AddressType.FixedColumn)]
        [InlineData("A$1", 0, 0, AddressType.FixedRow)]
        [InlineData("$A$1", 0, 0, AddressType.FixedRowAndColumn)]
        [InlineData("F100", 5, 99, AddressType.Default)]
        [InlineData("$F100", 5, 99, AddressType.FixedColumn)]
        [InlineData("F$100", 5, 99, AddressType.FixedRow)]
        [InlineData("$F$100", 5, 99, AddressType.FixedRowAndColumn)]
        [InlineData("XFD1048576", 16383, 1048575, AddressType.Default)]
        [InlineData("$XFD1048576", 16383, 1048575, AddressType.FixedColumn)]
        [InlineData("XFD$1048576", 16383, 1048575, AddressType.FixedRow)]
        [InlineData("$XFD$1048576", 16383, 1048575, AddressType.FixedRowAndColumn)]
        public void ResolveCellCoordinateTest2(string addressString, int expectedColumn, int expectedRow, AddressType expectedType)
        {
            int row, column;
            AddressType type;
            Cell.ResolveCellCoordinate(addressString, out column, out row);
            Assert.Equal(expectedColumn, column);
            Assert.Equal(expectedRow, row);
            // Other overloading
            Cell.ResolveCellCoordinate(addressString, out column, out row, out type);
            Assert.Equal(expectedColumn, column);
            Assert.Equal(expectedRow, row);
            Assert.Equal(expectedType, type);
        }

        [Theory(DisplayName = "Test of the ResolveCellRange method")]
        [InlineData("a1:a1", "A1", "A1")]
        [InlineData("C3:C4", "C3", "C4")]
        [InlineData("$a1:Z$10", "$A1", "Z$10")]
        [InlineData("$R$9:a2", "A2", "$R$9")]
        [InlineData("A1", "A1", "A1")]
        public void ResolveCellRangeTest(string rangeString, string expectedStartAddress, string expectedEndAddress)
        {
            NanoXLSX.Range range = Cell.ResolveCellRange(rangeString);
            Address start = new Address(expectedStartAddress);
            Address end = new Address(expectedEndAddress);
            Assert.Equal(start, range.StartAddress);
            Assert.Equal(end, range.EndAddress);
        }

        [Fact(DisplayName = "Test of the failing ResolveCellRange method")]
        public void ResolveCellRangeFailTest()
        {
            Exception ex = Assert.Throws<NanoXLSX.Exceptions.FormatException>(() => Cell.ResolveCellRange(null));
            Assert.Equal(typeof(NanoXLSX.Exceptions.FormatException), ex.GetType());
            ex = Assert.Throws<NanoXLSX.Exceptions.FormatException>(() => Cell.ResolveCellRange(""));
            Assert.Equal(typeof(NanoXLSX.Exceptions.FormatException), ex.GetType());
            ex = Assert.Throws<NanoXLSX.Exceptions.FormatException>(() => Cell.ResolveCellRange("A2:B3:C4"));
            Assert.Equal(typeof(NanoXLSX.Exceptions.FormatException), ex.GetType());
        }

        [Theory(DisplayName = "Test of the ResolveColumn method")]
        [InlineData("A", 0)]
        [InlineData("c", 2)]
        [InlineData("XFD", 16383)]
        public void ResolveColumnTest(string address, int expectedColumn)
        {
            int column = Cell.ResolveColumn(address);
            Assert.Equal(expectedColumn, column);
        }

        [Fact(DisplayName = "Test of the failing ResolveColumn method")]
        public void ResolveColumnTest2()
        {
            Exception ex = Assert.Throws<RangeException>(() => Cell.ResolveColumn(null));
            Assert.Equal(typeof(RangeException), ex.GetType());
            ex = Assert.Throws<RangeException>(() => Cell.ResolveColumn(""));
            Assert.Equal(typeof(RangeException), ex.GetType());
            ex = Assert.Throws<RangeException>(() => Cell.ResolveColumn("XFE"));
            Assert.Equal(typeof(RangeException), ex.GetType());
        }

        [Theory(DisplayName = "Test of the ResolveColumnAddress method")]
        [InlineData(0, "A")]
        [InlineData(2, "C")]
        [InlineData(16383, "XFD")]
        public void ResolveColumnAddressTest(int columnNumber, string expectedAddress)
        {
            string address = Cell.ResolveColumnAddress(columnNumber);
            Assert.Equal(expectedAddress, address);
        }

        [Fact(DisplayName = "Test of the failing ResolveColumnAddress method")]
        public void ResolveColumnAddressFailingTest()
        {
            Exception ex = Assert.Throws<RangeException>(() => Cell.ResolveColumnAddress(-1));
            Assert.Equal(typeof(RangeException), ex.GetType());
            ex = Assert.Throws<RangeException>(() => Cell.ResolveColumnAddress(16384));
            Assert.Equal(typeof(RangeException), ex.GetType());
        }

        [Theory(DisplayName = "Test of the ValidateColumnNumber method")]
        [InlineData(-1, false)]
        [InlineData(0, true)]
        [InlineData(1, true)]
        [InlineData(16382, true)]
        [InlineData(16383, true)]
        [InlineData(16384, false)]
        public void ValidateColumnNumberTest(int column, bool valid)
        {
            if (valid)
            {
                Cell.ValidateColumnNumber(column);
                Assert.True(true); // Pass if reached this line
            }
            else
            {
                Assert.Throws<RangeException>(() => Cell.ValidateColumnNumber(column));
            }
        }

        [Theory(DisplayName = "Test of the ValidateRowNumber method")]
        [InlineData(-1, false)]
        [InlineData(0, true)]
        [InlineData(1, true)]
        [InlineData(1048574, true)]
        [InlineData(1048575, true)]
        [InlineData(1048576, false)]
        public void ValidateRowNumberTest(int row, bool valid)
        {
            if (valid)
            {
                Cell.ValidateRowNumber(row);
                Assert.True(true); // Pass if reached this line
            }
            else
            {
                Assert.Throws<RangeException>(() => Cell.ValidateRowNumber(row));
            }
        }

        [Theory(DisplayName = "Test of the address scope check function")]
        [InlineData("A1", AddressScope.SingleAddress)]
        [InlineData("$A$1", AddressScope.SingleAddress)]
        [InlineData("A1:B2", AddressScope.Range)]
        [InlineData("$A$1:$C5", AddressScope.Range)]
        [InlineData("A0", AddressScope.Invalid)]
        [InlineData("ZZZZZZZZZZZZZZZZZ0", AddressScope.Invalid)]
        [InlineData("A1:C0", AddressScope.Invalid)]
        [InlineData("A1:ZZZZZZZZZZZZ0", AddressScope.Invalid)]
        [InlineData("ZZZZZZZZZZ1:C1", AddressScope.Invalid)]
        [InlineData("ZZZZZZZZZZZZZZ:ZZZZZZZZZZZZZ", AddressScope.Invalid)]
        [InlineData(":Z5", AddressScope.Invalid)]
        [InlineData("A2:", AddressScope.Invalid)]
        [InlineData(":", AddressScope.Invalid)]
        public void AddressScopeTest(string addressString, AddressScope expectedScope)
        {
            AddressScope scope = Cell.GetAddressScope(addressString);
            Assert.Equal(expectedScope, scope);
        }

        [Theory(DisplayName = "Test of the GetHashCode function of cells")]
        [InlineData("A1", "A1", 23, 23, CellType.Number, CellType.Number, true)]
        [InlineData("C3", "C3", 42, 42, CellType.Number, CellType.Number, true)]
        [InlineData("D10", "D10", true, true, CellType.Bool, CellType.Bool, true)]
        [InlineData("E5", "E5", "3+4", "3+4", CellType.Formula, CellType.Formula, true)]
        [InlineData("F7", "F7", 1, 1, CellType.Number, CellType.Bool, false)]
        [InlineData("G8", "G8", "5+5", "5+5", CellType.Formula, CellType.Number, false)]
        [InlineData("H4", "H4", 10, 11, CellType.Number, CellType.Number, false)]
        [InlineData("J12", "J12", false, true, CellType.Bool, CellType.Bool, false)]
        [InlineData("A1", "$A$1", 12, 12, CellType.Number, CellType.Number, false)]
        [InlineData("$B2", "B$2", 0.5, 0.5, CellType.Number, CellType.Number, false)]
        [InlineData("A1", "A2", 5, 5, CellType.Number, CellType.Number, false)]
        [InlineData("C10", "D10", true, true, CellType.Bool, CellType.Bool, false)]
        [InlineData("K1", "K1", "2024-01-01", "2024-01-01", CellType.Date, CellType.Date, true)]
        [InlineData("K2", "K2", "2024-01-01", "2024-01-02", CellType.Date, CellType.Date, false)]
        [InlineData("L1", "L1", "12:30:00", "12:30:00", CellType.Time, CellType.Time, true)]
        [InlineData("M1", "M1", null, null, CellType.Empty, CellType.Empty, true)]
        [InlineData("M2", "M2", null, 0, CellType.Empty, CellType.Number, false)]
        [InlineData("N5", "N5", "SUM(A1:A3)", "SUM(A1:A3)", CellType.Formula, CellType.Formula, true)]
        [InlineData("N6", "N6", "5", 5, CellType.Formula, CellType.Number, false)]
        public void CellGetHashCodeTest(string address1, string address2, object value1, object value2, CellType type1, CellType type2, bool expectedEquality)
        {
            Cell cell1 = new Cell(value1, type1, address1);
            Cell cell2 = new Cell(value2, type2, address2);
            if (expectedEquality)
            {
                Assert.Equal(cell1.GetHashCode(), cell2.GetHashCode());
            }
            else
            {
                Assert.NotEqual(cell1.GetHashCode(), cell2.GetHashCode());
            }
        }

        [Fact(DisplayName = "Test of the == operator of cells")]
        public void CellEqualsTest()
        {
            Cell cell1 = new Cell(25, CellType.Number, "A1");
            Cell cell2 = new Cell(25, CellType.Number, "A1");
            Cell cell3 = new Cell(30, CellType.Number, "A1");
            Cell cell4 = new Cell(25, CellType.Number, "B2");
            Assert.True(cell1 == cell2);
            Assert.False(cell1 == cell3);
            Assert.False(cell1 == cell4);
            Assert.False(cell1 == null);
            Assert.False(null == cell2);
        }

        [Fact(DisplayName = "Test of the != operator of cells")]
        public void CellNotEqualsTest()
        {
            Cell cell1 = new Cell(25, CellType.Number, "A1");
            Cell cell2 = new Cell(25, CellType.Number, "A1");
            Cell cell3 = new Cell(30, CellType.Number, "A1");
            Cell cell4 = new Cell(25, CellType.Number, "B2");
            Assert.False(cell1 != cell2);
            Assert.True(cell1 != cell3);
            Assert.True(cell1 != cell4);
            Assert.True(cell1 != null);
            Assert.True(null != cell2);
        }

        [Theory(DisplayName = "Test of the > operator of cells (checks only row and column numbers)")]
        [InlineData(1, 1, 0, 0, 25, 11, true)]
        [InlineData(1, 1, 0, 0, 11, 25, true)] // data should have no effect
        [InlineData(1, 0, 0, 1, 25, 11, true)]
        [InlineData(0, 0, 1, 1, 25, 11, false)]
        [InlineData(0, 0, 1, 1, 11, 25, false)] // data should have no effect
        [InlineData(0, 1, 1, 0, 25, 11, false)]
        [InlineData(10, 10, 9, 9, true, -60, true)]
        [InlineData(100, 100, 99, 99, "test", null, true)]
        [InlineData(0, 0, 0, 0, 25, 11, false)]
        [InlineData(100, 100, 100, 100, 25, 11, false)]
        public void CellGreaterThanTest(int row1, int column1, int row2, int column2, object sampleData1, object sampleData2, bool expectedResult)
        {
            Cell cell1 = new Cell(sampleData1, CellType.Default, new Address(column1, row1));
            Cell cell2 = new Cell(sampleData2, CellType.Default, new Address(column2, row2));
            bool result = cell1 > cell2;
            Assert.Equal(expectedResult, result);
        }

        [Theory(DisplayName = "Test of the >= operator of cells (checks only row and column numbers)")]
        [InlineData(1, 1, 0, 0, 25, 11, true)]
        [InlineData(1, 1, 0, 0, 11, 25, true)] // data should have no effect
        [InlineData(1, 0, 0, 1, 25, 11, true)]
        [InlineData(0, 0, 1, 1, 25, 11, false)]
        [InlineData(0, 0, 1, 1, 11, 25, false)] // data should have no effect
        [InlineData(0, 1, 1, 0, 25, 11, false)]
        [InlineData(10, 10, 9, 9, true, -60, true)]
        [InlineData(100, 100, 99, 99, "test", null, true)]
        [InlineData(0, 0, 0, 0, 25, 11, true)]
        [InlineData(100, 100, 100, 100, 25, 11, true)]
        public void CellGreaterOrEqualsThanTest(int row1, int column1, int row2, int column2, object sampleData1, object sampleData2, bool expectedResult)
        {
            Cell cell1 = new Cell(sampleData1, CellType.Default, new Address(column1, row1));
            Cell cell2 = new Cell(sampleData2, CellType.Default, new Address(column2, row2));
            bool result = cell1 >= cell2;
            Assert.Equal(expectedResult, result);
        }

        [Theory(DisplayName = "Test of the < operator of cells (checks only row and column numbers)")]
        [InlineData(1, 1, 0, 0, 25, 11, false)]
        [InlineData(1, 1, 0, 0, 11, 25, false)] // data should have no effect
        [InlineData(1, 0, 0, 1, 25, 11, false)]
        [InlineData(0, 0, 1, 1, 25, 11, true)]
        [InlineData(0, 0, 1, 1, 11, 25, true)] // data should have no effect
        [InlineData(0, 1, 1, 0, 25, 11, true)]
        [InlineData(10, 10, 9, 9, true, -60, false)]
        [InlineData(100, 100, 99, 99, "test", null, false)]
        [InlineData(0, 0, 0, 0, 25, 11, false)]
        [InlineData(100, 100, 100, 100, 25, 11, false)]
        public void CellSmallerThanTest(int row1, int column1, int row2, int column2, object sampleData1, object sampleData2, bool expectedResult)
        {
            Cell cell1 = new Cell(sampleData1, CellType.Default, new Address(column1, row1));
            Cell cell2 = new Cell(sampleData2, CellType.Default, new Address(column2, row2));
            bool result = cell1 < cell2;
            Assert.Equal(expectedResult, result);
        }

        [Theory(DisplayName = "Test of the < operator of cells (checks only row and column numbers)")]
        [InlineData(1, 1, 0, 0, 25, 11, false)]
        [InlineData(1, 1, 0, 0, 11, 25, false)] // data should have no effect
        [InlineData(1, 0, 0, 1, 25, 11, false)]
        [InlineData(0, 0, 1, 1, 25, 11, true)]
        [InlineData(0, 0, 1, 1, 11, 25, true)] // data should have no effect
        [InlineData(0, 1, 1, 0, 25, 11, true)]
        [InlineData(10, 10, 9, 9, true, -60, false)]
        [InlineData(100, 100, 99, 99, "test", null, false)]
        [InlineData(0, 0, 0, 0, 25, 11, true)]
        [InlineData(100, 100, 100, 100, 25, 11, true)]
        public void CellSmallerOrEqualsThanTest(int row1, int column1, int row2, int column2, object sampleData1, object sampleData2, bool expectedResult)
        {
            Cell cell1 = new Cell(sampleData1, CellType.Default, new Address(column1, row1));
            Cell cell2 = new Cell(sampleData2, CellType.Default, new Address(column2, row2));
            bool result = cell1 <= cell2;
            Assert.Equal(expectedResult, result);
        }

    }
}
