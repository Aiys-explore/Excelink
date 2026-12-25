using System;
using System.IO;
using Excelink.Word;
using Xunit;

namespace Excelink.Tests
{
    public class SavedWorkbookTests
    {
        static ExcelLinkMetadata Link(string sheet, string address)
        {
            return new ExcelLinkMetadata { SheetName = sheet, Address = address, FieldId = "AUDIT" };
        }

        [Fact]
        public void OmittedCell_IsEmpty()
        {
            string path = WorkbookFixture.WriteWorkbook("费用明细",
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                "<row r=\"4\"><c r=\"A4\" t=\"inlineStr\"><is><t>审计费</t></is></c></row>" +
                "</sheetData></worksheet>");
            var book = new SavedWorkbook(path, new[] { Link("费用明细", "B4") });
            Assert.Equal("", book.Read(Link("费用明细", "B4")));
        }

        [Fact]
        public void EmptyStyledCell_IsEmpty()
        {
            string path = WorkbookFixture.WriteWorkbook("费用明细",
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                "<row r=\"4\"><c r=\"B4\" s=\"1\"/></row>" +
                "</sheetData></worksheet>");
            var book = new SavedWorkbook(path, new[] { Link("费用明细", "B4") });
            Assert.Equal("", book.Read(Link("费用明细", "B4")));
        }

        [Fact]
        public void FormulaWithoutCache_Fails()
        {
            string path = WorkbookFixture.WriteWorkbook("费用明细",
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                "<row r=\"4\"><c r=\"B4\"><f>A4*2</f></c></row>" +
                "</sheetData></worksheet>");
            var book = new SavedWorkbook(path, new[] { Link("费用明细", "B4") });
            var ex = Assert.Throws<InvalidDataException>(() => book.Read(Link("费用明细", "B4")));
            Assert.Contains("公式没有缓存结果", ex.Message);
            Assert.True(book.Formula(Link("费用明细", "B4")));
        }

        [Fact]
        public void InvalidAddress_Fails()
        {
            string path = WorkbookFixture.WriteWorkbook("费用明细",
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                "<row r=\"4\"><c r=\"B4\"><v>1</v></c></row>" +
                "</sheetData></worksheet>");
            var book = new SavedWorkbook(path, new[] { Link("费用明细", "B4") });
            var ex = Assert.Throws<InvalidDataException>(() => book.Read(Link("费用明细", "NotACell")));
            Assert.Contains("不是有效的单个 A1 地址", ex.Message);
        }

        [Fact]
        public void DateSerial_UsesStyles()
        {
            string styles =
                "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                "<cellXfs count=\"2\"><xf numFmtId=\"0\"/><xf numFmtId=\"14\"/></cellXfs></styleSheet>";
            string path = WorkbookFixture.WriteWorkbook("费用明细",
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                "<row r=\"4\"><c r=\"B4\" s=\"1\"><v>44927</v></c></row>" +
                "</sheetData></worksheet>",
                styles: styles);
            var book = new SavedWorkbook(path, new[] { Link("费用明细", "B4") });
            var value = Assert.IsType<DateTime>(book.Read(Link("费用明细", "B4")));
            Assert.Equal(new DateTime(2023, 1, 1), value.Date);
            Assert.Equal("2023-01-01", ExcelDates.Format(value));
        }

        [Fact]
        public void SharedStringOutOfRange_Fails()
        {
            string sst = "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"1\" uniqueCount=\"1\"><si><t>审计费</t></si></sst>";
            string path = WorkbookFixture.WriteWorkbook("费用明细",
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                "<row r=\"4\"><c r=\"B4\" t=\"s\"><v>9</v></c></row>" +
                "</sheetData></worksheet>",
                sst);
            var book = new SavedWorkbook(path, new[] { Link("费用明细", "B4") });
            var ex = Assert.Throws<InvalidDataException>(() => book.Read(Link("费用明细", "B4")));
            Assert.Contains("共享字符串索引无效", ex.Message);
        }

        [Fact]
        public void MissingCellReference_IsInferred()
        {
            string path = WorkbookFixture.WriteWorkbook("费用明细",
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                "<row r=\"4\"><c t=\"inlineStr\"><is><t>A</t></is></c><c><v>120000</v></c></row>" +
                "</sheetData></worksheet>");
            var book = new SavedWorkbook(path, new[] { Link("费用明细", "B4") });
            Assert.Equal(120000d, book.Read(Link("费用明细", "B4")));
        }

        [Fact]
        public void ExampleWorkbook_ReadsAuditFee()
        {
            string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "examples", "财报底稿.xlsx"));
            Assert.True(File.Exists(path), path);
            var book = new SavedWorkbook(path, new[] { Link("费用明细", "B4") });
            Assert.Equal(120000d, book.Read(Link("费用明细", "B4")));
        }
    }
}
