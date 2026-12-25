using System.IO;
using System.Linq;
using System.Text;
using Excelink.Word;
using Xunit;

namespace Excelink.Tests
{
    public class MappingAndCsvTests
    {
        public MappingAndCsvTests()
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        }

        [Fact]
        public void XlsxMapping_DefaultWritableFalse()
        {
            string path = WorkbookFixture.MappingWorkbook(
                "<row r=\"3\"><c r=\"B3\" t=\"inlineStr\"><is><t>财报底稿.xlsx</t></is></c></row>" +
                "<row r=\"5\"><c r=\"A5\" t=\"inlineStr\"><is><t>id</t></is></c><c r=\"B5\" t=\"inlineStr\"><is><t>sheet</t></is></c><c r=\"C5\" t=\"inlineStr\"><is><t>cell</t></is></c></row>" +
                "<row r=\"6\"><c r=\"A6\" t=\"inlineStr\"><is><t>AUDIT</t></is></c><c r=\"B6\" t=\"inlineStr\"><is><t>费用明细</t></is></c><c r=\"C6\" t=\"inlineStr\"><is><t>B4</t></is></c></row>");
            var map = MappingImport.ReadXlsx(path);
            Assert.Equal("财报底稿.xlsx", map.workbook);
            Assert.Single(map.fields);
            Assert.False(map.fields[0].writable);
        }

        [Fact]
        public void XlsxMapping_WritableColumnAndExtraRows()
        {
            string path = WorkbookFixture.MappingWorkbook(
                "<row r=\"5\"><c r=\"A5\" t=\"inlineStr\"><is><t>id</t></is></c><c r=\"B5\" t=\"inlineStr\"><is><t>sheet</t></is></c><c r=\"C5\" t=\"inlineStr\"><is><t>cell</t></is></c><c r=\"D5\" t=\"inlineStr\"><is><t>writable</t></is></c></row>" +
                "<row r=\"6\"><c r=\"A6\" t=\"inlineStr\"><is><t>AUDIT</t></is></c><c r=\"B6\" t=\"inlineStr\"><is><t>费用明细</t></is></c><c r=\"C6\" t=\"inlineStr\"><is><t>B4</t></is></c><c r=\"D6\" t=\"inlineStr\"><is><t>true</t></is></c></row>" +
                "<row r=\"7\"><c r=\"A7\" t=\"inlineStr\"><is><t>UNUSED</t></is></c><c r=\"B7\" t=\"inlineStr\"><is><t>费用明细</t></is></c><c r=\"C7\" t=\"inlineStr\"><is><t>B5</t></is></c><c r=\"D7\" t=\"inlineStr\"><is><t>false</t></is></c></row>");
            var map = MappingImport.ReadXlsx(path);
            Assert.Equal(2, map.fields.Count);
            Assert.True(map.fields.Single(f => f.id == "AUDIT").writable);
            Assert.False(map.fields.Single(f => f.id == "UNUSED").writable);
        }

        [Fact]
        public void XlsmExtension_IsTreatedAsMappingWorkbook()
        {
            Assert.True(FieldSyntax.IsMappingWorkbook("字段映射.xlsm"));
            Assert.True(FieldSyntax.IsMappingWorkbook("map.xlsx"));
            Assert.False(FieldSyntax.IsMappingWorkbook("map.csv"));
        }

        [Fact]
        public void ExampleMapping_ReadsThreeFields()
        {
            string path = Path.GetFullPath(Path.Combine(System.AppContext.BaseDirectory, "..", "..", "..", "..", "examples", "字段映射.xlsx"));
            var map = MappingImport.ReadXlsx(path);
            Assert.Equal("财报底稿.xlsx", map.workbook);
            Assert.Equal(new[] { "AUDIT", "ADVICE", "OFFICE" }, map.fields.Select(f => f.id).ToArray());
        }

        [Fact]
        public void Csv_LeadingBlankLines_ValidateHeader()
        {
            string path = Path.GetTempFileName();
            File.WriteAllText(path, "\n\nid,sheet,cell,writable\nAUDIT,费用明细,B4,true\n", new UTF8Encoding(false));
            var map = CsvMapping.Read(path);
            Assert.Single(map.fields);
            Assert.True(map.fields[0].writable);
        }

        [Fact]
        public void Csv_GbkChineseExcel_IsAccepted()
        {
            string path = Path.GetTempFileName();
            var gbk = Encoding.GetEncoding(936);
            File.WriteAllBytes(path, gbk.GetBytes("id,sheet,cell,writable\nAUDIT,费用明细,B4,true\n"));
            var map = CsvMapping.Read(path);
            Assert.Equal("费用明细", map.fields[0].sheet);
            Assert.True(map.fields[0].writable);
        }

        [Fact]
        public void Csv_InvalidEncoding_HasClearMessage()
        {
            string path = Path.GetTempFileName();
            File.WriteAllBytes(path, new byte[] { 0xFF, 0xFE, 0x00, 0x01, 0x80, 0x81 });
            var ex = Assert.Throws<InvalidDataException>(() => CsvMapping.Read(path));
            Assert.Contains("UTF-8", ex.Message);
        }
    }
}
