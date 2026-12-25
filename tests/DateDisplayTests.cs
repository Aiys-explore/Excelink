using System;
using Excelink.Word;
using Xunit;

namespace Excelink.Tests
{
    public class DateDisplayTests
    {
        [Theory]
        [InlineData("yyyy/mm/dd", "2023/01/02")]
        [InlineData("yyyy/m/d", "2023/1/2")]
        [InlineData(@"yyyy\/mm\/dd", "2023/01/02")]
        [InlineData("yyyy\"年\"m\"月\"d\"日\"", "2023年1月2日")]
        [InlineData("dd-mm-yyyy hh:mm:ss", "02-01-2023 15:04:05")]
        [InlineData("mm:ss", "04:05")]
        [InlineData("h:mm", "15:04")]
        [InlineData("[$-409]yyyy.mm.dd;@", "2023.01.02")]
        [InlineData("[h]:mm", "2023-01-02 15:04:05")]
        [InlineData("yyyy\"bad", "2023-01-02 15:04:05")]
        public void DateCodeOrSafeFallback(string code, string expected)
        {
            Assert.Equal(expected, ExcelDates.Format(new DateTime(2023, 1, 2, 15, 4, 5), code));
        }

        [Theory]
        [InlineData(false, 44927)]
        [InlineData(true, 43465)]
        public void DateStyleFollowsCellWithoutChangingTypedValue(bool date1904, int serial)
        {
            const string styles = "<styleSheet><numFmts><numFmt numFmtId=\"176\" formatCode=\"yyyy/mm/dd\"/></numFmts>" +
                "<cellXfs><xf numFmtId=\"0\"/><xf numFmtId=\"176\"/></cellXfs></styleSheet>";
            var path = WorkbookFixture.WriteWorkbook("Sheet", "<worksheet><sheetData><row r=\"1\">" +
                "<c r=\"A1\" s=\"1\"><v>" + serial + "</v></c><c r=\"B1\"><v>44927</v></c>" +
                "</row></sheetData></worksheet>", styles: styles, date1904: date1904);
            var date = new ExcelLinkMetadata { SheetName = "Sheet", Address = "A1" };
            var number = new ExcelLinkMetadata { SheetName = "Sheet", Address = "B1" };
            var book = new SavedWorkbook(path, new[] { date, number });
            var value = Assert.IsType<DateTime>(book.Read(date));
            Assert.Equal("2023/01/01", ExcelDates.Format(value, book.DateFormat(date)));
            Assert.Null(book.DateFormat(number));
            Assert.Equal(44927d, book.Read(number));
        }
    }
}
