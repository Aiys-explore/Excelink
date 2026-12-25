using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using Excelink.Word;
using Xunit;

namespace Excelink.Tests
{
    public class ConstantCellWriterTests
    {
        const string Data = "<row r='1'><c r='A1' t='n'><v>120000</v></c><c r='B1'><v>42</v></c></row>";
        static readonly ExcelLinkMetadata Link = new ExcelLinkMetadata { SheetName = "Mapping", Address = "A1" };

        static void Add(string file, string name, string xml)
        {
            using var zip = ZipFile.Open(file, ZipArchiveMode.Update);
            using var writer = new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(xml);
        }

        [Fact]
        public void RepeatedEditsPreserveOtherCellsAndParts()
        {
            string file = WorkbookFixture.MappingWorkbook(Data, "<sst/>");
            using var original = ZipFile.OpenRead(file);
            var before = original.Entries.ToDictionary(e => e.FullName, e => {
                using var r = new StreamReader(e.Open());
                return r.ReadToEnd();
            });
            original.Dispose();
            Assert.True(ConstantCellWriter.TryWrite(file, Link, 120000d, -3.25));
            Assert.True(ConstantCellWriter.TryWrite(file, Link, -3.25, 0d));
            Assert.Equal(0d, new SavedWorkbook(file, new[] { Link }).Read(Link));
            using var result = ZipFile.OpenRead(file);
            Assert.Equal(before.Count, result.Entries.Count);
            foreach (var entry in result.Entries)
            {
                using var reader = new StreamReader(entry.Open());
                string xml = reader.ReadToEnd();
                if (entry.FullName == "xl/worksheets/sheet1.xml")
                    Assert.True(XNode.DeepEquals(XElement.Parse(before[entry.FullName].Replace("120000", "0")), XElement.Parse(xml)));
                else Assert.Equal(before[entry.FullName], xml);
            }
        }

        [Theory]
        [InlineData("<sheetProtection sheet='1'/>")]
        [InlineData("<mergeCells><mergeCell ref='A1:C2'/></mergeCells>")]
        public void ProtectedOrMergedCellsAreRejected(string guard)
        {
            string file = WorkbookFixture.WriteWorkbook("Mapping",
                "<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>" +
                "<sheetData>" + Data + "</sheetData>" + guard + "</worksheet>");
            byte[] original = File.ReadAllBytes(file);
            Assert.Throws<InvalidOperationException>(() => ConstantCellWriter.TryWrite(file, Link, 120000d, 1d));
            Assert.Equal(original, File.ReadAllBytes(file));
        }

        [Fact]
        public void StaleValuesAndFormulasAreRejected()
        {
            foreach (var data in new[] { Data.Replace("120000", "15"), Data.Replace("<v>120000", "<f>B1</f><v>120000") })
            {
                string file = WorkbookFixture.MappingWorkbook(data);
                byte[] original = File.ReadAllBytes(file);
                Assert.Throws<InvalidDataException>(() => ConstantCellWriter.TryWrite(file, Link, 120000d, 1d));
                Assert.Equal(original, File.ReadAllBytes(file));
            }
        }

        [Theory]
        [InlineData("xl/worksheets/sheet2.xml", "<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'><sheetData><row><c><f>Mapping!A1*2</f></c></row></sheetData></worksheet>")]
        [InlineData("xl/tables/table1.xml", "<table/>")]
        [InlineData("xl/calcChain.xml", "<calcChain/>")]
        public void ComplexWorkbooksAreHandedToExcelUntouched(string name, string content)
        {
            string file = WorkbookFixture.MappingWorkbook(Data);
            Add(file, name, content);
            byte[] before = File.ReadAllBytes(file);
            Assert.False(ConstantCellWriter.TryWrite(file, Link, 120000d, 3d));
            Assert.Equal(before, File.ReadAllBytes(file));
        }

        [Fact]
        public void OnlySimpleExistingNumbersAreEligible()
        {
            string file = WorkbookFixture.MappingWorkbook(Data);
            byte[] before = File.ReadAllBytes(file);
            Assert.False(ConstantCellWriter.TryWrite(file, Link, 120000d, 1.234567890123456));
            Assert.False(ConstantCellWriter.TryWrite(file, Link, 120000d, "001"));
            Assert.False(ConstantCellWriter.TryWrite(file, Link, DateTime.Today, 1d));
            Assert.False(ConstantCellWriter.TryWrite(file, Link, null, 1d));
            Assert.Equal(before, File.ReadAllBytes(file));
            foreach (string rows in new[] { "", Data.Replace("<v>42", "<f>A1*2</f><v>42") })
            {
                string other = WorkbookFixture.MappingWorkbook(rows);
                byte[] bytes = File.ReadAllBytes(other);
                Assert.False(ConstantCellWriter.TryWrite(other, Link, 120000d, 1d));
                Assert.Equal(bytes, File.ReadAllBytes(other));
            }
        }
    }
}
