using System.IO;
using System.Linq;
using Excelink.Word;
using Xunit;

namespace Excelink.Tests
{
    public class SyntaxAndMetadataTests
    {
        [Theory]
        [InlineData("{{AUDIT}}", "AUDIT")]
        [InlineData("费用 {{审计费}} 元", "审计费")]
        [InlineData("{{FEE.PRIOR}}", "FEE.PRIOR")]
        [InlineData("{{A-1}}", "A-1")]
        public void Token_MatchesValidFields(string text, string id)
        {
            var match = FieldSyntax.Token.Match(text);
            Assert.True(match.Success);
            Assert.Equal(id, match.Groups[1].Value);
        }

        [Theory]
        [InlineData("{{ AUDIT }}")]
        [InlineData("{{{AUDIT}}}")]
        [InlineData("{{AUDIT}")]
        [InlineData("{{.AUDIT}}")]
        public void Token_RejectsInvalidMarkers(string text)
        {
            Assert.DoesNotMatch(FieldSyntax.Token, text);
        }

        [Fact]
        public void FieldId_MaxLength50()
        {
            Assert.True(FieldSyntax.IsFieldId(new string('A', 50)));
            Assert.False(FieldSyntax.IsFieldId(new string('A', 51)));
        }

        [Theory]
        [InlineData("b4", "B4")]
        [InlineData("$B$4", "B4")]
        [InlineData("XFD1048576", "XFD1048576")]
        public void Address_Normalizes(string input, string expected)
        {
            Assert.Equal(expected, FieldSyntax.Address(input));
        }

        [Theory]
        [InlineData("B4:C4")]
        [InlineData("A0")]
        [InlineData("XFE1")]
        [InlineData("")]
        public void Address_RejectsInvalid(string input)
        {
            Assert.Throws<InvalidDataException>(() => FieldSyntax.Address(input));
        }

        [Fact]
        public void Metadata_V4_RoundTrip()
        {
            var original = new ExcelLinkMetadata
            {
                LinkId = "abc123def456",
                FieldId = "AUDIT",
                WorkbookPath = @"C:\books\财报底稿.xlsx",
                SheetName = "费用明细",
                Address = "B4",
                WordLocation = "表格",
                FormatKind = "Number",
                Decimals = 0,
                Thousands = true,
                Writable = true,
                Baseline = "N120000"
            };
            var restored = ExcelLinkMetadata.FromStorage(original.ToStorage());
            Assert.Equal(original.LinkId, restored.LinkId);
            Assert.Equal(original.FieldId, restored.FieldId);
            Assert.Equal(original.WorkbookPath, restored.WorkbookPath);
            Assert.Equal("表格", restored.WordLocation);
            Assert.True(restored.Writable);
            Assert.Equal("N120000", restored.Baseline);
        }

        [Fact]
        public void Metadata_V3_StillLoads()
        {
            var v4 = new ExcelLinkMetadata
            {
                LinkId = "abc123def456",
                FieldId = "AUDIT",
                WorkbookPath = "book.xlsx",
                SheetName = "费用明细",
                Address = "B4",
                WordLocation = "正文",
                FormatKind = "Auto"
            }.ToStorage();
            string v3 = "v3" + v4.Substring(2);
            var restored = ExcelLinkMetadata.FromStorage(v3);
            Assert.NotNull(restored);
            Assert.Equal("AUDIT", restored.FieldId);
            Assert.False(restored.Writable);
        }
    }
}
