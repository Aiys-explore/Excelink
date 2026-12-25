using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace Excelink.Word
{
    // The caller owns a disposable candidate, verifies it after saving, then replaces the source.
    // Only edit plain input workbooks. A formula on ANY sheet may depend on the changed cell.
    internal static class ConstantCellWriter
    {
        static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        static readonly Regex SheetPart = new Regex(@"^xl/worksheets/sheet[0-9]+\.xml\z");
        static readonly HashSet<string> PlainParts = new HashSet<string>(StringComparer.Ordinal)
        {
            "[Content_Types].xml", "_rels/.rels", "docProps/core.xml", "docProps/app.xml",
            "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/theme/theme1.xml",
            "xl/sharedStrings.xml"
        };

        // Return false without changing a byte if Excel must handle the workbook.
        internal static bool TryWrite(string candidate, ExcelLinkMetadata link, object oldValue, object value)
        {
            using (var file = new FileStream(candidate, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                string part;
                XElement sheet;
                using (var zip = new ZipArchive(file, ZipArchiveMode.Read, true))
                {
                    if (!Prepare(zip, link, oldValue, value, out part, out sheet)) return false;
                }
                file.Position = 0;
                using (var zip = new ZipArchive(file, ZipArchiveMode.Update))
                using (var stream = zip.GetEntry(part).Open())
                {
                    stream.SetLength(0);
                    using (var xml = XmlWriter.Create(stream, new XmlWriterSettings { NewLineHandling = NewLineHandling.Entitize }))
                        sheet.Save(xml);
                }
            }
            return true;
        }

        static bool Prepare(ZipArchive zip, ExcelLinkMetadata link, object oldValue, object value,
                            out string part, out XElement sheet)
        {
            part = null;
            sheet = null;
            long remaining = 32L * 1024 * 1024;
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var e in zip.Entries)
            {
                if (!names.Add(e.FullName)) throw new InvalidDataException("工作簿存在重复部件。");
                if (!PlainParts.Contains(e.FullName) && !SheetPart.IsMatch(e.FullName)) return false;
                if (e.Length > remaining) return false;
                remaining -= e.Length;
            }

            var book = SavedWorkbook.Part(zip, "xl/workbook.xml");
            if (book.Name != Main + "workbook" || book.Element(Main + "fileSharing") != null) return false;
            var protection = book.Element(Main + "workbookProtection");
            if (protection != null && protection.HasAttributes) return false;
            var target = book.Element(Main + "sheets")?.Elements(Main + "sheet")
                .SingleOrDefault(x => FieldSyntax.Comparer.Equals((string)x.Attribute("name"), link.SheetName));
            if (target == null) return false;
            string id = (string)target.Attribute(Rel + "id");
            if (string.IsNullOrEmpty(id)) return false;
            var rel = SavedWorkbook.Part(zip, "xl/_rels/workbook.xml.rels").Elements()
                .SingleOrDefault(x => (string)x.Attribute("Id") == id);
            if (rel == null || rel.Attribute("TargetMode") != null ||
                (string)rel.Attribute("Type") != Rel.NamespaceName + "/worksheet") return false;
            string path = (string)rel.Attribute("Target") ?? "";
            part = path.StartsWith("/", StringComparison.Ordinal) ? path.Substring(1) : "xl/" + path;
            if (!SheetPart.IsMatch(part) || zip.GetEntry(part) == null) return false;

            using (var reader = SavedWorkbook.Reader(zip, part))
                sheet = XElement.Load(reader, LoadOptions.PreserveWhitespace);
            if (sheet.Name != Main + "worksheet") return false;
            var guard = sheet.Element(Main + "sheetProtection");
            if (guard != null)
            {
                string flag = (string)guard.Attribute("sheet");
                if (flag == "1" || flag == "true")
                    throw new InvalidOperationException("公式、数组、合并或受保护单元格禁止回写。");
                return false;
            }
            foreach (var merge in sheet.Descendants(Main + "mergeCell"))
                if (Contains((string)merge.Attribute("ref"), link.Address))
                    throw new InvalidOperationException("公式、数组、合并或受保护单元格禁止回写。");

            var cells = sheet.Element(Main + "sheetData")?.Elements(Main + "row").Elements(Main + "c");
            if (cells == null || cells.Any(x => x.Attribute("r") == null)) return false;
            var cell = cells.SingleOrDefault(x => FieldSyntax.Comparer.Equals((string)x.Attribute("r"), link.Address));
            if (cell == null || cell.Attribute("cm") != null || cell.Attribute("vm") != null) return false;
            if (cell.Element(Main + "f") != null) throw new InvalidDataException("公式单元格禁止回写。");
            if (book.Descendants(Main + "definedName").Any() ||
                book.Descendants(Main + "extLst").Any() ||
                book.Element(Main + "calcPr")?.Attribute("fullPrecision") != null) return false;
            foreach (var entry in zip.Entries.Where(x => SheetPart.IsMatch(x.FullName)))
            {
                using (var reader = SavedWorkbook.Reader(zip, entry.FullName))
                    while (reader.Read())
                        if (reader.NodeType == XmlNodeType.Element &&
                            (reader.LocalName == "f" || reader.LocalName == "extLst" ||
                             reader.LocalName == "dataValidations" || reader.LocalName == "autoFilter" ||
                             reader.LocalName == "conditionalFormatting")) return false;
            }

            // Preserve the format, cell type and all unrelated parts. Let Excel handle conversions,
            // shared strings, new cells, dates and values exceeding Excel's 15 significant digits.
            if (!(oldValue is double) || !(value is double)) return false;
            string type = (string)cell.Attribute("t");
            if (type != null && type != "n") return false;
            var v = cell.Elements(Main + "v").SingleOrDefault();
            if (v == null || cell.Elements().Count() != 1) return false;
            double old;
            if (!double.TryParse(v.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out old) ||
                old != (double)oldValue) throw new InvalidDataException("输入单元格已变化。");
            double number = (double)value;
            if (double.IsNaN(number) || double.IsInfinity(number)) throw new InvalidDataException("无效数值。");
            string text = number.ToString("G15", CultureInfo.InvariantCulture);
            double parsed;
            if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out parsed) ||
                number != parsed || Math.Abs(number) > 9.99999999999999E307 ||
                (number != 0 && Math.Abs(number) < 2.2250738585072014E-308)) return false;
            v.Value = text;
            return true;
        }

        static bool Contains(string range, string address)
        {
            var ends = (range ?? "").Split(':');
            int x, y, left, top, right, bottom;
            if (ends.Length > 2 || !FieldSyntax.TryParseAddress(address, out x, out y) ||
                !FieldSyntax.TryParseAddress(ends[0], out left, out top) ||
                !FieldSyntax.TryParseAddress(ends[ends.Length - 1], out right, out bottom) ||
                left > right || top > bottom) throw new InvalidDataException("无效的合并区域。");
            return left <= x && x <= right && top <= y && y <= bottom;
        }
    }
}
