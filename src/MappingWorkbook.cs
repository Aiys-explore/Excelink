using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Excelink.Word
{
    internal sealed partial class SavedWorkbook
    {
        internal static IDictionary<int, string[]> MappingRows(string file)
        {
            var rows = new SortedDictionary<int, string[]>();
            using (var input = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var z = new ZipArchive(input, ZipArchiveMode.Read))
            {
                var sh = Part(z, "xl/workbook.xml").Descendants().FirstOrDefault(q => q.Name.LocalName == "sheet" && string.Equals((string)q.Attribute("name"), "Mapping", StringComparison.OrdinalIgnoreCase));
                if (sh == null) throw new InvalidDataException("未找到 Mapping 工作表。请先选映射表，再选数据底稿。");
                var id = sh.Attributes().First(q => q.Name.LocalName == "id").Value;
                var rel = Part(z, "xl/_rels/workbook.xml.rels").Elements().Single(q => (string)q.Attribute("Id") == id && (string)q.Attribute("TargetMode") != "External");
                var url = new Uri(new Uri("https://package.invalid/xl/workbook.xml"), (string)rel.Attribute("Target"));
                if (url.Host != "package.invalid" || !url.AbsolutePath.StartsWith("/xl/worksheets/")) throw new InvalidDataException("Mapping 工作表路径无效。");
                var path = Uri.UnescapeDataString(url.AbsolutePath.TrimStart('/'));
                if (z.GetEntry(path) == null || z.GetEntry(path).Length > 33554432 || (z.GetEntry("xl/sharedStrings.xml") == null ? 0 : z.GetEntry("xl/sharedStrings.xml").Length) > 33554432)
                    throw new InvalidDataException("映射文件过大或无效，请使用提供的模板。");
                var strings = new List<string>();
                if (z.GetEntry("xl/sharedStrings.xml") != null)
                    strings = Part(z, "xl/sharedStrings.xml").Elements().Where(x => x.Name.LocalName == "si").Select(RichText).ToList();
                int rowIndex = 0, colIndex = 0;
                foreach (var node in Part(z, path).Descendants())
                {
                    if (node.Name.LocalName == "row")
                    {
                        int parsedRow;
                        rowIndex = int.TryParse((string)node.Attribute("r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out parsedRow) ? parsedRow : rowIndex + 1;
                        colIndex = 0;
                        continue;
                    }
                    if (node.Name.LocalName != "c") continue;
                    colIndex++;
                    string addr = (string)node.Attribute("r") ?? "";
                    if (addr.Length == 0)
                        addr = FieldSyntax.ColumnName(colIndex) + rowIndex.ToString(CultureInfo.InvariantCulture);
                    else
                    {
                        int parsedCol, parsedRow;
                        if (FieldSyntax.TryParseAddress(addr, out parsedCol, out parsedRow))
                        {
                            colIndex = parsedCol;
                            rowIndex = parsedRow;
                        }
                    }
                    var match = Regex.Match(addr, "^([A-D])([1-9][0-9]{0,6})$");
                    if (!match.Success) continue;
                    int line = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
                    if (line < 5 && addr != "B3") continue;
                    var ns = node.Name.Namespace;
                    string kind = (string)node.Attribute("t");
                    if (node.Element(ns + "f") != null || kind == "e") throw new InvalidDataException("Mapping!" + addr + " 不接受公式或错误，请填写纯文本。");
                    string raw = kind == "inlineStr" ? RichText(node) : ((string)node.Element(ns + "v") ?? "");
                    if (kind == "s" && raw.Length != 0) raw = SharedString(strings, raw);
                    if (string.IsNullOrWhiteSpace(raw)) continue;
                    if (!rows.ContainsKey(line)) rows[line] = new[] { "", "", "", "" };
                    rows[line][addr[0] - 'A'] = raw.Trim();
                }
            }
            return rows;
        }
    }
}
