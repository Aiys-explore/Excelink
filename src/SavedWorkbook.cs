using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using System.Xml.Linq;

namespace Excelink.Word
{
    // Only read persisted values. Never follow external relationships or execute Excel code.
    internal sealed partial class SavedWorkbook
    {
        readonly Dictionary<string, object> values = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        readonly Dictionary<string, string> failures = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        // Keep the format separate so baseline comparisons still use the typed value.
        readonly Dictionary<string, string> dateFormats = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        internal string DateFormat(ExcelLinkMetadata m)
        {
            string code;
            return dateFormats.TryGetValue(Key(m.SheetName, m.Address), out code) ? code : null;
        }

        readonly HashSet<string> formulas = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        internal bool Formula(ExcelLinkMetadata m) { return formulas.Contains(Key(m.SheetName, m.Address)); }
        static string Key(string sheet, string cell)
        {
            string address;
            if (FieldSyntax.TryAddress(cell, out address)) cell = address;
            return sheet + "!" + (cell ?? "").Replace("$", "");
        }

        internal object Read(ExcelLinkMetadata m)
        {
            string address;
            if (!FieldSyntax.TryAddress(m.Address, out address))
                throw new InvalidDataException((m.SheetName ?? "") + "!" + m.Address + " 不是有效的单个 A1 地址。");
            string key = Key(m.SheetName, address);
            string error;
            if (failures.TryGetValue(key, out error)) throw new InvalidDataException(key + " " + error);
            object value;
            if (!values.TryGetValue(key, out value)) throw new InvalidDataException(key + " 没有已保存的值，请检查来源并保存 Excel。");
            return value;
        }

        internal static XmlReader Reader(ZipArchive book, string name)
        {
            var part = book.GetEntry(name);
            if (part == null) throw new InvalidDataException("工作簿缺少 " + name);
            return XmlReader.Create(part.Open(), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CloseInput = true, MaxCharactersInDocument = 268435456 });
        }
        internal static XElement Part(ZipArchive book, string name)
        {
            using (var reader = Reader(book, name)) return XElement.Load(reader);
        }
        internal static XElement OptionalPart(ZipArchive book, string name)
        {
            return book.GetEntry(name) == null ? null : Part(book, name);
        }
        internal static string RichText(XElement e)
        {
            return string.Concat(e.Descendants().Where(t => t.Name.LocalName == "t" && t.Parent.Name.LocalName != "rPh").Select(t => t.Value));
        }

        internal static string SharedString(List<string> strings, string raw)
        {
            int index;
            if (!int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out index) || index < 0 || index >= strings.Count)
                throw new InvalidDataException("共享字符串索引无效。");
            return strings[index];
        }

        internal SavedWorkbook(string path, IEnumerable<ExcelLinkMetadata> requested)
        {
            var fields = requested.ToList();
            using (var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var book = new ZipArchive(file, ZipArchiveMode.Read))
            {
                var targets = Part(book, "xl/_rels/workbook.xml.rels").Elements()
                    .Where(r => (string)r.Attribute("TargetMode") != "External")
                    .ToDictionary(r => (string)r.Attribute("Id"), r => (string)r.Attribute("Target"));
                var workbook = Part(book, "xl/workbook.xml");
                var sheets = workbook.Descendants().Where(e => e.Name.LocalName == "sheet")
                    .ToDictionary(e => (string)e.Attribute("name"), e => e.Attributes().First(a => a.Name.LocalName == "id").Value, StringComparer.OrdinalIgnoreCase);
                var styles = WorkbookStyles.Load(workbook, OptionalPart(book, "xl/styles.xml"));
                List<string> strings = null;
                foreach (var group in fields.GroupBy(m => m.SheetName, StringComparer.OrdinalIgnoreCase))
                {
                    string rel, target;
                    if (!sheets.TryGetValue(group.Key, out rel) || !targets.TryGetValue(rel, out target))
                    {
                        foreach (var m in group) failures[Key(group.Key, m.Address)] = "找不到工作表。";
                        continue;
                    }
                    var wanted = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var m in group)
                    {
                        string address;
                        if (!FieldSyntax.TryAddress(m.Address, out address))
                            failures[Key(group.Key, m.Address)] = "不是有效的单个 A1 地址。";
                        else
                            wanted.Add(address);
                    }
                    var uri = new Uri(new Uri("https://package.invalid/xl/workbook.xml"), target);
                    if (uri.Host != "package.invalid") throw new InvalidDataException("无效的工作表路径。");
                    int rowIndex = 0, colIndex = 0;
                    using (var r = Reader(book, Uri.UnescapeDataString(uri.AbsolutePath.TrimStart('/'))))
                    {
                        while (wanted.Count != 0 && r.Read())
                        {
                            if (r.NodeType != XmlNodeType.Element) continue;
                            if (r.LocalName == "row")
                            {
                                string rowAttr = r.GetAttribute("r");
                                int parsedRow;
                                rowIndex = int.TryParse(rowAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsedRow) ? parsedRow : rowIndex + 1;
                                colIndex = 0;
                                continue;
                            }
                            if (r.LocalName != "c") continue;
                            colIndex++;
                            string addr = r.GetAttribute("r");
                            if (string.IsNullOrEmpty(addr))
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
                            if (!wanted.Remove(addr)) continue;
                            string key = Key(group.Key, addr);
                            XElement cell;
                            using (var sub = r.ReadSubtree()) cell = XElement.Load(sub);
                            var ns = cell.Name.Namespace;
                            bool formula = cell.Element(ns + "f") != null;
                            if (formula) formulas.Add(key);
                            string raw = (string)cell.Element(ns + "v"), type = (string)cell.Attribute("t");
                            if (type == "e") { failures[key] = "Excel 错误 " + raw; continue; }
                            if (type == "inlineStr") { values[key] = RichText(cell); continue; }
                            if (string.IsNullOrEmpty(raw))
                            {
                                if (formula) failures[key] = "公式没有缓存结果，请用 Excel 重算并保存。";
                                else values[key] = "";
                                continue;
                            }
                            try
                            {
                                if (type == "s")
                                {
                                    if (strings == null)
                                    {
                                        var sst = OptionalPart(book, "xl/sharedStrings.xml");
                                        strings = sst == null ? new List<string>() : sst.Elements().Where(e => e.Name.LocalName == "si").Select(RichText).ToList();
                                    }
                                    values[key] = SharedString(strings, raw);
                                }
                                else if (type == "b") values[key] = raw == "1" ? "TRUE" : "FALSE";
                                else if (type == null || type == "n")
                                {
                                    double number = double.Parse(raw, NumberStyles.Float, CultureInfo.InvariantCulture);
                                    string format;
                                    if (styles.TryDateFormat((string)cell.Attribute("s"), out format))
                                    {
                                        values[key] = ExcelDates.FromSerial(number, styles.Date1904);
                                        dateFormats[key] = format;
                                    }
                                    else values[key] = number;
                                }
                                else if (type == "d")
                                {
                                    string format;
                                    if (styles.TryDateFormat((string)cell.Attribute("s"), out format))
                                        dateFormats[key] = format;
                                    DateTime parsed;
                                    values[key] = DateTime.TryParse(raw, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out parsed) ? (object)parsed : raw;
                                }
                                else values[key] = raw;
                            }
                            catch (Exception ex)
                            {
                                failures[key] = ex.Message;
                            }
                        }
                    }
                    foreach (var missing in wanted)
                        values[Key(group.Key, missing)] = "";
                }
            }
        }
    }
}
