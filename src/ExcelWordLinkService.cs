using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Reflection;
using System.Windows.Forms;

namespace Excelink.Word
{
    internal sealed partial class ExcelWordLinkService
    {
        private const string TagPrefix = ComIdentity.Prefix + "3|";
        private const string VariablePrefix = ComIdentity.Prefix + "L_";
        private readonly dynamic _wordApplication;
        private dynamic CurrentDocument()
        {
            if (_wordApplication.ActiveProtectedViewWindow != null || _wordApplication.Documents.Count == 0)
                throw new InvalidOperationException("请先打开可编辑的 Word 文档。");
            dynamic doc = _wordApplication.ActiveDocument;
            DevSession.RequireFile((string)doc.FullName);
            return doc;
        }

        internal ExcelWordLinkService(dynamic wordApplication)
        {
            _wordApplication = wordApplication;
        }

        // Word returns the instructional placeholder as Range.Text, including on PDF export.
        static string ControlText(dynamic control)
        {
            return control.ShowingPlaceholderText ? "" :
                Convert.ToString(control.Range.Text, CultureInfo.CurrentCulture).Trim('\r', '\a');
        }

        static void SetControlText(dynamic control, string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                // An empty placeholder resets Word's default prompt. Use a single space instead.
                if (!control.ShowingPlaceholderText || (string)control.Range.Text != " ")
                    // Both optional Word object arguments require VT_DISPATCH, even when null.
                    control.SetPlaceholderText(new DispatchWrapper(null), new DispatchWrapper(null), " ");
                if (!control.ShowingPlaceholderText) control.Range.Text = "";
            }
            else if (ControlText(control) != value)
                control.Range.Text = value;
        }

        internal List<ExcelLinkInfo> GetDocumentLinks()
        {
            var result = new List<ExcelLinkInfo>();
            dynamic document = CurrentDocument();
            dynamic controls = document.ContentControls;
            int count = controls.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic control = null;
                string current = "";
                try
                {
                    control = GetWordItem(controls, i);
                    try { current = ControlText(control); }
                    catch { }
                    ExcelLinkMetadata metadata = ReadMetadata(document, control);
                    if (metadata == null)
                    {
                        continue;
                    }
                    result.Add(new ExcelLinkInfo
                    {
                        Metadata = metadata,
                        CurrentValue = current,
                        ControlIndex = i
                    });
                }
                catch (Exception e)
                {
                    string tag = "";
                    try { tag = Convert.ToString(control.Tag, CultureInfo.InvariantCulture); } catch { }
                    if (tag.StartsWith(TagPrefix, StringComparison.Ordinal) || tag.StartsWith(ComIdentity.Prefix + "|", StringComparison.Ordinal))
                    {
                        result.Add(new ExcelLinkInfo
                        {
                            Metadata = new ExcelLinkMetadata { LinkId = "BROKEN|" + i, FieldId = "(损坏)", FormatKind = "Auto" },
                            CurrentValue = current,
                            ControlIndex = i,
                            Broken = true,
                            Error = e.Message
                        });
                    }
                }
            }
            return result;
        }

        internal string UpdateLinkFormat(string linkId, string formatKind, int decimals, bool thousands, bool zeroAsDash, bool negativeParentheses)
        {
            dynamic document = Editable();
            var links = GetDocumentLinks().Where(x => !x.Broken).ToList();
            var selected = links.FirstOrDefault(x => string.Equals(x.Metadata.LinkId, linkId, StringComparison.Ordinal));
            if (selected == null) throw new InvalidOperationException("没有找到选中的联动字段。");
            var targets = links.Where(x => CI.Equals(x.Metadata.FieldId, selected.Metadata.FieldId) &&
                (selected.Metadata.FieldId != "LEGACY" || x.ControlIndex == selected.ControlIndex)).ToList();
            string kind = string.IsNullOrWhiteSpace(formatKind) ? "Auto" : formatKind;
            int places = Math.Max(0, Math.Min(8, decimals));
            var mapped = targets.Where(x => x.Metadata.Mapped).ToList();
            if (mapped.Count == 0)
            {
                foreach (var item in targets)
                {
                    item.Metadata.FormatKind = kind;
                    item.Metadata.Decimals = places;
                    item.Metadata.Thousands = thousands;
                    item.Metadata.ZeroAsDash = zeroAsDash;
                    item.Metadata.NegativeParentheses = negativeParentheses;
                    SaveMetadata(document, item.Metadata);
                }
                return "格式已保存。导入映射或更新 Word 时应用。";
            }
            dynamic undo = _wordApplication.UndoRecord;
            undo.StartCustomRecord("应用字段格式");
            try
            {
                foreach (var group in mapped.GroupBy(x => x.Metadata.WorkbookPath, StringComparer.OrdinalIgnoreCase))
                {
                    using (var source = new Source(group.Key, group.Select(x => x.Metadata)))
                    {
                        foreach (var item in group)
                        {
                            var metadata = item.Metadata;
                            metadata.FormatKind = kind;
                            metadata.Decimals = places;
                            metadata.Thousands = thousands;
                            metadata.ZeroAsDash = zeroAsDash;
                            metadata.NegativeParentheses = negativeParentheses;
                            object raw = source.Read(metadata);
                            string text = source.Display(raw, metadata);
                            if (metadata.Writable) metadata.Baseline = Stamp(raw);
                            SaveMetadata(document, metadata);
                            dynamic control = ControlFor(item);
                            SetControlText(control, text);
                        }
                    }
                }
                foreach (var item in targets.Where(x => !x.Metadata.Mapped))
                {
                    item.Metadata.FormatKind = kind;
                    item.Metadata.Decimals = places;
                    item.Metadata.Thousands = thousands;
                    item.Metadata.ZeroAsDash = zeroAsDash;
                    item.Metadata.NegativeParentheses = negativeParentheses;
                    SaveMetadata(document, item.Metadata);
                }
            }
            finally { undo.EndCustomRecord(); }
            return "已更新格式并刷新 " + selected.Metadata.FieldId + " 共 " + targets.Count + " 处。";
        }

        // Native Open XML workbooks never use an Excel COM server. Binary .xls retains
        // a private read-only instance, with statically bound cleanup after Close/Quit.
        private sealed class Source : IDisposable
        {
            private readonly SavedWorkbook saved;
            private dynamic app, books, book;
            internal Source(string path, IEnumerable<ExcelLinkMetadata> links)
            {
                DevSession.RequireFile(path);
                if (!File.Exists(path)) throw new FileNotFoundException("底稿无法访问，原值已保留。", path);
                if (!string.Equals(Path.GetExtension(path), ".xls", StringComparison.OrdinalIgnoreCase))
                {
                    saved = new SavedWorkbook(path, links);
                    return;
                }
                try
                {
                    app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
                    app.Visible = false;
                    app.ScreenUpdating = false;
                    app.AutomationSecurity = 3;
                    app.DisplayAlerts = false;
                    app.EnableEvents = false;
                    books = app.Workbooks;
                    book = books.Open(path, UpdateLinks: 0, ReadOnly: true, AddToMru: false, IgnoreReadOnlyRecommended: true, Notify: false);
                }
                catch { Dispose(); throw; }
            }
            internal string Display(object raw, ExcelLinkMetadata metadata)
            {
                if (raw is DateTime && saved != null)
                    return ExcelDates.Format((DateTime)raw, saved.DateFormat(metadata));
                return FormatValue(raw, metadata);
            }

            internal object Read(ExcelLinkMetadata metadata)
            {
                if (saved != null) return saved.Read(metadata);
                dynamic sheets = null, sheet = null, cell = null;
                try
                {
                    sheets = book.Worksheets;
                    sheet = sheets.Item(metadata.SheetName);
                    cell = sheet.Range[metadata.Address];
                    object raw = cell.Value2;
                    if (raw is double)
                    {
                        string format = Convert.ToString(cell.NumberFormat, CultureInfo.InvariantCulture);
                        if (ExcelDates.IsDateFormat(0, format))
                            return ExcelDates.Format(ExcelDates.FromSerial((double)raw, (bool)book.Date1904), format);
                    }
                    return raw;
                }
                finally { ReleaseCom((object)cell); ReleaseCom((object)sheet); ReleaseCom((object)sheets); }
            }
            public void Dispose()
            {
                if ((object)book != null) { try { book.Close(false); } catch {} ReleaseCom((object)book); book=null; }
                ReleaseCom((object)books);
                books = null;
                if ((object)app != null) { try { app.Quit(); } catch {} ReleaseCom((object)app); app=null; }
            }
        }

        internal string RefreshAllLinks()
        {
            dynamic document = Editable();
            var links = GetDocumentLinks();
            int updated = 0;
            var errors = new List<string>();
            int broken = links.Count(i => i.Broken);
            if (broken > 0) errors.Add("损坏链接 " + broken + " 处，已跳过。");
            int unmapped = links.Count(i => !i.Broken && !i.Metadata.Mapped);
            if(unmapped>0) errors.Add("待映射 "+unmapped+" 处，已保留。");
            dynamic undo = _wordApplication.UndoRecord;
            undo.StartCustomRecord("更新全文档");
            try
            {
                foreach (var group in links.Where(i => !i.Broken && i.Metadata.Mapped).GroupBy(i => i.Metadata.WorkbookPath, StringComparer.OrdinalIgnoreCase))
                {
                    try
                    {
                        using (var source = new Source(group.Key, group.Select(i => i.Metadata)))
                        {
                            foreach (var link in group)
                            {
                                var m = link.Metadata;
                                try
                                {
                                    object raw = source.Read(m);
                                    string value = source.Display(raw, m);
                                    dynamic control = GetWordItem(document.ContentControls, link.ControlIndex);
                                    string tag = (string)control.Tag;
                                    if (tag != TagPrefix + m.LinkId && "LEGACY|" + tag != m.LinkId)
                                        throw new InvalidOperationException("控件位置已改变，请重新载入。");
                                    if ((string)control.Title != ComIdentity.Title + " | " + m.FieldId)
                                        control.Title = ComIdentity.Title + " | " + m.FieldId;
                                    SetControlText(control, value);
                                    if (m.Writable && m.Baseline != Stamp(raw)) { m.Baseline = Stamp(raw); SaveMetadata(document, m); }
                                    updated++;
                                }
                                catch (Exception e) { errors.Add(m.FieldId + " " + e.Message); }
                            }
                        }
                    }
                    catch (Exception e) { errors.Add(Path.GetFileName(group.Key) + " " + e.Message); }
                }
            }
            finally { undo.EndCustomRecord(); }
            string diagnostics = string.Join(Environment.NewLine, errors);
            return "更新完成。已更新 " + updated + " 个字段，跳过 " + (links.Count-updated) + " 个字段。" +
                (errors.Count == 0 ? "" : Environment.NewLine + diagnostics);
        }

        internal string SelectMappingFileAndLoad()
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "选择批量映射文件";
                dialog.Filter = "字段映射 (*.xlsx;*.xlsm;*.json;*.csv)|*.xlsx;*.xlsm;*.json;*.csv";
#if !EXCELINK_RELEASE
                dialog.InitialDirectory = (string)CurrentDocument().Path;
                dialog.RestoreDirectory = true;
#endif
                dialog.CheckFileExists = true;
                if (dialog.ShowDialog() != DialogResult.OK)
                {
                    return "未选择映射文件。";
                }
                return ImportFields(dialog.FileName);
            }
        }

        private static MappingDocument ReadMapping(string mappingPath)
        {
            var serializer = new DataContractJsonSerializer(typeof(MappingDocument));
            using (FileStream stream = File.OpenRead(mappingPath))
            {
                return (MappingDocument)serializer.ReadObject(stream);
            }
        }

        private static void SetMetadata(dynamic document, dynamic control, ExcelLinkMetadata metadata)
        {
            control.Title = ComIdentity.Title + " | " + metadata.FieldId;
            control.Tag = TagPrefix + metadata.LinkId;
            SaveMetadata(document, metadata);
        }

        private static void SaveMetadata(dynamic document, ExcelLinkMetadata metadata)
        {
            string variableName = VariablePrefix + metadata.LinkId;
            var stored = metadata.Clone();
            if(!stored.Writable) stored.WorkbookPath=PackPath(document,metadata.WorkbookPath);
            string value = stored.ToStorage();
            try
            {
                dynamic variable = GetWordNamedItem(document.Variables, variableName);
                variable.Value = value;
            }
            catch
            {
                document.Variables.Add(variableName, value);
            }
        }

        private static ExcelLinkMetadata ReadMetadata(dynamic document, dynamic control)
        {
            string tag = Convert.ToString(control.Tag, CultureInfo.InvariantCulture);
            if (tag.StartsWith(TagPrefix, StringComparison.Ordinal))
            {
                string linkId = tag.Substring(TagPrefix.Length);
                try
                {
                    string stored = Convert.ToString(GetWordNamedItem(document.Variables, VariablePrefix + linkId).Value, CultureInfo.InvariantCulture);
                    var m = ExcelLinkMetadata.FromStorage(stored);
                    if (m == null || m.LinkId != linkId) throw new InvalidDataException("链接记录不完整。");
                    m.WorkbookPath=ResolvePath(document,m.WorkbookPath);
                    return m;
                }
                catch (Exception e)
                {
                    throw new InvalidDataException("读取链接 "+linkId+" 失败。"+e.Message,e);
                }
            }

            if (tag.StartsWith(ComIdentity.Prefix + "|", StringComparison.Ordinal))
            {
                string[] parts = tag.Split(new[] { '|' }, 4);
                if (parts.Length == 4)
                {
                    return new ExcelLinkMetadata
                    {
                        LinkId = "LEGACY|" + tag,
                        FieldId = "LEGACY",
                        WorkbookPath = parts[1],
                        SheetName = parts[2],
                        Address = parts[3],
                        FormatKind = "Auto"
                    };
                }
            }
            return null;
        }

        private static string FormatValue(object value, ExcelLinkMetadata metadata)
        {
            if (value == null || value is DBNull)
            {
                return string.Empty;
            }

            if (value is string && (metadata.FormatKind=="Text" || metadata.FormatKind=="Auto")) return (string)value;
            if (value is DateTime) return ExcelDates.Format((DateTime)value);
            double number;
            if (TryGetDouble(value, out number))
            {
                if (metadata != null && metadata.ZeroAsDash && Math.Abs(number) < 0.0000000001)
                {
                    return "-";
                }
                string kind = metadata == null ? "Auto" : metadata.FormatKind;
                if (string.Equals(kind, "Percent", StringComparison.OrdinalIgnoreCase))
                {
                    number *= 100.0;
                }
                if (string.Equals(kind, "Number", StringComparison.OrdinalIgnoreCase) || string.Equals(kind, "Percent", StringComparison.OrdinalIgnoreCase))
                {
                    int decimals = metadata == null ? 0 : Math.Max(0, Math.Min(8, metadata.Decimals));
                    string format = metadata != null && metadata.Thousands ? "#,##0" : "0";
                    if (decimals > 0)
                    {
                        format += "." + new string('0', decimals);
                    }
                    bool negative = number < 0;
                    string result = Math.Abs(number).ToString(format, CultureInfo.InvariantCulture);
                    if (negative)
                    {
                        result = metadata != null && metadata.NegativeParentheses ? "(" + result + ")" : "-" + result;
                    }
                    if (string.Equals(kind, "Percent", StringComparison.OrdinalIgnoreCase))
                    {
                        result += "%";
                    }
                    return result;
                }
                return number.ToString(CultureInfo.InvariantCulture);
            }
            return Convert.ToString(value, CultureInfo.CurrentCulture) ?? string.Empty;
        }

        private static dynamic GetWordItem(dynamic collection, int index)
        {
            object itemIndex = index;
            try
            {
                return collection.Item(ref itemIndex);
            }
            catch
            {
                return collection.Item(index);
            }
        }

        private static dynamic GetWordNamedItem(dynamic collection, string name)
        {
            object itemName = name;
            try
            {
                return collection.Item(ref itemName);
            }
            catch
            {
                return collection.Item(name);
            }
        }

        private static bool TryGetDouble(object value, out double number)
        {
            if (value is double) { number = (double)value; return true; }
            if (value is float) { number = (float)value; return true; }
            if (value is decimal) { number = Convert.ToDouble(value, CultureInfo.InvariantCulture); return true; }
            return double.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out number);
        }

        private static void ReleaseCom(object value)
        {
            try
            {
                if (value != null && Marshal.IsComObject(value))
                {
                    Marshal.FinalReleaseComObject(value);
                }
            }
            catch
            {
            }
        }
    }
}
