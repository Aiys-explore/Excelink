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
        private const string TagPrefix = "EXCELINK3|";
        private const string VariablePrefix = "EXCELINKL_";
        private readonly dynamic _wordApplication;
        private dynamic CurrentDocument()
        {
            if (_wordApplication.ActiveProtectedViewWindow != null || _wordApplication.Documents.Count == 0)
                throw new InvalidOperationException("请先打开可编辑的 Word 文档。");
            return _wordApplication.ActiveDocument;
        }
        internal string LastRefreshDiagnostics { get; private set; }

        internal ExcelWordLinkService(dynamic wordApplication)
        {
            _wordApplication = wordApplication;
        }

        internal List<ExcelLinkInfo> GetDocumentLinks()
        {
            var result = new List<ExcelLinkInfo>();
            dynamic document = CurrentDocument();
            dynamic controls = document.ContentControls;
            int count = controls.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic control = GetWordItem(controls, i);
                ExcelLinkMetadata metadata = ReadMetadata(document, control);
                if (metadata == null)
                {
                    continue;
                }
                result.Add(new ExcelLinkInfo
                {
                    Metadata = metadata,
                    CurrentValue = Convert.ToString(control.Range.Text, CultureInfo.CurrentCulture).Trim('\r', '\a'),
                    ControlIndex = i
                });
            }
            return result;
        }

        internal string UpdateLinkFormat(string linkId, string formatKind, int decimals, bool thousands, bool zeroAsDash, bool negativeParentheses)
        {
            dynamic document = CurrentDocument();
            dynamic controls = document.ContentControls;
            int count = controls.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic control = GetWordItem(controls, i);
                ExcelLinkMetadata metadata = ReadMetadata(document, control);
                if (metadata == null || !string.Equals(metadata.LinkId, linkId, StringComparison.Ordinal))
                {
                    continue;
                }

                metadata.FormatKind = string.IsNullOrWhiteSpace(formatKind) ? "Auto" : formatKind;
                metadata.Decimals = Math.Max(0, Math.Min(8, decimals));
                metadata.Thousands = thousands;
                metadata.ZeroAsDash = zeroAsDash;
                metadata.NegativeParentheses = negativeParentheses;
                if (!metadata.Mapped)
                {
                    SaveMetadata(document,metadata);
                    return "格式已保存。导入映射或更新 Word 时应用。";
                }
                using (var source = new Source(metadata.WorkbookPath, new[]{metadata}))
                {
                    object raw=source.Read(metadata);
                    string text = FormatValue(raw, metadata);
                    if(metadata.Writable) metadata.Baseline=Stamp(raw);
                    SaveMetadata(document, metadata);
                    control.Range.Text = text;
                }
                return "已更新格式并刷新 " + metadata.FieldId + "。";
            }
            throw new InvalidOperationException("没有找到选中的联动字段。");
        }

        // Native Open XML workbooks never use an Excel COM server. Binary .xls retains
        // a private read-only instance, with statically bound cleanup after Close/Quit.
        private sealed class Source : IDisposable
        {
            private readonly SavedWorkbook saved;
            private dynamic app, book;
            internal Source(string path, IEnumerable<ExcelLinkMetadata> links)
            {
                if (!File.Exists(path)) throw new FileNotFoundException("底稿无法访问，原值已保留。", path);
                if (!string.Equals(Path.GetExtension(path), ".xls", StringComparison.OrdinalIgnoreCase))
                {
                    saved = new SavedWorkbook(path, links);
                    return;
                }
                try
                {
                    app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
                    app.AutomationSecurity = 3;
                    app.DisplayAlerts = false;
                    app.EnableEvents = false;
                    book = app.Workbooks.Open(path, UpdateLinks: 0, ReadOnly: true, AddToMru: false, IgnoreReadOnlyRecommended: true, Notify: false);
                }
                catch { Dispose(); throw; }
            }
            internal object Read(ExcelLinkMetadata metadata)
            {
                if (saved != null) return saved.Read(metadata);
                dynamic sheet = null, cell = null;
                try
                {
                    sheet = book.Worksheets.Item(metadata.SheetName);
                    cell = sheet.Range[metadata.Address];
                    return cell.Value2;
                }
                finally { ReleaseCom((object)cell); ReleaseCom((object)sheet); }
            }
            public void Dispose()
            {
                if ((object)book != null) { try { book.Close(false); } catch {} ReleaseCom((object)book); book=null; }
                if ((object)app != null) { try { app.Quit(); } catch {} ReleaseCom((object)app); app=null; }
            }
        }

        internal string RefreshAllLinks()
        {
            dynamic document = CurrentDocument();
            var links = GetDocumentLinks();
            int updated = 0;
            var errors = new List<string>();
            int unmapped = links.Count(i=>!i.Metadata.Mapped);
            if(unmapped>0) errors.Add("待映射 "+unmapped+" 处，已保留。");
            foreach (var group in links.Where(i=>i.Metadata.Mapped).GroupBy(i=>i.Metadata.WorkbookPath, StringComparer.OrdinalIgnoreCase))
            {
                try
                {
                    using (var source = new Source(group.Key, group.Select(i=>i.Metadata)))
                    {
                        foreach (var link in group)
                        {
                            var m = link.Metadata;
                            try
                            {
                                object raw=source.Read(m);
                                string value = FormatValue(raw, m);
                                dynamic control = GetWordItem(document.ContentControls, link.ControlIndex);
                                string tag = (string)control.Tag;
                                if (tag != TagPrefix + m.LinkId && "LEGACY|" + tag != m.LinkId)
                                    throw new InvalidOperationException("控件位置已改变，请重新载入。");
                                if ((string)control.Title != "Excelink | " + m.FieldId)
                                    control.Title = "Excelink | " + m.FieldId;
                                if (link.CurrentValue != value) control.Range.Text = value;
                                if(m.Writable && m.Baseline!=Stamp(raw)) {m.Baseline=Stamp(raw); SaveMetadata(document,m);}
                                updated++;
                            }
                            catch (Exception e) { errors.Add(m.FieldId + " " + e.Message); }
                        }
                    }
                }
                catch (Exception e) { errors.Add(Path.GetFileName(group.Key) + " " + e.Message); }
            }
            LastRefreshDiagnostics = string.Join(Environment.NewLine, errors);
            return "更新完成。已更新 " + updated + " 个字段，跳过 " + (links.Count-updated) + " 个字段。" +
                (errors.Count == 0 ? "" : Environment.NewLine + LastRefreshDiagnostics);
        }

        internal string SelectMappingFileAndLoad()
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "选择批量映射文件";
                dialog.Filter = "字段映射 (*.xlsx;*.json;*.csv)|*.xlsx;*.json;*.csv";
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
            control.Title = "Excelink | " + metadata.FieldId;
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

            if (tag.StartsWith("EXCELINK|", StringComparison.Ordinal))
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

        [DataContract]
        private sealed class MappingDocument
        {
            [DataMember(Name = "workbook")]
            internal string workbook { get; set; }
            [DataMember(Name = "fields")]
            internal List<MappingField> fields { get; set; }
        }

        [DataContract]
        private sealed class MappingField
        {
            internal int Line;
            [DataMember(Name = "id")]
            internal string id { get; set; }
            [DataMember(Name = "sheet")]
            internal string sheet { get; set; }
            [DataMember(Name = "cell")]
            internal string cell { get; set; }
            [DataMember(Name = "writable")]
            internal bool writable { get; set; }
            [DataMember(Name = "word_display")]
            internal string word_display { get; set; }
        }
    }
}
