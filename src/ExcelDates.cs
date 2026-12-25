using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Excelink.Word
{
    internal sealed class WorkbookStyles
    {
        internal bool Date1904;
        readonly List<int> _xfNumFmt = new List<int>();
        readonly Dictionary<int, string> _custom = new Dictionary<int, string>();

        internal static WorkbookStyles Load(XElement workbook, XElement styles)
        {
            var result = new WorkbookStyles();
            if (workbook != null)
            {
                var pr = workbook.Descendants().FirstOrDefault(e => e.Name.LocalName == "workbookPr");
                string flag = pr == null ? null : (string)pr.Attribute("date1904");
                result.Date1904 = flag == "1" || string.Equals(flag, "true", StringComparison.OrdinalIgnoreCase);
            }
            if (styles == null) return result;
            foreach (var fmt in styles.Descendants().Where(e => e.Name.LocalName == "numFmt"))
            {
                int id;
                if (int.TryParse((string)fmt.Attribute("numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out id))
                    result._custom[id] = (string)fmt.Attribute("formatCode") ?? "";
            }
            var cellXfs = styles.Descendants().FirstOrDefault(e => e.Name.LocalName == "cellXfs");
            if (cellXfs != null)
            {
                foreach (var xf in cellXfs.Elements().Where(e => e.Name.LocalName == "xf"))
                {
                    int id;
                    if (!int.TryParse((string)xf.Attribute("numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out id))
                        id = 0;
                    result._xfNumFmt.Add(id);
                }
            }
            return result;
        }

        internal bool IsDateStyle(string styleIndex)
        {
            int index;
            if (!int.TryParse(styleIndex, NumberStyles.Integer, CultureInfo.InvariantCulture, out index))
                index = 0;
            int numFmt = index >= 0 && index < _xfNumFmt.Count ? _xfNumFmt[index] : 0;
            string custom;
            _custom.TryGetValue(numFmt, out custom);
            return ExcelDates.IsDateFormat(numFmt, custom);
        }
    }

    internal static class ExcelDates
    {
        static readonly HashSet<int> BuiltInDates = new HashSet<int>
        {
            14, 15, 16, 17, 18, 19, 20, 21, 22,
            27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
            45, 46, 47,
            50, 51, 52, 53, 54, 55, 56, 57, 58
        };

        internal static bool IsDateFormat(int numFmtId, string formatCode)
        {
            if (BuiltInDates.Contains(numFmtId)) return true;
            if (string.IsNullOrWhiteSpace(formatCode)) return false;
            string cleaned = StripFormat(formatCode);
            return Regex.IsMatch(cleaned, "[ymdhsYMDHS]");
        }

        internal static DateTime FromSerial(double serial, bool date1904)
        {
            if (date1904) serial += 1462.0;
            return DateTime.FromOADate(serial);
        }

        internal static string Format(DateTime value)
        {
            if (value.TimeOfDay.TotalSeconds < 0.5)
                return value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            if (value.Date <= new DateTime(1899, 12, 31))
                return value.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
            return value.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }

        static string StripFormat(string format)
        {
            var text = new StringBuilder();
            bool quoted = false;
            for (int i = 0; i < format.Length; i++)
            {
                char c = format[i];
                if (c == '"') { quoted = !quoted; continue; }
                if (quoted) continue;
                if (c == '\\' && i + 1 < format.Length) { i++; continue; }
                if (c == '[')
                {
                    int end = format.IndexOf(']', i + 1);
                    if (end < 0) break;
                    i = end;
                    continue;
                }
                text.Append(c);
            }
            return text.ToString();
        }
    }
}
