using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace Excelink.Word
{
    internal static class FieldSyntax
    {
        internal const string Pattern = @"[\p{L}\p{Nd}_][\p{L}\p{Nd}_.-]{0,49}";
        internal static readonly Regex Token = new Regex(@"(?<!\{)\{\{(" + Pattern + @")\}\}(?!\})", RegexOptions.CultureInvariant);
        internal static readonly StringComparer Comparer = StringComparer.OrdinalIgnoreCase;

        internal static bool IsFieldId(string value)
        {
            return !string.IsNullOrEmpty(value) && Regex.IsMatch(value, "^" + Pattern + "$");
        }

        internal static string Address(string input)
        {
            string normalized;
            if (!TryAddress(input, out normalized))
                throw new InvalidDataException("不是有效的单个 A1 地址：" + input);
            return normalized;
        }

        internal static bool TryAddress(string input, out string normalized)
        {
            normalized = null;
            var match = Regex.Match((input ?? "").Trim().ToUpperInvariant(), @"^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})$");
            if (!match.Success) return false;
            int row = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
            int column = match.Groups[1].Value.Aggregate(0, (n, c) => 26 * n + c - 'A' + 1);
            if (row > 1048576 || column > 16384) return false;
            normalized = match.Groups[1].Value + match.Groups[2].Value;
            return true;
        }

        internal static bool TryParseAddress(string input, out int column, out int row)
        {
            column = 0;
            row = 0;
            string normalized;
            if (!TryAddress(input, out normalized)) return false;
            var match = Regex.Match(normalized, @"^([A-Z]{1,3})([1-9][0-9]{0,6})$");
            column = match.Groups[1].Value.Aggregate(0, (n, c) => 26 * n + c - 'A' + 1);
            row = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
            return true;
        }

        internal static string ColumnName(int column)
        {
            if (column < 1) throw new ArgumentOutOfRangeException("column");
            string name = "";
            int n = column;
            while (n > 0)
            {
                n--;
                name = (char)('A' + n % 26) + name;
                n /= 26;
            }
            return name;
        }

        internal static bool IsMappingWorkbook(string path)
        {
            string ext = Path.GetExtension(path ?? "");
            return Comparer.Equals(ext, ".xlsx") || Comparer.Equals(ext, ".xlsm");
        }
    }
}
