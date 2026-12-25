using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace Excelink.Word
{
    internal static class MappingImport
    {
        internal static bool SimpleName(string s)
        {
            return !string.IsNullOrWhiteSpace(s) && s.IndexOfAny(Path.GetInvalidFileNameChars()) < 0 && Path.GetFileName(s) == s
                && new[] { ".xlsx", ".xlsm" }.Contains(Path.GetExtension(s), FieldSyntax.Comparer);
        }

        internal static MappingDocument ReadXlsx(string file)
        {
            var rows = SavedWorkbook.MappingRows(file);
            string[] header;
            if (!rows.TryGetValue(5, out header) ||
                !FieldSyntax.Comparer.Equals(header[0], "id") ||
                !FieldSyntax.Comparer.Equals(header[1], "sheet") ||
                !FieldSyntax.Comparer.Equals(header[2], "cell") ||
                !(header[3] == "" || FieldSyntax.Comparer.Equals(header[3], "writable")))
                throw new InvalidDataException("Mapping 第 5 行表头应为 id、sheet、cell，可选第四列 writable。");
            bool writableColumn = FieldSyntax.Comparer.Equals(header[3], "writable");
            string book = rows.ContainsKey(3) ? rows[3][1] : "";
            if (book.Length > 0 && !SimpleName(book))
                throw new InvalidDataException("Mapping!B3 只填同目录底稿文件名（含 .xlsx 或 .xlsm），留空则导入时选择。");
            var result = new MappingDocument { workbook = book, fields = new List<MappingField>() };
            var seen = new HashSet<string>(FieldSyntax.Comparer);
            foreach (var line in rows.Keys.Where(x => x > 5))
            {
                string[] r = rows[line];
                if (r[1] == "" && r[2] == "") continue;
                string prefix = "Mapping 第 " + line + " 行，";
                if (!FieldSyntax.IsFieldId(r[0])) throw new InvalidDataException(prefix + "字段名为空或无效。");
                if (!seen.Add(r[0])) throw new InvalidDataException(prefix + "重复字段 " + r[0]);
                if (r[1] == "" || r[2] == "") throw new InvalidDataException(prefix + "请同时填写工作表和单元格，或同时留空。");
                string cell;
                try { cell = FieldSyntax.Address(r[2]); }
                catch (InvalidDataException ex) { throw new InvalidDataException(prefix + ex.Message); }
                bool writable = false;
                if (writableColumn && r[3] != "")
                {
                    string flag = r[3].ToLowerInvariant();
                    if (!new[] { "true", "false", "1", "0" }.Contains(flag))
                        throw new InvalidDataException(prefix + "writable 请填 true 或 false。");
                    writable = flag == "true" || flag == "1";
                }
                result.fields.Add(new MappingField { id = r[0], sheet = r[1], cell = cell, writable = writable, Line = line });
            }
            return result;
        }
    }
}
