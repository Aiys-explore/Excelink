using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Excelink.Word
{
    internal static class CsvMapping
    {
        internal static MappingDocument Read(string file)
        {
            string text = ReadText(file);
            var rows = new List<MappingField>();
            int line = 0, columns = 0;
            bool headerSeen = false;
            using (var reader = new StringReader(text))
            {
                string row;
                while ((row = reader.ReadLine()) != null)
                {
                    line++;
                    if (string.IsNullOrWhiteSpace(row)) continue;
                    var parts = Split(row);
                    if (parts == null) throw new InvalidDataException("CSV 第 " + line + " 行格式错误。");
                    if (!headerSeen)
                    {
                        columns = parts.Count;
                        if (!Regex.IsMatch(string.Join(",", parts), @"^id,sheet,cell(,writable)?$", RegexOptions.IgnoreCase))
                            throw new InvalidDataException("CSV 表头请使用 id,sheet,cell,writable");
                        headerSeen = true;
                        continue;
                    }
                    if (parts.Count != columns) throw new InvalidDataException("CSV 列数与表头不一致，行 " + line);
                    string flag = parts.Count == 4 ? parts[3].ToLowerInvariant() : "";
                    if (!new[] { "", "true", "false", "1", "0" }.Contains(flag))
                        throw new InvalidDataException("第 " + line + " 行 writable 请填 true 或 false。");
                    rows.Add(new MappingField { id = parts[0], sheet = parts[1], cell = parts[2], writable = flag == "true" || flag == "1", Line = line });
                }
            }
            if (!headerSeen) throw new InvalidDataException("CSV 缺少表头。请使用 id,sheet,cell,writable");
            return new MappingDocument { fields = rows };
        }

        internal static string ReadText(string file)
        {
            byte[] bytes = File.ReadAllBytes(file);
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
            try
            {
                return new UTF8Encoding(false, true).GetString(bytes);
            }
            catch (DecoderFallbackException)
            {
                Encoding gbk = TryGbk();
                if (gbk == null)
                    throw new InvalidDataException("CSV 不是有效的 UTF-8。请用 Excel 另存为“CSV UTF-8”，或提供 GBK/ANSI 编码的中文 CSV。");
                string decoded = gbk.GetString(bytes);
                if (!LooksLikeMappingHeader(decoded))
                    throw new InvalidDataException("CSV 不是有效的 UTF-8，按 GBK 解码后也未识别到 id,sheet,cell 表头。请另存为 CSV UTF-8。");
                return decoded;
            }
        }

        static Encoding TryGbk()
        {
            try { return Encoding.GetEncoding(936); }
            catch (Exception)
            {
                try
                {
                    var providerType = Type.GetType("System.Text.CodePagesEncodingProvider, System.Text.Encoding.CodePages");
                    if (providerType != null)
                    {
                        var instance = providerType.GetProperty("Instance").GetValue(null, null) as EncodingProvider;
                        if (instance != null) Encoding.RegisterProvider(instance);
                        return Encoding.GetEncoding(936);
                    }
                }
                catch { }
                return null;
            }
        }

        static bool LooksLikeMappingHeader(string text)
        {
            using (var reader = new StringReader(text ?? ""))
            {
                string row;
                while ((row = reader.ReadLine()) != null)
                {
                    if (string.IsNullOrWhiteSpace(row)) continue;
                    var parts = Split(row);
                    return parts != null && Regex.IsMatch(string.Join(",", parts), @"^id,sheet,cell(,writable)?$", RegexOptions.IgnoreCase);
                }
            }
            return false;
        }

        static List<string> Split(string row)
        {
            var parts = new List<string>();
            var value = new StringBuilder();
            bool quoted = false;
            for (int i = 0; i < row.Length; i++)
            {
                char c = row[i];
                if (c == '"')
                {
                    if (quoted && i + 1 < row.Length && row[i + 1] == '"') { value.Append('"'); i++; }
                    else quoted = !quoted;
                }
                else if (c == ',' && !quoted) { parts.Add(value.ToString().Trim()); value.Clear(); }
                else value.Append(c);
            }
            if (quoted || parts.Count + 1 < 3) return null;
            parts.Add(value.ToString().Trim());
            if (parts.Count < 3 || parts.Count > 4) return null;
            return parts;
        }
    }
}
