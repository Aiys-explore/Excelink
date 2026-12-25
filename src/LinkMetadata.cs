using System;
using System.Globalization;
using System.Text;

namespace Excelink.Word
{
    internal sealed class ExcelLinkMetadata
    {
        internal string LinkId { get; set; }
        internal string FieldId { get; set; }
        internal string WorkbookPath { get; set; }
        internal string SheetName { get; set; }
        internal string Address { get; set; }
        internal bool Writable { get; set; }
        internal string Baseline { get; set; }
        internal bool Mapped { get { return !string.IsNullOrEmpty(WorkbookPath) && !string.IsNullOrEmpty(SheetName) && !string.IsNullOrEmpty(Address); } }
        internal string WordLocation { get; set; }
        internal string FormatKind { get; set; }
        internal int Decimals { get; set; }
        internal bool Thousands { get; set; }
        internal bool ZeroAsDash { get; set; }
        internal bool NegativeParentheses { get; set; }

        internal ExcelLinkMetadata()
        {
            LinkId = Guid.NewGuid().ToString("N").Substring(0, 12);
            FormatKind = "Auto";
            Decimals = 0;
            Thousands = true;
        }

        internal string ToStorage()
        {
            return string.Join("|", new[]
            {
                "v4",
                Encode(LinkId),
                Encode(FieldId),
                Encode(WorkbookPath),
                Encode(SheetName),
                Encode(Address),
                Encode(WordLocation),
                Encode(FormatKind),
                Decimals.ToString(CultureInfo.InvariantCulture),
                Thousands ? "1" : "0",
                ZeroAsDash ? "1" : "0",
                NegativeParentheses ? "1" : "0",
                Writable ? "1" : "0", Encode(Baseline)
            });
        }

        internal static ExcelLinkMetadata FromStorage(string storage)
        {
            if (string.IsNullOrWhiteSpace(storage))
            {
                return null;
            }

            string[] parts = storage.Split('|');
            if (parts.Length < 11 || (parts[0] != "v3" && parts[0] != "v4"))
            {
                return null;
            }

            var metadata = new ExcelLinkMetadata
            {
                LinkId = Decode(parts[1]),
                FieldId = Decode(parts[2]),
                WorkbookPath = Decode(parts[3]),
                SheetName = Decode(parts[4]),
                Address = Decode(parts[5]),
                WordLocation = Decode(parts[6]),
                FormatKind = Decode(parts[7])
            };
            int decimals;
            if (int.TryParse(parts[8], NumberStyles.Integer, CultureInfo.InvariantCulture, out decimals))
            {
                metadata.Decimals = Math.Max(0, Math.Min(8, decimals));
            }
            metadata.Thousands = parts[9] == "1";
            metadata.ZeroAsDash = parts[10] == "1";
            metadata.NegativeParentheses = parts.Length > 11 && parts[11] == "1";
            metadata.Writable = parts.Length > 13 && parts[12]=="1";
            metadata.Baseline = parts.Length > 13 ? Decode(parts[13]) : "";
            return metadata;
        }

        internal string FormatLabel()
        {
            string kind = string.IsNullOrWhiteSpace(FormatKind) ? "Auto" : FormatKind;
            string separator = Thousands ? "," : "无千分位";
            return kind + ", 小数位 " + Decimals + ", " + separator + (ZeroAsDash ? ", 零显示 -" : string.Empty);
        }

        internal ExcelLinkMetadata Clone()
        {
            return FromStorage(ToStorage());
        }

        private static string Encode(string value)
        {
            if (value == null)
            {
                value = string.Empty;
            }
            return Convert.ToBase64String(Encoding.UTF8.GetBytes(value));
        }

        private static string Decode(string value)
        {
            try
            {
                return Encoding.UTF8.GetString(Convert.FromBase64String(value ?? string.Empty));
            }
            catch
            {
                return string.Empty;
            }
        }
    }

    internal sealed class ExcelLinkInfo
    {
        internal ExcelLinkMetadata Metadata { get; set; }
        internal string CurrentValue { get; set; }
        internal int ControlIndex { get; set; }
        internal bool Broken { get; set; }
        internal string Error { get; set; }
    }
}
