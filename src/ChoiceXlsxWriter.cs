using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

internal sealed class BankLoanRow
{
    public int Order;
    public string NoticeDate;
    public string FundingParty;
    public double? FinanceAmtWan;
    public double? RatePercent;
    public string Currency;
    public string Term;
    public string StartDate;
    public string EndDate;
    public string OrgName;
    public string GroupOrgName;
    public string Source;
}

internal sealed class BankCreditRow
{
    public string EndDate;
    public string NoticeDate;
    public string InstName;
    public double? CreditQuota;
    public double? UnusedQuota;
    public double? UsedQuota;
    public double? UcdRatio;
    public int? CreditBankCount;
    public string Currency;
}

internal static class ChoiceXlsxWriter
{
    private static readonly string[] Headers =
    {
        "序号", "日期", "银行", "融资金额（万元）", "利率（%）", "原始币种",
        "期限", "起始日期", "截止日期", "融资方", "所属集团", "信息来源"
    };

    private static readonly string[] CreditHeaders =
    {
        "截止日期", "公告日期", "发行人名称", "授信额度(亿元)", "未使用授信额度(亿元)",
        "已使用授信额度(亿元)", "未使用的授信额度/有息债务", "授信银行数（家）", "币种"
    };

    private static readonly double[] ColumnWidths =
    {
        14, 13, 46.40625, 17, 14, 12.65625,
        12.65625, 13, 13, 23.203125, 12.65625, 12.65625
    };

    private static readonly double[] CreditColumnWidths =
    {
        14, 14, 34, 18, 22, 22, 26, 18, 12
    };

    internal static string SanitizeFileName(string raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return "unnamed-file";
        string replaced = Regex.Replace(raw, @"[/\\?*:|""<>~`\x00-\x1F]", "-");
        replaced = Regex.Replace(replaced, @"-+", "-").Trim('-', ' ');
        return replaced.Length == 0 ? "unnamed-file" : replaced;
    }

    internal static BankLoanRow MapApiRow(IDictionary<string, object> item, int order)
    {
        return new BankLoanRow
        {
            Order = order,
            NoticeDate = FormatDate(GetString(item, "NOTICE_DATE")),
            FundingParty = GetString(item, "FUNDING_PARTY") ?? "",
            FinanceAmtWan = FormatAmountWan(GetObject(item, "FINANCE_AMT")),
            RatePercent = FormatRateJs(GetObject(item, "RATE")),
            Currency = NonEmptyOrDash(GetString(item, "CURRENCY")),
            Term = NonEmptyOrDash(GetString(item, "TERM")),
            StartDate = FormatDate(GetString(item, "START_DATE")),
            EndDate = FormatDate(GetString(item, "END_DATE")),
            OrgName = GetString(item, "ORG_NAME") ?? "",
            GroupOrgName = GetString(item, "GROUP_ORG_NAME") ?? "",
            Source = NonEmptyOrDash(GetString(item, "SOURCE"))
        };
    }

    private static object GetObject(IDictionary<string, object> dict, string key)
    {
        object val;
        return dict != null && dict.TryGetValue(key, out val) ? val : null;
    }

    private static string GetString(IDictionary<string, object> dict, string key)
    {
        object val = GetObject(dict, key);
        return val == null ? null : Convert.ToString(val, CultureInfo.InvariantCulture);
    }

    private static string FormatDate(string raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return "-";
        string trimmed = raw.Trim();
        if (trimmed.Length >= 10 && trimmed[4] == '-' && trimmed[7] == '-')
            return trimmed.Substring(0, 10);
        DateTime dt;
        return DateTime.TryParse(trimmed, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt)
            ? dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            : trimmed;
    }

    private static string NonEmptyOrDash(string raw)
    {
        return string.IsNullOrEmpty(raw) ? "-" : raw;
    }

    internal static double? FormatAmountWan(object raw)
    {
        if (raw == null) return null;
        string text = Convert.ToString(raw, CultureInfo.InvariantCulture);
        if (string.IsNullOrWhiteSpace(text)) return null;
        decimal val;
        if (!decimal.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out val))
            return null;
        decimal wan = Math.Round(val / 10000m, 2, MidpointRounding.AwayFromZero);
        return (double)wan;
    }

    internal static BankCreditRow MapCreditApiRow(IDictionary<string, object> item)
    {
        return new BankCreditRow
        {
            EndDate = FormatDate(GetString(item, "END_DATE")),
            NoticeDate = FormatDate(GetString(item, "NOTICE_DATE")),
            InstName = NonEmptyOrDash(GetString(item, "INSTNAME")),
            CreditQuota = RoundJs(GetObject(item, "CREDIT_QUOTA"), 2),
            UnusedQuota = RoundJs(GetObject(item, "UNUSED_QUOTA"), 2),
            UsedQuota = RoundJs(GetObject(item, "USED_QUOTA"), 2),
            UcdRatio = RoundJs(GetObject(item, "UCD_RATIO"), 4),
            CreditBankCount = ParseNullableInt(GetObject(item, "CREDITBANKCOUNT")),
            Currency = "CNY"
        };
    }

    internal static double? RoundJs(object raw, int decimals)
    {
        if (raw == null) return null;
        string text = Convert.ToString(raw, CultureInfo.InvariantCulture);
        if (string.IsNullOrWhiteSpace(text)) return null;
        double d;
        if (!double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out d) || double.IsNaN(d) || double.IsInfinity(d))
            return null;
        decimal exactBinary = ToExactDecimal(d);
        decimal rounded = Math.Round(exactBinary, decimals, MidpointRounding.AwayFromZero);
        return (double)rounded;
    }

    private static int? ParseNullableInt(object raw)
    {
        if (raw == null) return null;
        string text = Convert.ToString(raw, CultureInfo.InvariantCulture);
        if (string.IsNullOrWhiteSpace(text)) return null;
        decimal d;
        if (!decimal.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out d))
            return null;
        return (int)Math.Round(d, 0, MidpointRounding.AwayFromZero);
    }

    internal static double? FormatRateJs(object raw)
    {
        return RoundJs(raw, 2);
    }

    private static decimal ToExactDecimal(double value)
    {
        long bits = BitConverter.DoubleToInt64Bits(value);
        bool negative = (bits & (1L << 63)) != 0;
        int exponent = (int)((bits >> 52) & 0x7FFL);
        long mantissa = bits & 0xFFFFFFFFFFFFFL;
        if (exponent == 0)
        {
            if (mantissa == 0) return 0m;
            exponent = 1 - 1023 - 52;
        }
        else
        {
            mantissa |= (1L << 52);
            exponent = exponent - 1023 - 52;
        }
        decimal result = mantissa;
        if (exponent > 0)
        {
            for (int i = 0; i < exponent; i++) result *= 2m;
        }
        else if (exponent < 0)
        {
            for (int i = 0; i < -exponent; i++) result /= 2m;
        }
        return negative ? -result : result;
    }

    internal static void WriteWorkbook(string targetPath, IList<BankLoanRow> rows)
    {
        string dir = Path.GetDirectoryName(Path.GetFullPath(targetPath));
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
        string tempPath = targetPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            BuildZipPackage(tempPath, rows);
            int actual = VerifyWorkbookRows(tempPath);
            if (actual != rows.Count)
                throw new InvalidDataException("生成的工作簿行数校验不一致：" + actual + " != " + rows.Count);
            if (File.Exists(targetPath)) File.Delete(targetPath);
            File.Move(tempPath, targetPath);
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
    }

    private static void BuildZipPackage(string path, IList<BankLoanRow> rows)
    {
        var sharedStrings = new List<string>();
        var stringIndex = new Dictionary<string, int>(StringComparer.Ordinal);
        Func<string, int> intern = s =>
        {
            string key = s ?? "";
            int idx;
            if (!stringIndex.TryGetValue(key, out idx))
            {
                idx = sharedStrings.Count;
                sharedStrings.Add(key);
                stringIndex[key] = idx;
            }
            return idx;
        };

        foreach (string h in Headers) intern(h);

        var sheetXml = new StringBuilder(Math.Max(4096, rows.Count * 240));
        sheetXml.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>");
        sheetXml.Append(@"<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">");
        sheetXml.Append(@"<dimension ref=""A1""/>");
        sheetXml.Append(@"<sheetViews><sheetView tabSelected=""1"" showRuler=""1"" showOutlineSymbols=""1"" defaultGridColor=""1"" colorId=""64"" zoomScale=""100"" workbookViewId=""0""/></sheetViews>");
        sheetXml.Append(@"<sheetFormatPr baseColWidth=""8"" defaultRowHeight=""15""/>");
        sheetXml.Append("<cols>");
        for (int i = 0; i < ColumnWidths.Length; i++)
        {
            int colNum = i + 1;
            sheetXml.AppendFormat(CultureInfo.InvariantCulture,
                @"<col min=""{0}"" max=""{0}"" width=""{1}"" customWidth=""1"" collapsed=""1""/>",
                colNum, ColumnWidths[i]);
        }
        sheetXml.Append("</cols><sheetData>");

        // Header row 1
        sheetXml.Append(@"<row r=""1"">");
        for (int c = 0; c < Headers.Length; c++)
        {
            int style = c == 0 ? 2 : 1;
            int sIdx = intern(Headers[c]);
            sheetXml.AppendFormat(CultureInfo.InvariantCulture,
                @"<c r=""{0}1"" s=""{1}"" t=""s""><v>{2}</v></c>",
                ColName(c), style, sIdx);
        }
        sheetXml.Append("</row>");

        // Data rows
        for (int i = 0; i < rows.Count; i++)
        {
            BankLoanRow r = rows[i];
            int rowNum = i + 2;
            sheetXml.AppendFormat(CultureInfo.InvariantCulture, @"<row r=""{0}"">", rowNum);
            sheetXml.AppendFormat(CultureInfo.InvariantCulture, @"<c r=""A{0}"" s=""5""><v>{1}</v></c>", rowNum, r.Order);
            AppendStringCell(sheetXml, "B", rowNum, 5, intern(r.NoticeDate));
            AppendStringCell(sheetXml, "C", rowNum, 5, intern(r.FundingParty));
            AppendNullableNumberCell(sheetXml, "D", rowNum, r.FinanceAmtWan, intern);
            AppendNullableNumberCell(sheetXml, "E", rowNum, r.RatePercent, intern);
            AppendStringCell(sheetXml, "F", rowNum, 5, intern(r.Currency));
            AppendStringCell(sheetXml, "G", rowNum, 5, intern(r.Term));
            AppendStringCell(sheetXml, "H", rowNum, 5, intern(r.StartDate));
            AppendStringCell(sheetXml, "I", rowNum, 5, intern(r.EndDate));
            AppendStringCell(sheetXml, "J", rowNum, 5, intern(r.OrgName));
            AppendStringCell(sheetXml, "K", rowNum, 5, intern(r.GroupOrgName));
            AppendStringCell(sheetXml, "L", rowNum, 5, intern(r.Source));
            sheetXml.Append("</row>");
        }

        // Footer row (rows.Count + 8, matching Choice NPOI offset +7 after last data row)
        int footerRow = rows.Count + 8;
        int footerIdx = intern("数据来源：妙想Choice");
        sheetXml.AppendFormat(CultureInfo.InvariantCulture,
            @"<row r=""{0}"" ht=""25"" customHeight=""1""><c r=""A{0}"" s=""9"" t=""s""><v>{1}</v></c></row>",
            footerRow, footerIdx);

        sheetXml.Append(@"</sheetData><pageMargins left=""0.7"" right=""0.7"" top=""0.75"" bottom=""0.75"" header=""0.3"" footer=""0.3""/></worksheet>");

        var sstXml = new StringBuilder(sharedStrings.Count * 48 + 256);
        sstXml.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>");
        sstXml.AppendFormat(CultureInfo.InvariantCulture,
            @"<sst xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" count=""{0}"" uniqueCount=""{0}"">",
            sharedStrings.Count);
        foreach (string s in sharedStrings)
        {
            bool preserveSpace = s.Length > 0 && (char.IsWhiteSpace(s[0]) || char.IsWhiteSpace(s[s.Length - 1]));
            sstXml.Append(preserveSpace ? @"<si><t xml:space=""preserve"">" : "<si><t>");
            sstXml.Append(EscapeXml(s));
            sstXml.Append("</t></si>");
        }
        sstXml.Append("</sst>");

        using (var fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
        {
            WriteEntry(zip, "[Content_Types].xml", ContentTypesXml);
            WriteEntry(zip, "_rels/.rels", RootRelsXml);
            WriteEntry(zip, "docProps/app.xml", AppPropsXml);
            WriteEntry(zip, "docProps/core.xml", CorePropsXml());
            WriteEntry(zip, "docProps/custom.xml", CustomPropsXml);
            WriteEntry(zip, "xl/workbook.xml", WorkbookXml);
            WriteEntry(zip, "xl/_rels/workbook.xml.rels", WorkbookRelsXml);
            WriteEntry(zip, "xl/styles.xml", StylesXml);
            WriteEntry(zip, "xl/sharedStrings.xml", sstXml.ToString());
            WriteEntry(zip, "xl/worksheets/sheet1.xml", sheetXml.ToString());
        }
    }

    private static void AppendStringCell(StringBuilder sb, string col, int rowNum, int style, int sstIndex)
    {
        sb.AppendFormat(CultureInfo.InvariantCulture,
            @"<c r=""{0}{1}"" s=""{2}"" t=""s""><v>{3}</v></c>",
            col, rowNum, style, sstIndex);
    }

    private static void AppendNullableNumberCell(StringBuilder sb, string col, int rowNum, double? val, Func<string, int> intern)
    {
        if (!val.HasValue)
        {
            int emptyIdx = intern("");
            sb.AppendFormat(CultureInfo.InvariantCulture,
                @"<c r=""{0}{1}"" s=""5"" t=""s""><v>{2}</v></c>",
                col, rowNum, emptyIdx);
        }
        else
        {
            sb.AppendFormat(CultureInfo.InvariantCulture,
                @"<c r=""{0}{1}"" s=""8""><v>{2}</v></c>",
                col, rowNum, FormatDoubleClean(val.Value));
        }
    }

    private static string FormatDoubleClean(double val)
    {
        double rounded = Math.Round(val, 2, MidpointRounding.AwayFromZero);
        if (Math.Abs(rounded - Math.Round(rounded)) < 1e-9)
            return ((long)Math.Round(rounded)).ToString(CultureInfo.InvariantCulture);
        return rounded.ToString("0.##", CultureInfo.InvariantCulture);
    }

    private static string ColName(int zeroBased)
    {
        return ((char)('A' + zeroBased)).ToString();
    }

    private static string EscapeXml(string s)
    {
        if (string.IsNullOrEmpty(s)) return "";
        var sb = new StringBuilder(s.Length);
        foreach (char ch in s)
        {
            if (ch == '&') sb.Append("&amp;");
            else if (ch == '<') sb.Append("&lt;");
            else if (ch == '>') sb.Append("&gt;");
            else if (ch == '"') sb.Append("&quot;");
            else if (XmlConvert.IsXmlChar(ch)) sb.Append(ch);
        }
        return sb.ToString();
    }

    private static void WriteEntry(ZipArchive zip, string entryName, string content)
    {
        var entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
        using (var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
            writer.Write(content);
    }

    internal static void WriteCreditWorkbook(string targetPath, IList<BankCreditRow> rows)
    {
        string dir = Path.GetDirectoryName(Path.GetFullPath(targetPath));
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
        string tempPath = targetPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            BuildCreditZipPackage(tempPath, rows);
            int actual = VerifyCreditWorkbookRows(tempPath);
            if (actual != rows.Count)
                throw new InvalidDataException("生成的银行授信工作簿行数校验不一致：" + actual + " != " + rows.Count);
            if (File.Exists(targetPath)) File.Delete(targetPath);
            File.Move(tempPath, targetPath);
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
    }

    private static void BuildCreditZipPackage(string path, IList<BankCreditRow> rows)
    {
        var sharedStrings = new List<string>();
        var stringIndex = new Dictionary<string, int>(StringComparer.Ordinal);
        Func<string, int> intern = s =>
        {
            string key = s ?? "";
            int idx;
            if (!stringIndex.TryGetValue(key, out idx))
            {
                idx = sharedStrings.Count;
                sharedStrings.Add(key);
                stringIndex[key] = idx;
            }
            return idx;
        };

        foreach (string h in CreditHeaders) intern(h);

        var sheetXml = new StringBuilder(Math.Max(4096, rows.Count * 220));
        sheetXml.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>");
        sheetXml.Append(@"<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">");
        sheetXml.Append(@"<dimension ref=""A1""/>");
        sheetXml.Append(@"<sheetViews><sheetView tabSelected=""1"" showRuler=""1"" showOutlineSymbols=""1"" defaultGridColor=""1"" colorId=""64"" zoomScale=""100"" workbookViewId=""0""/></sheetViews>");
        sheetXml.Append(@"<sheetFormatPr baseColWidth=""8"" defaultRowHeight=""15""/>");
        sheetXml.Append("<cols>");
        for (int i = 0; i < CreditColumnWidths.Length; i++)
        {
            int colNum = i + 1;
            sheetXml.AppendFormat(CultureInfo.InvariantCulture,
                @"<col min=""{0}"" max=""{0}"" width=""{1}"" customWidth=""1"" collapsed=""1""/>",
                colNum, CreditColumnWidths[i]);
        }
        sheetXml.Append("</cols><sheetData>");

        sheetXml.Append(@"<row r=""1"">");
        for (int c = 0; c < CreditHeaders.Length; c++)
        {
            int style = c == 0 ? 2 : 1;
            int sIdx = intern(CreditHeaders[c]);
            sheetXml.AppendFormat(CultureInfo.InvariantCulture,
                @"<c r=""{0}1"" s=""{1}"" t=""s""><v>{2}</v></c>",
                ColName(c), style, sIdx);
        }
        sheetXml.Append("</row>");

        for (int i = 0; i < rows.Count; i++)
        {
            BankCreditRow r = rows[i];
            int rowNum = i + 2;
            sheetXml.AppendFormat(CultureInfo.InvariantCulture, @"<row r=""{0}"">", rowNum);
            AppendStringCell(sheetXml, "A", rowNum, 5, intern(r.EndDate));
            AppendStringCell(sheetXml, "B", rowNum, 5, intern(r.NoticeDate));
            AppendStringCell(sheetXml, "C", rowNum, 5, intern(r.InstName));
            AppendCreditNumberOrDashCell(sheetXml, "D", rowNum, r.CreditQuota, 2, intern);
            AppendCreditNumberOrDashCell(sheetXml, "E", rowNum, r.UnusedQuota, 2, intern);
            AppendCreditNumberOrDashCell(sheetXml, "F", rowNum, r.UsedQuota, 2, intern);
            AppendCreditNumberOrDashCell(sheetXml, "G", rowNum, r.UcdRatio, 4, intern);
            if (r.CreditBankCount.HasValue)
                sheetXml.AppendFormat(CultureInfo.InvariantCulture, @"<c r=""H{0}"" s=""5""><v>{1}</v></c>", rowNum, r.CreditBankCount.Value);
            else
                AppendStringCell(sheetXml, "H", rowNum, 5, intern("-"));
            AppendStringCell(sheetXml, "I", rowNum, 5, intern(r.Currency));
            sheetXml.Append("</row>");
        }

        int footerRow = rows.Count + 8;
        int footerIdx = intern("数据来源：妙想Choice");
        sheetXml.AppendFormat(CultureInfo.InvariantCulture,
            @"<row r=""{0}"" ht=""25"" customHeight=""1""><c r=""A{0}"" s=""9"" t=""s""><v>{1}</v></c></row>",
            footerRow, footerIdx);

        sheetXml.Append(@"</sheetData><pageMargins left=""0.7"" right=""0.7"" top=""0.75"" bottom=""0.75"" header=""0.3"" footer=""0.3""/></worksheet>");

        var sstXml = new StringBuilder(sharedStrings.Count * 48 + 256);
        sstXml.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>");
        sstXml.AppendFormat(CultureInfo.InvariantCulture,
            @"<sst xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" count=""{0}"" uniqueCount=""{0}"">",
            sharedStrings.Count);
        foreach (string s in sharedStrings)
        {
            bool preserveSpace = s.Length > 0 && (char.IsWhiteSpace(s[0]) || char.IsWhiteSpace(s[s.Length - 1]));
            sstXml.Append(preserveSpace ? @"<si><t xml:space=""preserve"">" : "<si><t>");
            sstXml.Append(EscapeXml(s));
            sstXml.Append("</t></si>");
        }
        sstXml.Append("</sst>");

        using (var fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
        {
            WriteEntry(zip, "[Content_Types].xml", ContentTypesXml);
            WriteEntry(zip, "_rels/.rels", RootRelsXml);
            WriteEntry(zip, "docProps/app.xml", AppPropsXml);
            WriteEntry(zip, "docProps/core.xml", CorePropsXml());
            WriteEntry(zip, "docProps/custom.xml", CustomPropsXml);
            WriteEntry(zip, "xl/workbook.xml", CreditWorkbookXml);
            WriteEntry(zip, "xl/_rels/workbook.xml.rels", WorkbookRelsXml);
            WriteEntry(zip, "xl/styles.xml", StylesXml);
            WriteEntry(zip, "xl/sharedStrings.xml", sstXml.ToString());
            WriteEntry(zip, "xl/worksheets/sheet1.xml", sheetXml.ToString());
        }
    }

    private static void AppendCreditNumberOrDashCell(StringBuilder sb, string col, int rowNum, double? val, int decimals, Func<string, int> intern)
    {
        if (!val.HasValue)
        {
            AppendStringCell(sb, col, rowNum, 5, intern("-"));
        }
        else
        {
            double rounded = Math.Round(val.Value, decimals, MidpointRounding.AwayFromZero);
            string fmt = Math.Abs(rounded - Math.Round(rounded)) < 1e-9
                ? ((long)Math.Round(rounded)).ToString(CultureInfo.InvariantCulture)
                : rounded.ToString(decimals == 4 ? "0.####" : "0.##", CultureInfo.InvariantCulture);
            sb.AppendFormat(CultureInfo.InvariantCulture, @"<c r=""{0}{1}"" s=""8""><v>{2}</v></c>", col, rowNum, fmt);
        }
    }

    internal static int VerifyCreditWorkbookRows(string file)
    {
        using (var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
        {
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var entry = zip.GetEntry("xl/worksheets/sheet1.xml");
            var book = zip.GetEntry("xl/workbook.xml");
            if (entry == null || book == null)
                throw new InvalidDataException("无法验证银行授信工作表 " + file);
            using (var wb = book.Open())
            {
                if (!XDocument.Load(wb).Descendants(ns + "sheet").Any(e => (string)e.Attribute("name") == "银行授信"))
                    throw new InvalidDataException("工作簿没有银行授信工作表 " + file);
            }
            using (var data = entry.Open())
            {
                var shared = new List<string>();
                var strings = zip.GetEntry("xl/sharedStrings.xml");
                if (strings != null)
                    using (var input = strings.Open())
                        shared.AddRange(XDocument.Load(input).Descendants(ns + "si").Select(e => e.Value));
                var sheet = XDocument.Load(data);
                var colA = sheet.Descendants(ns + "c")
                    .Where(c => Regex.IsMatch((string)c.Attribute("r") ?? "", @"^A\d+$"))
                    .Select(c =>
                    {
                        string value = (string)c.Element(ns + "v") ?? (string)c.Element(ns + "is") ?? "";
                        int index;
                        return (string)c.Attribute("t") == "s" && int.TryParse(value, out index) && index >= 0 && index < shared.Count
                            ? shared[index]
                            : value;
                    })
                    .ToList();
                if (colA.Count == 0 || colA[0] != "截止日期")
                    throw new InvalidDataException("银行授信工作簿首列标题不是截止日期 " + file);
                int count = 0;
                for (int i = 1; i < colA.Count; i++)
                {
                    if (colA[i] == "数据来源：妙想Choice") continue;
                    if (!string.IsNullOrWhiteSpace(colA[i])) count++;
                }
                if (count <= 0)
                    throw new InvalidDataException("工作簿没有有效银行授信记录 " + file);
                return count;
            }
        }
    }

    internal static int VerifyAnyWorkbookRows(string file)
    {
        using (var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
        {
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var book = zip.GetEntry("xl/workbook.xml");
            if (book == null) throw new InvalidDataException("无效的工作簿 " + file);
            using (var wb = book.Open())
            {
                var names = XDocument.Load(wb).Descendants(ns + "sheet").Select(e => (string)e.Attribute("name")).ToList();
                if (names.Contains("银行授信")) return VerifyCreditWorkbookRows(file);
                return VerifyWorkbookRows(file);
            }
        }
    }

    private const string CreditWorkbookXml =
        @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" +
        @"<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">" +
        @"<workbookPr autoCompressPictures=""1""/><bookViews><workbookView tabRatio=""600""/></bookViews>" +
        @"<sheets><sheet name=""银行授信"" sheetId=""1"" r:id=""rId3""/></sheets></workbook>";

    internal static int VerifyWorkbookRows(string file)
    {
        using (var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
        {
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var entry = zip.GetEntry("xl/worksheets/sheet1.xml");
            var book = zip.GetEntry("xl/workbook.xml");
            if (entry == null || book == null)
                throw new InvalidDataException("无法验证银行借款工作表 " + file);
            using (var wb = book.Open())
            {
                if (!XDocument.Load(wb).Descendants(ns + "sheet").Any(e => (string)e.Attribute("name") == "银行借款"))
                    throw new InvalidDataException("工作簿没有银行借款工作表 " + file);
            }
            using (var data = entry.Open())
            {
                var shared = new List<string>();
                var strings = zip.GetEntry("xl/sharedStrings.xml");
                if (strings != null)
                    using (var input = strings.Open())
                        shared.AddRange(XDocument.Load(input).Descendants(ns + "si").Select(e => e.Value));
                var sheet = XDocument.Load(data);
                var values = sheet.Descendants(ns + "c")
                    .Where(c => Regex.IsMatch((string)c.Attribute("r") ?? "", @"^A\d+$"))
                    .Select(c =>
                    {
                        string value = (string)c.Element(ns + "v") ?? (string)c.Element(ns + "is") ?? "";
                        int index;
                        return (string)c.Attribute("t") == "s" && int.TryParse(value, out index) && index >= 0 && index < shared.Count
                            ? shared[index]
                            : value;
                    })
                    .ToList();
                if (values.Count == 0 || values[0] != "序号")
                    throw new InvalidDataException("工作簿首列标题不是序号 " + file);
                int count = 0;
                for (int i = 1; i < values.Count; i++)
                {
                    int seq;
                    if (int.TryParse(values[i], out seq))
                    {
                        if (seq != count + 1)
                            throw new InvalidDataException("工作簿序号不连续 " + file);
                        count++;
                    }
                }
                if (count <= 0)
                    throw new InvalidDataException("工作簿没有有效银行借款记录 " + file);
                return count;
            }
        }
    }

    private const string ContentTypesXml =
        @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" +
        @"<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">" +
        @"<Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>" +
        @"<Default Extension=""xml"" ContentType=""application/xml""/>" +
        @"<Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>" +
        @"<Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>" +
        @"<Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>" +
        @"<Override PartName=""/xl/sharedStrings.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml""/>" +
        @"<Override PartName=""/docProps/core.xml"" ContentType=""application/vnd.openxmlformats-package.core-properties+xml""/>" +
        @"<Override PartName=""/docProps/app.xml"" ContentType=""application/vnd.openxmlformats-officedocument.extended-properties+xml""/>" +
        @"<Override PartName=""/docProps/custom.xml"" ContentType=""application/vnd.openxmlformats-officedocument.custom-properties+xml""/>" +
        @"</Types>";

    private const string RootRelsXml =
        @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" +
        @"<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" +
        @"<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/>" +
        @"<Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"" Target=""docProps/core.xml""/>" +
        @"<Relationship Id=""rId3"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"" Target=""docProps/app.xml""/>" +
        @"<Relationship Id=""rId4"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"" Target=""docProps/custom.xml""/>" +
        @"</Relationships>";

    private const string AppPropsXml =
        @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" +
        @"<Properties xmlns:vt=""http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"" xmlns=""http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"">" +
        @"<ScaleCrop>false</ScaleCrop><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><Application>NPOI</Application><DocSecurity>0</DocSecurity></Properties>";

    private static string CorePropsXml()
    {
        return @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" +
               @"<cp:coreProperties xmlns:cp=""http://schemas.openxmlformats.org/package/2006/metadata/core-properties"" xmlns:dc=""http://purl.org/dc/elements/1.1/"" xmlns:dcterms=""http://purl.org/dc/terms/"" xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"">" +
               @"<dcterms:created xsi:type=""dcterms:W3CDTF"">" + DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture) + "</dcterms:created>" +
               @"<dc:creator>NPOI</dc:creator></cp:coreProperties>";
    }

    private const string CustomPropsXml =
        @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" +
        @"<Properties xmlns=""http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"" xmlns:vt=""http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"">" +
        @"<property fmtid=""{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"" pid=""2"" name=""Generator""><vt:lpwstr>NPOI</vt:lpwstr></property>" +
        @"<property fmtid=""{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"" pid=""3"" name=""Generator Version""><vt:lpwstr>1.0.0</vt:lpwstr></property></Properties>";

    private const string WorkbookXml =
        @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" +
        @"<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">" +
        @"<workbookPr autoCompressPictures=""1""/><bookViews><workbookView tabRatio=""600""/></bookViews>" +
        @"<sheets><sheet name=""银行借款"" sheetId=""1"" r:id=""rId3""/></sheets></workbook>";

    private const string WorkbookRelsXml =
        @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" +
        @"<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" +
        @"<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>" +
        @"<Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"" Target=""sharedStrings.xml""/>" +
        @"<Relationship Id=""rId3"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/>" +
        @"</Relationships>";

    private const string StylesXml =
        @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" +
        @"<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">" +
        @"<numFmts count=""0""/>" +
        @"<fonts count=""4"">" +
        @"<font><sz val=""11""/><color indexed=""8""/><name val=""Calibri""/><family val=""2""/><scheme val=""minor""/></font>" +
        @"<font><b/><sz val=""12""/><color indexed=""8""/><name val=""Calibri""/></font>" +
        @"<font><sz val=""11""/><color indexed=""8""/><name val=""Calibri""/></font>" +
        @"<font><b/><sz val=""11""/><color indexed=""8""/><name val=""Calibri""/></font>" +
        @"</fonts>" +
        @"<fills count=""2""><fill><patternFill patternType=""none""/></fill><fill><patternFill patternType=""darkGray""/></fill></fills>" +
        @"<borders count=""1""><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
        @"<cellStyleXfs count=""1""><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0""/></cellStyleXfs>" +
        @"<cellXfs count=""10"">" +
        @"<xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0""/>" +
        @"<xf numFmtId=""0"" fontId=""1"" fillId=""0"" borderId=""0"" xfId=""0"" applyFont=""1""><alignment horizontal=""center"" vertical=""center"" wrapText=""1""/></xf>" +
        @"<xf numFmtId=""0"" fontId=""1"" fillId=""0"" borderId=""0"" xfId=""0"" applyFont=""1""><alignment horizontal=""center"" vertical=""center"" wrapText=""1""/></xf>" +
        @"<xf numFmtId=""0"" fontId=""1"" fillId=""0"" borderId=""0"" xfId=""0"" applyFont=""1""><alignment horizontal=""center"" vertical=""center"" wrapText=""1""/></xf>" +
        @"<xf numFmtId=""0"" fontId=""1"" fillId=""0"" borderId=""0"" xfId=""0"" applyFont=""1""><alignment horizontal=""center"" vertical=""center"" wrapText=""1""/></xf>" +
        @"<xf numFmtId=""0"" fontId=""2"" fillId=""0"" borderId=""0"" xfId=""0"" applyFont=""1""/>" +
        @"<xf numFmtId=""0"" fontId=""3"" fillId=""0"" borderId=""0"" xfId=""0"" applyFont=""1""/>" +
        @"<xf numFmtId=""4"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0"" applyNumberFormat=""1""/>" +
        @"<xf numFmtId=""4"" fontId=""2"" fillId=""0"" borderId=""0"" xfId=""0"" applyNumberFormat=""1"" applyFont=""1""/>" +
        @"<xf numFmtId=""0"" fontId=""2"" fillId=""0"" borderId=""0"" xfId=""0"" applyFont=""1""><alignment horizontal=""left""/></xf>" +
        @"</cellXfs></styleSheet>";
}
