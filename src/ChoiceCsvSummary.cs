using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;

internal sealed class SummaryRecord
{
    public string Province;
    public string Year;
    public int CrawlCount;
    public int TotalPlatforms;
    public int ProcessedCount;
    public int ExportedExcelCount;
    public int TotalLoanRows;
    public int EmptyCount;
    public int FailedCount;
    public string ElapsedSeconds;
    public string ZipFileName;
    public string StatusNote;
    public List<string> CrawlTimestamps = new List<string>();
}

internal static class ChoiceCsvSummary
{
    private static readonly string[] FixedHeaders =
    {
        "省区",
        "财报年份",
        "累计爬取次数",
        "平台总数",
        "已处理家数",
        "导出Excel家数",
        "借款记录总条数",
        "无数据家数",
        "失败家数",
        "最新耗时秒",
        "压缩包文件",
        "最新状态与说明"
    };

    internal static void UpsertProvinceRun(
        string csvPath,
        string province,
        string year,
        int totalPlatforms,
        int processedCount,
        int exportedExcelCount,
        int totalLoanRows,
        int emptyCount,
        int failedCount,
        double elapsedSeconds,
        string zipFileName,
        string baseStatus,
        string timestamp)
    {
        List<SummaryRecord> records = LoadExisting(csvPath);
        SummaryRecord target = records.FirstOrDefault(r => r.Province == province && r.Year == year);
        if (target == null)
        {
            target = new SummaryRecord
            {
                Province = province,
                Year = year
            };
            records.Add(target);
        }

        target.CrawlCount = Math.Max(target.CrawlCount, target.CrawlTimestamps.Count) + 1;
        target.TotalPlatforms = totalPlatforms;
        target.ProcessedCount = processedCount;
        target.ExportedExcelCount = exportedExcelCount;
        target.TotalLoanRows = totalLoanRows;
        target.EmptyCount = emptyCount;
        target.FailedCount = failedCount;
        target.ElapsedSeconds = elapsedSeconds.ToString("F1", CultureInfo.InvariantCulture);
        target.ZipFileName = zipFileName ?? "";
        target.StatusNote = string.Format(
            CultureInfo.InvariantCulture,
            "{0}（各项数量均为最新第{1}次爬取结果；重爬不跳过并新增时间列）",
            baseStatus,
            target.CrawlCount);

        while (target.CrawlTimestamps.Count < target.CrawlCount - 1)
            target.CrawlTimestamps.Add("");
        if (target.CrawlTimestamps.Count == target.CrawlCount - 1)
            target.CrawlTimestamps.Add(timestamp);
        else
            target.CrawlTimestamps[target.CrawlCount - 1] = timestamp;

        SaveAll(csvPath, records);
    }

    internal static List<SummaryRecord> LoadExisting(string csvPath)
    {
        var list = new List<SummaryRecord>();
        if (!File.Exists(csvPath)) return list;

        string content = File.ReadAllText(csvPath, Encoding.UTF8);
        List<List<string>> rows = ParseCsv(content);
        if (rows.Count <= 1) return list;

        int fixedCount = FixedHeaders.Length;
        for (int i = 1; i < rows.Count; i++)
        {
            List<string> cols = rows[i];
            if (cols.Count == 0 || string.IsNullOrWhiteSpace(cols[0])) continue;
            var rec = new SummaryRecord
            {
                Province = GetCol(cols, 0),
                Year = GetCol(cols, 1),
                CrawlCount = ParseInt(GetCol(cols, 2)),
                TotalPlatforms = ParseInt(GetCol(cols, 3)),
                ProcessedCount = ParseInt(GetCol(cols, 4)),
                ExportedExcelCount = ParseInt(GetCol(cols, 5)),
                TotalLoanRows = ParseInt(GetCol(cols, 6)),
                EmptyCount = ParseInt(GetCol(cols, 7)),
                FailedCount = ParseInt(GetCol(cols, 8)),
                ElapsedSeconds = GetCol(cols, 9),
                ZipFileName = GetCol(cols, 10),
                StatusNote = GetCol(cols, 11)
            };
            for (int t = fixedCount; t < cols.Count; t++)
                rec.CrawlTimestamps.Add(cols[t] ?? "");
            while (rec.CrawlTimestamps.Count > 0 && string.IsNullOrEmpty(rec.CrawlTimestamps[rec.CrawlTimestamps.Count - 1]) && rec.CrawlTimestamps.Count > rec.CrawlCount)
                rec.CrawlTimestamps.RemoveAt(rec.CrawlTimestamps.Count - 1);
            if (rec.CrawlCount < rec.CrawlTimestamps.Count)
                rec.CrawlCount = rec.CrawlTimestamps.Count;
            list.Add(rec);
        }
        return list;
    }

    private static void SaveAll(string csvPath, List<SummaryRecord> records)
    {
        int maxTimes = 1;
        foreach (SummaryRecord r in records)
        {
            if (r.CrawlCount > maxTimes) maxTimes = r.CrawlCount;
            if (r.CrawlTimestamps.Count > maxTimes) maxTimes = r.CrawlTimestamps.Count;
        }

        var sb = new StringBuilder();
        var headerCols = new List<string>(FixedHeaders);
        for (int k = 1; k <= maxTimes; k++)
            headerCols.Add(string.Format(CultureInfo.InvariantCulture, "第{0}次爬取时间", k));
        AppendCsvRow(sb, headerCols);

        foreach (SummaryRecord r in records)
        {
            var row = new List<string>
            {
                r.Province,
                r.Year,
                r.CrawlCount.ToString(CultureInfo.InvariantCulture),
                r.TotalPlatforms.ToString(CultureInfo.InvariantCulture),
                r.ProcessedCount.ToString(CultureInfo.InvariantCulture),
                r.ExportedExcelCount.ToString(CultureInfo.InvariantCulture),
                r.TotalLoanRows.ToString(CultureInfo.InvariantCulture),
                r.EmptyCount.ToString(CultureInfo.InvariantCulture),
                r.FailedCount.ToString(CultureInfo.InvariantCulture),
                r.ElapsedSeconds ?? "0.0",
                r.ZipFileName ?? "",
                r.StatusNote ?? ""
            };
            for (int k = 0; k < maxTimes; k++)
                row.Add(k < r.CrawlTimestamps.Count ? (r.CrawlTimestamps[k] ?? "") : "");
            AppendCsvRow(sb, row);
        }

        string tempPath = csvPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllText(tempPath, sb.ToString(), new UTF8Encoding(true));
            if (File.Exists(csvPath)) File.Delete(csvPath);
            File.Move(tempPath, csvPath);
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
    }

    internal static void WriteCsvHeaderIfMissing(string path, params string[] columns)
    {
        if (File.Exists(path)) return;
        var sb = new StringBuilder();
        AppendCsvRow(sb, columns);
        File.WriteAllText(path, sb.ToString(), new UTF8Encoding(true));
    }

    internal static void OverwriteCsvHeader(string path, params string[] columns)
    {
        var sb = new StringBuilder();
        AppendCsvRow(sb, columns);
        File.WriteAllText(path, sb.ToString(), new UTF8Encoding(true));
    }

    internal static void AppendCsvLine(string path, params string[] fields)
    {
        var sb = new StringBuilder();
        AppendCsvRow(sb, fields);
        File.AppendAllText(path, sb.ToString(), new UTF8Encoding(true));
    }

    internal static void AppendCsvRow(StringBuilder sb, IEnumerable<string> fields)
    {
        bool first = true;
        foreach (string raw in fields)
        {
            if (!first) sb.Append(',');
            first = false;
            sb.Append(EscapeCsvField(raw ?? ""));
        }
        sb.Append("\r\n");
    }

    internal static string EscapeCsvField(string value)
    {
        if (value == null) return "";
        bool mustQuote = value.IndexOfAny(new[] { ',', '"', '\r', '\n' }) >= 0
            || (value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1])));
        if (!mustQuote) return value;
        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }

    internal static List<List<string>> ParseCsv(string content)
    {
        var rows = new List<List<string>>();
        if (string.IsNullOrEmpty(content)) return rows;
        int i = 0;
        if (content[0] == '\uFEFF') i = 1;

        var currentRow = new List<string>();
        var currentField = new StringBuilder();
        bool inQuotes = false;

        while (i < content.Length)
        {
            char c = content[i];
            if (inQuotes)
            {
                if (c == '"')
                {
                    if (i + 1 < content.Length && content[i + 1] == '"')
                    {
                        currentField.Append('"');
                        i += 2;
                        continue;
                    }
                    inQuotes = false;
                    i++;
                    continue;
                }
                currentField.Append(c);
                i++;
            }
            else
            {
                if (c == '"' && currentField.Length == 0)
                {
                    inQuotes = true;
                    i++;
                }
                else if (c == ',')
                {
                    currentRow.Add(currentField.ToString());
                    currentField.Clear();
                    i++;
                }
                else if (c == '\r' || c == '\n')
                {
                    currentRow.Add(currentField.ToString());
                    currentField.Clear();
                    if (currentRow.Count > 1 || (currentRow.Count == 1 && currentRow[0].Length > 0))
                        rows.Add(currentRow);
                    currentRow = new List<string>();
                    if (c == '\r' && i + 1 < content.Length && content[i + 1] == '\n') i += 2;
                    else i++;
                }
                else
                {
                    currentField.Append(c);
                    i++;
                }
            }
        }

        if (currentField.Length > 0 || currentRow.Count > 0)
        {
            currentRow.Add(currentField.ToString());
            if (currentRow.Count > 1 || (currentRow.Count == 1 && currentRow[0].Length > 0))
                rows.Add(currentRow);
        }
        return rows;
    }

    internal static string PackProvinceZip(string rootDir, string provinceShortName, string provinceFolder)
    {
        string zipFileName = provinceShortName + ".zip";
        string zipPath = Path.Combine(rootDir, zipFileName);
        string tempZip = zipPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            using (var fs = new FileStream(tempZip, FileMode.Create, FileAccess.Write, FileShare.None))
            using (var archive = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                string prefix = provinceFolder.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                foreach (string filePath in Directory.EnumerateFiles(provinceFolder, "*", SearchOption.AllDirectories).OrderBy(p => p, StringComparer.Ordinal))
                {
                    string name = Path.GetFileName(filePath);
                    if (name.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase)) continue;
                    string relPath = filePath.Substring(prefix.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar).Replace('\\', '/');
                    string entryPath = provinceShortName + "/" + relPath;
                    var entry = archive.CreateEntry(entryPath, CompressionLevel.Optimal);
                    entry.LastWriteTime = File.GetLastWriteTime(filePath);
                    using (var inStream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (var outStream = entry.Open())
                    {
                        inStream.CopyTo(outStream);
                    }
                }
            }
            if (File.Exists(zipPath)) File.Delete(zipPath);
            File.Move(tempZip, zipPath);
            return zipFileName;
        }
        finally
        {
            if (File.Exists(tempZip)) File.Delete(tempZip);
        }
    }

    private static string GetCol(List<string> cols, int index)
    {
        return index >= 0 && index < cols.Count ? (cols[index] ?? "") : "";
    }

    private static int ParseInt(string s)
    {
        int v;
        return int.TryParse((s ?? "").Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out v) ? v : 0;
    }
}
