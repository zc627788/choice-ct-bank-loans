using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

internal static class ChoiceBatchExporter
{
    internal static readonly string[] DefaultProvinces =
    {
        "江西省", "山东省", "山西省", "湖北省", "广东省", "广西壮族自治区", "海南省", "宁夏回族自治区"
    };

    private const int VirtualPageSize = 50;
    private static volatile bool stopRequested;
    private static string stopReason = "用户停止";

    private sealed class ProvinceRunStats
    {
        public int Total;
        public int Seen;
        public int Saved;
        public int TotalLoanRows;
        public int Empty;
        public int Failed;
    }

    internal static void RequestStop(string reason)
    {
        stopReason = string.IsNullOrWhiteSpace(reason) ? "用户停止" : reason;
        stopRequested = true;
    }

    internal static int Execute(string[] args)
    {
        stopRequested = false;
        if (args.Contains("--help") || args.Contains("-h"))
        {
            Console.WriteLine("ChoiceBatchExport.exe [--output 目录] [--dataset borrow|credit|both] [--only 江西,山东 | --all | --uncrawled] [--year 2018] [--limit N] [--check] [--resume] [--choice-dir D:\\Choice]");
            Console.WriteLine("ChoiceBatchExport.exe --verify 工作簿.xlsx");
            Console.WriteLine("说明：支持银行借贷（银行借贷\\）与银行授信（银行授信\\）分目录导出；完成后自动打包含双子目录的 <省名>.zip 并更新对应汇总表 CSV。");
            return 0;
        }

        if (args.Length == 2 && args[0] == "--verify")
        {
            int rows = ChoiceXlsxWriter.VerifyAnyWorkbookRows(args[1]);
            Console.WriteLine("有效记录数 " + rows);
            return 0;
        }

        Dictionary<string, string> options = ParseOptions(args);
        string year = GetOption(options, "--year", "2018");
        if (!Regex.IsMatch(year, @"^\d{4}$"))
            throw new ArgumentException("请检查财报年份参数（需为四位数字，如 2018）。");

        int limit = int.Parse(GetOption(options, "--limit", int.MaxValue.ToString(CultureInfo.InvariantCulture)), CultureInfo.InvariantCulture);
        if (limit <= 0)
            throw new ArgumentException("请检查试跑数量 --limit（需大于 0）。");

        bool checkOnly = options.ContainsKey("--check");
        bool connectOnly = options.ContainsKey("--connect-only");
        bool resumeInterrupted = options.ContainsKey("--resume");
        bool allProvinces = options.ContainsKey("--all");
        bool uncrawledOnly = options.ContainsKey("--uncrawled");
        string dataset = GetOption(options, "--dataset", "borrow").Trim().ToLowerInvariant();
        if (dataset != "borrow" && dataset != "credit" && dataset != "both")
            throw new ArgumentException("请检查 --dataset 参数（仅支持 borrow、credit 或 both）。");
        string defaultOut = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "导出结果");
        string root = Path.GetFullPath(GetOption(options, "--output", defaultOut));
        string choiceDir = GetOption(options, "--choice-dir", "");

        Directory.CreateDirectory(root);
        string statusPath = Path.Combine(root, "_choice_status.txt");
        WriteStatus(statusPath, "准备连接 Choice 数据接口", "", year, null, "", "", "");

        var client = new ChoiceDataClient(choiceDir);
        Console.WriteLine("已读取 Choice 客户端登录会话（" + Path.GetDirectoryName(Path.GetDirectoryName(Path.GetDirectoryName(client.TokenFilePath))) + "），输出目录：" + root);

        Dictionary<string, string> provinceCodes = client.FetchProvinceCodes();
        Console.WriteLine("已连接 Choice 数据接口，成功校验地区编码表（共 " + provinceCodes.Count + " 个省级行政区）。");
        if (connectOnly)
        {
            WriteStatus(statusPath, "连接检查完成", "", year, null, "", "", "接口连接正常");
            return 0;
        }

        string borrowSummaryCsv = Path.Combine(root, "_choice_summary_v2.csv");
        string creditSummaryCsv = Path.Combine(root, "_choice_summary_credit_v2.csv");
        string activeSummaryForUncrawled = dataset == "credit" ? creditSummaryCsv : borrowSummaryCsv;
        string[] selectedProvinces = SelectProvinces(options, provinceCodes.Keys, allProvinces, uncrawledOnly, activeSummaryForUncrawled);
        Console.WriteLine("本次模式：{0}；计划处理省份（共 {1} 个）：{2}", dataset, selectedProvinces.Length, string.Join("、", selectedProvinces));

        string endDateYmd = DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        string endDateCompact = DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
        using (new FileStream(Path.Combine(root, "_choice.lock"), FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None))
        {
            int totalFailedAcrossProvinces = 0;

            foreach (string region in selectedProvinces)
            {
                CheckStopped();
                string provinceCode;
                if (!provinceCodes.TryGetValue(region, out provinceCode))
                    throw new InvalidOperationException("Choice 地区编码表中未找到省份：" + region);

                string shortProvince = ProvinceFolderName(region);
                string provinceFolder = Path.Combine(root, shortProvince);
                string borrowFolder = Path.Combine(provinceFolder, "银行借贷");
                string creditFolder = Path.Combine(provinceFolder, "银行授信");

                WriteStatus(statusPath, "查询城投平台列表", region, year, null, "", "", "");
                int declaredTotal;
                List<PlatformEntry> platforms = client.FetchProvincePlatforms(provinceCode, year, out declaredTotal);
                Console.WriteLine("{0} {1} 年报（东财口径），共 {2} 家平台（本次全量重新拉取，不跳过已爬省份）。", region, year, declaredTotal);

                if (checkOnly)
                {
                    for (int idx = 0; idx < Math.Min(5, platforms.Count); idx++)
                    {
                        PlatformEntry p = platforms[idx];
                        Console.WriteLine("  样本 {0}: {1}  {2}  ({3})", idx + 1, p.OrgCode, p.OrgName, p.Area);
                    }
                    continue;
                }

                Directory.CreateDirectory(borrowFolder);
                Directory.CreateDirectory(creditFolder);

                var tasks = new List<string>();
                if (dataset == "borrow" || dataset == "both") tasks.Add("borrow");
                if (dataset == "credit" || dataset == "both") tasks.Add("credit");

                var pendingSummaries = new List<Action<string>>();
                foreach (string modeKey in tasks)
                {
                    bool isCredit = modeKey == "credit";
                    string subFolder = isCredit ? creditFolder : borrowFolder;
                    string modeLabel = isCredit ? "银行授信" : "银行借贷";
                    string summaryPath = isCredit ? creditSummaryCsv : borrowSummaryCsv;
                    string exportCsvPath = Path.Combine(subFolder, "_choice_export.csv");
                    string timingsCsvPath = Path.Combine(subFolder, "_choice_timings.csv");

                    var stats = new ProvinceRunStats { Total = declaredTotal };
                    var clock = Stopwatch.StartNew();
                    string runStatus = "完成";
                    try
                    {
                        Dictionary<string, string[]> checkpoints = resumeInterrupted
                            ? LoadValidCheckpoints(exportCsvPath, subFolder, region, year)
                            : new Dictionary<string, string[]>(StringComparer.Ordinal);

                        if (resumeInterrupted)
                        {
                            ChoiceCsvSummary.WriteCsvHeaderIfMissing(exportCsvPath, "时间", "省份", "财报年份", "页码", "页内序号", "Choice代码", "状态", "记录数", "文件", "备注");
                            ChoiceCsvSummary.WriteCsvHeaderIfMissing(timingsCsvPath, "时间", "省份", "财报年份", "页码", "页内序号", "Choice代码", "企业名称", "记录数", "耗时秒");
                        }
                        else
                        {
                            ChoiceCsvSummary.OverwriteCsvHeader(exportCsvPath, "时间", "省份", "财报年份", "页码", "页内序号", "Choice代码", "状态", "记录数", "文件", "备注");
                            ChoiceCsvSummary.OverwriteCsvHeader(timingsCsvPath, "时间", "省份", "财报年份", "页码", "页内序号", "Choice代码", "企业名称", "记录数", "耗时秒");
                        }

                        var currentRunFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        var usedFileNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                        for (int i = 0; i < platforms.Count && stats.Seen < limit; i++)
                        {
                            CheckStopped();
                            PlatformEntry platform = platforms[i];
                            int page = (i / VirtualPageSize) + 1;
                            int indexInPage = (i % VirtualPageSize) + 1;
                            stats.Seen++;

                            string[] prior;
                            if (resumeInterrupted && checkpoints.TryGetValue(platform.OrgCode, out prior))
                            {
                                string priorStatus = prior[6];
                                int priorRows = int.Parse(prior[7], CultureInfo.InvariantCulture);
                                string priorFile = prior[8];
                                if (!string.IsNullOrEmpty(priorFile))
                                {
                                    usedFileNames[priorFile] = platform.OrgCode;
                                    currentRunFiles.Add(priorFile);
                                }
                                if (priorStatus == "无数据") stats.Empty++;
                                else
                                {
                                    stats.Saved++;
                                    stats.TotalLoanRows += priorRows;
                                }
                                continue;
                            }

                            var itemClock = Stopwatch.StartNew();
                            string canonicalName = platform.OrgName;
                            try
                            {
                                WriteStatus(statusPath, "拉取企业" + modeLabel, region, year, stats, platform.OrgName, platform.OrgCode, "");
                                canonicalName = client.FetchCanonicalOrgName(platform.OrgCode, platform.OrgName);
                                int rowCount;
                                string baseFileName;

                                if (isCredit)
                                {
                                    List<BankCreditRow> credits = client.FetchAllBankCredits(platform.OrgCode, endDateYmd, out rowCount);
                                    if (rowCount == 0)
                                    {
                                        RecordExport(exportCsvPath, region, year, page, indexInPage, platform.OrgCode, "无数据", 0, "", canonicalName);
                                        AppendTiming(timingsCsvPath, region, year, page, indexInPage, platform.OrgCode, canonicalName, 0, itemClock.Elapsed.TotalSeconds);
                                        stats.Empty++;
                                        WriteStatus(statusPath, "企业无银行授信数据", region, year, stats, canonicalName, platform.OrgCode, "无数据");
                                        continue;
                                    }
                                    baseFileName = ChoiceXlsxWriter.SanitizeFileName(canonicalName) + "_银行授信_" + endDateCompact + ".xlsx";
                                    string ownerCode;
                                    if (usedFileNames.TryGetValue(baseFileName, out ownerCode) && ownerCode != platform.OrgCode)
                                        baseFileName = ChoiceXlsxWriter.SanitizeFileName(canonicalName) + "_" + platform.OrgCode + "_银行授信_" + endDateCompact + ".xlsx";
                                    ChoiceXlsxWriter.WriteCreditWorkbook(Path.Combine(subFolder, baseFileName), credits);
                                }
                                else
                                {
                                    List<BankLoanRow> loans = client.FetchAllBankLoans(platform.OrgCode, endDateYmd, out rowCount);
                                    if (rowCount == 0)
                                    {
                                        RecordExport(exportCsvPath, region, year, page, indexInPage, platform.OrgCode, "无数据", 0, "", canonicalName);
                                        AppendTiming(timingsCsvPath, region, year, page, indexInPage, platform.OrgCode, canonicalName, 0, itemClock.Elapsed.TotalSeconds);
                                        stats.Empty++;
                                        WriteStatus(statusPath, "企业无银行借款数据", region, year, stats, canonicalName, platform.OrgCode, "无数据");
                                        continue;
                                    }
                                    baseFileName = "银行借款_" + ChoiceXlsxWriter.SanitizeFileName(canonicalName) + ".xlsx";
                                    string ownerCode;
                                    if (usedFileNames.TryGetValue(baseFileName, out ownerCode) && ownerCode != platform.OrgCode)
                                        baseFileName = "银行借款_" + ChoiceXlsxWriter.SanitizeFileName(canonicalName) + "_" + platform.OrgCode + ".xlsx";
                                    ChoiceXlsxWriter.WriteWorkbook(Path.Combine(subFolder, baseFileName), loans);
                                }

                                usedFileNames[baseFileName] = platform.OrgCode;
                                currentRunFiles.Add(baseFileName);
                                RecordExport(exportCsvPath, region, year, page, indexInPage, platform.OrgCode, "已导出", rowCount, baseFileName, "");
                                AppendTiming(timingsCsvPath, region, year, page, indexInPage, platform.OrgCode, canonicalName, rowCount, itemClock.Elapsed.TotalSeconds);
                                stats.Saved++;
                                stats.TotalLoanRows += rowCount;
                                WriteStatus(statusPath, "已导出企业" + modeLabel, region, year, stats, canonicalName, platform.OrgCode, baseFileName);
                            }
                            catch (OperationCanceledException)
                            {
                                throw;
                            }
                            catch (Exception itemError)
                            {
                                stats.Failed++;
                                totalFailedAcrossProvinces++;
                                RecordExport(exportCsvPath, region, year, page, indexInPage, platform.OrgCode, "失败", 0, "", itemError.Message);
                                WriteStatus(statusPath, "单家导出失败", region, year, stats, canonicalName, platform.OrgCode, itemError.Message);
                            }
                        }

                        if (!resumeInterrupted && stats.Failed == 0 && stats.Seen == stats.Total)
                        {
                            foreach (string existingXlsx in Directory.EnumerateFiles(subFolder, "*.xlsx"))
                            {
                                string fn = Path.GetFileName(existingXlsx);
                                if (!currentRunFiles.Contains(fn)) File.Delete(existingXlsx);
                            }
                        }

                        if (stats.Failed > 0) runStatus = "部分失败";
                        else if (stats.Seen < stats.Total) runStatus = "试跑";
                        else runStatus = "完成";
                    }
                    catch (Exception ex)
                    {
                        runStatus = (ex is OperationCanceledException ? "已停止：" : "异常停止：") + CleanSingleLine(ex.Message);
                        ChoiceCsvSummary.UpsertProvinceRun(
                            summaryPath, region, year, stats.Total, stats.Seen, stats.Saved, stats.TotalLoanRows,
                            stats.Empty, stats.Failed, clock.Elapsed.TotalSeconds, "", CleanSingleLine(runStatus),
                            DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture));
                        throw;
                    }

                    double elapsedSec = clock.Elapsed.TotalSeconds;
                    string capturedStatus = CleanSingleLine(runStatus);
                    string capturedTimestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                    pendingSummaries.Add(zipName => ChoiceCsvSummary.UpsertProvinceRun(
                        summaryPath, region, year, stats.Total, stats.Seen, stats.Saved, stats.TotalLoanRows,
                        stats.Empty, stats.Failed, elapsedSec, zipName, capturedStatus, capturedTimestamp));
                }

                WriteStatus(statusPath, "正在打包省份压缩包", region, year, null, "", "", shortProvince + ".zip");
                string zipFileName = ChoiceCsvSummary.PackProvinceZip(root, shortProvince, provinceFolder);
                Console.WriteLine("已更新省份压缩包：{0}（包含银行借贷与银行授信子目录）。", Path.Combine(root, zipFileName));
                foreach (var writeSummary in pendingSummaries) writeSummary(zipFileName);
            }

            if (totalFailedAcrossProvinces > 0)
            {
                WriteStatus(statusPath, "存在失败记录", "", year, null, "", "", "失败家数：" + totalFailedAcrossProvinces);
                return 1;
            }
        }

        WriteStatus(
            statusPath,
            checkOnly ? "筛选核查完成" : (limit < int.MaxValue ? "试跑完成" : "全部所选省区导出并打包完成"),
            "",
            year,
            null,
            "",
            "",
            "成功结束");
        return 0;
    }

    private static void CheckStopped()
    {
        if (stopRequested)
            throw new OperationCanceledException(stopReason);
    }

    private static Dictionary<string, string> ParseOptions(string[] args)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        for (int i = 0; i < args.Length; i++)
        {
            string key = args[i];
            if (key == "--check" || key == "--current" || key == "--connect-only" || key == "--resume" || key == "--all" || key == "--uncrawled")
            {
                result[key] = "";
            }
            else if (key == "--province" || key == "--only" || key == "--year" || key == "--output" || key == "--limit" || key == "--choice-dir" || key == "--dataset")
            {
                if (i + 1 >= args.Length || args[i + 1].StartsWith("--", StringComparison.Ordinal))
                    throw new ArgumentException("参数缺少取值：" + key + "。请运行 --help 查看说明。");
                result[key] = args[++i];
            }
            else
            {
                throw new ArgumentException("未识别的参数：" + key + "。请运行 --help 查看说明。");
            }
        }
        return result;
    }

    private static string GetOption(Dictionary<string, string> options, string key, string fallback)
    {
        string value;
        return options.TryGetValue(key, out value) ? value : fallback;
    }

    internal static string[] SelectProvinces(
        Dictionary<string, string> options,
        IEnumerable<string> availableProvinces = null,
        bool allProvinces = false,
        bool uncrawledOnly = false,
        string summaryCsvPath = null)
    {
        var candidates = availableProvinces == null
            ? DefaultProvinces
            : DefaultProvinces.Concat(availableProvinces).Distinct().ToArray();

        if (uncrawledOnly && !string.IsNullOrEmpty(summaryCsvPath))
        {
            var crawled = new HashSet<string>(
                ChoiceCsvSummary.LoadExisting(summaryCsvPath).Select(r => r.Province),
                StringComparer.Ordinal);
            return candidates.Where(p => !crawled.Contains(p)).ToArray();
        }

        string selection = GetOption(options, "--only", GetOption(options, "--province", ""));
        if (allProvinces && string.IsNullOrWhiteSpace(selection))
            return candidates;

        if (string.IsNullOrWhiteSpace(selection))
            return DefaultProvinces;

        var selected = new List<string>();
        foreach (string raw in selection.Split(new[] { ',', '，', '、' }, StringSplitOptions.RemoveEmptyEntries))
        {
            string token = raw.Trim();
            if (token.Equals("Jiangxi", StringComparison.OrdinalIgnoreCase)) token = "江西省";
            string match = candidates.FirstOrDefault(p => p == token || ProvinceFolderName(p) == token);
            if (match == null)
                throw new ArgumentException("地区编码表中找不到省份：" + token);
            if (!selected.Contains(match))
                selected.Add(match);
        }
        if (selected.Count == 0)
            throw new ArgumentException("请至少指定一个有效省份。");
        return selected.ToArray();
    }

    internal static string ProvinceFolderName(string provinceFullName)
    {
        string shortName = Regex.Replace(provinceFullName ?? "", "(省|市|壮族自治区|回族自治区|维吾尔自治区|自治区|特别行政区)$", "");
        if (shortName.Length == 0 || shortName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || shortName == "." || shortName == "..")
            throw new ArgumentException("省份目录名无效：" + provinceFullName);
        return shortName;
    }

    internal static bool VerifyCheckpointFields(string[] fields, string provinceFolder, string expectedProvince, string expectedYear)
    {
        if (fields == null || fields.Length < 10) return false;
        if (fields[1] != expectedProvince || fields[2] != expectedYear) return false;
        if (string.IsNullOrWhiteSpace(fields[5])) return false;

        string status = fields[6];
        if (status == "无数据")
            return fields[7] == "0";
        if (status != "已导出" && status != "已存在")
            return false;

        string fileName = fields[8];
        if (string.IsNullOrWhiteSpace(fileName) || Path.GetFileName(fileName) != fileName
            || (!fileName.StartsWith("银行借款_", StringComparison.Ordinal) && !fileName.Contains("_银行授信_")))
            return false;

        int expectedRows;
        if (!int.TryParse(fields[7], NumberStyles.Integer, CultureInfo.InvariantCulture, out expectedRows) || expectedRows <= 0)
            return false;

        string fullPath = Path.Combine(provinceFolder, fileName);
        if (!File.Exists(fullPath)) return false;
        try
        {
            return ChoiceXlsxWriter.VerifyAnyWorkbookRows(fullPath) == expectedRows;
        }
        catch
        {
            return false;
        }
    }

    private static Dictionary<string, string[]> LoadValidCheckpoints(string exportCsvPath, string provinceFolder, string region, string year)
    {
        var map = new Dictionary<string, string[]>(StringComparer.Ordinal);
        if (!File.Exists(exportCsvPath)) return map;
        List<List<string>> rows = ChoiceCsvSummary.ParseCsv(File.ReadAllText(exportCsvPath, Encoding.UTF8));
        for (int i = 1; i < rows.Count; i++)
        {
            string[] fields = rows[i].ToArray();
            if (VerifyCheckpointFields(fields, provinceFolder, region, year))
                map[fields[5]] = fields;
        }
        return map;
    }

    private static void RecordExport(
        string exportCsvPath,
        string region,
        string year,
        int page,
        int indexInPage,
        string orgCode,
        string status,
        int rows,
        string fileName,
        string note)
    {
        string cleanNote = CleanSingleLine(note);
        ChoiceCsvSummary.AppendCsvLine(
            exportCsvPath,
            DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
            region,
            year,
            page.ToString(CultureInfo.InvariantCulture),
            indexInPage.ToString(CultureInfo.InvariantCulture),
            orgCode,
            status,
            rows.ToString(CultureInfo.InvariantCulture),
            fileName ?? "",
            cleanNote);
        Console.WriteLine("{0} 第 {1} 页第 {2} 家 [{3}]  {4}  {5} 条  {6} {7}",
            region, page, indexInPage, orgCode, status, rows, fileName, cleanNote);
    }

    private static void AppendTiming(
        string timingsCsvPath,
        string region,
        string year,
        int page,
        int indexInPage,
        string orgCode,
        string orgName,
        int rows,
        double elapsedSeconds)
    {
        ChoiceCsvSummary.AppendCsvLine(
            timingsCsvPath,
            DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
            region,
            year,
            page.ToString(CultureInfo.InvariantCulture),
            indexInPage.ToString(CultureInfo.InvariantCulture),
            orgCode,
            CleanSingleLine(orgName),
            rows.ToString(CultureInfo.InvariantCulture),
            elapsedSeconds.ToString("F2", CultureInfo.InvariantCulture));
    }

    private static void WriteStatus(
        string statusPath,
        string stage,
        string region,
        string year,
        ProvinceRunStats stats,
        string activeName,
        string activeCode,
        string detail)
    {
        if (string.IsNullOrEmpty(statusPath)) return;
        try
        {
            int total = stats == null ? 0 : stats.Total;
            int saved = stats == null ? 0 : stats.Saved;
            int loanRows = stats == null ? 0 : stats.TotalLoanRows;
            int empty = stats == null ? 0 : stats.Empty;
            int failed = stats == null ? 0 : stats.Failed;
            string text = "更新时间：" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)
                + "\r\n状态：" + stage
                + "\r\n省区：" + (region ?? "")
                + "\r\n财报：" + year + " 年报"
                + "\r\n平台总数：" + total
                + "\r\n已处理：" + (saved + empty + failed)
                + "\r\n最新导出Excel家数：" + saved
                + "\r\n最新借款总条数：" + loanRows
                + "\r\n明确无数据：" + empty
                + "\r\n导出失败：" + failed
                + "\r\n当前企业：" + (activeName ?? "")
                + "\r\nChoice 代码：" + (activeCode ?? "")
                + "\r\n说明：" + CleanSingleLine(detail) + "\r\n";
            File.WriteAllText(statusPath, text, new UTF8Encoding(true));
        }
        catch (IOException)
        {
        }
        catch (UnauthorizedAccessException)
        {
        }
    }

    private static string CleanSingleLine(string text)
    {
        return Regex.Replace(text ?? "", @"[\r\n\t]+", " ").Trim();
    }
}
