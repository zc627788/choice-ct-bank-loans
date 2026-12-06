using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Text;

internal static class OfflineRows
{
    private const BindingFlags InternalStatic = BindingFlags.Static | BindingFlags.NonPublic;
    private static Assembly asm;
    private static Type xlsxWriter;
    private static Type batchExporter;
    private static Type csvSummary;

    [STAThread]
    private static int Main(string[] args)
    {
        string tempDir = Path.Combine(Path.GetTempPath(), "choice-api-offline-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        try
        {
            string root = AppDomain.CurrentDomain.BaseDirectory;
            asm = Assembly.LoadFrom(Path.Combine(root, "ChoiceBatchExport.exe"));
            xlsxWriter = asm.GetType("ChoiceXlsxWriter");
            batchExporter = asm.GetType("ChoiceBatchExporter");
            csvSummary = asm.GetType("ChoiceCsvSummary");

            CheckFormattingRules();
            CheckProvinceFolderNames();
            CheckWorkbookAndZipAndCsvSummary(tempDir);

            if (args.Length == 1 && Directory.Exists(args[0]))
                CheckSavedSampleWorkbooks(Path.GetFullPath(args[0]), tempDir);

            Console.WriteLine("All offline checks passed.");
            return 0;
        }
        catch (Exception error)
        {
            Console.Error.WriteLine(error);
            return 1;
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true);
        }
    }

    private static void Assert(bool condition, string description)
    {
        if (!condition) throw new InvalidOperationException("ASSERT FAILED: " + description);
        Console.WriteLine("PASS " + description);
    }

    private static void CheckFormattingRules()
    {
        MethodInfo fmtAmt = xlsxWriter.GetMethod("FormatAmountWan", InternalStatic);
        MethodInfo fmtRate = xlsxWriter.GetMethod("FormatRateJs", InternalStatic);
        MethodInfo sanitize = xlsxWriter.GetMethod("SanitizeFileName", InternalStatic);

        Assert(fmtAmt.Invoke(null, new object[] { null }) == null, "Null amount stays null (empty cell)");
        Assert(Math.Abs((double)fmtAmt.Invoke(null, new object[] { 200000000m }) - 20000.0) < 1e-9, "200,000,000 yuan -> 20,000 wan");
        Assert(Math.Abs((double)fmtRate.Invoke(null, new object[] { 3.465 }) - 3.46) < 1e-9, "JS toFixed(2) parity for 3.465 -> 3.46");
        Assert(Math.Abs((double)fmtRate.Invoke(null, new object[] { 4.35 }) - 4.35) < 1e-9, "Exact 2-decimal rate 4.35");
        Assert((string)sanitize.Invoke(null, new object[] { "A/B*C:有限公司" }) == "A-B-C-有限公司", "Filename sanitizer replaces invalid path chars");
    }

    private static void CheckProvinceFolderNames()
    {
        MethodInfo folderName = batchExporter.GetMethod("ProvinceFolderName", InternalStatic);
        Assert((string)folderName.Invoke(null, new object[] { "江西省" }) == "江西", "江西省 -> 江西");
        Assert((string)folderName.Invoke(null, new object[] { "广西壮族自治区" }) == "广西", "广西壮族自治区 -> 广西");
        Assert((string)folderName.Invoke(null, new object[] { "宁夏回族自治区" }) == "宁夏", "宁夏回族自治区 -> 宁夏");
    }

    private static void CheckWorkbookAndZipAndCsvSummary(string tempDir)
    {
        string provDir = Path.Combine(tempDir, "江西");
        Directory.CreateDirectory(provDir);

        Type rowType = asm.GetType("BankLoanRow");
        Type listType = typeof(List<>).MakeGenericType(rowType);
        object list = Activator.CreateInstance(listType);
        MethodInfo add = listType.GetMethod("Add");

        for (int i = 1; i <= 3; i++)
        {
            object r = Activator.CreateInstance(rowType);
            rowType.GetField("Order").SetValue(r, i);
            rowType.GetField("NoticeDate").SetValue(r, "2025-08-22");
            rowType.GetField("FundingParty").SetValue(r, "测试银行");
            rowType.GetField("FinanceAmtWan").SetValue(r, i == 2 ? (double?)null : 1000.5);
            rowType.GetField("RatePercent").SetValue(r, i == 3 ? (double?)null : 3.46);
            rowType.GetField("Currency").SetValue(r, "CNY");
            rowType.GetField("Term").SetValue(r, "1年");
            rowType.GetField("StartDate").SetValue(r, "2024-01-01");
            rowType.GetField("EndDate").SetValue(r, "2025-01-01");
            rowType.GetField("OrgName").SetValue(r, "测试企业");
            rowType.GetField("GroupOrgName").SetValue(r, "测试集团");
            rowType.GetField("Source").SetValue(r, "公司公告");
            add.Invoke(list, new[] { r });
        }

        string sampleFile = Path.Combine(provDir, "银行借款_测试企业.xlsx");
        xlsxWriter.GetMethod("WriteWorkbook", InternalStatic).Invoke(null, new[] { sampleFile, list });
        int verified = (int)xlsxWriter.GetMethod("VerifyWorkbookRows", InternalStatic).Invoke(null, new object[] { sampleFile });
        Assert(verified == 3, "Generated workbook round-trips with 3 verified rows");

        // Test per-province ZIP packaging
        MethodInfo packZip = csvSummary.GetMethod("PackProvinceZip", InternalStatic);
        string zipName = (string)packZip.Invoke(null, new object[] { tempDir, "江西", provDir });
        Assert(zipName == "江西.zip" && File.Exists(Path.Combine(tempDir, "江西.zip")), "Province ZIP file created");
        using (ZipArchive z = ZipFile.OpenRead(Path.Combine(tempDir, "江西.zip")))
        {
            Assert(z.GetEntry("江西/银行借款_测试企业.xlsx") != null, "Province ZIP contains 江西/银行借款_测试企业.xlsx");
        }

        // Test _choice_summary_v2.csv upsert + dynamic crawl time columns
        string summaryCsv = Path.Combine(tempDir, "_choice_summary_v2.csv");
        MethodInfo upsert = csvSummary.GetMethod("UpsertProvinceRun", InternalStatic);

        // 1st crawl of 江西省
        upsert.Invoke(null, new object[] { summaryCsv, "江西省", "2018", 130, 130, 100, 8598, 30, 0, 68.9, "江西.zip", "完成", "2026-12-03 11:28:22" });
        // 1st crawl of 山东省 (new province appended)
        upsert.Invoke(null, new object[] { summaryCsv, "山东省", "2018", 221, 221, 180, 15200, 41, 0, 112.4, "山东.zip", "完成", "2026-12-03 11:30:10" });
        // 2nd crawl of 江西省 (re-crawl updates latest counts + increments crawl count + adds 第2次爬取时间 column!)
        upsert.Invoke(null, new object[] { summaryCsv, "江西省", "2018", 130, 130, 101, 8610, 29, 0, 64.2, "江西.zip", "完成", "2026-12-03 11:45:00" });

        MethodInfo parseCsv = csvSummary.GetMethod("ParseCsv", InternalStatic);
        var rows = (List<List<string>>)parseCsv.Invoke(null, new object[] { File.ReadAllText(summaryCsv, Encoding.UTF8) });
        Assert(rows.Count == 3, "Summary CSV keeps exactly 1 header + 2 province rows (no duplicate province rows)");
        Assert(rows[0].Contains("第1次爬取时间") && rows[0].Contains("第2次爬取时间"), "Summary CSV dynamically expanded 第2次爬取时间 column");
        Assert(rows[1][0] == "江西省" && rows[1][2] == "2" && rows[1][5] == "101" && rows[1][6] == "8610", "Re-crawled province updated crawl count=2 and latest counts");
        Assert(rows[1][12] == "2026-12-03 11:28:22" && rows[1][13] == "2026-12-03 11:45:00", "Re-crawled province retains 1st time and fills 2nd time column");
        Assert(rows[2][0] == "山东省" && rows[2][2] == "1" && rows[2][12] == "2026-12-03 11:30:10" && rows[2][13] == "", "Other province retains crawl count=1 and blank 2nd time column");
    }

    private static void CheckSavedSampleWorkbooks(string directory, string tempDir)
    {
        var samples = new Dictionary<string, int>
        {
            { "银行借款_江西省交通投资集团有限责任公司.xlsx", 1041 },
            { "银行借款_南昌市建设投资集团有限公司.xlsx", 1063 },
            { "银行借款_江西省投资集团有限公司.xlsx", 137 },
            { "银行借款_赣州城市投资控股集团有限责任公司.xlsx", 90 }
        };
        MethodInfo verify = xlsxWriter.GetMethod("VerifyWorkbookRows", InternalStatic);
        foreach (var kv in samples)
        {
            string full = Path.Combine(directory, kv.Key);
            if (File.Exists(full))
            {
                int rows = (int)verify.Invoke(null, new object[] { full });
                Assert(rows == kv.Value, "Reference Choice workbook " + kv.Key + " == " + kv.Value);
            }
        }
    }
}
