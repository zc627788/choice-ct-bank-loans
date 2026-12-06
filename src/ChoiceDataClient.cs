using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

internal sealed class PlatformEntry
{
    public string OrgCode;
    public string OrgName;
    public string Area;
}

internal sealed class ChoiceDataClient
{
    private const string BaseUrl = "https://datacenter-choice.eastmoney.com";
    private const string UserAgentString =
        "Mozilla/5.0 (Windows NT 6.2; WOW64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/104.0.5112.102 Safari/537.36 Choice/9.17.0.2 (Connect:Normal; Skin:Black)";

    private readonly string tokenFilePath;
    private readonly JavaScriptSerializer serializer;
    private string cachedToken;

    internal ChoiceDataClient(string explicitChoiceDirOrTokenFile)
    {
        ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
        ServicePointManager.DefaultConnectionLimit = 16;
        tokenFilePath = ResolveTokenFile(explicitChoiceDirOrTokenFile);
        serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
        ReloadToken();
    }

    internal string TokenFilePath
    {
        get { return tokenFilePath; }
    }

    private void ReloadToken()
    {
        if (!File.Exists(tokenFilePath))
            throw new InvalidOperationException("未找到已登录的 Choice 会话文件：" + tokenFilePath + "。请先打开并登录 Choice 金融终端。");
        string raw = File.ReadAllText(tokenFilePath, Encoding.UTF8).Trim();
        if (string.IsNullOrEmpty(raw))
            throw new InvalidOperationException("Choice 会话文件为空：" + tokenFilePath + "。请确认 Choice 金融终端处于已登录状态。");
        cachedToken = raw;
    }

    private static string ResolveTokenFile(string explicitPath)
    {
        var candidates = new List<string>();
        if (!string.IsNullOrWhiteSpace(explicitPath))
        {
            string full = Path.GetFullPath(explicitPath.Trim());
            if (File.Exists(full)) return full;
            candidates.Add(Path.Combine(full, @"data\EMweb\UserToken.txt"));
        }

        string envChoice = Environment.GetEnvironmentVariable("CHOICE_DIR");
        if (!string.IsNullOrWhiteSpace(envChoice))
            candidates.Add(Path.Combine(envChoice.Trim(), @"data\EMweb\UserToken.txt"));

        try
        {
            foreach (Process proc in Process.GetProcessesByName("Choice"))
            {
                try
                {
                    string exe = proc.MainModule.FileName;
                    if (!string.IsNullOrEmpty(exe))
                        candidates.Add(Path.Combine(Path.GetDirectoryName(exe), @"data\EMweb\UserToken.txt"));
                }
                catch
                {
                    // Ignore inaccessible process handles.
                }
            }
        }
        catch
        {
            // Fall back to standard install directories.
        }

        foreach (string root in new[]
        {
            @"D:\Choice",
            @"C:\Choice",
            @"D:\Eastmoney\Choice",
            @"C:\Eastmoney\Choice",
            @"C:\Program Files (x86)\Eastmoney\Choice",
            @"C:\Program Files\Eastmoney\Choice",
            @"E:\Choice"
        })
        {
            candidates.Add(Path.Combine(root, @"data\EMweb\UserToken.txt"));
        }

        foreach (string path in candidates)
        {
            if (File.Exists(path)) return path;
        }

        throw new InvalidOperationException(
            "未能自动定位 Choice 客户端目录（data\\EMweb\\UserToken.txt）。请先打开并登录 Choice 金融终端，或通过 --choice-dir 指定安装目录。");
    }

    internal Dictionary<string, string> FetchProvinceCodes()
    {
        var query = new Dictionary<string, string>
        {
            { "reportName", "RPT_BOND_CITYBOND_MAP" },
            { "columns", "PROVINCE,PROVINCE_CODE,PROVINCE_STATE" },
            { "filter", "" },
            { "pageNumber", "" },
            { "pageSize", "" },
            { "sortTypes", "1" },
            { "sortColumns", "PROVINCE_CODE" },
            { "source", "choice" },
            { "client", "SW" },
            { "quoteColumns", "" }
        };
        var root = RequestWithRetry("GET", "/choice/api/data/v1/get", query, null);
        var result = GetDict(root, "result");
        var data = GetList(result, "data");
        if (data == null || data.Count == 0)
            throw new InvalidOperationException("Choice 地区编码接口未返回数据，请确认账号已登录且网络正常。");

        var map = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (object item in data)
        {
            var row = item as IDictionary<string, object>;
            if (row == null) continue;
            string name = GetStr(row, "PROVINCE");
            string code = GetStr(row, "PROVINCE_CODE");
            if (!string.IsNullOrEmpty(name) && !string.IsNullOrEmpty(code) && !map.ContainsKey(name))
                map[name] = code;
        }
        return map;
    }

    internal List<PlatformEntry> FetchProvincePlatforms(string provinceCode, string year, out int declaredTotal)
    {
        const int pageSize = 500;
        var all = new List<PlatformEntry>();
        var seenCodes = new HashSet<string>(StringComparer.Ordinal);
        declaredTotal = 0;

        for (int page = 1; ; page++)
        {
            string filter = string.Format(
                CultureInfo.InvariantCulture,
                @"(IS_EM=""是"")((PROVINCE_CODE_EM in (""{0}"")))(REPORT_TYPE_CODE=""6"")(REPORT_YEAR=""{1}"")",
                provinceCode, year);

            var form = new Dictionary<string, string>
            {
                { "reportName", "RPT_BOND_BS_URBATERR" },
                { "columns", "ORG_CODE,ORG_NAME,AREA,INTEREST_DEBT" },
                { "filter", filter },
                { "pageNumber", page.ToString(CultureInfo.InvariantCulture) },
                { "pageSize", pageSize.ToString(CultureInfo.InvariantCulture) },
                { "sortTypes", "-1,1" },
                { "sortColumns", "INTEREST_DEBT,ORG_CODE" }
            };

            var root = RequestWithRetry("POST", "/distinct/api/data/v1/get", null, form);
            var result = GetDict(root, "result");
            if (result == null)
            {
                if (page == 1) declaredTotal = 0;
                break;
            }

            if (page == 1)
                declaredTotal = GetInt(result, "count");

            var data = GetList(result, "data");
            if (data == null || data.Count == 0) break;

            foreach (object item in data)
            {
                var row = item as IDictionary<string, object>;
                if (row == null) continue;
                string orgCode = GetStr(row, "ORG_CODE");
                string orgName = GetStr(row, "ORG_NAME");
                string area = GetStr(row, "AREA");
                if (string.IsNullOrEmpty(orgCode))
                    throw new InvalidOperationException("城投平台列表返回了缺少 ORG_CODE 的记录。");
                if (!seenCodes.Add(orgCode))
                    throw new InvalidOperationException("城投平台列表出现重复企业代码：" + orgCode);
                all.Add(new PlatformEntry { OrgCode = orgCode, OrgName = orgName ?? "", Area = area ?? "" });
            }

            if (all.Count >= declaredTotal || data.Count < pageSize) break;
        }

        if (all.Count != declaredTotal)
            throw new InvalidOperationException(
                string.Format(CultureInfo.InvariantCulture, "城投平台列表条数不一致：接口声明 {0} 家，实际获取 {1} 家。", declaredTotal, all.Count));

        return all;
    }

    internal string FetchCanonicalOrgName(string orgCode, string fallbackName)
    {
        var query = new Dictionary<string, string>
        {
            { "reportName", "RPT_CUSTOM_ENT_ORG_INFO" },
            { "columns", "ORG_CODE,ORG_NAME" },
            { "filter", string.Format(CultureInfo.InvariantCulture, @"(ORG_CODE=""{0}"")", orgCode) },
            { "pageNumber", "1" },
            { "pageSize", "1" },
            { "source", "CHOICE" },
            { "client", "SW" }
        };
        var root = RequestWithRetry("GET", "/choice/api/data/v1/get", query, null);
        var result = GetDict(root, "result");
        var data = GetList(result, "data");
        if (data != null && data.Count > 0)
        {
            var first = data[0] as IDictionary<string, object>;
            string name = GetStr(first, "ORG_NAME");
            if (!string.IsNullOrWhiteSpace(name)) return name.Trim();
        }
        return (fallbackName ?? "").Trim();
    }

    internal List<BankLoanRow> FetchAllBankLoans(string orgCode, string endDateYmd, out int declaredCount)
    {
        string filter = string.Format(
            CultureInfo.InvariantCulture,
            @"(ORG_CODE=""{0}"")(NOTICE_DATE>='1900-01-01')(NOTICE_DATE<='{1}')(EXPIRED_STATUS in (""已到期"",""未到期"",""未知""))",
            orgCode, endDateYmd);

        var query = new Dictionary<string, string>
        {
            { "reportName", "RPT_BOND_BORBANK" },
            { "entColumns", "enterprise_eid,is_support_f9~FUNDING_PARTY_CODE,FUNDING_PARTY~org_code,name~FUNDING_ENTERPRISE_EID,FUNDING_IS_SUPPORT_F9;enterprise_eid,is_support_f9~ORG_CODE,ORG_NAME~org_code,name~ENTERPRISE_EID,IS_SUPPORT_F9" },
            { "columns", "ORG_CODE,NOTICE_DATE,FUNDING_PARTY_CODE,FUNDING_PARTY,FINANCE_AMT,RATE,TERM,START_DATE,END_DATE,SOURCE,ATTACH_URL,CURRENCY,IS_ISSUER,EXPIRED_STATUS,ATTACH_TYPE,GROUP_ORG_NAME,ORG_NAME,IS_ISSUER_ORG" },
            { "quoteColumns", "" },
            { "filter", filter },
            { "sortColumns", "NOTICE_DATE,BANK_ID,ORG_CODE,NOTICE_DATE,FUNDING_PARTY_CODE,FINANCE_AMT" },
            { "sortTypes", "-1,1,1,1,1,-1" },
            { "pageNumber", "" },
            { "pageSize", "" },
            { "client", "SW" },
            { "source", "CHOICE" }
        };

        var root = RequestWithRetry("GET", "/choice/api/data/v1/get", query, null);
        var result = GetDict(root, "result");
        if (result == null)
        {
            declaredCount = 0;
            return new List<BankLoanRow>();
        }

        declaredCount = GetInt(result, "count");
        var data = GetList(result, "data");
        if (declaredCount == 0 || data == null || data.Count == 0)
        {
            if (declaredCount > 0)
                throw new InvalidOperationException("银行借款接口声明有 " + declaredCount + " 条记录，但返回数据为空。");
            declaredCount = 0;
            return new List<BankLoanRow>();
        }

        var rawItems = new List<IDictionary<string, object>>(declaredCount);
        foreach (object item in data)
        {
            var dict = item as IDictionary<string, object>;
            if (dict != null) rawItems.Add(dict);
        }

        // If the backend ever caps unpaged responses, fetch remaining pages explicitly.
        if (rawItems.Count < declaredCount)
        {
            rawItems.Clear();
            const int pageSize = 500;
            for (int page = 1; rawItems.Count < declaredCount; page++)
            {
                query["pageNumber"] = page.ToString(CultureInfo.InvariantCulture);
                query["pageSize"] = pageSize.ToString(CultureInfo.InvariantCulture);
                var pageRoot = RequestWithRetry("GET", "/choice/api/data/v1/get", query, null);
                var pageResult = GetDict(pageRoot, "result");
                var pageData = GetList(pageResult, "data");
                if (pageData == null || pageData.Count == 0) break;
                foreach (object item in pageData)
                {
                    var dict = item as IDictionary<string, object>;
                    if (dict != null) rawItems.Add(dict);
                }
                if (pageData.Count < pageSize) break;
            }
        }

        if (rawItems.Count != declaredCount)
            throw new InvalidOperationException(
                string.Format(CultureInfo.InvariantCulture, "企业 {0} 银行借款条数不一致：声明 {1} 条，实际 {2} 条。", orgCode, declaredCount, rawItems.Count));

        var mapped = new List<BankLoanRow>(rawItems.Count);
        for (int i = 0; i < rawItems.Count; i++)
            mapped.Add(ChoiceXlsxWriter.MapApiRow(rawItems[i], i + 1));

        return mapped;
    }

    internal List<BankCreditRow> FetchAllBankCredits(string orgCode, string endDateYmd, out int declaredCount)
    {
        string filter = string.Format(
            CultureInfo.InvariantCulture,
            @"(ORG_CODE=""{0}"")(END_DATE<='{1}')",
            orgCode, endDateYmd);

        var query = new Dictionary<string, string>
        {
            { "reportName", "RPT_BOND_CREDIT_SCALE_USAGE" },
            { "columns", "ORG_CODE,END_DATE,NOTICE_DATE,INSTNAME,CREDIT_QUOTA,USED_QUOTA,UNUSED_QUOTA,UCD_RATIO,CREDITBANKCOUNT,USED_QUOTA_RATIO,IS_ISSUER,GROUP_ORG_CODE,GROUP_ORG_NAME" },
            { "quoteColumns", "" },
            { "filter", filter },
            { "sortColumns", "END_DATE,NOTICE_DATE" },
            { "sortTypes", "-1,-1" },
            { "pageNumber", "" },
            { "pageSize", "" },
            { "client", "SW" },
            { "source", "CHOICE" }
        };

        var root = RequestWithRetry("GET", "/choice/api/data/v1/get", query, null);
        var result = GetDict(root, "result");
        if (result == null)
        {
            declaredCount = 0;
            return new List<BankCreditRow>();
        }

        declaredCount = GetInt(result, "count");
        var data = GetList(result, "data");
        if (declaredCount == 0 || data == null || data.Count == 0)
        {
            if (declaredCount > 0)
                throw new InvalidOperationException("银行授信接口声明有 " + declaredCount + " 条记录，但返回数据为空。");
            declaredCount = 0;
            return new List<BankCreditRow>();
        }

        var rawItems = new List<IDictionary<string, object>>(declaredCount);
        foreach (object item in data)
        {
            var dict = item as IDictionary<string, object>;
            if (dict != null) rawItems.Add(dict);
        }

        if (rawItems.Count < declaredCount)
        {
            rawItems.Clear();
            const int pageSize = 500;
            for (int page = 1; rawItems.Count < declaredCount; page++)
            {
                query["pageNumber"] = page.ToString(CultureInfo.InvariantCulture);
                query["pageSize"] = pageSize.ToString(CultureInfo.InvariantCulture);
                var pageRoot = RequestWithRetry("GET", "/choice/api/data/v1/get", query, null);
                var pageResult = GetDict(pageRoot, "result");
                var pageData = GetList(pageResult, "data");
                if (pageData == null || pageData.Count == 0) break;
                foreach (object item in pageData)
                {
                    var dict = item as IDictionary<string, object>;
                    if (dict != null) rawItems.Add(dict);
                }
                if (pageData.Count < pageSize) break;
            }
        }

        if (rawItems.Count != declaredCount)
            throw new InvalidOperationException(
                string.Format(CultureInfo.InvariantCulture, "企业 {0} 银行授信条数不一致：声明 {1} 条，实际 {2} 条。", orgCode, declaredCount, rawItems.Count));

        var mapped = new List<BankCreditRow>(rawItems.Count);
        for (int i = 0; i < rawItems.Count; i++)
            mapped.Add(ChoiceXlsxWriter.MapCreditApiRow(rawItems[i]));

        return mapped;
    }

    private IDictionary<string, object> RequestWithRetry(
        string method,
        string path,
        IDictionary<string, string> query,
        IDictionary<string, string> multipartForm)
    {
        Exception lastError = null;
        for (int attempt = 1; attempt <= 3; attempt++)
        {
            try
            {
                var parsed = SendOnce(method, path, query, multipartForm);
                string codeStr = GetStr(parsed, "code");
                if (codeStr == "9601")
                {
                    ReloadToken();
                    Thread.Sleep(400 * attempt);
                    lastError = new InvalidOperationException("Choice 接口返回鉴权状态码 9601，请确认 Choice 客户端保持登录状态。");
                    continue;
                }
                if (codeStr != "0")
                {
                    if (codeStr == "9201" && GetDict(parsed, "result") == null)
                        return parsed;
                    throw new InvalidOperationException("Choice 接口返回错误码 " + (codeStr ?? "未知") + "：" + (GetStr(parsed, "message") ?? ""));
                }
                return parsed;
            }
            catch (WebException ex)
            {
                lastError = ex;
                if (attempt < 3) Thread.Sleep(500 * attempt);
            }
            catch (IOException ex)
            {
                lastError = ex;
                if (attempt < 3) Thread.Sleep(500 * attempt);
            }
        }
        throw new InvalidOperationException("请求 Choice 数据接口失败：" + (lastError == null ? "未知错误" : lastError.Message), lastError);
    }

    private IDictionary<string, object> SendOnce(
        string method,
        string path,
        IDictionary<string, string> query,
        IDictionary<string, string> multipartForm)
    {
        var urlBuilder = new StringBuilder(BaseUrl);
        if (!path.StartsWith("/", StringComparison.Ordinal)) urlBuilder.Append('/');
        urlBuilder.Append(path);
        if (query != null && query.Count > 0)
        {
            urlBuilder.Append('?');
            bool first = true;
            foreach (var kv in query)
            {
                if (!first) urlBuilder.Append('&');
                first = false;
                urlBuilder.Append(Uri.EscapeDataString(kv.Key));
                urlBuilder.Append('=');
                urlBuilder.Append(Uri.EscapeDataString(kv.Value ?? ""));
            }
        }

        var req = (HttpWebRequest)WebRequest.Create(urlBuilder.ToString());
        req.Method = method;
        req.UserAgent = UserAgentString;
        req.Accept = "application/json, text/plain, */*";
        req.Timeout = 30000;
        req.ReadWriteTimeout = 30000;
        req.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;
        req.Headers["EdasClientToken"] = cachedToken;

        if (multipartForm != null)
        {
            string boundary = "----ChoiceFormBoundary" + Guid.NewGuid().ToString("N");
            req.ContentType = "multipart/form-data; boundary=" + boundary;
            var body = new StringBuilder();
            foreach (var kv in multipartForm)
            {
                body.Append("--").Append(boundary).Append("\r\n");
                body.AppendFormat(CultureInfo.InvariantCulture, "Content-Disposition: form-data; name=\"{0}\"\r\n\r\n", kv.Key);
                body.Append(kv.Value ?? "").Append("\r\n");
            }
            body.Append("--").Append(boundary).Append("--\r\n");
            byte[] bytes = Encoding.UTF8.GetBytes(body.ToString());
            req.ContentLength = bytes.Length;
            using (Stream reqStream = req.GetRequestStream())
                reqStream.Write(bytes, 0, bytes.Length);
        }

        using (var resp = (HttpWebResponse)req.GetResponse())
        using (Stream respStream = resp.GetResponseStream())
        using (var reader = new StreamReader(respStream, Encoding.UTF8))
        {
            string json = reader.ReadToEnd();
            var obj = serializer.DeserializeObject(json) as IDictionary<string, object>;
            if (obj == null)
                throw new InvalidDataException("Choice 接口返回了无法解析的 JSON 响应。");
            return obj;
        }
    }

    private static IDictionary<string, object> GetDict(IDictionary<string, object> parent, string key)
    {
        object val;
        return parent != null && parent.TryGetValue(key, out val) ? val as IDictionary<string, object> : null;
    }

    private static IList GetList(IDictionary<string, object> parent, string key)
    {
        object val;
        return parent != null && parent.TryGetValue(key, out val) ? val as IList : null;
    }

    private static string GetStr(IDictionary<string, object> parent, string key)
    {
        object val;
        return parent != null && parent.TryGetValue(key, out val) && val != null
            ? Convert.ToString(val, CultureInfo.InvariantCulture)
            : null;
    }

    private static int GetInt(IDictionary<string, object> parent, string key)
    {
        string s = GetStr(parent, key);
        int v;
        return int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out v) ? v : 0;
    }
}
