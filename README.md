# Choice 城投平台银行借款批量导出工具（客户端 API 版）

基于东方财富 Choice 金融终端本地已登录会话，通过客户端内嵌网页同源数据接口批量拉取各省区城投平台（2018 年报 / 东财口径）**企业融资 → 银行借款（时间范围：全部）**明细，自动生成与客户端导出一致的 `.xlsx` 工作簿、分省 `.zip` 压缩包及跨省汇总表 `_choice_summary_v2.csv`。

> **免责声明**：本仓库仅用于个人学习桌面混合应用通信机制与合规自动化办公研究。运行时要求本机已登录正版 Choice 金融终端，不绕过任何账号权限与认证校验，请勿用于任何违规用途。

---

## 一、从“界面模拟点击”到“客户端 API”的思路与过程

### 1. 背景：混合架构桌面客户端的工作原理
Choice 金融终端外层采用 Qt 桌面框架，内部嵌套了 Chromium 内核（`EMWeb`）来渲染“城投平台搜索”“企业 F9 详情”“银行借款”等页面。前端表格、筛选与翻页本质上都是浏览器向数据中心（`datacenter-choice.eastmoney.com`）发起 HTTPS 请求获取 JSON 后再渲染。

- **旧方案（UI 自动化 + OCR）**：模拟鼠标键盘、截屏 OCR 识别页面文字、等待网页加载与保存弹窗，单家企业耗时约 15~25 秒，且易受窗口遮挡、缩放比例、异步加载延迟影响。
- **新方案（客户端 API 直连）**：复用本机已登录 Choice 客户端的会话令牌（`data\EMweb\UserToken.txt`），直接按前端同源请求格式拉取 JSON 并生成标准 `.xlsx`，将单省耗时从数十分钟缩短至数十秒，且不占用鼠标键盘。

### 2. 核心业务链路拆解（4 个关键接口）
对照源码 [src/ChoiceDataClient.cs](src/ChoiceDataClient.cs)，整套导出流程拆解为 4 步：

1. **获取省级行政区编码表**（`RPT_BOND_CITYBOND_MAP`）
   - 接口：`GET /choice/api/data/v1/get`
   - 作用：将省区名称（如 `江西省`、`广西壮族自治区`）映射为 Choice 内部 `PROVINCE_CODE`。
2. **分页拉取目标省区城投平台列表**（`RPT_BOND_BS_URBATERR`）
   - 接口：`POST /distinct/api/data/v1/get`
   - 筛选条件：`(IS_EM="是")((PROVINCE_CODE_EM in ("{provinceCode}")))(REPORT_TYPE_CODE="6")(REPORT_YEAR="2018")`
   - 作用：获取该省全部城投平台的 `ORG_CODE`、`ORG_NAME`、`AREA` 及接口声明总数 `count`。
3. **核对企业标准全称**（`RPT_CUSTOM_ENT_ORG_INFO`）
   - 接口：`GET /choice/api/data/v1/get`
   - 作用：通过 `ORG_CODE` 校验企业标准全称，保证生成的 `银行借款_<企业全称>.xlsx` 与客户端默认命名一致。
4. **拉取企业“全部”时间范围银行借款明细**（`RPT_BOND_BORBANK`）
   - 接口：`GET /choice/api/data/v1/get`
   - 筛选条件：`(ORG_CODE="{orgCode}")(NOTICE_DATE>='1900-01-01')(NOTICE_DATE<='{endDateYmd}')(EXPIRED_STATUS in ("已到期","未到期","未知"))`
   - 作用：获取单家企业全量银行借款记录，并核对返回行数与声明总数一致。

### 3. 数据精度与格式对齐细节
- **金额单位换算**：接口返回 `FINANCE_AMT` 单位为“元”，写入 Excel 时换算为“万元”（除以 `10000`）。
- **利率舍入对齐**：对齐前端 JavaScript `toFixed(2)` 的四舍五入行为，避免与 C# 默认银行家舍入法产生 0.01 偏差（见 `OfflineRows.cs` 中 `3.465 -> 3.46` 断言）。
- **文件结构与校验**：直接生成标准 OpenXML `.xlsx`（`银行借款` 工作表，包含完整序号连续性校验），不依赖本地安装 WPS/Excel。
- **跨省汇总与重爬机制**：`_choice_summary_v2.csv` 采用 UTF-8 带 BOM 编码；新省份自动追加行，已爬省份重爬时不跳过并刷新为最新数量，同时向右动态新增 `第N次爬取时间` 列。

---

## 二、示例数据（Sample Data）

仓库 `examples/` 目录收录了**八省各一家验收样本**与**全国 34 省区汇总结果示例**：

- [examples/全国34省区汇总_choice_summary_v2.csv](examples/%E5%85%A8%E5%9B%BD34%E7%9C%81%E5%8C%BA%E6%B1%87%E6%80%BB_choice_summary_v2.csv)：全国 34 个省级行政区（2018 年报东财口径）完整爬取统计汇总。
- [examples/八省各一家验收样本/](examples/%E5%85%AB%E7%9C%81%E5%90%84%E4%B8%80%E5%AE%B6%E9%AA%8C%E6%94%B6%E6%A0%B7%E6%9C%AC/)：江西、山东、山西、湖北、广东、广西、海南、宁夏各 1 家样本企业导出的 `.xlsx`、`_choice_export.csv` 与 `_choice_timings.csv`。

### 八省单家样本示例

| 省区 | 示例企业 | 借款记录数 | 示例文件 |
| --- | --- | ---: | --- |
| 江西省 | 江西省交通投资集团有限责任公司 | 1,041 | [银行借款_江西省交通投资集团有限责任公司.xlsx](examples/%E5%85%AB%E7%9C%81%E5%90%84%E4%B8%80%E5%AE%B6%E9%AA%8C%E6%94%B6%E6%A0%B7%E6%9C%AC/%E6%B1%9F%E8%A5%BF/%E9%93%B6%E8%A1%8C%E5%80%9F%E6%AC%BE_%E6%B1%9F%E8%A5%BF%E7%9C%81%E4%BA%A4%E9%80%9A%E6%8A%95%E8%B5%84%E9%9B%86%E5%9B%A2%E6%9C%89%E9%99%90%E8%B4%A3%E4%BB%BB%E5%85%AC%E5%8F%B8.xlsx) |
| 山东省 | 山东高速集团有限公司 | 75 | [银行借款_山东高速集团有限公司.xlsx](examples/%E5%85%AB%E7%9C%81%E5%90%84%E4%B8%80%E5%AE%B6%E9%AA%8C%E6%94%B6%E6%A0%B7%E6%9C%AC/%E5%B1%B1%E4%B8%9C/%E9%93%B6%E8%A1%8C%E5%80%9F%E6%AC%BE_%E5%B1%B1%E4%B8%9C%E9%AB%98%E9%80%9F%E9%9B%86%E5%9B%A2%E6%9C%89%E9%99%90%E5%85%AC%E5%8F%B8.xlsx) |
| 山西省 | 大同市经济建设投资集团有限责任公司 | 9 | [银行借款_大同市经济建设投资集团有限责任公司.xlsx](examples/%E5%85%AB%E7%9C%81%E5%90%84%E4%B8%80%E5%AE%B6%E9%AA%8C%E6%94%B6%E6%A0%B7%E6%9C%AC/%E5%B1%B1%E8%A5%BF/%E9%93%B6%E8%A1%8C%E5%80%9F%E6%AC%BE_%E5%A4%A7%E5%90%8C%E5%B8%82%E7%BB%8F%E6%B5%8E%E5%BB%BA%E8%AE%BE%E6%8A%95%E8%B5%84%E9%9B%86%E5%9B%A2%E6%9C%89%E9%99%90%E8%B4%A3%E4%BB%BB%E5%85%AC%E5%8F%B8.xlsx) |
| 湖北省 | 武汉市城市建设投资开发集团有限公司 | 178 | [银行借款_武汉市城市建设投资开发集团有限公司.xlsx](examples/%E5%85%AB%E7%9C%81%E5%90%84%E4%B8%80%E5%AE%B6%E9%AA%8C%E6%94%B6%E6%A0%B7%E6%9C%AC/%E6%B9%96%E5%8C%97/%E9%93%B6%E8%A1%8C%E5%80%9F%E6%AC%BE_%E6%AD%A6%E6%B1%89%E5%B8%82%E5%9F%8E%E5%B8%82%E5%BB%BA%E8%AE%BE%E6%8A%95%E8%B5%84%E5%BC%80%E5%8F%91%E9%9B%86%E5%9B%A2%E6%9C%89%E9%99%90%E5%85%AC%E5%8F%B8.xlsx) |
| 广东省 | 广东省交通集团有限公司 | 17 | [银行借款_广东省交通集团有限公司.xlsx](examples/%E5%85%AB%E7%9C%81%E5%90%84%E4%B8%80%E5%AE%B6%E9%AA%8C%E6%94%B6%E6%A0%B7%E6%9C%AC/%E5%B9%BF%E4%B8%9C/%E9%93%B6%E8%A1%8C%E5%80%9F%E6%AC%BE_%E5%B9%BF%E4%B8%9C%E7%9C%81%E4%BA%A4%E9%80%9A%E9%9B%86%E5%9B%A2%E6%9C%89%E9%99%90%E5%85%AC%E5%8F%B8.xlsx) |
| 广西壮族自治区 | 广西北部湾投资集团有限公司 | 489 | [银行借款_广西北部湾投资集团有限公司.xlsx](examples/%E5%85%AB%E7%9C%81%E5%90%84%E4%B8%80%E5%AE%B6%E9%AA%8C%E6%94%B6%E6%A0%B7%E6%9C%AC/%E5%B9%BF%E8%A5%BF/%E9%93%B6%E8%A1%8C%E5%80%9F%E6%AC%BE_%E5%B9%BF%E8%A5%BF%E5%8C%97%E9%83%A8%E6%B9%BE%E6%8A%95%E8%B5%84%E9%9B%86%E5%9B%A2%E6%9C%89%E9%99%90%E5%85%AC%E5%8F%B8.xlsx) |
| 海南省 | 海南省交通投资集团有限公司 | 9 | [银行借款_海南省交通投资集团有限公司.xlsx](examples/%E5%85%AB%E7%9C%81%E5%90%84%E4%B8%80%E5%AE%B6%E9%AA%8C%E6%94%B6%E6%A0%B7%E6%9C%AC/%E6%B5%B7%E5%8D%97/%E9%93%B6%E8%A1%8C%E5%80%9F%E6%AC%BE_%E6%B5%B7%E5%8D%97%E7%9C%81%E4%BA%A4%E9%80%9A%E6%8A%95%E8%B5%84%E9%9B%86%E5%9B%A2%E6%9C%89%E9%99%90%E5%85%AC%E5%8F%B8.xlsx) |
| 宁夏回族自治区 | 宁夏交通投资集团有限公司 | 42 | [银行借款_宁夏交通投资集团有限公司.xlsx](examples/%E5%85%AB%E7%9C%81%E5%90%84%E4%B8%80%E5%AE%B6%E9%AA%8C%E6%94%B6%E6%A0%B7%E6%9C%AC/%E5%AE%81%E5%A4%8F/%E9%93%B6%E8%A1%8C%E5%80%9F%E6%AC%BE_%E5%AE%81%E5%A4%8F%E4%BA%A4%E9%80%9A%E6%8A%95%E8%B5%84%E9%9B%86%E5%9B%A2%E6%9C%89%E9%99%90%E5%85%AC%E5%8F%B8.xlsx) |

---

## 三、编译与运行

### 环境要求
- Windows 10 / 11 64 位，系统自带 `.NET Framework 4.x`（`C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe`），无需额外安装 Visual Studio 或 Python。
- 本机已安装并登录 Choice 金融终端。

### 编译与离线验证
```powershell
cd src
.\verify-offline.ps1
```
运行后将自动编译生成 `ChoiceBatchExport.exe` 并执行 20 项离线回归断言（金额/利率格式、省名映射、XLSX 生成与校验、ZIP 打包、汇总 CSV 动态列更新等）。

### 命令行用法
```powershell
# 1. 双击 ChoiceBatchExport.exe 启动图形界面，或命令行指定参数：
ChoiceBatchExport.exe --output "D:\aa\Choice_城投银行借款\导出结果"

# 2. 导出指定省区（支持简称或全称，逗号分隔）
ChoiceBatchExport.exe --only 陕西,甘肃,青海,西藏,新疆 --year 2018 --output "D:\aa\Choice_城投银行借款\导出结果"

# 3. 每省仅试跑前 1 家（快速验收）
ChoiceBatchExport.exe --only 江西,山东,山西,湖北,广东,广西,海南,宁夏 --year 2018 --limit 1 --output "D:\aa\Choice_城投银行借款\八省各一家验收样本"

# 4. 校验已生成的 Excel 记录数
ChoiceBatchExport.exe --verify "银行借款_江西省交通投资集团有限责任公司.xlsx"
```

---

## 四、Python 扩展脚本（授信银行明细 & 自定义企业名单三表批抓）

除上述 C# 版（城投银行借款导出）外，[src/](src/) 目录现已整合两套零第三方依赖（仅用 Python 标准库）的扩展脚本：

1. **[src/export_credit_bank_detail.py](src/export_credit_bank_detail.py)** — 全国城投企业 **授信银行明细** 批量导出
   - 对接接口 `RPT_BOND_CREDITBANK_DETAIL`，按省区批量导出各城投平台分报告期、分授信银行的授信额度、已使用/未使用额度及银行类型明细。
2. **[src/export_from_csv.py](src/export_from_csv.py)** — 按自定义企业名单（CSV）批量导出 **银行借款 + 银行授信汇总 + 授信银行明细** 三组数据
   - **主辅双通道主体匹配**：优先使用 `RPT_CUSTOM_ENT_ORG_INFO`（自动兼容全角/半角括号），未命中时自动回落至 Choice 企业检索接口 `/enterprise/api/dropdown`（按**统一社会信用代码**精确找回已更名主体及全角字符主体）与 `RPT_BOND_CREDIT_SCALE_USAGE` 历史名称匹配，实测 4,546 家企业名单匹配率达 **99.98%**。
   - **三表并发与断点续传**：多线程并发拉取 `RPT_BOND_BORBANK`、`RPT_BOND_CREDIT_SCALE_USAGE`、`RPT_BOND_CREDITBANK_DETAIL`，自动校验返回行数与接口声明 `count` 一致，并输出逐家索引汇总表 `_公司汇总与匹配结果.csv`。

```powershell
# 示例：按企业名单 CSV 批量导出三组数据（需本机已登录 Choice 金融终端）
python src/export_from_csv.py --csv "企业名单.csv" --out "导出结果目录" --workers 6
```
