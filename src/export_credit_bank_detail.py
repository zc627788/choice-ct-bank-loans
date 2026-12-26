# -*- coding: utf-8 -*-
r"""
Choice 城投平台「授信银行明细」(RPT_BOND_CREDITBANK_DETAIL) 全国批量导出脚本
- 复用本机已登录 Choice 会话 (D:\Choice\data\EMweb\UserToken.txt)
- 每家企业一次请求拉取全部历史报告期的所有银行授信明细，校验 count == 实际行数
- 原子写入标准 OpenXML .xlsx（冻结首行、千分位两位小数、自适应列宽）
- 支持断点续跑 (--resume)、指定省区 (--only)、试跑数量 (--limit)、并发线程数 (--workers)
- 自动生成分省 <省名>.zip 与总表 _choice_summary_credit_detail_v2.csv
"""
import argparse
import csv
import json
import os
import re
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from xml.sax.saxutils import escape

BASE_URL = "https://datacenter-choice.eastmoney.com"
UA = (
    "Mozilla/5.0 (Windows NT 6.2; WOW64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/104.0.5112.102 Safari/537.36 "
    "Choice/9.17.0.2 (Connect:Normal; Skin:Black)"
)
DEFAULT_TOKEN_PATH = r"D:\Choice\data\EMweb\UserToken.txt"
DEFAULT_OUTPUT_DIR = r"D:\aa\Choice_城投银行借款\授信银行明细_导出结果"
YEAR = "2018"

DETAIL_COLUMNS = (
    "ORG_CODE,END_DATE,CREDIT_ORG_NAME,BANK_TYPE,CREDIT_ORG_CODE,"
    "CNY_CREDIT_PRICE,CNY_USED_QUOTA,CNY_UNUSED_QUOTA,"
    "NOTICE_DATE,CURRENCY,RN,IS_ISSUER,IS_ISSUER2"
)
HEADERS = [
    "Choice代码", "发行人名称", "截止日期", "公告日期", "序号",
    "授信银行名称", "授信银行代码", "授信银行类型",
    "授信额度(亿元)", "已使用额度(亿元)", "未使用额度(亿元)", "币种",
]
COL_WIDTHS = [13, 30, 13, 13, 8, 32, 15, 16, 16, 17, 17, 9]

STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts>'
    '<fonts count="2">'
    '<font><sz val="10"/><name val="Microsoft YaHei"/></font>'
    '<font><b/><sz val="10"/><name val="Microsoft YaHei"/><color rgb="FF1F2937"/></font>'
    '</fonts>'
    '<fills count="3">'
    '<fill><patternFill patternType="none"/></fill>'
    '<fill><patternFill patternType="gray125"/></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFEAF2F8"/><bgColor indexed="64"/></patternFill></fill>'
    '</fills>'
    '<borders count="2">'
    '<border><left/><right/><top/><bottom/><diagonal/></border>'
    '<border><left style="thin"><color rgb="FFD0D7DE"/></left>'
    '<right style="thin"><color rgb="FFD0D7DE"/></right>'
    '<top style="thin"><color rgb="FFD0D7DE"/></top>'
    '<bottom style="thin"><color rgb="FFD0D7DE"/></bottom>'
    '<diagonal/></border>'
    '</borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="5">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>'
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
    '</cellXfs></styleSheet>'
)
WB_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    '<sheets><sheet name="授信银行明细" sheetId="1" r:id="rId1"/></sheets></workbook>'
)
WB_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '</Relationships>'
)
ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
    '</Relationships>'
)
CT_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.sharedStrings+xml"/>'
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.styles+xml"/>'
    '</Types>'
)


def short_province_name(full_name):
    return re.sub(r"(省|壮族自治区|回族自治区|维吾尔自治区|自治区|特别行政区)$", "", full_name or "")


def sanitize_filename(name):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "-", (name or "").strip())
    return s.rstrip(". ") or "unknown"


def ymd(val):
    return str(val)[:10] if val else ""


def r2(val):
    if val is None or val == "":
        return None
    try:
        return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    except Exception:
        return None


def xml_clean(s):
    # Strip illegal XML 1.0 control characters
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(s))


def col_letter(idx):
    res = ""
    n = idx + 1
    while n > 0:
        n, r = divmod(n - 1, 26)
        res = chr(65 + r) + res
    return res


def write_xlsx_atomic(out_path, data_rows):
    shared = []
    s_map = {}

    def intern(s):
        s = xml_clean(s)
        idx = s_map.get(s)
        if idx is None:
            idx = len(shared)
            s_map[s] = idx
            shared.append(s)
        return idx

    rows_xml = []
    h_cells = [f'<c r="{col_letter(c_i)}1" s="1" t="s"><v>{intern(h)}</v></c>' for c_i, h in enumerate(HEADERS)]
    rows_xml.append(f'<row r="1" ht="22" customHeight="1">{"".join(h_cells)}</row>')

    for r_i, row in enumerate(data_rows, start=2):
        cells = []
        for c_i, val in enumerate(row):
            ref = f"{col_letter(c_i)}{r_i}"
            if val is None or val == "":
                cells.append(f'<c r="{ref}" s="2"/>')
            elif isinstance(val, int) and not isinstance(val, bool):
                cells.append(f'<c r="{ref}" s="4"><v>{val}</v></c>')
            elif isinstance(val, float):
                cells.append(f'<c r="{ref}" s="3"><v>{val}</v></c>')
            else:
                cells.append(f'<c r="{ref}" s="2" t="s"><v>{intern(val)}</v></c>')
        rows_xml.append(f'<row r="{r_i}">{"".join(cells)}</row>')

    cols_xml = "".join(f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>' for i, w in enumerate(COL_WIDTHS))
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
        f'<cols>{cols_xml}</cols><sheetData>{"".join(rows_xml)}</sheetData></worksheet>'
    )
    sst_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(shared)}" uniqueCount="{len(shared)}">'
        + "".join(f'<si><t xml:space="preserve">{escape(s)}</t></si>' for s in shared)
        + "</sst>"
    )

    tmp_path = out_path + ".tmp"
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CT_XML)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("xl/workbook.xml", WB_XML)
        z.writestr("xl/_rels/workbook.xml.rels", WB_RELS)
        z.writestr("xl/styles.xml", STYLES_XML)
        z.writestr("xl/sharedStrings.xml", sst_xml)
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    os.replace(tmp_path, out_path)


class ChoiceClient:
    def __init__(self, token_path=DEFAULT_TOKEN_PATH):
        self.token_path = token_path
        self._lock = threading.Lock()
        self.token = ""
        self.reload_token()

    def reload_token(self):
        with self._lock:
            raw = open(self.token_path, "r", encoding="utf-8").read().strip()
            if not raw:
                raise RuntimeError(f"Choice token file is empty: {self.token_path}")
            self.token = raw

    def request_json(self, method, path, query=None, form=None, retries=4):
        last_err = None
        for attempt in range(1, retries + 1):
            try:
                url = BASE_URL + path
                if query:
                    url += "?" + urllib.parse.urlencode(query)
                headers = {
                    "User-Agent": UA,
                    "EdasClientToken": self.token,
                    "Accept": "application/json, text/plain, */*",
                }
                data = None
                if form is not None:
                    boundary = "----ChoiceFormBoundary" + os.urandom(12).hex()
                    headers["Content-Type"] = f"multipart/form-data; boundary={boundary}"
                    parts = []
                    for k, v in form.items():
                        parts.append(
                            f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'
                        )
                    parts.append(f"--{boundary}--\r\n")
                    data = "".join(parts).encode("utf-8")

                req = urllib.request.Request(url, data=data, headers=headers, method=method)
                with urllib.request.urlopen(req, timeout=30) as resp:
                    body = json.loads(resp.read().decode("utf-8"))
                code = str(body.get("code"))
                if code == "9601":
                    self.reload_token()
                    time.sleep(0.5 * attempt)
                    last_err = RuntimeError("Auth 9601, reloaded token")
                    continue
                if code == "9201" and body.get("result") is None:
                    return body
                if code != "0":
                    raise RuntimeError(f"API error {code}: {body.get('message')}")
                return body
            except (urllib.error.URLError, TimeoutError, json.JSONDecodeError, OSError) as exc:
                last_err = exc
                if attempt < retries:
                    time.sleep(0.6 * attempt)
        raise RuntimeError(f"Request failed after {retries} attempts: {last_err}")

    def fetch_provinces(self):
        body = self.request_json("GET", "/choice/api/data/v1/get", query={
            "reportName": "RPT_BOND_CITYBOND_MAP",
            "columns": "PROVINCE,PROVINCE_CODE,PROVINCE_STATE",
            "filter": "",
            "pageNumber": "",
            "pageSize": "",
            "sortTypes": "1",
            "sortColumns": "PROVINCE_CODE",
            "source": "choice",
            "client": "SW",
            "quoteColumns": "",
        })
        data = (body.get("result") or {}).get("data") or []
        out = []
        seen = set()
        for row in data:
            name = (row.get("PROVINCE") or "").strip()
            code = str(row.get("PROVINCE_CODE") or "").strip()
            if name and code and name not in seen:
                seen.add(name)
                out.append((name, code))
        return out

    def fetch_platforms(self, prov_code, year):
        page_size = 500
        all_items = []
        seen_codes = set()
        declared = 0
        page = 1
        while True:
            flt = f'(IS_EM="是")((PROVINCE_CODE_EM in ("{prov_code}")))(REPORT_TYPE_CODE="6")(REPORT_YEAR="{year}")'
            body = self.request_json("POST", "/distinct/api/data/v1/get", form={
                "reportName": "RPT_BOND_BS_URBATERR",
                "columns": "ORG_CODE,ORG_NAME,AREA,INTEREST_DEBT",
                "filter": flt,
                "pageNumber": str(page),
                "pageSize": str(page_size),
                "sortTypes": "-1,1",
                "sortColumns": "INTEREST_DEBT,ORG_CODE",
            })
            res = body.get("result")
            if not res:
                break
            if page == 1:
                declared = int(res.get("count") or 0)
            data = res.get("data") or []
            if not data:
                break
            for row in data:
                oc = str(row.get("ORG_CODE") or "").strip()
                if oc and oc not in seen_codes:
                    seen_codes.add(oc)
                    all_items.append({
                        "org_code": oc,
                        "org_name": (row.get("ORG_NAME") or "").strip(),
                        "area": (row.get("AREA") or "").strip(),
                    })
            if len(all_items) >= declared or len(data) < page_size:
                break
            page += 1
        if len(all_items) != declared:
            raise RuntimeError(f"Platform count mismatch: declared={declared}, got={len(all_items)}")
        return declared, all_items

    def fetch_credit_bank_details(self, org_code):
        page_size = 500
        all_rows = []
        declared = 0
        page = 1
        while True:
            body = self.request_json("GET", "/choice/api/data/v1/get", query={
                "reportName": "RPT_BOND_CREDITBANK_DETAIL",
                "columns": DETAIL_COLUMNS,
                "quoteColumns": "",
                "filter": f'(ORG_CODE="{org_code}")',
                "pageNumber": str(page),
                "pageSize": str(page_size),
                "sortTypes": "-1,1",
                "sortColumns": "END_DATE,RN",
                "source": "CHOICE",
                "client": "SW",
            })
            res = body.get("result")
            if not res:
                if page == 1:
                    return 0, []
                break
            if page == 1:
                declared = int(res.get("count") or 0)
                if declared == 0:
                    return 0, []
            data = res.get("data") or []
            if not data:
                break
            all_rows.extend(data)
            if len(all_rows) >= declared or len(data) < page_size:
                break
            page += 1
        if len(all_rows) != declared:
            raise RuntimeError(f"Credit detail count mismatch for {org_code}: declared={declared}, got={len(all_rows)}")
        return declared, all_rows


def pack_province_zip(root, short_name, prov_dir):
    zip_path = os.path.join(root, f"{short_name}.zip")
    tmp_zip = zip_path + ".tmp"
    with zipfile.ZipFile(tmp_zip, "w", zipfile.ZIP_DEFLATED) as z:
        for fn in sorted(os.listdir(prov_dir)):
            full = os.path.join(prov_dir, fn)
            if os.path.isfile(full) and not fn.endswith(".tmp"):
                z.write(full, arcname=f"{short_name}/{fn}")
    os.replace(tmp_zip, zip_path)
    return os.path.basename(zip_path)


def update_summary_csv(summary_path, row_dict):
    cols = [
        "省区", "财报年份", "平台总数", "已处理家数", "有明细导出家数",
        "无明细家数", "失败家数", "授信明细总条数", "最新耗时秒",
        "压缩包文件", "状态", "完成时间",
    ]
    existing = []
    if os.path.exists(summary_path):
        with open(summary_path, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for r in reader:
                if r.get("省区") != row_dict["省区"]:
                    existing.append(r)
    existing.append({k: str(row_dict.get(k, "")) for k in cols})
    tmp = summary_path + ".tmp"
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        w.writerows(existing)
    os.replace(tmp, summary_path)


def process_one(client, platform, prov_dir, name_lock, used_filenames):
    org_code = platform["org_code"]
    org_name = platform["org_name"]
    t0 = time.time()
    count, raw_rows = client.fetch_credit_bank_details(org_code)
    if count == 0:
        return {
            "org_code": org_code, "org_name": org_name,
            "status": "无数据", "rows": 0, "periods": 0,
            "file": "", "elapsed": round(time.time() - t0, 2), "note": "",
        }
    periods = len({ymd(r.get("END_DATE")) for r in raw_rows})
    base_name = f"授信银行明细_{sanitize_filename(org_name)}.xlsx"
    with name_lock:
        if used_filenames.get(base_name) not in (None, org_code):
            base_name = f"授信银行明细_{sanitize_filename(org_name)}_{org_code}.xlsx"
        used_filenames[base_name] = org_code
    out_file = os.path.join(prov_dir, base_name)

    data_rows = []
    for r in raw_rows:
        rn_val = r.get("RN")
        try:
            rn_out = int(rn_val) if rn_val not in (None, "") else ""
        except Exception:
            rn_out = str(rn_val)
        data_rows.append([
            r.get("ORG_CODE") or org_code,
            org_name,
            ymd(r.get("END_DATE")),
            ymd(r.get("NOTICE_DATE")),
            rn_out,
            r.get("CREDIT_ORG_NAME") or "",
            r.get("CREDIT_ORG_CODE") or "",
            r.get("BANK_TYPE") or "",
            r2(r.get("CNY_CREDIT_PRICE")),
            r2(r.get("CNY_USED_QUOTA")),
            r2(r.get("CNY_UNUSED_QUOTA")),
            r.get("CURRENCY") or "",
        ])
    write_xlsx_atomic(out_file, data_rows)
    return {
        "org_code": org_code, "org_name": org_name,
        "status": "已导出", "rows": count, "periods": periods,
        "file": base_name, "elapsed": round(time.time() - t0, 2), "note": "",
    }


def load_done_codes(export_csv, prov_dir):
    done = {}
    if not os.path.exists(export_csv):
        return done
    with open(export_csv, "r", encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            oc = r.get("Choice代码", "")
            st = r.get("状态", "")
            fn = r.get("文件", "")
            if st == "无数据":
                done[oc] = r
            elif st == "已导出" and fn and os.path.exists(os.path.join(prov_dir, fn)):
                done[oc] = r
    return done


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default=DEFAULT_OUTPUT_DIR)
    parser.add_argument("--only", default="")
    parser.add_argument("--year", default=YEAR)
    parser.add_argument("--limit", type=int, default=0)
    parser.add_argument("--workers", type=int, default=3)
    parser.add_argument("--resume", action="store_true")
    parser.add_argument("--token-file", default=DEFAULT_TOKEN_PATH)
    args = parser.parse_args()

    os.makedirs(args.output, exist_ok=True)
    summary_path = os.path.join(args.output, "_choice_summary_credit_detail_v2.csv")
    client = ChoiceClient(args.token_file)
    all_provinces = client.fetch_provinces()

    if args.only.strip():
        wanted = {t.strip() for t in re.split(r"[,，、]", args.only) if t.strip()}
        selected = [
            (name, code) for name, code in all_provinces
            if name in wanted or short_province_name(name) in wanted
        ]
        if not selected:
            raise SystemExit(f"No matching provinces for --only {args.only}")
    else:
        selected = all_provinces

    print(f"[{datetime.now():%H:%M:%S}] Starting credit-bank-detail export: {len(selected)} provinces, workers={args.workers}, resume={args.resume}, out={args.output}", flush=True)
    grand_rows = 0
    grand_files = 0
    grand_empty = 0
    grand_failed = 0
    grand_t0 = time.time()

    for idx_p, (prov_name, prov_code) in enumerate(selected, start=1):
        p_t0 = time.time()
        short = short_province_name(prov_name)
        prov_dir = os.path.join(args.output, short)
        os.makedirs(prov_dir, exist_ok=True)
        export_csv = os.path.join(prov_dir, "_choice_export.csv")

        declared, platforms = client.fetch_platforms(prov_code, args.year)
        if args.limit > 0:
            platforms = platforms[:args.limit]

        done_map = load_done_codes(export_csv, prov_dir) if args.resume else {}
        used_filenames = {}
        for oc, rec in done_map.items():
            if rec.get("文件"):
                used_filenames[rec["文件"]] = oc

        name_lock = threading.Lock()
        to_run = [p for p in platforms if p["org_code"] not in done_map]

        results_by_code = dict(done_map)
        saved_cnt = sum(1 for r in done_map.values() if r.get("状态") == "已导出")
        empty_cnt = sum(1 for r in done_map.values() if r.get("状态") == "无数据")
        fail_cnt = 0
        total_rows = sum(int(r.get("记录数") or 0) for r in done_map.values())

        if to_run:
            with ThreadPoolExecutor(max_workers=max(1, args.workers)) as pool:
                futs = {
                    pool.submit(process_one, client, p, prov_dir, name_lock, used_filenames): p
                    for p in to_run
                }
                for fut in as_completed(futs):
                    p = futs[fut]
                    try:
                        res = fut.result()
                    except Exception as exc:
                        fail_cnt += 1
                        res = {
                            "org_code": p["org_code"], "org_name": p["org_name"],
                            "status": "失败", "rows": 0, "periods": 0,
                            "file": "", "elapsed": 0, "note": str(exc).replace("\n", " "),
                        }
                        print(f"  FAIL [{short}] {p['org_code']} {p['org_name']}: {exc}", flush=True)
                    if res["status"] == "已导出":
                        saved_cnt += 1
                        total_rows += res["rows"]
                    elif res["status"] == "无数据":
                        empty_cnt += 1
                    results_by_code[res["org_code"]] = {
                        "时间": f"{datetime.now():%Y-%m-%d %H:%M:%S}",
                        "省份": prov_name,
                        "财报年份": args.year,
                        "Choice代码": res["org_code"],
                        "企业名称": res["org_name"],
                        "状态": res["status"],
                        "报告期数": str(res["periods"]),
                        "记录数": str(res["rows"]),
                        "文件": res["file"],
                        "耗时秒": str(res["elapsed"]),
                        "备注": res["note"],
                    }

        # Write clean ordered _choice_export.csv
        csv_cols = ["时间", "省份", "财报年份", "Choice代码", "企业名称", "状态", "报告期数", "记录数", "文件", "耗时秒", "备注"]
        with open(export_csv, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=csv_cols)
            w.writeheader()
            for p in platforms:
                row = results_by_code.get(p["org_code"])
                if row:
                    w.writerow(row)

        zip_name = pack_province_zip(args.output, short, prov_dir)
        p_elapsed = round(time.time() - p_t0, 1)
        status_str = "完成" if fail_cnt == 0 else f"部分失败({fail_cnt})"
        if args.limit > 0 and fail_cnt == 0:
            status_str = "试跑完成"

        update_summary_csv(summary_path, {
            "省区": prov_name,
            "财报年份": args.year,
            "平台总数": declared,
            "已处理家数": len(platforms),
            "有明细导出家数": saved_cnt,
            "无明细家数": empty_cnt,
            "失败家数": fail_cnt,
            "授信明细总条数": total_rows,
            "最新耗时秒": p_elapsed,
            "压缩包文件": zip_name,
            "状态": status_str,
            "完成时间": f"{datetime.now():%Y-%m-%d %H:%M:%S}",
        })
        grand_files += saved_cnt
        grand_empty += empty_cnt
        grand_failed += fail_cnt
        grand_rows += total_rows
        print(
            f"[{datetime.now():%H:%M:%S}] ({idx_p}/{len(selected)}) {prov_name}: "
            f"平台={declared}, 导出={saved_cnt}, 无明细={empty_cnt}, 失败={fail_cnt}, "
            f"明细行={total_rows}, 用时={p_elapsed}s -> {zip_name}",
            flush=True,
        )

    total_min = (time.time() - grand_t0) / 60.0
    print(
        f"\nDONE! Total: files={grand_files}, empty={grand_empty}, failed={grand_failed}, "
        f"rows={grand_rows}, elapsed={total_min:.2f} min",
        flush=True,
    )
    if grand_failed > 0:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
