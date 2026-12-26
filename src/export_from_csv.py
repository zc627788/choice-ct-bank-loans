# -*- coding: utf-8 -*-
r"""
按企业名单 CSV（如 基本工商信息.csv）批量抓取 Choice：
1. 银行借款 (RPT_BOND_BORBANK)
2. 银行授信汇总 (RPT_BOND_CREDIT_SCALE_USAGE)
3. 授信银行明细 (RPT_BOND_CREDITBANK_DETAIL)

支持：
- 按 企业名称 (ORG_NAME) 精确匹配 Choice ORG_CODE，并核对统一社会信用代码
- 并发拉取 (--workers 6)、9601 自动重读 Token 重试、count==实际行数 闭环校验
- 断点续跑 (--resume)、试跑数量 (--limit)
- 原子写入标准 OpenXML .xlsx（与 Choice 客户端导出格式及舍入精度对齐）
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
from decimal import Decimal, ROUND_HALF_UP
from xml.sax.saxutils import escape

BASE_URL = "https://datacenter-choice.eastmoney.com"
UA = (
    "Mozilla/5.0 (Windows NT 6.2; WOW64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/104.0.5112.102 Safari/537.36 "
    "Choice/9.17.0.2 (Connect:Normal; Skin:Black)"
)
DEFAULT_TOKEN_PATH = r"D:\Choice\data\EMweb\UserToken.txt"
DEFAULT_INPUT_CSV = r"D:\chat\xwechat_files\wxid_li1y0tk95dm822_cf6f\msg\file\2026-12\基本工商信息.csv"
DEFAULT_OUTPUT_DIR = r"D:\aa\Choice_基本工商信息_导出结果"

BORROW_COLUMNS = (
    "ORG_CODE,NOTICE_DATE,FUNDING_PARTY_CODE,FUNDING_PARTY,FINANCE_AMT,RATE,"
    "TERM,START_DATE,END_DATE,SOURCE,ATTACH_URL,CURRENCY,IS_ISSUER,"
    "EXPIRED_STATUS,ATTACH_TYPE,GROUP_ORG_NAME,ORG_NAME,IS_ISSUER_ORG"
)
CREDIT_SUM_COLUMNS = (
    "ORG_CODE,END_DATE,NOTICE_DATE,INSTNAME,CREDIT_QUOTA,USED_QUOTA,UNUSED_QUOTA,"
    "UCD_RATIO,CREDITBANKCOUNT,USED_QUOTA_RATIO,IS_ISSUER,GROUP_ORG_CODE,GROUP_ORG_NAME"
)
CREDIT_DETAIL_COLUMNS = (
    "ORG_CODE,END_DATE,CREDIT_ORG_NAME,BANK_TYPE,CREDIT_ORG_CODE,"
    "CNY_CREDIT_PRICE,CNY_USED_QUOTA,CNY_UNUSED_QUOTA,"
    "NOTICE_DATE,CURRENCY,RN,IS_ISSUER,IS_ISSUER2"
)

BORROW_HEADERS = [
    "序号", "公告日期", "资金融出方", "融资金额（万元）", "利率（%）", "币种",
    "期限", "起始日期", "截止日期", "借款主体", "所属集团", "数据来源"
]
BORROW_WIDTHS = [8, 13, 30, 17, 11, 9, 12, 13, 13, 30, 26, 14]

CREDIT_SUM_HEADERS = [
    "截止日期", "公告日期", "发行人名称", "授信额度(亿元)", "未使用授信额度(亿元)",
    "已使用授信额度(亿元)", "未使用的授信额度/有息债务", "授信银行数（家）", "币种"
]
CREDIT_SUM_WIDTHS = [13, 13, 30, 16, 20, 20, 24, 17, 9]

CREDIT_DTL_HEADERS = [
    "Choice代码", "发行人名称", "截止日期", "公告日期", "序号",
    "授信银行名称", "授信银行代码", "授信银行类型",
    "授信额度(亿元)", "已使用额度(亿元)", "未使用额度(亿元)", "币种"
]
CREDIT_DTL_WIDTHS = [13, 30, 13, 13, 8, 32, 15, 16, 16, 17, 17, 9]

STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<numFmts count="2">'
    '<numFmt numFmtId="164" formatCode="#,##0.00"/>'
    '<numFmt numFmtId="165" formatCode="0.0000"/>'
    '</numFmts>'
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
    '<cellXfs count="6">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>'
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
    '<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>'
    '</cellXfs></styleSheet>'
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


def sanitize_filename(name):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "-", (name or "").strip())
    return s.rstrip(". ") or "unknown"


def ymd(val):
    return str(val)[:10] if val else ""


def round_dec(val, digits=2, div=1):
    if val is None or val == "":
        return None
    try:
        d = Decimal(str(val)) / Decimal(str(div))
        q = Decimal("1." + "0" * digits) if digits > 0 else Decimal("1")
        return float(d.quantize(q, rounding=ROUND_HALF_UP))
    except Exception:
        return None


def xml_clean(s):
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(s))


def col_letter(idx):
    res = ""
    n = idx + 1
    while n > 0:
        n, r = divmod(n - 1, 26)
        res = chr(65 + r) + res
    return res


def write_xlsx_atomic(out_path, sheet_name, headers, col_widths, data_rows, four_dec_cols=()):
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
    h_cells = [f'<c r="{col_letter(c_i)}1" s="1" t="s"><v>{intern(h)}</v></c>' for c_i, h in enumerate(headers)]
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
                st = "5" if c_i in four_dec_cols else "3"
                cells.append(f'<c r="{ref}" s="{st}"><v>{val}</v></c>')
            else:
                cells.append(f'<c r="{ref}" s="2" t="s"><v>{intern(val)}</v></c>')
        rows_xml.append(f'<row r="{r_i}">{"".join(cells)}</row>')

    cols_xml = "".join(f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>' for i, w in enumerate(col_widths))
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
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{escape(sheet_name)}" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )

    tmp_path = out_path + ".tmp"
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CT_XML)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("xl/workbook.xml", wb_xml)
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
                raise RuntimeError(f"Choice token empty: {self.token_path}")
            self.token = raw

    def request_json(self, path, query, retries=4):
        last_err = None
        for attempt in range(1, retries + 1):
            try:
                url = BASE_URL + path + "?" + urllib.parse.urlencode(query)
                req = urllib.request.Request(url, headers={
                    "User-Agent": UA,
                    "EdasClientToken": self.token,
                    "Accept": "application/json, text/plain, */*",
                })
                with urllib.request.urlopen(req, timeout=30) as resp:
                    body = json.loads(resp.read().decode("utf-8"))
                code = str(body.get("code"))
                if code == "9601":
                    self.reload_token()
                    time.sleep(0.5 * attempt)
                    last_err = RuntimeError("9601 auth")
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
        raise RuntimeError(f"Request failed: {last_err}")

    def lookup_org_code(self, company_name, expected_uscc):
        raw_name = company_name.replace('"', "").strip()
        if not raw_name:
            return "", "", "名称为空"
        candidates = [raw_name]
        half = raw_name.replace("（", "(").replace("）", ")")
        if half != raw_name:
            candidates.append(half)
        full = raw_name.replace("(", "（").replace(")", "）")
        if full not in candidates:
            candidates.append(full)

        data = []
        for cand in candidates:
            body = self.request_json("/choice/api/data/v1/get", {
                "reportName": "RPT_CUSTOM_ENT_ORG_INFO",
                "columns": "ORG_CODE,ORG_NAME,SOCIAL_CREDIT_CODE",
                "filter": f'(ORG_NAME="{cand}")',
                "pageNumber": "1",
                "pageSize": "10",
                "source": "CHOICE",
                "client": "SW",
            })
            data = (body.get("result") or {}).get("data") or []
            if data:
                break
        if not data:
            # Fallback 1: Choice enterprise dropdown search by USCC (handles renamed companies & full-width chars)
            if expected_uscc:
                items = self._dropdown_search(expected_uscc)
                for it in items:
                    oc = str(it.get("em_org_code") or it.get("org_code") or "").strip()
                    if oc:
                        cname = (it.get("org_name") or raw_name).strip()
                        note = "信用代码匹配(更名)" if cname != raw_name else "信用代码匹配"
                        return oc, cname, note
            # Fallback 2: Choice historical name in RPT_BOND_CREDIT_SCALE_USAGE
            for cand in candidates:
                b2 = self.request_json("/choice/api/data/v1/get", {
                    "reportName": "RPT_BOND_CREDIT_SCALE_USAGE",
                    "columns": "ORG_CODE,INSTNAME",
                    "filter": f'(INSTNAME="{cand}")',
                    "pageNumber": "1",
                    "pageSize": "1",
                    "source": "CHOICE",
                    "client": "SW",
                })
                d2 = (b2.get("result") or {}).get("data") or []
                if d2 and d2[0].get("ORG_CODE"):
                    return str(d2[0]["ORG_CODE"]).strip(), (d2[0].get("INSTNAME") or cand).strip(), "历史名称匹配"
            return "", "", "Choice未收录"
        # Prefer exact USCC match if multiple
        if expected_uscc:
            for item in data:
                if (item.get("SOCIAL_CREDIT_CODE") or "").strip().upper() == expected_uscc.upper():
                    return str(item.get("ORG_CODE") or "").strip(), (item.get("ORG_NAME") or "").strip(), "精确匹配"
        first = data[0]
        return str(first.get("ORG_CODE") or "").strip(), (first.get("ORG_NAME") or "").strip(), "名称匹配"

    def _dropdown_search(self, keyword, retries=3):
        url = "https://datacenter-choice.eastmoney.com/enterprise/api/dropdown"
        for attempt in range(1, retries + 1):
            try:
                payload = json.dumps({
                    "token": self.token,
                    "source": "CHOICE",
                    "client": "SW",
                    "search_keyword": keyword.strip(),
                    "search_mode": "fuzzy",
                    "highlight": False,
                }).encode("utf-8")
                req = urllib.request.Request(url, data=payload, headers={
                    "User-Agent": UA,
                    "EdasClientToken": self.token,
                    "Accept": "application/json",
                    "Content-Type": "application/json",
                }, method="POST")
                with urllib.request.urlopen(req, timeout=20) as resp:
                    body = json.loads(resp.read().decode("utf-8"))
                if body.get("code") == 0:
                    return body.get("data") or []
            except (urllib.error.URLError, TimeoutError, json.JSONDecodeError, OSError):
                if attempt < retries:
                    time.sleep(0.5 * attempt)
        return []

    def fetch_paged(self, report_name, columns, flt, sort_cols, sort_types):
        page_size = 500
        all_rows = []
        declared = 0
        page = 1
        while True:
            body = self.request_json("/choice/api/data/v1/get", {
                "reportName": report_name,
                "columns": columns,
                "quoteColumns": "",
                "filter": flt,
                "pageNumber": str(page),
                "pageSize": str(page_size),
                "sortTypes": sort_types,
                "sortColumns": sort_cols,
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
            raise RuntimeError(f"{report_name} count mismatch: declared={declared}, got={len(all_rows)}")
        return declared, all_rows


def unique_filename(prefix, org_name, org_code, suffix, used_dict, lock):
    base = f"{prefix}{sanitize_filename(org_name)}{suffix}.xlsx"
    with lock:
        if used_dict.get(base) not in (None, org_code):
            base = f"{prefix}{sanitize_filename(org_name)}_{org_code}{suffix}.xlsx"
        used_dict[base] = org_code
    return base


def process_company(client, idx, row, end_ymd, dirs, used_dicts, locks):
    uscc = (row.get("统一社会信用代码") or row.get("issueruscc") or "").strip()
    csv_name = (row.get("系统匹配企业名称") or "").strip()
    org_code, choice_name, match_note = client.lookup_org_code(csv_name, uscc)
    if not org_code:
        return {
            "序号": idx, "统一社会信用代码": uscc, "企业名称": csv_name,
            "Choice代码": "", "Choice匹配名称": "", "匹配状态": match_note,
            "银行借款条数": 0, "银行借款文件": "",
            "银行授信期数": 0, "银行授信文件": "",
            "授信银行明细条数": 0, "授信银行明细文件": "",
            "状态": "未匹配", "备注": match_note,
        }

    # 1. 银行借款
    b_cnt, b_raw = client.fetch_paged(
        "RPT_BOND_BORBANK",
        BORROW_COLUMNS,
        f'(ORG_CODE="{org_code}")(NOTICE_DATE>=\'1900-01-01\')(NOTICE_DATE<=\'{end_ymd}\')(EXPIRED_STATUS in ("已到期","未到期","未知"))',
        "NOTICE_DATE,BANK_ID,ORG_CODE,NOTICE_DATE,FUNDING_PARTY_CODE,FINANCE_AMT",
        "-1,1,1,1,1,-1",
    )
    b_file = ""
    if b_cnt > 0:
        b_file = unique_filename("银行借款_", choice_name, org_code, "", used_dicts["borrow"], locks["borrow"])
        b_rows = []
        for i, r in enumerate(b_raw, start=1):
            b_rows.append([
                i, ymd(r.get("NOTICE_DATE")), r.get("FUNDING_PARTY") or "",
                round_dec(r.get("FINANCE_AMT"), 2, 10000),
                round_dec(r.get("RATE"), 2, 1),
                r.get("CURRENCY") or "", r.get("TERM") or "",
                ymd(r.get("START_DATE")), ymd(r.get("END_DATE")),
                r.get("ORG_NAME") or choice_name, r.get("GROUP_ORG_NAME") or "",
                r.get("SOURCE") or "",
            ])
        write_xlsx_atomic(os.path.join(dirs["borrow"], b_file), "银行借款", BORROW_HEADERS, BORROW_WIDTHS, b_rows)

    # 2. 银行授信汇总
    cs_cnt, cs_raw = client.fetch_paged(
        "RPT_BOND_CREDIT_SCALE_USAGE",
        CREDIT_SUM_COLUMNS,
        f'(ORG_CODE="{org_code}")(END_DATE<=\'{end_ymd}\')',
        "END_DATE,NOTICE_DATE",
        "-1,-1",
    )
    cs_file = ""
    if cs_cnt > 0:
        cs_file = unique_filename("", choice_name, org_code, "_银行授信", used_dicts["credit_sum"], locks["credit_sum"])
        cs_rows = []
        for r in cs_raw:
            bc = r.get("CREDITBANKCOUNT")
            try:
                bc_out = int(bc) if bc not in (None, "") else None
            except Exception:
                bc_out = None
            cs_rows.append([
                ymd(r.get("END_DATE")), ymd(r.get("NOTICE_DATE")),
                r.get("INSTNAME") or choice_name,
                round_dec(r.get("CREDIT_QUOTA"), 2, 1),
                round_dec(r.get("UNUSED_QUOTA"), 2, 1),
                round_dec(r.get("USED_QUOTA"), 2, 1),
                round_dec(r.get("UCD_RATIO"), 4, 1),
                bc_out,
                "CNY",
            ])
        write_xlsx_atomic(
            os.path.join(dirs["credit_sum"], cs_file), "银行授信",
            CREDIT_SUM_HEADERS, CREDIT_SUM_WIDTHS, cs_rows, four_dec_cols=(6,)
        )

    # 3. 授信银行明细
    cd_cnt, cd_raw = client.fetch_paged(
        "RPT_BOND_CREDITBANK_DETAIL",
        CREDIT_DETAIL_COLUMNS,
        f'(ORG_CODE="{org_code}")',
        "END_DATE,RN",
        "-1,1",
    )
    cd_file = ""
    if cd_cnt > 0:
        cd_file = unique_filename("授信银行明细_", choice_name, org_code, "", used_dicts["credit_dtl"], locks["credit_dtl"])
        cd_rows = []
        for r in cd_raw:
            rn_val = r.get("RN")
            try:
                rn_out = int(rn_val) if rn_val not in (None, "") else ""
            except Exception:
                rn_out = str(rn_val)
            cd_rows.append([
                r.get("ORG_CODE") or org_code, choice_name,
                ymd(r.get("END_DATE")), ymd(r.get("NOTICE_DATE")), rn_out,
                r.get("CREDIT_ORG_NAME") or "", r.get("CREDIT_ORG_CODE") or "",
                r.get("BANK_TYPE") or "",
                round_dec(r.get("CNY_CREDIT_PRICE"), 2, 1),
                round_dec(r.get("CNY_USED_QUOTA"), 2, 1),
                round_dec(r.get("CNY_UNUSED_QUOTA"), 2, 1),
                r.get("CURRENCY") or "",
            ])
        write_xlsx_atomic(os.path.join(dirs["credit_dtl"], cd_file), "授信银行明细", CREDIT_DTL_HEADERS, CREDIT_DTL_WIDTHS, cd_rows)

    return {
        "序号": idx, "统一社会信用代码": uscc, "企业名称": csv_name,
        "Choice代码": org_code, "Choice匹配名称": choice_name, "匹配状态": match_note,
        "银行借款条数": b_cnt, "银行借款文件": b_file,
        "银行授信期数": cs_cnt, "银行授信文件": cs_file,
        "授信银行明细条数": cd_cnt, "授信银行明细文件": cd_file,
        "状态": "完成", "备注": "",
    }


def load_resume_map(summary_csv, dirs):
    done = {}
    if not os.path.exists(summary_csv):
        return done
    with open(summary_csv, "r", encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            st = r.get("状态", "")
            if st != "完成":
                continue
            ok = True
            for col_file, dkey in [("银行借款文件", "borrow"), ("银行授信文件", "credit_sum"), ("授信银行明细文件", "credit_dtl")]:
                fn = r.get(col_file, "")
                if fn and not os.path.exists(os.path.join(dirs[dkey], fn)):
                    ok = False
                    break
            if ok:
                done[int(r["序号"])] = r
    return done


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", default=DEFAULT_INPUT_CSV)
    parser.add_argument("--output", default=DEFAULT_OUTPUT_DIR)
    parser.add_argument("--workers", type=int, default=6)
    parser.add_argument("--limit", type=int, default=0)
    parser.add_argument("--resume", action="store_true")
    parser.add_argument("--token-file", default=DEFAULT_TOKEN_PATH)
    args = parser.parse_args()

    dirs = {
        "borrow": os.path.join(args.output, "银行借款"),
        "credit_sum": os.path.join(args.output, "银行授信汇总"),
        "credit_dtl": os.path.join(args.output, "授信银行明细"),
    }
    for d in dirs.values():
        os.makedirs(d, exist_ok=True)
    summary_csv = os.path.join(args.output, "_公司汇总与匹配结果.csv")

    with open(args.input, "r", encoding="utf-8-sig", newline="") as f:
        all_rows = list(csv.DictReader(f))
    if args.limit > 0:
        all_rows = all_rows[:args.limit]

    client = ChoiceClient(args.token_file)
    end_ymd = time.strftime("%Y-%m-%d")

    done_map = load_resume_map(summary_csv, dirs) if args.resume else {}
    used_dicts = {"borrow": {}, "credit_sum": {}, "credit_dtl": {}}
    locks = {"borrow": threading.Lock(), "credit_sum": threading.Lock(), "credit_dtl": threading.Lock()}
    for r in done_map.values():
        oc = r.get("Choice代码", "")
        if r.get("银行借款文件"):
            used_dicts["borrow"][r["银行借款文件"]] = oc
        if r.get("银行授信文件"):
            used_dicts["credit_sum"][r["银行授信文件"]] = oc
        if r.get("授信银行明细文件"):
            used_dicts["credit_dtl"][r["授信银行明细文件"]] = oc

    to_run = [(i, r) for i, r in enumerate(all_rows, start=1) if i not in done_map]
    print(f"Total companies: {len(all_rows)}, already done: {len(done_map)}, remaining: {len(to_run)}, workers={args.workers}", flush=True)

    results = dict(done_map)
    failed = 0
    processed = 0
    with ThreadPoolExecutor(max_workers=max(1, args.workers)) as pool:
        futs = {
            pool.submit(process_company, client, idx, row, end_ymd, dirs, used_dicts, locks): (idx, row)
            for idx, row in to_run
        }
        for fut in as_completed(futs):
            idx, row = futs[fut]
            processed += 1
            try:
                results[idx] = fut.result()
            except Exception as exc:
                failed += 1
                results[idx] = {
                    "序号": idx,
                    "统一社会信用代码": (row.get("统一社会信用代码") or row.get("issueruscc") or "").strip(),
                    "企业名称": (row.get("系统匹配企业名称") or "").strip(),
                    "Choice代码": "", "Choice匹配名称": "", "匹配状态": "",
                    "银行借款条数": 0, "银行借款文件": "",
                    "银行授信期数": 0, "银行授信文件": "",
                    "授信银行明细条数": 0, "授信银行明细文件": "",
                    "状态": "失败", "备注": str(exc).replace("\n", " "),
                }
                print(f"  FAIL #{idx} {row.get('系统匹配企业名称')}: {exc}", flush=True)
            if processed % 250 == 0 or processed == len(to_run):
                print(f"  Progress: {processed}/{len(to_run)} (failed={failed})", flush=True)

    cols = [
        "序号", "统一社会信用代码", "企业名称", "Choice代码", "Choice匹配名称", "匹配状态",
        "银行借款条数", "银行借款文件", "银行授信期数", "银行授信文件",
        "授信银行明细条数", "授信银行明细文件", "状态", "备注",
    ]
    with open(summary_csv, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        for i in range(1, len(all_rows) + 1):
            if i in results:
                w.writerow(results[i])

    matched = sum(1 for r in results.values() if r.get("状态") == "完成")
    unmatched = sum(1 for r in results.values() if r.get("状态") == "未匹配")
    b_has = sum(1 for r in results.values() if int(r.get("银行借款条数") or 0) > 0)
    cs_has = sum(1 for r in results.values() if int(r.get("银行授信期数") or 0) > 0)
    cd_has = sum(1 for r in results.values() if int(r.get("授信银行明细条数") or 0) > 0)
    print(
        f"\nSUMMARY: total={len(all_rows)}, matched={matched}, unmatched={unmatched}, failed={failed} | "
        f"银行借款有数据={b_has}, 银行授信汇总有数据={cs_has}, 授信银行明细有数据={cd_has}",
        flush=True,
    )
    if failed > 0:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
