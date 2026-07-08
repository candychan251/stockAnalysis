import argparse
import csv
import html
import importlib
import json
import math
import os
import random
import re
import sqlite3
import statistics
import sys
import time
import urllib.parse
import urllib.error
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path


def u(text):
    return text.encode("ascii").decode("unicode_escape")


CN = {
    "data": u("\\u6570\\u636e"),
    "stock_analysis": u("\\u80a1\\u7968\\u5206\\u6790"),
    "holding_info": "holdingInfo",
    "date": u("\\u65e5\\u671f"),
    "open": u("\\u5f00\\u76d8"),
    "close": u("\\u6536\\u76d8"),
    "high": u("\\u6700\\u9ad8"),
    "low": u("\\u6700\\u4f4e"),
    "volume": u("\\u6210\\u4ea4\\u91cf"),
    "amount": u("\\u6210\\u4ea4\\u989d"),
    "amplitude": u("\\u632f\\u5e45"),
    "cost": u("\\u6301\\u4ed3\\u6210\\u672c"),
    "shares": u("\\u6301\\u4ed3\\u4efd\\u989d"),
    "high_risk": u("\\u9ad8"),
    "mid_high": u("\\u4e2d\\u9ad8"),
    "mid": u("\\u4e2d"),
    "low_risk": u("\\u4f4e"),
    "data_missing": u("\\u6570\\u636e\\u4e0d\\u8db3"),
}

NS = {
    "a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
RISK_ORDER = {CN["high_risk"]: 0, CN["mid_high"]: 1, CN["mid"]: 2, CN["low_risk"]: 3, CN["data_missing"]: 4}
RISK_COLOR = {CN["high_risk"]: "#c2410c", CN["mid_high"]: "#ea580c", CN["mid"]: "#ca8a04", CN["low_risk"]: "#15803d", CN["data_missing"]: "#64748b"}


def as_float(value):
    if value is None or value == "":
        return None
    try:
        out = float(str(value).strip().replace(",", ""))
        return out if math.isfinite(out) else None
    except Exception:
        return None


def fmt_num(value, digits=2):
    return "" if value is None else f"{value:.{digits}f}"


def fmt_pct(value):
    return "" if value is None else f"{value * 100:.2f}%"


def normalize_code(raw):
    if raw is None:
        return ""
    text = str(raw).strip()
    if "." in text:
        text = text.split(".")[-1]
    return text.zfill(6) if text.isdigit() else text


def is_fund_like(code, name=""):
    text = (name or "").upper()
    return code.startswith(("15", "51", "56", "58")) or "ETF" in text or u("\\u57fa\\u91d1") in text


def excel_date(value):
    if value is None:
        return ""
    text = str(value).strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        return text
    try:
        return (datetime(1899, 12, 30) + timedelta(days=float(text))).date().isoformat()
    except Exception:
        return text


def write_csv(path, rows, fields):
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows({k: r.get(k) for k in fields} for r in rows)


def write_json(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2, default=str), encoding="utf-8")


def write_jsonl(path, rows):
    with path.open("w", encoding="utf-8") as f:
        for row in rows:
            f.write(json.dumps(row, ensure_ascii=False, default=str) + "\n")


def log_event(log_path, message, also_print=True):
    if not log_path:
        return
    text = f"{datetime.now().isoformat(timespec='seconds')} {message}"
    log_path = Path(log_path)
    log_path.parent.mkdir(parents=True, exist_ok=True)
    with log_path.open("a", encoding="utf-8") as f:
        f.write(text + "\n")
    if also_print:
        print(text)


def make_run_dir(base_dir):
    now = datetime.now()
    run_dir = base_dir / now.strftime("%Y-%m-%d") / now.strftime("%H%M%S")
    counter = 1
    while run_dir.exists():
        run_dir = run_dir.parent / f"{now.strftime('%H%M%S')}_{counter:02d}"
        counter += 1
    run_dir.mkdir(parents=True)
    return run_dir, now


def parse_position_token(token):
    parts = re.split(r"[:：,\s]+", token.strip())
    parts = [p for p in parts if p]
    if len(parts) < 3:
        raise ValueError(f"bad holding token: {token}")
    return {"code": normalize_code(parts[0]), "cost": as_float(parts[1]), "shares": as_float(parts[2]), "is_holding": True}


def parse_args():
    parser = argparse.ArgumentParser(description="Public Equity Investing stock risk analyzer")
    parser.add_argument("--input", help="JSON or CSV file with holdings/watchlist.")
    parser.add_argument("--holdings", help="Inline holdings, e.g. 600522:57.542:3500,002066:21.804:7500")
    parser.add_argument("--watchlist", help="Comma separated unheld codes, e.g. 688549,159866")
    parser.add_argument("--output-dir", default="analysis_output")
    parser.add_argument("--no-network", action="store_true", help="Skip online collection and use workbook/local data only.")
    parser.add_argument("--workbook", default="stock.xlsm", help="Optional workbook fallback for existing local history.")
    parser.add_argument("--thesis", default="thesis_input.json", help="Optional Public Equity Investing thesis/catalyst input file.")
    parser.add_argument("--history-days", type=int, default=260)
    parser.add_argument("--data-request-interval", type=float, default=1.2, help="Minimum seconds between online market-data requests.")
    parser.add_argument("--data-timeout", type=float, default=6.0, help="Seconds before one online market-data request times out.")
    parser.add_argument("--data-retries", type=int, default=2, help="Retries for one online market-data request.")
    parser.add_argument("--max-consecutive-data-failures", type=int, default=6, help="Suspend online collection after this many consecutive market-data failures.")
    parser.add_argument("--data-providers", default="eastmoney,akshare,tushare,baostock", help="Comma separated online data providers in fallback order.")
    parser.add_argument("--tushare-token", default=os.environ.get("TUSHARE_TOKEN", ""), help="Optional TuShare token. Defaults to TUSHARE_TOKEN.")
    parser.add_argument("--warehouse-dir", default=r"F:\dataStorage", help="Local lightweight data warehouse directory.")
    parser.add_argument("--no-warehouse", action="store_true", help="Do not append this run to the local data warehouse.")
    parser.add_argument("--recommendation-limit", type=int, default=5, help="Number of out-of-input recommendation candidates to show.")
    parser.add_argument("--recommendation-universe", default="a_share", choices=["a_share", "workbook"], help="Candidate universe for daily recommendations.")
    parser.add_argument("--recommendation-pool-size", type=int, default=30, help="Prefiltered A-share candidate count to score for recommendations.")
    parser.add_argument("--no-auto-thesis", action="store_true", help="Do not create preliminary Public Equity Investing thesis drafts for missing thesis fields.")
    parser.add_argument("--ai-analysis", action="store_true", help="Use Google AI Studio/Gemini API to add optional AI review notes to detail pages.")
    parser.add_argument("--ai-model", default=os.environ.get("GEMINI_MODEL", "gemini-2.0-flash"), help="Gemini model for optional AI review.")
    parser.add_argument("--ai-batch-size", type=int, default=5, help="Number of analyzable stocks per Gemini request.")
    parser.add_argument("--ai-retries", type=int, default=5, help="Retries for Gemini requests when rate limited or temporarily unavailable.")
    parser.add_argument("--ai-retry-wait", type=float, default=8.0, help="Base seconds for Gemini exponential backoff.")
    parser.add_argument("--ai-max-retry-wait", type=float, default=120.0, help="Maximum seconds to wait between Gemini retries.")
    parser.add_argument("--ai-request-interval", type=float, default=8.0, help="Minimum seconds to wait between Gemini requests.")
    parser.add_argument("--risk-budget-pct", type=float, default=0.03, help="Portfolio loss budget per position under stop/stress scenario.")
    parser.add_argument("--max-position-pct", type=float, default=0.20, help="Position weight threshold treated as concentration risk.")
    parser.add_argument("--quiet-log", action="store_true", help="Write progress logs without printing progress lines.")
    return parser.parse_args()


def load_thesis_file(path):
    path = Path(path)
    if not path.exists():
        return {}
    data = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(data, dict) and "securities" in data:
        data = data["securities"]
    return {normalize_code(code): value for code, value in data.items() if re.fullmatch(r"\d{6}", normalize_code(code))}


def save_thesis_file(path, thesis_data):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    ordered = {code: thesis_data[code] for code in sorted(thesis_data)}
    write_json(path, {"securities": ordered})


def valuation_anchor_text(anchor):
    if not isinstance(anchor, dict) or not anchor:
        return ""
    parts = []
    for key in ("bear_pe", "target_pe", "bull_pe", "bear_pb", "target_pb", "bull_pb"):
        if anchor.get(key) is not None:
            parts.append(f"{key}={anchor.get(key)}")
    return "; ".join(parts)


def infer_asset_theme(code, name, industry):
    text = f"{name or ''} {industry or ''}".upper()
    if is_fund_like(code, name):
        if "黄金" in text or code.startswith("518"):
            return "黄金/贵金属避险资产"
        if "日经" in text or "NIKKEI" in text:
            return "日本权益市场指数资产"
        if "科创" in text or code.startswith("588"):
            return "科创板成长风格指数资产"
        return "ETF/指数资产"
    return industry or "公司基本面与行业景气"


def auto_thesis_for_security(code, position, market):
    name = market.get("name") or position.get("name") or code
    industry = market.get("industry") or position.get("industry") or ""
    theme = infer_asset_theme(code, name, industry)
    if is_fund_like(code, name):
        valuation_anchor = {"method": "trend_and_tracking_error", "note": "ETF/基金不按单一 PE/PB 估值，重点跟踪净值、指数趋势、溢价率和流动性。"}
        catalysts = ["指数或标的资产趋势变化", "成交额和溢价率变化", "宏观利率/汇率/风险偏好变化"]
        thesis = f"自动草稿：关注{name}主要是为了跟踪{theme}的阶段性机会，后续需要用标的指数、净值表现和成交流动性验证。"
        break_trigger = "自动草稿：若标的指数趋势转弱、成交流动性明显下降、溢价率异常扩大或宏观条件与持有逻辑相反，则重新评估。"
    else:
        valuation_anchor = {"method": "relative_pe_pb", "note": "自动草稿暂未接入一致预期，先用行业估值、PE/PB、利润趋势和现金流质量复核。"}
        catalysts = ["定期财报", "行业景气数据", "订单/价格/政策等经营信号"]
        thesis = f"自动草稿：关注{name}主要基于{theme}可能带来的业绩或估值修复机会，需用财报、行业数据和估值变化继续验证。"
        break_trigger = "自动草稿：若收入/利润趋势低于预期、估值无法被业绩支撑、行业景气转弱或价格跌破风控位，则重新评估。"
    return {
        "thesis": thesis,
        "intended_exposure": f"自动草稿：保留对{theme}的观察暴露，实际仓位需结合风险预算。",
        "thesis_break_trigger": break_trigger,
        "re_underwrite_trigger": "自动草稿：触发风控位、财报低于预期、估值偏离或关键催化剂证伪时重新研究。",
        "valuation_anchor": valuation_anchor,
        "catalysts": catalysts,
        "add_rule": "自动草稿：只有在价格行为和基本面证据同时改善后，再考虑提高关注优先级。",
        "trim_rule": "自动草稿：若反弹接近压力位但证据未改善，或风险分上升，优先降低风险暴露。",
        "exit_rule": "自动草稿：触发逻辑失效条件或跌破风控位后，重新评估是否退出。",
        "auto_generated": True,
        "source_label": "assumption_inferred",
    }


def complete_thesis_data(positions, thesis_data, market_by_code, auto_enabled=True, run_time=None):
    completed = {code: dict(value or {}) for code, value in thesis_data.items()}
    drafts = {}
    if not auto_enabled:
        return completed, drafts
    required = ("thesis", "thesis_break_trigger", "valuation_anchor", "catalysts")
    for code, position in positions.items():
        current = completed.get(code) or {}
        missing = [field for field in required if not current.get(field)]
        if not missing:
            continue
        draft = auto_thesis_for_security(code, position, market_by_code.get(code, {}))
        merged = dict(draft)
        merged.update({k: v for k, v in current.items() if v not in (None, "", [], {})})
        merged["auto_generated"] = True
        merged["auto_missing_fields_filled"] = missing
        merged["auto_updated_at"] = (run_time or datetime.now()).isoformat(timespec="seconds")
        completed[code] = merged
        drafts[code] = merged
    return completed, drafts


def auto_generated_thesis_rows(thesis_data):
    return {code: value for code, value in thesis_data.items() if isinstance(value, dict) and value.get("auto_generated")}


def update_thesis_input_at_start(path, positions, thesis_data, run_time, auto_enabled=True):
    updated, drafts = complete_thesis_data(positions, thesis_data, {}, auto_enabled=auto_enabled, run_time=run_time)
    if drafts:
        save_thesis_file(path, updated)
    return updated, drafts


def refresh_auto_thesis_after_market(path, positions, thesis_data, market_by_code, run_time, auto_enabled=True):
    if not auto_enabled:
        return thesis_data, {}
    updated = {code: dict(value or {}) for code, value in thesis_data.items()}
    refreshed = {}
    for code, position in positions.items():
        current = updated.get(code) or {}
        if not current.get("auto_generated"):
            continue
        draft = auto_thesis_for_security(code, position, market_by_code.get(code, {}))
        draft["auto_generated"] = True
        draft["auto_missing_fields_filled"] = current.get("auto_missing_fields_filled") or ["thesis", "thesis_break_trigger", "valuation_anchor", "catalysts"]
        draft["auto_updated_at"] = run_time.isoformat(timespec="seconds")
        updated[code] = draft
        refreshed[code] = draft
    if refreshed:
        save_thesis_file(path, updated)
    return updated, refreshed


def load_input_file(path):
    path = Path(path)
    if path.suffix.lower() == ".json":
        data = json.loads(path.read_text(encoding="utf-8"))
        holdings = [{**h, "code": normalize_code(h.get("code")), "is_holding": True} for h in data.get("holdings", [])]
        watchlist = [
            {
                "code": normalize_code(c.get("code") if isinstance(c, dict) else c),
                "name": c.get("name") if isinstance(c, dict) else None,
                "is_holding": False,
            }
            for c in data.get("watchlist", [])
        ]
        return holdings, watchlist
    rows = []
    with path.open(encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            code = normalize_code(row.get("code") or row.get("代码"))
            if not re.fullmatch(r"\d{6}", code):
                continue
            is_holding = str(row.get("is_holding") or row.get("是否持仓") or "").strip().lower() in ("1", "true", "yes", "y", "持仓")
            rows.append({
                "code": code,
                "name": row.get("name") or row.get("名称"),
                "cost": as_float(row.get("cost") or row.get("持仓成本")),
                "shares": as_float(row.get("shares") or row.get("持仓份额")),
                "is_holding": is_holding,
            })
    return [r for r in rows if r["is_holding"]], [r for r in rows if not r["is_holding"]]


def interactive_input():
    print(u("\\u8bf7\\u8f93\\u5165\\u6301\\u4ed3\\uff0c\\u683c\\u5f0f\\uff1a\\u4ee3\\u7801 \\u6210\\u672c \\u4efd\\u989d\\u3002\\u7a7a\\u884c\\u7ed3\\u675f\\u3002"))
    holdings = []
    while True:
        line = input("> ").strip()
        if not line:
            break
        holdings.append(parse_position_token(line))
    print(u("\\u8bf7\\u8f93\\u5165\\u91cd\\u70b9\\u5173\\u6ce8\\u7684\\u672a\\u6301\\u4ed3\\u4ee3\\u7801\\uff0c\\u7528\\u9017\\u53f7\\u5206\\u9694\\uff1a"))
    watch = input("> ").strip()
    watchlist = [{"code": normalize_code(x), "is_holding": False} for x in re.split(r"[,，\s]+", watch) if normalize_code(x)]
    return holdings, watchlist


def load_positions(args, workbook_holdings=None):
    holdings, watchlist = [], []
    if args.input:
        holdings, watchlist = load_input_file(args.input)
    if args.holdings:
        holdings.extend(parse_position_token(x) for x in args.holdings.split(",") if x.strip())
    if args.watchlist:
        watchlist.extend({"code": normalize_code(x), "is_holding": False} for x in re.split(r"[,，\s]+", args.watchlist) if normalize_code(x))
    if not holdings and not watchlist and sys.stdin.isatty():
        holdings, watchlist = interactive_input()
    if not holdings and not watchlist and workbook_holdings:
        holdings = [{**v, "is_holding": True} for v in workbook_holdings.values()]

    by_code = {}
    for item in holdings:
        code = normalize_code(item.get("code"))
        if re.fullmatch(r"\d{6}", code):
            by_code[code] = {
                "code": code,
                "name": item.get("name"),
                "cost": as_float(item.get("cost")),
                "shares": as_float(item.get("shares")),
                "is_holding": True,
            }
    for item in watchlist:
        code = normalize_code(item.get("code"))
        if re.fullmatch(r"\d{6}", code) and code not in by_code:
            by_code[code] = {"code": code, "name": item.get("name"), "cost": None, "shares": None, "is_holding": False}
    return by_code


def col_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch.upper()) - 64
    return n


def parse_sheet(xml_bytes, shared):
    root = ET.fromstring(xml_bytes)
    rows = []
    for row in root.findall("a:sheetData/a:row", NS):
        values = {}
        for cell in row.findall("a:c", NS):
            m = re.match(r"([A-Z]+)", cell.attrib.get("r", "A"))
            col = col_to_num(m.group(1)) if m else 1
            typ = cell.attrib.get("t")
            v = cell.find("a:v", NS)
            value = None if v is None else v.text
            if typ == "s" and value is not None:
                value = shared[int(value)]
            elif typ == "inlineStr":
                value = "".join(t.text or "" for t in cell.findall(".//a:t", NS))
            values[col] = value
        if values:
            rows.append([values.get(i) for i in range(1, max(values) + 1)])
    return rows


def load_workbook(path):
    path = Path(path)
    if not path.exists():
        return {}
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for item in root.findall("a:si", NS):
                shared.append("".join(t.text or "" for t in item.findall(".//a:t", NS)))
        workbook = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        targets = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}
        sheets = {}
        for sheet in workbook.findall("a:sheets/a:sheet", NS):
            name = sheet.attrib["name"]
            rid = sheet.attrib[f"{{{NS['r']}}}id"]
            target = targets[rid]
            xml_path = target[1:] if target.startswith("/") else f"xl/{target}"
            if not xml_path.startswith("xl/"):
                xml_path = f"xl/{xml_path}"
            sheets[name] = parse_sheet(z.read(xml_path), shared)
    return sheets


def clean_header(value):
    return re.sub(r"\s+", "", str(value or "")).lower()


def find_header_row(rows, required):
    required = {clean_header(x) for x in required}
    for idx, row in enumerate(rows[:20]):
        headers = {clean_header(x) for x in row if x is not None}
        if required.issubset(headers):
            return idx, [str(x).strip() if x is not None else "" for x in row]
    return None, []


def header_index(headers, aliases):
    normalized = [clean_header(x) for x in headers]
    for alias in aliases:
        key = clean_header(alias)
        if key in normalized:
            return normalized.index(key)
    return None


def read_security_names(sheets):
    names = {}
    for sheet_name in (CN["data"], "Sheet1", CN["stock_analysis"]):
        for row in sheets.get(sheet_name, []):
            for idx, value in enumerate(row):
                code = normalize_code(value)
                if not re.fullmatch(r"\d{6}", code):
                    continue
                left = str(row[idx - 1]).strip() if idx > 0 and row[idx - 1] else ""
                right = str(row[idx + 1]).strip() if idx + 1 < len(row) and row[idx + 1] else ""
                if left and not re.fullmatch(r"\d{6}", left):
                    names.setdefault(code, left)
                elif right and not re.fullmatch(r"\d{6}", right):
                    names.setdefault(code, right)
    return names


def read_prior_names(base_dir):
    names = {}
    for path in base_dir.glob("**/stock_risk_strategy.csv"):
        try:
            with path.open(encoding="utf-8-sig", newline="") as f:
                for row in csv.DictReader(f):
                    code = normalize_code(row.get("code"))
                    name = (row.get("name") or "").strip()
                    if re.fullmatch(r"\d{6}", code) and name and name != code:
                        names.setdefault(code, name)
        except Exception:
                continue
    return names


def read_prior_market_snapshots(base_dir):
    snapshots = {}
    paths = sorted(base_dir.glob("**/network_market_snapshot.csv"), key=lambda p: p.stat().st_mtime)
    for path in paths:
        try:
            with path.open(encoding="utf-8-sig", newline="") as f:
                for row in csv.DictReader(f):
                    code = normalize_code(row.get("code"))
                    if not re.fullmatch(r"\d{6}", code):
                        continue
                    if str(row.get("fetch_ok")).lower() != "true":
                        continue
                    market = {
                        "code": code,
                        "source": "network_cache",
                        "source_url": row.get("source_url"),
                        "name": row.get("name"),
                        "latest_price": as_float(row.get("latest_price")),
                        "prev_close": as_float(row.get("prev_close")),
                        "market_cap": as_float(row.get("market_cap")),
                        "float_market_cap": as_float(row.get("float_market_cap")),
                        "industry": row.get("industry"),
                        "pe_dynamic": as_float(row.get("pe_dynamic")),
                        "pb": as_float(row.get("pb")),
                        "turnover_rate": as_float(row.get("turnover_rate")),
                        "change_pct": as_float(row.get("change_pct")),
                        "amplitude": as_float(row.get("amplitude")),
                        "roe": as_float(row.get("roe")),
                        "market_status": row.get("market_status"),
                        "fetch_ok": False,
                        "cached": True,
                        "error": "current network fetch failed; using previous successful snapshot",
                    }
                    snapshots[code] = market
        except Exception:
            continue
    return snapshots


def read_holding_info(rows):
    holdings = {}
    header_idx, headers = find_header_row(rows, [CN["cost"], CN["shares"]])
    if header_idx is None:
        return holdings
    cost_idx = header_index(headers, [CN["cost"], "cost"])
    shares_idx = header_index(headers, [CN["shares"], "shares"])
    for row in rows[header_idx + 1:]:
        code_idx = next((i for i, v in enumerate(row) if re.fullmatch(r"\d{1,6}", str(v or "").strip())), None)
        if code_idx is None:
            continue
        code = normalize_code(row[code_idx])
        holdings[code] = {
            "code": code,
            "cost": as_float(row[cost_idx] if cost_idx is not None and cost_idx < len(row) else None),
            "shares": as_float(row[shares_idx] if shares_idx is not None and shares_idx < len(row) else None),
        }
    return holdings


def read_history_from_workbook(sheet_name, rows):
    header_idx, headers = find_header_row(rows, [CN["date"], CN["close"]])
    if header_idx is None:
        return []
    cols = {
        "date": header_index(headers, [CN["date"], "date"]),
        "open": header_index(headers, [CN["open"], "open"]),
        "close": header_index(headers, [CN["close"], "close"]),
        "high": header_index(headers, [CN["high"], "high"]),
        "low": header_index(headers, [CN["low"], "low"]),
        "volume": header_index(headers, [CN["volume"], "volume"]),
        "amount": header_index(headers, [CN["amount"], "amount"]),
        "amplitude": header_index(headers, [CN["amplitude"]]),
        "ma5": header_index(headers, ["MA5"]),
        "ma10": header_index(headers, ["MA10"]),
        "ma20": header_index(headers, ["MA20"]),
        "boll_upper": header_index(headers, ["BOLLupper", "BOLL upper"]),
        "boll_mid": header_index(headers, ["BOLLmid", "BOLL mid"]),
        "boll_lower": header_index(headers, ["BOLLlower", "BOLL lower"]),
        "rsi": header_index(headers, ["RSI"]),
    }
    out = []
    for row in rows[header_idx + 1:]:
        close_idx = cols["close"]
        if close_idx is None or len(row) <= close_idx or as_float(row[close_idx]) is None:
            continue
        item = {"code": normalize_code(sheet_name)}
        for key, idx in cols.items():
            if idx is None:
                item[key] = None
            elif key == "date":
                item[key] = excel_date(row[idx] if idx < len(row) else None)
            else:
                item[key] = as_float(row[idx] if idx < len(row) else None)
        out.append(item)
    return add_indicators(out)


def eastmoney_secid(code):
    return ("1." if code.startswith(("5", "6", "9")) else "0.") + code


def eastmoney_value(raw, scale=1.0):
    value = as_float(raw)
    if value is None or value == -1:
        return None
    return value / scale


def http_json(url, timeout=12, retries=4):
    last_error = None
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, headers={
                "User-Agent": "Mozilla/5.0",
                "Accept": "application/json,text/plain,*/*",
                "Referer": "https://quote.eastmoney.com/",
                "Connection": "close",
            })
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return json.loads(resp.read().decode("utf-8", errors="ignore"))
        except Exception as exc:
            last_error = exc
            time.sleep(min(8.0, 0.8 * (2 ** attempt)) + random.uniform(0, 0.5))
    raise last_error


def fetch_market_snapshot(code, timeout=10, retries=4):
    fields = "f57,f58,f43,f60,f116,f117,f127,f162,f167,f168,f169,f170,f171,f173,f292"
    url = "https://push2.eastmoney.com/api/qt/stock/get?" + urllib.parse.urlencode({"secid": eastmoney_secid(code), "fields": fields})
    payload = http_json(url, timeout=timeout, retries=retries)
    data = payload.get("data") or {}
    return {
        "code": code,
        "source": "eastmoney_push2",
        "source_url": url,
        "name": data.get("f58"),
        "latest_price": eastmoney_value(data.get("f43"), 100),
        "prev_close": eastmoney_value(data.get("f60"), 100),
        "market_cap": eastmoney_value(data.get("f116"), 1),
        "float_market_cap": eastmoney_value(data.get("f117"), 1),
        "industry": data.get("f127"),
        "pe_dynamic": eastmoney_value(data.get("f162"), 100),
        "pb": eastmoney_value(data.get("f167"), 100),
        "turnover_rate": eastmoney_value(data.get("f168"), 100),
        "change_pct": eastmoney_value(data.get("f170"), 100),
        "amplitude": eastmoney_value(data.get("f171"), 100),
        "roe": eastmoney_value(data.get("f173"), 100),
        "market_status": data.get("f292"),
        "fetch_ok": True,
        "error": "",
        "raw": data,
    }


def fetch_kline_history(code, days=260, timeout=10, retries=4):
    url = "https://push2his.eastmoney.com/api/qt/stock/kline/get?" + urllib.parse.urlencode({
        "secid": eastmoney_secid(code),
        "fields1": "f1,f2,f3,f4,f5,f6",
        "fields2": "f51,f52,f53,f54,f55,f56,f57,f58,f59,f60,f61",
        "klt": "101",
        "fqt": "1",
        "beg": "20200101",
        "end": "20500101",
    })
    payload = http_json(url, timeout=timeout, retries=retries)
    klines = ((payload.get("data") or {}).get("klines") or [])[-days:]
    history = []
    for line in klines:
        parts = line.split(",")
        if len(parts) < 7:
            continue
        history.append({
            "code": code,
            "date": parts[0],
            "open": as_float(parts[1]),
            "close": as_float(parts[2]),
            "high": as_float(parts[3]),
            "low": as_float(parts[4]),
            "volume": as_float(parts[5]),
            "amount": as_float(parts[6]),
            "amplitude": as_float(parts[7]) if len(parts) > 7 else None,
        })
    add_indicators(history)
    return history, {"source": "eastmoney_push2his", "source_url": url, "raw": payload}


def optional_module(name):
    try:
        return importlib.import_module(name)
    except Exception as exc:
        raise RuntimeError(f"{name} not installed or unavailable: {exc}")


def dataframe_records(df):
    if df is None:
        return []
    try:
        return df.to_dict(orient="records")
    except Exception:
        return []


def first_present(row, names):
    for name in names:
        if name in row and row.get(name) not in (None, ""):
            return row.get(name)
    return None


def fetch_market_snapshot_akshare(code, timeout=10, retries=1):
    ak = optional_module("akshare")
    funcs = []
    if is_fund_like(code):
        funcs.append(("akshare_fund_etf_spot_em", lambda: ak.fund_etf_spot_em()))
    funcs.append(("akshare_stock_zh_a_spot_em", lambda: ak.stock_zh_a_spot_em()))
    last_error = None
    for source, loader in funcs:
        try:
            rows = dataframe_records(loader())
            row = next((r for r in rows if normalize_code(first_present(r, ["代码", "code", "symbol"])) == code), None)
            if not row:
                continue
            return {
                "code": code,
                "source": source,
                "source_url": "akshare",
                "name": first_present(row, ["名称", "name"]),
                "latest_price": as_float(first_present(row, ["最新价", "最新", "现价"])),
                "prev_close": as_float(first_present(row, ["昨收", "昨收价"])),
                "market_cap": as_float(first_present(row, ["总市值"])),
                "float_market_cap": as_float(first_present(row, ["流通市值"])),
                "industry": first_present(row, ["行业", "所属行业"]),
                "pe_dynamic": as_float(first_present(row, ["市盈率-动态", "动态市盈率", "市盈率"])),
                "pb": as_float(first_present(row, ["市净率"])),
                "turnover_rate": as_float(first_present(row, ["换手率"])),
                "change_pct": as_float(first_present(row, ["涨跌幅"])),
                "amplitude": as_float(first_present(row, ["振幅"])),
                "roe": None,
                "market_status": "",
                "fetch_ok": True,
                "error": "",
                "raw": row,
            }
        except Exception as exc:
            last_error = exc
    if last_error:
        raise last_error
    raise RuntimeError("akshare returned no matching market snapshot")


def fetch_kline_history_akshare(code, days=260, timeout=10, retries=1):
    ak = optional_module("akshare")
    start_date = (datetime.now() - timedelta(days=max(days * 3, 120))).strftime("%Y%m%d")
    funcs = []
    if is_fund_like(code):
        funcs.append(("akshare_fund_etf_hist_em", lambda: ak.fund_etf_hist_em(symbol=code, period="daily", start_date=start_date, adjust="qfq")))
    funcs.append(("akshare_stock_zh_a_hist", lambda: ak.stock_zh_a_hist(symbol=code, period="daily", start_date=start_date, adjust="qfq")))
    last_error = None
    for source, loader in funcs:
        try:
            rows = dataframe_records(loader())[-days:]
            history = []
            for row in rows:
                history.append({
                    "code": code,
                    "date": str(first_present(row, ["日期", "date"]))[:10],
                    "open": as_float(first_present(row, ["开盘", "open"])),
                    "close": as_float(first_present(row, ["收盘", "close"])),
                    "high": as_float(first_present(row, ["最高", "high"])),
                    "low": as_float(first_present(row, ["最低", "low"])),
                    "volume": as_float(first_present(row, ["成交量", "volume"])),
                    "amount": as_float(first_present(row, ["成交额", "amount"])),
                    "amplitude": as_float(first_present(row, ["振幅"])),
                })
            history = [row for row in history if row.get("date") and row.get("close") is not None]
            if history:
                add_indicators(history)
                return history, {"source": source, "source_url": "akshare", "raw": {"rows": rows[-5:]}}
        except Exception as exc:
            last_error = exc
    if last_error:
        raise last_error
    raise RuntimeError("akshare returned no kline history")


def tushare_ts_code(code):
    suffix = "SH" if code.startswith(("5", "6", "9")) else "SZ"
    return f"{code}.{suffix}"


def tushare_pro_api():
    token = os.environ.get("TUSHARE_TOKEN", "")
    if not token:
        raise RuntimeError("TUSHARE_TOKEN is not configured")
    ts = optional_module("tushare")
    ts.set_token(token)
    return ts.pro_api()


def fetch_market_snapshot_tushare(code, timeout=10, retries=1):
    if is_fund_like(code):
        raise RuntimeError("tushare provider is limited to stocks in this script")
    pro = tushare_pro_api()
    ts_code = tushare_ts_code(code)
    end_date = datetime.now().strftime("%Y%m%d")
    start_date = (datetime.now() - timedelta(days=14)).strftime("%Y%m%d")
    basic_rows = dataframe_records(pro.stock_basic(ts_code=ts_code, fields="ts_code,symbol,name,industry,list_date"))
    daily_rows = dataframe_records(pro.daily(ts_code=ts_code, start_date=start_date, end_date=end_date))
    valuation_rows = dataframe_records(pro.daily_basic(ts_code=ts_code, start_date=start_date, end_date=end_date, fields="ts_code,trade_date,close,turnover_rate,pe_ttm,pb,total_mv,circ_mv"))
    if not daily_rows and not valuation_rows:
        raise RuntimeError("tushare returned no recent daily data")
    daily = sorted(daily_rows, key=lambda r: str(r.get("trade_date") or ""))[-1] if daily_rows else {}
    valuation = sorted(valuation_rows, key=lambda r: str(r.get("trade_date") or ""))[-1] if valuation_rows else {}
    basic = basic_rows[0] if basic_rows else {}
    close = as_float(valuation.get("close")) or as_float(daily.get("close"))
    pre_close = as_float(daily.get("pre_close"))
    change_pct = close / pre_close - 1 if close and pre_close else as_float(daily.get("pct_chg"))
    if change_pct is not None and abs(change_pct) > 1:
        change_pct = change_pct / 100
    return {
        "code": code,
        "source": "tushare_daily_basic",
        "source_url": "tushare",
        "name": basic.get("name"),
        "latest_price": close,
        "prev_close": pre_close,
        "market_cap": (as_float(valuation.get("total_mv")) or 0) * 10000 if valuation.get("total_mv") is not None else None,
        "float_market_cap": (as_float(valuation.get("circ_mv")) or 0) * 10000 if valuation.get("circ_mv") is not None else None,
        "industry": basic.get("industry"),
        "pe_dynamic": as_float(valuation.get("pe_ttm")),
        "pb": as_float(valuation.get("pb")),
        "turnover_rate": (as_float(valuation.get("turnover_rate")) or 0) / 100 if valuation.get("turnover_rate") is not None else None,
        "change_pct": change_pct,
        "amplitude": None,
        "roe": None,
        "market_status": "",
        "fetch_ok": True,
        "error": "",
        "raw": {"basic": basic, "daily": daily, "valuation": valuation},
    }


def fetch_kline_history_tushare(code, days=260, timeout=10, retries=1):
    if is_fund_like(code):
        raise RuntimeError("tushare provider is limited to stocks in this script")
    pro = tushare_pro_api()
    ts_code = tushare_ts_code(code)
    start_date = (datetime.now() - timedelta(days=max(days * 3, 180))).strftime("%Y%m%d")
    end_date = datetime.now().strftime("%Y%m%d")
    rows = dataframe_records(pro.daily(ts_code=ts_code, start_date=start_date, end_date=end_date))
    rows = sorted(rows, key=lambda r: str(r.get("trade_date") or ""))[-days:]
    history = []
    for row in rows:
        trade_date = str(row.get("trade_date") or "")
        date = f"{trade_date[:4]}-{trade_date[4:6]}-{trade_date[6:8]}" if len(trade_date) == 8 else trade_date
        history.append({
            "code": code,
            "date": date,
            "open": as_float(row.get("open")),
            "close": as_float(row.get("close")),
            "high": as_float(row.get("high")),
            "low": as_float(row.get("low")),
            "volume": as_float(row.get("vol")),
            "amount": as_float(row.get("amount")),
            "amplitude": None,
        })
    history = [row for row in history if row.get("date") and row.get("close") is not None]
    if not history:
        raise RuntimeError("tushare returned no kline history")
    add_indicators(history)
    return history, {"source": "tushare_daily", "source_url": "tushare", "raw": {"rows": rows[-5:]}}


def baostock_code(code):
    return ("sh." if code.startswith(("5", "6", "9")) else "sz.") + code


def fetch_kline_history_baostock(code, days=260, timeout=10, retries=1):
    bs = optional_module("baostock")
    start_date = (datetime.now() - timedelta(days=max(days * 3, 120))).date().isoformat()
    end_date = datetime.now().date().isoformat()
    login = bs.login()
    try:
        if getattr(login, "error_code", "0") != "0":
            raise RuntimeError(getattr(login, "error_msg", "baostock login failed"))
        rs = bs.query_history_k_data_plus(
            baostock_code(code),
            "date,open,high,low,close,volume,amount",
            start_date=start_date,
            end_date=end_date,
            frequency="d",
            adjustflag="2",
        )
        if getattr(rs, "error_code", "0") != "0":
            raise RuntimeError(getattr(rs, "error_msg", "baostock query failed"))
        fields = rs.fields
        history = []
        while rs.next():
            row = dict(zip(fields, rs.get_row_data()))
            history.append({
                "code": code,
                "date": row.get("date"),
                "open": as_float(row.get("open")),
                "close": as_float(row.get("close")),
                "high": as_float(row.get("high")),
                "low": as_float(row.get("low")),
                "volume": as_float(row.get("volume")),
                "amount": as_float(row.get("amount")),
                "amplitude": None,
            })
        history = [row for row in history[-days:] if row.get("date") and row.get("close") is not None]
        if not history:
            raise RuntimeError("baostock returned no kline history")
        add_indicators(history)
        return history, {"source": "baostock_history_k", "source_url": "baostock", "raw": {"rows": history[-5:]}}
    finally:
        try:
            bs.logout()
        except Exception:
            pass


def provider_list(text):
    providers = [p.strip().lower() for p in str(text or "").split(",") if p.strip()]
    return providers or ["eastmoney"]


def fetch_market_snapshot_by_providers(code, providers, timeout=10, retries=2):
    errors = []
    for provider in providers:
        try:
            if provider == "eastmoney":
                return fetch_market_snapshot(code, timeout=timeout, retries=retries)
            if provider == "akshare":
                return fetch_market_snapshot_akshare(code, timeout=timeout, retries=1)
            if provider == "tushare":
                return fetch_market_snapshot_tushare(code, timeout=timeout, retries=1)
            if provider == "baostock":
                errors.append("baostock has no realtime market snapshot adapter")
                continue
            errors.append(f"unknown provider: {provider}")
        except Exception as exc:
            errors.append(f"{provider}: {exc}")
    raise RuntimeError("; ".join(errors) if errors else "no market provider available")


def fetch_kline_history_by_providers(code, providers, days=260, timeout=10, retries=2):
    errors = []
    for provider in providers:
        try:
            if provider == "eastmoney":
                return fetch_kline_history(code, days=days, timeout=timeout, retries=retries)
            if provider == "akshare":
                return fetch_kline_history_akshare(code, days=days, timeout=timeout, retries=1)
            if provider == "tushare":
                return fetch_kline_history_tushare(code, days=days, timeout=timeout, retries=1)
            if provider == "baostock":
                return fetch_kline_history_baostock(code, days=days, timeout=timeout, retries=1)
            errors.append(f"unknown provider: {provider}")
        except Exception as exc:
            errors.append(f"{provider}: {exc}")
    raise RuntimeError("; ".join(errors) if errors else "no history provider available")


def a_share_universe_candidates(limit=80, exclude_codes=None):
    exclude_codes = set(exclude_codes or [])
    ak = optional_module("akshare")
    rows = dataframe_records(ak.stock_zh_a_spot_em())
    candidates = []
    for row in rows:
        code = normalize_code(first_present(row, ["代码", "code", "symbol"]))
        name = str(first_present(row, ["名称", "name"]) or "")
        if not re.fullmatch(r"\d{6}", code) or code in exclude_codes:
            continue
        if "ST" in name.upper() or "退" in name:
            continue
        price = as_float(first_present(row, ["最新价", "最新", "现价"]))
        change_pct = as_float(first_present(row, ["涨跌幅"]))
        turnover = as_float(first_present(row, ["换手率"]))
        amount = as_float(first_present(row, ["成交额"]))
        market_cap = as_float(first_present(row, ["总市值"]))
        pe = as_float(first_present(row, ["市盈率-动态", "动态市盈率", "市盈率"]))
        if price is None or price < 2 or amount is None or amount < 100000000:
            continue
        if change_pct is None or change_pct < -3 or change_pct > 12:
            continue
        score = 0
        score += max(0, min(change_pct, 8)) * 2
        score += max(0, min(turnover or 0, 12)) * 0.8
        if market_cap and market_cap > 5000000000:
            score += 4
        if pe and 0 < pe < 80:
            score += 3
        candidates.append({
            "code": code,
            "name": name,
            "score": score,
            "change_pct": change_pct,
            "turnover_rate": turnover,
            "amount": amount,
            "market_cap": market_cap,
            "pe_dynamic": pe,
        })
    candidates.sort(key=lambda x: x["score"], reverse=True)
    return candidates[:max(1, limit)]


def universe_candidate_result(item):
    change = item.get("change_pct")
    turnover = item.get("turnover_rate")
    score = item.get("score") or 0
    risk = CN["low_risk"] if score >= 18 else CN["mid"] if score >= 12 else CN["mid_high"]
    close = item.get("latest_price")
    support = close * 0.96 if close else None
    stop = close * 0.92 if close else None
    pressure = close * 1.08 if close else None
    thesis = f"全A股截面预筛：{item.get('name') or item.get('code')} 当前量价强度、流动性和基础估值进入候选池，需要用后续K线、财报和行业信息复核。"
    return {
        "code": item.get("code"),
        "name": item.get("name") or item.get("code"),
        "status": u("\\u63a8\\u8350\\u5019\\u9009"),
        "date": datetime.now().date().isoformat(),
        "industry": "",
        "close": close,
        "cost": None,
        "shares": None,
        "market_value": None,
        "weight": None,
        "pnl": None,
        "pnl_pct": None,
        "pe_dynamic": item.get("pe_dynamic"),
        "pb": None,
        "roe": None,
        "market_cap": item.get("market_cap"),
        "float_market_cap": None,
        "turnover_rate": turnover,
        "risk": risk,
        "risk_points": 1 if risk == CN["low_risk"] else 3,
        "technical_score": 1,
        "position_score": 0,
        "valuation_score": 0,
        "liquidity_score": 0,
        "r1": change / 100 if change is not None else None,
        "r5": change / 100 if change is not None else None,
        "r10": None,
        "r20": None,
        "rsi": None,
        "vol_ratio": None,
        "boll_pos": None,
        "drawdown20": None,
        "vol20": None,
        "support": support,
        "stop": stop,
        "pressure": pressure,
        "ma5": None,
        "ma10": None,
        "ma20": None,
        "stop_loss_amount": None,
        "stop_loss_pct_of_portfolio": None,
        "stress_move_pct": None,
        "stress_loss_amount": None,
        "stress_loss_pct_of_portfolio": None,
        "binding_constraint": "全A股截面预筛，尚未完成个股深度验证",
        "retained_exposure": "量价和流动性候选暴露",
        "unwanted_risk": "只依据截面数据筛选，缺少财报、行业和完整K线验证",
        "action_readiness": "观察名单，非执行就绪",
        "missing_evidence": "需要补充完整K线、行业分类、财报和催化剂验证",
        "thesis": thesis,
        "intended_exposure": "优先研究候选，不作为直接买入指令",
        "thesis_break_trigger": "若后续成交额萎缩、价格跌破截面风控位，或基本面证据无法支撑，则剔出候选池",
        "re_underwrite_trigger": "进入正式观察后补充K线、财报和行业证据",
        "valuation_anchor": "全A股截面估值初筛",
        "catalysts": "量价延续、行业热度、财报或公告事件",
        "add_rule": "",
        "trim_rule": "",
        "exit_rule": "跌破截面风控位或量能退潮",
        "action_rule": "仅进入优先研究清单，等待完整证据确认",
        "ai_analysis": "",
        "reasons": f"全A股预筛分 {fmt_num(score)}；涨跌幅 {fmt_num(change)}%；换手率 {fmt_num(turnover)}%。",
        "strategy": "先补证据，再决定是否进入观察股或交易计划。",
        "sparkline": [],
        "data_quality": "a_share_universe_screen",
    }


def mean(values):
    vals = [v for v in values if v is not None]
    return statistics.mean(vals) if vals else None


def add_indicators(history):
    closes = []
    gains = []
    losses = []
    ema = {}
    trs = []
    obv = 0
    macd_signal = None
    for i, item in enumerate(history):
        close = item.get("close")
        prev = closes[-1] if closes else None
        closes.append(close)
        for window in (5, 10, 20):
            item[f"ma{window}"] = mean(closes[-window:]) if len(closes) >= window else None
        if len(closes) >= 20:
            last20 = [x for x in closes[-20:] if x is not None]
            mid = mean(last20)
            sd = statistics.pstdev(last20) if len(last20) > 1 else 0
            item["boll_mid"] = mid
            item["boll_upper"] = mid + 2 * sd if mid is not None else None
            item["boll_lower"] = mid - 2 * sd if mid is not None else None
        else:
            item["boll_mid"] = item["boll_upper"] = item["boll_lower"] = None
        for window in (5, 10, 20):
            alpha = 2 / (window + 1)
            ema[window] = close if ema.get(window) is None else close * alpha + ema[window] * (1 - alpha)
            item[f"ema{window}"] = ema[window]
        ema12 = close if item.get("_ema12") is None else None
        if i == 0:
            item["_ema12"] = close
            item["_ema26"] = close
        else:
            prev_item = history[i - 1]
            item["_ema12"] = close * (2 / 13) + prev_item.get("_ema12") * (1 - 2 / 13)
            item["_ema26"] = close * (2 / 27) + prev_item.get("_ema26") * (1 - 2 / 27)
        item["macd_dif"] = item["_ema12"] - item["_ema26"] if item.get("_ema12") is not None and item.get("_ema26") is not None else None
        macd_signal = item["macd_dif"] if macd_signal is None else item["macd_dif"] * (2 / 10) + macd_signal * (1 - 2 / 10)
        item["macd_dea"] = macd_signal
        item["macd_hist"] = (item["macd_dif"] - item["macd_dea"]) * 2 if item.get("macd_dif") is not None and item.get("macd_dea") is not None else None
        high = item.get("high")
        low = item.get("low")
        if high is not None and low is not None:
            tr = max(
                high - low,
                abs(high - prev) if prev is not None else high - low,
                abs(low - prev) if prev is not None else high - low,
            )
            trs.append(tr)
        item["atr14"] = mean(trs[-14:]) if len(trs) >= 14 else None
        if prev is not None and close is not None:
            volume = item.get("volume") or 0
            if close > prev:
                obv += volume
            elif close < prev:
                obv -= volume
        item["obv"] = obv
        volumes = [x.get("volume") for x in history[max(0, i - 19):i + 1] if x.get("volume")]
        item["volume_ma20"] = mean(volumes) if len(volumes) >= 5 else None
        item["ma20_distance"] = close / item["ma20"] - 1 if close is not None and item.get("ma20") else None
        if prev is not None and close is not None:
            change = close - prev
            gains.append(max(change, 0))
            losses.append(abs(min(change, 0)))
        if len(gains) >= 14:
            avg_gain = mean(gains[-14:])
            avg_loss = mean(losses[-14:])
            item["rsi"] = 100 if not avg_loss else 100 - 100 / (1 + avg_gain / avg_loss)
        else:
            item["rsi"] = None
    for item in history:
        item.pop("_ema12", None)
        item.pop("_ema26", None)
    return history


def pct_change(history, days):
    if len(history) <= days:
        return None
    base = history[-1 - days].get("close")
    return None if not base else history[-1].get("close") / base - 1


def rolling_return_vol(history, window=20):
    closes = [x.get("close") for x in history[-(window + 1):] if x.get("close")]
    if len(closes) < 3:
        return None
    returns = [closes[i] / closes[i - 1] - 1 for i in range(1, len(closes))]
    return statistics.pstdev(returns)


def score_valuation(code, name, market):
    if is_fund_like(code, name):
        return 0, [u("\\u57fa\\u91d1/ETF \\u4f30\\u503c\\u53e3\\u5f84\\u4e0d\\u5b8c\\u6574\\uff0c\\u4e0d\\u6309 PE/PB \\u6253\\u5206")]
    pe = market.get("pe_dynamic")
    pb = market.get("pb")
    points = 0
    notes = []
    if pe is not None:
        if pe == 0:
            notes.append(u("\\u672a\\u83b7\\u53d6\\u6709\\u6548 PE"))
        elif pe < 0:
            points += 2
            notes.append(u("\\u4f30\\u503c\\u53ef\\u80fd\\u53cd\\u6620\\u4e8f\\u635f\\u6216\\u975e\\u7ecf\\u5e38\\u5229\\u6da6"))
        elif pe > 80:
            points += 2
            notes.append("PE > 80")
        elif pe > 45:
            points += 1
            notes.append("PE > 45")
    if pb is not None and pb > 8:
        points += 1
        notes.append("PB > 8")
    return points, notes


def analyze_one(code, position, history, market, total_holding_value, thesis=None, risk_budget_pct=0.03, max_position_pct=0.20):
    thesis = thesis or {}
    latest = history[-1]
    close = market.get("latest_price") or latest.get("close")
    name = market.get("name") or position.get("name") or code
    cost = position.get("cost")
    shares = position.get("shares")
    is_holding = bool(position.get("is_holding"))
    market_value = shares * close if is_holding and shares and close else None
    weight = market_value / total_holding_value if market_value and total_holding_value else None
    pnl = shares * (close - cost) if is_holding and shares and cost and cost > 0 and close else None
    pnl_pct = close / cost - 1 if is_holding and cost and cost > 0 and close else None

    ma5, ma10, ma20 = latest.get("ma5"), latest.get("ma10"), latest.get("ma20")
    rsi = latest.get("rsi")
    atr14 = latest.get("atr14")
    macd_dif, macd_dea, macd_hist = latest.get("macd_dif"), latest.get("macd_dea"), latest.get("macd_hist")
    prev_macd_hist = history[-2].get("macd_hist") if len(history) >= 2 else None
    obv = latest.get("obv")
    prev_obv20 = history[-21].get("obv") if len(history) >= 21 else None
    volume_ma20 = latest.get("volume_ma20")
    ma20_distance = latest.get("ma20_distance")
    r1, r5, r10, r20 = (pct_change(history, d) for d in (1, 5, 10, 20))
    vol20 = [x.get("volume") for x in history[-21:-1] if x.get("volume")]
    vol_ratio = latest.get("volume") / statistics.mean(vol20) if vol20 and latest.get("volume") else None
    high20 = max(x.get("close") for x in history[-20:] if x.get("close"))
    low20 = min(x.get("close") for x in history[-20:] if x.get("close"))
    boll_upper, boll_lower = latest.get("boll_upper"), latest.get("boll_lower")
    boll_pos = (close - boll_lower) / (boll_upper - boll_lower) if close and boll_upper and boll_lower and boll_upper != boll_lower else None

    technical_score = 0
    position_score = 0
    valuation_score = 0
    liquidity_score = 0
    notes = []

    if ma5 and ma10 and ma20:
        if close < ma5 < ma10:
            technical_score += 2
            notes.append(u("\\u6536\\u76d8\\u4ef7\\u8dcc\\u7834\\u77ed\\u4e2d\\u671f\\u5747\\u7ebf"))
        elif close < ma20:
            technical_score += 2
            notes.append(u("\\u6536\\u76d8\\u4ef7\\u4f4e\\u4e8e MA20"))
        elif close > ma5 > ma10 > ma20:
            notes.append(u("\\u77ed\\u671f\\u5747\\u7ebf\\u591a\\u5934\\u6392\\u5217"))
    if r5 is not None and r5 < -0.05:
        technical_score += 2
        notes.append(u("5 \\u65e5\\u8dcc\\u5e45\\u8f83\\u5927"))
    if r1 is not None and r1 < -0.03 and vol_ratio and vol_ratio > 1.3:
        technical_score += 2
        notes.append(u("\\u653e\\u91cf\\u4e0b\\u8dcc"))
    if rsi is not None and (rsi >= 75 or rsi <= 30):
        technical_score += 1
        notes.append("RSI " + (u("\\u8fc7\\u70ed") if rsi >= 75 else u("\\u8d85\\u5356")))
    if boll_pos is not None and (boll_pos >= 0.9 or boll_pos <= 0.1):
        technical_score += 1
        notes.append(u("\\u4ef7\\u683c\\u8d34\\u8fd1 BOLL \\u8fb9\\u754c"))
    if macd_dif is not None and macd_dea is not None and macd_hist is not None:
        if macd_dif < macd_dea and prev_macd_hist is not None and macd_hist < prev_macd_hist:
            technical_score += 1
            notes.append("MACD momentum weakening")
        elif macd_dif > macd_dea and prev_macd_hist is not None and macd_hist > prev_macd_hist:
            notes.append("MACD momentum improving")
    if obv is not None and prev_obv20 is not None and close and close >= ma20 if ma20 else False:
        if obv < prev_obv20:
            technical_score += 1
            notes.append("OBV not confirming price strength")
        else:
            notes.append("OBV confirming accumulation")
    vol = rolling_return_vol(history)
    if vol is not None and vol > 0.035:
        technical_score += 1
        notes.append(u("20 \\u65e5\\u6ce2\\u52a8\\u504f\\u9ad8"))

    if is_holding:
        if weight is not None and weight >= max_position_pct:
            position_score += 2
            notes.append(u("\\u6301\\u4ed3\\u6743\\u91cd\\u8f83\\u9ad8"))
        elif weight is not None and weight >= max_position_pct * 0.5:
            position_score += 1
            notes.append(u("\\u6301\\u4ed3\\u6743\\u91cd\\u504f\\u9ad8"))
        if pnl_pct is not None and pnl_pct < -0.10:
            position_score += 2
            notes.append(u("\\u6301\\u4ed3\\u4e8f\\u635f\\u8d85\\u8fc7 10%"))
        elif pnl_pct is not None and pnl_pct < -0.05:
            position_score += 1
            notes.append(u("\\u6301\\u4ed3\\u4e8f\\u635f\\u8d85\\u8fc7 5%"))

    valuation_score, valuation_notes = score_valuation(code, name, market)
    notes.extend(valuation_notes)
    if market.get("turnover_rate") is not None and market["turnover_rate"] < 0.005:
        liquidity_score += 1
        notes.append(u("\\u6362\\u624b\\u504f\\u4f4e\\uff0c\\u6d41\\u52a8\\u6027\\u9700\\u786e\\u8ba4"))

    levels = [x for x in [ma5, ma10, ma20, latest.get("boll_lower"), latest.get("boll_mid"), low20] if x is not None]
    support = max([x for x in levels if close and x <= close], default=low20)
    pressure = min([x for x in levels + [latest.get("boll_upper"), high20] if close and x and x >= close], default=high20)
    atr_pct = atr14 / close if atr14 and close else None
    stop_buffer = min(max((atr_pct or (vol or 0.02)) * 1.5, 0.015), 0.08)
    stop = support * (1 - stop_buffer) if support else low20

    stop_loss_amount = None
    stop_loss_pct_of_portfolio = None
    stress_move_pct = None
    stress_loss_amount = None
    stress_loss_pct_of_portfolio = None
    if is_holding and shares and close and total_holding_value:
        stop_loss_amount = max(close - stop, 0) * shares if stop else None
        stop_loss_pct_of_portfolio = stop_loss_amount / total_holding_value if stop_loss_amount is not None else None
        stress_move_pct = min(max((vol or 0.02) * math.sqrt(5) * 2.0, 0.06), 0.20)
        stress_loss_amount = close * stress_move_pct * shares
        stress_loss_pct_of_portfolio = stress_loss_amount / total_holding_value
        if stop_loss_pct_of_portfolio and stop_loss_pct_of_portfolio > risk_budget_pct:
            position_score += 1
            notes.append(u("\\u8dcc\\u81f3\\u98ce\\u9669\\u4f4d\\u7684\\u7ec4\\u5408\\u635f\\u5931\\u8d85\\u8fc7\\u9884\\u7b97"))
        if stress_loss_pct_of_portfolio and stress_loss_pct_of_portfolio > risk_budget_pct:
            position_score += 1
            notes.append(u("\\u538b\\u529b\\u573a\\u666f\\u4e0b\\u7ec4\\u5408\\u635f\\u5931\\u8d85\\u8fc7\\u9884\\u7b97"))

    total_score = technical_score + position_score + valuation_score + liquidity_score
    risk = CN["high_risk"] if total_score >= 6 else CN["mid_high"] if total_score >= 4 else CN["mid"] if total_score >= 2 else CN["low_risk"]

    constraints = []
    if technical_score >= 3:
        constraints.append(u("\\u8d8b\\u52bf/\\u6280\\u672f\\u9762"))
    if position_score >= 2:
        constraints.append(u("\\u4ed3\\u4f4d/\\u635f\\u76ca\\u98ce\\u9669"))
    if valuation_score >= 2:
        constraints.append(u("\\u4f30\\u503c/\\u76c8\\u5229\\u8d28\\u91cf"))
    if liquidity_score:
        constraints.append(u("\\u6d41\\u52a8\\u6027"))
    binding_constraint = u("\\u3001").join(constraints) if constraints else u("\\u6682\\u65e0\\u660e\\u663e\\u5355\\u4e00\\u7ea6\\u675f")

    thesis_text = thesis.get("thesis") or ""
    intended_exposure = thesis.get("intended_exposure") or ""
    thesis_break_trigger = thesis.get("thesis_break_trigger") or ""
    re_underwrite_trigger = thesis.get("re_underwrite_trigger") or thesis_break_trigger
    valuation_anchor = valuation_anchor_text(thesis.get("valuation_anchor") or {})
    catalysts = thesis.get("catalysts") or []
    catalysts_text = u("\\uff1b").join(str(x) for x in catalysts) if isinstance(catalysts, list) else str(catalysts or "")
    add_rule = thesis.get("add_rule") or ""
    trim_rule = thesis.get("trim_rule") or ""
    exit_rule = thesis.get("exit_rule") or thesis_break_trigger
    action_rule = u("\\uff1b").join(x for x in [add_rule, trim_rule, exit_rule] if x)

    missing_evidence = []
    if not market.get("fetch_ok"):
        missing_evidence.append(u("\\u7f51\\u7edc\\u884c\\u60c5/\\u4f30\\u503c\\u5feb\\u7167\\u672a\\u5b8c\\u6574\\u83b7\\u53d6"))
    if not market.get("industry"):
        missing_evidence.append(u("\\u884c\\u4e1a\\u5206\\u7c7b"))
    if market.get("pe_dynamic") in (None, 0) and not is_fund_like(code, name):
        missing_evidence.append(u("\\u6709\\u6548\\u4f30\\u503c\\u6570\\u636e"))
    if not thesis_text:
        missing_evidence.append(u("\\u6295\\u8d44\\u5047\\u8bbe"))
    if not thesis_break_trigger:
        missing_evidence.append(u("\\u6295\\u8d44\\u903b\\u8f91\\u5931\\u6548\\u6761\\u4ef6"))
    if not valuation_anchor and not is_fund_like(code, name):
        missing_evidence.append(u("\\u4f30\\u503c\\u951a"))
    if not catalysts_text:
        missing_evidence.append(u("\\u50ac\\u5316\\u5242/\\u4e8b\\u4ef6\\u8ddf\\u8e2a"))

    evidence_checks = [
        bool(market.get("fetch_ok")),
        bool(market.get("industry")),
        bool(market.get("pe_dynamic") not in (None, 0) or is_fund_like(code, name)),
        bool(thesis_text),
        bool(thesis_break_trigger),
        bool(valuation_anchor or is_fund_like(code, name)),
        bool(catalysts_text),
    ]
    pei_evidence_score = round(sum(1 for item in evidence_checks if item) / len(evidence_checks) * 100, 1)
    if pei_evidence_score >= 85:
        pei_evidence_grade = "A"
    elif pei_evidence_score >= 70:
        pei_evidence_grade = "B"
    elif pei_evidence_score >= 50:
        pei_evidence_grade = "C"
    else:
        pei_evidence_grade = "D"

    retained_exposure = intended_exposure or (u("\\u4fdd\\u7559\\u7684\\u4e0a\\u884c\\u5f39\\u6027\\u6216\\u6301\\u4ed3\\u66b4\\u9732") if is_holding else u("\\u4ec5\\u4fdd\\u7559\\u89c2\\u5bdf\\u6743\\uff0c\\u4e0d\\u627f\\u62c5\\u4ed3\\u4f4d\\u98ce\\u9669"))
    unwanted_risk = binding_constraint
    if not is_holding:
        action_readiness = u("\\u89c2\\u5bdf\\u540d\\u5355\\uff0c\\u4e0d\\u5177\\u5907\\u4e70\\u5165\\u7ed3\\u8bba")
    elif missing_evidence:
        action_readiness = u("\\u6761\\u4ef6\\u6027\\u98ce\\u63a7\\u63d0\\u793a\\uff0c\\u975e\\u6267\\u884c\\u5c31\\u7eea")
    else:
        action_readiness = u("\\u53ef\\u590d\\u76d8\\u89c2\\u5bdf\\uff0c\\u4ecd\\u9700\\u76d8\\u4e2d\\u4ef7\\u91cf\\u786e\\u8ba4")
    if is_holding and risk in (CN["high_risk"], CN["mid_high"]):
        strategy = u("\\u6301\\u4ed3\\u98ce\\u9669\\u4f18\\u5148\\u5904\\u7406\\uff1a\\u53cd\\u5f39\\u770b\\u538b\\u529b\\uff0c\\u8dcc\\u7834\\u652f\\u6491\\u6267\\u884c\\u51cf\\u4ed3/\\u6b62\\u635f\\u9884\\u6848")
    elif is_holding:
        strategy = u("\\u6301\\u6709\\u89c2\\u5bdf\\uff1a\\u8dcc\\u7834 MA20 \\u964d\\u4f4e\\u77ed\\u7ebf\\u9884\\u671f\\uff0c\\u9760\\u8fd1\\u538b\\u529b\\u5206\\u6279\\u6b62\\u76c8")
    elif risk in (CN["high_risk"], CN["mid_high"]):
        strategy = u("\\u672a\\u6301\\u4ed3\\uff1a\\u4e0d\\u8ffd\\u5165\\uff0c\\u7b49\\u5f85\\u98ce\\u9669\\u5206\\u6570\\u4e0b\\u964d\\u6216\\u91cd\\u65b0\\u7ad9\\u4e0a\\u5173\\u952e\\u5747\\u7ebf")
    else:
        strategy = u("\\u672a\\u6301\\u4ed3\\uff1a\\u7eb3\\u5165\\u89c2\\u5bdf\\uff0c\\u7b49\\u5f85\\u56de\\u8e29\\u652f\\u6491\\u4e0d\\u7834\\u6216\\u653e\\u91cf\\u7a81\\u7834\\u538b\\u529b")

    return {
        "code": code, "name": name, "status": u("\\u6301\\u4ed3") if is_holding else u("\\u5173\\u6ce8"),
        "date": latest.get("date"), "industry": market.get("industry"), "close": close, "cost": cost,
        "shares": shares, "market_value": market_value, "weight": weight, "pnl": pnl, "pnl_pct": pnl_pct,
        "pe_dynamic": market.get("pe_dynamic"), "pb": market.get("pb"), "roe": market.get("roe"),
        "market_cap": market.get("market_cap"), "float_market_cap": market.get("float_market_cap"),
        "turnover_rate": market.get("turnover_rate"), "r1": r1, "r5": r5, "r10": r10, "r20": r20,
        "rsi": rsi, "vol_ratio": vol_ratio, "boll_pos": boll_pos, "drawdown20": close / high20 - 1 if close and high20 else None,
        "atr14": atr14, "atr_pct": atr_pct, "macd_dif": macd_dif, "macd_dea": macd_dea,
        "macd_hist": macd_hist, "obv": obv, "volume_ma20": volume_ma20, "ma20_distance": ma20_distance,
        "stop_loss_amount": stop_loss_amount, "stop_loss_pct_of_portfolio": stop_loss_pct_of_portfolio,
        "stress_move_pct": stress_move_pct, "stress_loss_amount": stress_loss_amount,
        "stress_loss_pct_of_portfolio": stress_loss_pct_of_portfolio,
        "vol20": vol, "technical_score": technical_score, "position_score": position_score,
        "valuation_score": valuation_score, "liquidity_score": liquidity_score, "risk_points": total_score,
        "binding_constraint": binding_constraint, "retained_exposure": retained_exposure,
        "unwanted_risk": unwanted_risk, "action_readiness": action_readiness,
        "pei_evidence_score": pei_evidence_score, "pei_evidence_grade": pei_evidence_grade,
        "missing_evidence": u("\\uff1b").join(dict.fromkeys(missing_evidence)),
        "thesis": thesis_text, "intended_exposure": intended_exposure,
        "thesis_break_trigger": thesis_break_trigger, "re_underwrite_trigger": re_underwrite_trigger,
        "valuation_anchor": valuation_anchor, "catalysts": catalysts_text,
        "add_rule": add_rule, "trim_rule": trim_rule, "exit_rule": exit_rule, "action_rule": action_rule,
        "risk": risk, "reasons": u("\\uff1b").join(dict.fromkeys(notes)) or u("\\u672a\\u89c1\\u660e\\u663e\\u98ce\\u9669\\u4fe1\\u53f7"),
        "support": support, "stop": stop, "pressure": pressure, "ma5": ma5, "ma10": ma10, "ma20": ma20,
        "strategy": strategy, "sparkline": [x.get("close") for x in history[-40:]],
    }


def missing_data_result(code, position, market, reason, total_holding_value):
    close = market.get("latest_price")
    cost = position.get("cost")
    shares = position.get("shares")
    is_holding = bool(position.get("is_holding"))
    market_value = shares * close if is_holding and shares and close else None
    weight = market_value / total_holding_value if market_value and total_holding_value else None
    pnl = shares * (close - cost) if is_holding and shares and cost and cost > 0 and close else None
    pnl_pct = close / cost - 1 if is_holding and cost and cost > 0 and close else None
    status = u("\\u6301\\u4ed3") if is_holding else u("\\u5173\\u6ce8")
    missing = f"缺少可用历史行情；{reason}"
    return {
        "code": code, "name": market.get("name") or position.get("name") or code, "status": status,
        "date": "", "industry": market.get("industry"), "close": close, "cost": cost,
        "shares": shares, "market_value": market_value, "weight": weight, "pnl": pnl, "pnl_pct": pnl_pct,
        "pe_dynamic": market.get("pe_dynamic"), "pb": market.get("pb"), "roe": market.get("roe"),
        "market_cap": market.get("market_cap"), "float_market_cap": market.get("float_market_cap"),
        "turnover_rate": market.get("turnover_rate"), "r1": None, "r5": None, "r10": None, "r20": None,
        "rsi": None, "vol_ratio": None, "boll_pos": None, "drawdown20": None,
        "atr14": None, "atr_pct": None, "macd_dif": None, "macd_dea": None, "macd_hist": None,
        "obv": None, "volume_ma20": None, "ma20_distance": None,
        "stop_loss_amount": None, "stop_loss_pct_of_portfolio": None,
        "stress_move_pct": None, "stress_loss_amount": None, "stress_loss_pct_of_portfolio": None,
        "vol20": None, "technical_score": 0, "position_score": 0,
        "valuation_score": 0, "liquidity_score": 0, "risk_points": 0,
        "binding_constraint": u("\\u6570\\u636e\\u4e0d\\u8db3"),
        "retained_exposure": u("\\u4ec5\\u4fdd\\u7559\\u8f93\\u5165\\u8bb0\\u5f55\\uff0c\\u6682\\u4e0d\\u8fdb\\u884c\\u4ea4\\u6613\\u5224\\u65ad"),
        "unwanted_risk": u("\\u6570\\u636e\\u7f3a\\u53e3"),
        "action_readiness": u("\\u6570\\u636e\\u4e0d\\u8db3\\uff0c\\u6682\\u4e0d\\u53ef\\u6267\\u884c"),
        "pei_evidence_score": 0, "pei_evidence_grade": "D",
        "missing_evidence": missing,
        "thesis": "", "intended_exposure": "",
        "thesis_break_trigger": "", "re_underwrite_trigger": "",
        "valuation_anchor": "", "catalysts": "",
        "add_rule": "", "trim_rule": "", "exit_rule": "", "action_rule": "",
        "risk": CN["data_missing"], "reasons": missing,
        "support": None, "stop": None, "pressure": None, "ma5": None, "ma10": None, "ma20": None,
        "strategy": u("\\u5148\\u8865\\u9f50\\u7f51\\u7edc\\u6216\\u672c\\u5730\\u5386\\u53f2\\u884c\\u60c5\\uff0c\\u518d\\u751f\\u6210\\u70b9\\u4f4d\\u548c\\u7b56\\u7565"),
        "sparkline": [],
        "data_quality": "missing_history",
    }


def sparkline_svg(values, width=150, height=38):
    vals = [v for v in values if v is not None]
    if len(vals) < 2:
        return ""
    lo, hi = min(vals), max(vals)
    span = hi - lo or 1
    pts = []
    for i, v in enumerate(vals):
        x = i * width / (len(vals) - 1)
        y = height - ((v - lo) / span * (height - 6) + 3)
        pts.append(f"{x:.1f},{y:.1f}")
    color = "#15803d" if vals[-1] >= vals[0] else "#c2410c"
    return f'<svg viewBox="0 0 {width} {height}" class="spark"><polyline points="{" ".join(pts)}" fill="none" stroke="{color}" stroke-width="2"/></svg>'


def trend_chart_svg(result, width=920, height=260):
    values = [v for v in result.get("sparkline", []) if v is not None]
    if len(values) < 2:
        return '<div class="analysis-panel"><h3>趋势图</h3><p>缺少足够历史行情，暂无法绘制趋势图和标注支撑/止损/压力位。</p></div>'
    key_levels = [
        ("成本", result.get("cost"), "#7c3aed"),
        ("支撑", result.get("support"), "#15803d"),
        ("止损", result.get("stop"), "#dc2626"),
        ("压力", result.get("pressure"), "#ea580c"),
    ]
    level_values = [v for _, v, _ in key_levels if v is not None]
    lo = min(values + level_values)
    hi = max(values + level_values)
    padding = (hi - lo) * 0.08 or max(hi * 0.02, 1)
    lo -= padding
    hi += padding
    span = hi - lo or 1
    left, right, top, bottom = 54, width - 18, 18, height - 36
    chart_w = right - left
    chart_h = bottom - top

    def x_at(idx):
        return left + idx * chart_w / (len(values) - 1)

    def y_at(value):
        return bottom - (value - lo) / span * chart_h

    pts = " ".join(f"{x_at(i):.1f},{y_at(v):.1f}" for i, v in enumerate(values))
    start = values[0]
    end = values[-1]
    stroke = "#15803d" if end >= start else "#c2410c"
    y_ticks = []
    for i in range(5):
        val = lo + span * i / 4
        y = y_at(val)
        y_ticks.append(
            f'<line x1="{left}" y1="{y:.1f}" x2="{right}" y2="{y:.1f}" stroke="#e5e7eb" />'
            f'<text x="8" y="{y + 4:.1f}" class="axis">{val:.2f}</text>'
        )
    level_lines = []
    used_label_y = []
    for label, value, color in key_levels:
        if value is None:
            continue
        y = y_at(value)
        text_y = y - 5
        for old_y in used_label_y:
            if abs(text_y - old_y) < 14:
                text_y += 14
        used_label_y.append(text_y)
        level_lines.append(
            f'<line x1="{left}" y1="{y:.1f}" x2="{right}" y2="{y:.1f}" stroke="{color}" stroke-width="1.6" stroke-dasharray="6 5" />'
            f'<text x="{left + 8}" y="{text_y:.1f}" fill="{color}" class="level-label">{label} {value:.2f}</text>'
        )
    current_x = x_at(len(values) - 1)
    current_y = y_at(end)
    return (
        f'<svg viewBox="0 0 {width} {height}" class="trend-chart" role="img">'
        f'<rect x="0" y="0" width="{width}" height="{height}" fill="#ffffff" />'
        f'{"".join(y_ticks)}'
        f'<line x1="{left}" y1="{bottom}" x2="{right}" y2="{bottom}" stroke="#94a3b8" />'
        f'<polyline points="{pts}" fill="none" stroke="{stroke}" stroke-width="2.6" />'
        f'<circle cx="{current_x:.1f}" cy="{current_y:.1f}" r="4" fill="{stroke}" />'
        f'<text x="{max(left, current_x - 70):.1f}" y="{current_y - 10:.1f}" fill="{stroke}" class="level-label">当前 {end:.2f}</text>'
        f'{"".join(level_lines)}'
        f'<text x="{left}" y="{height - 10}" class="axis">近{len(values)}个交易日</text>'
        f'</svg>'
    )


def readiness_guidance(result):
    readiness = result.get("action_readiness") or ""
    missing = result.get("missing_evidence") or ""
    stop = fmt_num(result.get("stop")) or "-"
    pressure = fmt_num(result.get("pressure")) or "-"
    support = fmt_num(result.get("support")) or "-"
    is_holding = result.get("status") == u("\\u6301\\u4ed3")
    if u("\\u89c2\\u5bdf\\u540d\\u5355") in readiness:
        return (
            f"这只股票现在只是重点观察对象，不等于可以买入。操作上先等两个条件：价格能否有效站上压力位 {pressure}，"
            f"以及缺失证据是否补齐。若价格跌破支撑/风控参考位 {support}/{stop}，继续等待，不追求提前行动。"
        )
    if u("\\u975e\\u6267\\u884c\\u5c31\\u7eea") in readiness:
        if is_holding:
            evidence_text = f"当前缺口：{missing}。" if missing else ""
            return (
                f"意思是：报告只提示风险条件，还不能直接当作买入、卖出或加减仓指令。作为持仓股，先做三件事："
                f"1）确认投资假设、估值锚和催化剂是否仍成立；2）若价格跌破风控参考位 {stop}，按自己的仓位纪律降低风险；"
                f"3）若重新站上压力位 {pressure} 且证据补齐，再复盘是否继续持有或提高仓位。{evidence_text}"
            )
        return (
            f"意思是：这只关注股的证据还不够完整，不适合直接转成交易。操作上先补齐行业、估值、基本面或催化剂证据，"
            f"再看价格是否突破压力位 {pressure}；若跌破风控参考位 {stop}，把它降级为普通观察。"
        )
    return (
        f"意思是：当前数据可以进入复盘清单，但仍需要盘中价量和个人仓位约束确认。操作上围绕支撑 {support}、"
        f"风控参考位 {stop}、压力位 {pressure} 制定预案，而不是看到结论后立即下单。"
    )


def recommendation_score(result):
    score = 0
    signals = []
    risk = result.get("risk")
    if risk == CN["low_risk"]:
        score += 4
        signals.append("风险等级低")
    elif risk == CN["mid"]:
        score += 2
        signals.append("风险等级中等")
    elif risk == CN["mid_high"]:
        score -= 1
        signals.append("风险等级偏高")
    elif risk == CN["high_risk"]:
        score -= 3
        signals.append("风险等级高")
    close = result.get("close")
    ma20 = result.get("ma20")
    r5 = result.get("r5")
    if close is not None and ma20 is not None:
        if close >= ma20:
            score += 2
            signals.append("价格站上20日均线")
        else:
            score -= 1
            signals.append("价格仍在20日均线下方")
    if r5 is not None:
        if r5 > 0:
            score += 1
            signals.append("5日动量为正")
        elif r5 < -0.05:
            score -= 1
            signals.append("5日跌幅偏大")
    for field, label in [
        ("thesis", "有明确投资假设"),
        ("valuation_anchor", "有估值锚"),
        ("catalysts", "有催化剂"),
        ("action_rule", "有行动规则"),
        ("thesis_break_trigger", "有逻辑失效条件"),
    ]:
        if result.get(field):
            score += 1
            signals.append(label)
    if result.get("missing_evidence"):
        score -= 2
        signals.append("仍有关键证据缺口")
    if result.get("status") == u("\\u6301\\u4ed3") and result.get("weight") is not None:
        score += 1
        signals.append("已有持仓可做仓位复盘")
    return score, signals


def recommendation_reason(result, signals):
    preferred = []
    for signal in signals:
        if signal in {
            "风险等级低", "风险等级中等", "价格站上20日均线", "5日动量为正",
            "有明确投资假设", "有估值锚", "有催化剂", "有行动规则", "有逻辑失效条件",
        }:
            preferred.append(signal)
    if not preferred:
        preferred = signals[:3]
    status = result.get("status") or ""
    prefix = "持仓复盘优先" if status == u("\\u6301\\u4ed3") else "观察清单优先"
    return f"{prefix}：{'；'.join(preferred[:5])}。"


def falsification_test(result):
    checks = []
    stop = fmt_num(result.get("stop"))
    if stop:
        checks.append(f"价格跌破风控参考位 {stop}")
    thesis_break = result.get("thesis_break_trigger")
    if thesis_break:
        checks.append(f"发生逻辑失效条件：{thesis_break}")
    re_underwrite = result.get("re_underwrite_trigger")
    if re_underwrite:
        checks.append(f"触发重新研究条件：{re_underwrite}")
    missing = result.get("missing_evidence")
    if missing:
        checks.append(f"下一次复盘仍无法补齐证据：{missing}")
    if result.get("r5") is not None and result["r5"] < -0.05:
        checks.append("5日跌幅继续扩大且未出现量价修复")
    if not checks:
        checks.append("风险分上升到中高或高，或价格跌破风控参考位")
    return "；".join(checks)


def build_recommendations(results, limit=5):
    ranked = []
    for result in results:
        score, signals = recommendation_score(result)
        row = dict(result)
        row["recommendation_score"] = score
        row["recommendation_reason"] = recommendation_reason(result, signals)
        row["falsification_test"] = falsification_test(result)
        ranked.append(row)
    ranked.sort(key=lambda r: (-r["recommendation_score"], RISK_ORDER[r["risk"]], r.get("code") or ""))
    recommendations = ranked[:limit]
    for idx, row in enumerate(recommendations, 1):
        row["recommendation_rank"] = idx
    return recommendations


def html_report(results, meta):
    title = u("\\u80a1\\u7968\\u98ce\\u9669\\u4e0e Public Equity Investing \\u7b56\\u7565\\u62a5\\u544a")
    run_time_label = u("\\u6267\\u884c\\u65f6\\u95f4")
    source_label = u("\\u6570\\u636e\\u6e90")
    security_label = u("\\u6807\\u7684")
    holding_label = u("\\u6301\\u4ed3")
    note_label = u("\\u8bf4\\u660e\\uff1a\\u672c\\u62a5\\u544a\\u6309 Public Equity Investing \\u6846\\u67b6\\u5c06\\u6280\\u672f\\u9762\\u3001\\u6301\\u4ed3\\u635f\\u76ca\\u3001\\u4f30\\u503c\\u548c\\u6d41\\u52a8\\u6027\\u7eb3\\u5165\\u6761\\u4ef6\\u6027\\u98ce\\u9669\\u63d0\\u793a\\uff0c\\u4e0d\\u6784\\u6210\\u6295\\u8d44\\u5efa\\u8bae\\u3002")
    risk_strategy_label = u("\\u98ce\\u9669\\u6392\\u5e8f\\u4e0e\\u7b56\\u7565")
    code_label = u("\\u4ee3\\u7801")
    name_label = u("\\u540d\\u79f0")
    status_label = u("\\u72b6\\u6001")
    industry_label = u("\\u884c\\u4e1a")
    price_label = u("\\u73b0\\u4ef7")
    cost_label = u("\\u6210\\u672c")
    shares_label = u("\\u4efd\\u989d")
    pnl_label = u("\\u6d6e\\u76c8\\u4e8f")
    risk_label = u("\\u98ce\\u9669")
    score_label = u("\\u6280/\\u4ed3/\\u4f30/\\u6d41")
    readiness_label = u("\\u53ef\\u6267\\u884c\\u6027")
    binding_label = u("\\u4e3b\\u8981\\u7ea6\\u675f")
    scenario_label = u("\\u573a\\u666f\\u635f\\u5931")
    core_risk_label = u("\\u6838\\u5fc3\\u98ce\\u9669")
    strategy_label = u("\\u7b56\\u7565")
    thesis_label = u("\\u6295\\u8d44\\u5047\\u8bbe")
    catalyst_label = u("\\u50ac\\u5316\\u5242")
    valuation_anchor_label = u("\\u4f30\\u503c\\u951a")
    thesis_break_label = u("\\u903b\\u8f91\\u5931\\u6548")
    action_rule_label = u("\\u884c\\u52a8\\u89c4\\u5219")
    chart_section_label = u("\\u4e2a\\u80a1\\u8d8b\\u52bf\\u4e0e\\u5173\\u952e\\u70b9\\u4f4d")
    support_label = u("\\u652f\\u6491")
    stop_label = u("\\u6b62\\u635f")
    pressure_label = u("\\u538b\\u529b")
    current_label = u("\\u5f53\\u524d")
    cost_label_cn = u("\\u6210\\u672c")
    holding_count = sum(1 for r in results if r["status"] == holding_label)
    sorted_results = sorted(results, key=lambda x: (RISK_ORDER[x["risk"]], -x["risk_points"], x["status"]))
    recommendations = build_recommendations(results, limit=5)
    counts = {risk: sum(1 for r in results if r["risk"] == risk) for risk in RISK_ORDER}
    rows = []
    for r in sorted_results:
        rows.append(
            "<tr>"
            f"<td>{html.escape(r['code'])}</td><td>{html.escape(r['name'])}</td><td>{html.escape(r['status'])}</td>"
            f"<td>{html.escape(str(r.get('industry') or ''))}</td><td>{fmt_num(r['close'])}</td><td>{fmt_num(r.get('cost'))}</td>"
            f"<td>{fmt_num(r.get('shares'), 0)}</td><td>{fmt_pct(r.get('pnl_pct'))}</td><td>{fmt_num(r.get('pe_dynamic'))}</td><td>{fmt_num(r.get('pb'))}</td>"
            f"<td>{fmt_pct(r.get('r5'))}</td><td>{fmt_num(r.get('rsi'))}</td>"
            f"<td><span class='badge' style='background:{RISK_COLOR[r['risk']]}'>{html.escape(r['risk'])}</span></td>"
            f"<td>{r['technical_score']}/{r['position_score']}/{r['valuation_score']}/{r['liquidity_score']}</td>"
            f"<td><b>{html.escape(r.get('action_readiness') or '')}</b><br><span class='cell-note'>{html.escape(readiness_guidance(r))}</span></td>"
            f"<td>{html.escape(r.get('binding_constraint') or '')}</td>"
            f"<td>{fmt_pct(r.get('stop_loss_pct_of_portfolio'))}/{fmt_pct(r.get('stress_loss_pct_of_portfolio'))}</td>"
            f"<td>{html.escape(r['reasons'])}</td><td>{html.escape(r['strategy'])}</td>"
            "</tr>"
        )
    detail_blocks = []
    for r in sorted_results:
        detail_blocks.append(
            f'<section class="stock-detail">'
            f'<div class="detail-head"><div><h3>{html.escape(r["name"])} <span>{html.escape(r["code"])}</span></h3>'
            f'<p class="muted">{html.escape(r["status"])} | {html.escape(str(r.get("industry") or ""))} | {risk_label}: {html.escape(r["risk"])} | {binding_label}: {html.escape(r.get("binding_constraint") or "")}</p></div>'
            f'<div class="price-box"><b>{current_label}</b><span>{fmt_num(r.get("close"))}</span></div></div>'
            f'{trend_chart_svg(r)}'
            f'<div class="level-grid">'
            f'<div><b>{cost_label_cn}</b><span>{fmt_num(r.get("cost")) or "-"}</span></div>'
            f'<div><b>{support_label}</b><span>{fmt_num(r.get("support"))}</span></div>'
            f'<div><b>{stop_label}</b><span>{fmt_num(r.get("stop"))}</span></div>'
            f'<div><b>{pressure_label}</b><span>{fmt_num(r.get("pressure"))}</span></div>'
            f'<div><b>止损组合损失</b><span>{fmt_pct(r.get("stop_loss_pct_of_portfolio")) or "-"}</span></div>'
            f'<div><b>压力场景损失</b><span>{fmt_pct(r.get("stress_loss_pct_of_portfolio")) or "-"}</span></div>'
            f'</div>'
            f'<div class="pei-grid">'
            f'<div><b>{thesis_label}</b><p>{html.escape(r.get("thesis") or "未提供")}</p></div>'
            f'<div><b>{valuation_anchor_label}</b><p>{html.escape(r.get("valuation_anchor") or "未提供")}</p></div>'
            f'<div><b>{catalyst_label}</b><p>{html.escape(r.get("catalysts") or "未提供")}</p></div>'
            f'<div><b>{thesis_break_label}</b><p>{html.escape(r.get("thesis_break_trigger") or "未提供")}</p></div>'
            f'<div><b>{action_rule_label}</b><p>{html.escape(r.get("action_rule") or "未提供")}</p></div>'
            f'<div><b>{readiness_label}</b><p><strong>{html.escape(r.get("action_readiness") or "")}</strong><br>{html.escape(readiness_guidance(r))}</p></div>'
            f'</div>'
            f'<p class="detail-note"><b>{strategy_label}：</b>{html.escape(r.get("strategy") or "")}</p>'
            f'</section>'
        )
    recommendation_intro = (
        "以下为基于 Public Equity Investing 框架的每日优先研究候选，来源于风险分、趋势状态、估值锚、催化剂、"
        "行动规则和证据完整度的综合排序。它不是买入指令；每一条都列出证伪条件，便于下一次复盘时判断推荐是否失效。"
    )
    if len(results) < 5:
        recommendation_intro += " 当前输入股票不足5只，因此展示全部可排序候选。"
    recommendation_blocks = []
    for r in recommendations:
        recommendation_blocks.append(
            f'<article class="recommend-card">'
            f'<div class="recommend-rank">#{r["recommendation_rank"]}</div>'
            f'<h3>{html.escape(r["name"])} <span>{html.escape(r["code"])}</span></h3>'
            f'<p class="muted">{html.escape(r["status"])} | {risk_label}: {html.escape(r["risk"])} | 推荐分: {r["recommendation_score"]}</p>'
            f'<p><b>推荐理由：</b>{html.escape(r["recommendation_reason"])}</p>'
            f'<p><b>证伪条件：</b>{html.escape(r["falsification_test"])}</p>'
            f'<p><b>{action_rule_label}：</b>{html.escape(r.get("action_rule") or "未提供")}</p>'
            f'</article>'
        )
    cards = "".join(f"<div><b>{html.escape(k)}</b><span>{v}</span></div>" for k, v in counts.items())
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>{title}</title>
<style>
body{{margin:0;background:#f7f8fa;color:#172033;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei",Arial,sans-serif}}
main{{max-width:1500px;margin:auto;padding:28px}} h1{{font-size:26px;margin:0 0 8px}} h2{{font-size:18px;margin-top:26px}}
.muted{{color:#667085}} .cards{{display:grid;grid-template-columns:repeat(6,1fr);gap:12px;margin:18px 0}}
.cards div{{background:white;border:1px solid #e5e7eb;border-radius:8px;padding:14px}} .cards span{{display:block;font-size:22px;font-weight:700;margin-top:6px}}
table{{width:100%;border-collapse:collapse;background:white;border:1px solid #e5e7eb}} th,td{{padding:9px;border-bottom:1px solid #edf0f3;font-size:13px;text-align:left;vertical-align:top}}
th{{background:#f1f5f9}} .badge{{color:white;border-radius:4px;padding:3px 8px;font-weight:700}}
.cell-note{{display:block;color:#475569;line-height:1.45;margin-top:4px;min-width:220px}}
.stock-detail{{background:white;border:1px solid #e5e7eb;border-radius:8px;margin-top:16px;padding:16px}}
.detail-head{{display:flex;justify-content:space-between;gap:16px;align-items:flex-start;margin-bottom:10px}}
.detail-head h3{{margin:0;font-size:18px}} .detail-head h3 span{{color:#64748b;font-weight:500}}
.price-box{{min-width:110px;text-align:right}} .price-box b{{display:block;color:#64748b;font-size:12px}} .price-box span{{font-size:22px;font-weight:700}}
.trend-chart{{width:100%;height:auto;border:1px solid #eef2f7;border-radius:6px;background:white}}
.axis{{font-size:11px;fill:#64748b}} .level-label{{font-size:12px;font-weight:700}}
.level-grid{{display:grid;grid-template-columns:repeat(6,1fr);gap:10px;margin-top:12px}}
.level-grid div{{background:#f8fafc;border:1px solid #e5e7eb;border-radius:6px;padding:10px}} .level-grid b{{display:block;color:#64748b;font-size:12px}} .level-grid span{{font-weight:700}}
.pei-grid{{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin-top:12px}}
.pei-grid div{{background:#fff;border:1px solid #e5e7eb;border-radius:6px;padding:10px}} .pei-grid b{{display:block;color:#475569;font-size:12px;margin-bottom:4px}} .pei-grid p{{margin:0;color:#1f2937;line-height:1.45}}
.detail-note{{margin:12px 0 0;color:#334155}}
.recommend-grid{{display:grid;grid-template-columns:repeat(5,1fr);gap:12px;margin-top:12px}}
.recommend-card{{position:relative;background:white;border:1px solid #d8dee8;border-radius:8px;padding:14px;min-height:210px}}
.recommend-card h3{{margin:22px 0 6px;font-size:17px}} .recommend-card h3 span{{color:#64748b;font-weight:500}}
.recommend-card p{{margin:8px 0;color:#263241;line-height:1.48}} .recommend-rank{{position:absolute;top:10px;right:10px;background:#172033;color:#fff;border-radius:4px;padding:4px 8px;font-weight:700}}
@media (max-width:1000px){{main{{padding:14px}}.cards{{grid-template-columns:1fr 1fr}}.level-grid,.pei-grid{{grid-template-columns:1fr 1fr}}table{{display:block;overflow:auto}}}}
@media (max-width:1200px){{.recommend-grid{{grid-template-columns:1fr 1fr}}}}
@media (max-width:700px){{.recommend-grid{{grid-template-columns:1fr}}}}
</style></head><body><main>
<h1>{title}</h1>
<div class="muted">{run_time_label}: {meta['run_time']} | {source_label}: user input + Eastmoney + workbook fallback</div>
<div class="cards"><div><b>{security_label}</b><span>{len(results)}</span></div><div><b>{holding_label}</b><span>{holding_count}</span></div>{cards}</div>
<p class="muted">{note_label}</p>
<h2>{risk_strategy_label}</h2>
<table><thead><tr><th>{code_label}</th><th>{name_label}</th><th>{status_label}</th><th>{industry_label}</th><th>{price_label}</th><th>{cost_label}</th><th>{shares_label}</th><th>{pnl_label}</th><th>PE</th><th>PB</th><th>5D</th><th>RSI</th><th>{risk_label}</th><th>{score_label}</th><th>{readiness_label}</th><th>{binding_label}</th><th>{scenario_label}</th><th>{core_risk_label}</th><th>{strategy_label}</th></tr></thead><tbody>{''.join(rows)}</tbody></table>
<h2>{chart_section_label}</h2>
{''.join(detail_blocks)}
<h2>每日推荐候选</h2>
<p class="muted">{recommendation_intro}</p>
<div class="recommend-grid">{''.join(recommendation_blocks)}</div>
</main></body></html>"""


def detail_filename(code):
    return f"stock_{normalize_code(code)}.html"


def report_css():
    return """
body{margin:0;background:#f6f7f9;color:#172033;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei",Arial,sans-serif}
main{max-width:1500px;margin:auto;padding:28px} h1{font-size:26px;margin:0 0 8px} h2{font-size:18px;margin-top:28px}
a{color:#0f766e;text-decoration:none;font-weight:700} a:hover{text-decoration:underline}
.muted{color:#667085}.cards{display:grid;grid-template-columns:repeat(6,1fr);gap:12px;margin:18px 0}
.cards div{background:white;border:1px solid #e5e7eb;border-radius:8px;padding:14px}.cards span{display:block;font-size:22px;font-weight:700;margin-top:6px}
table{width:100%;border-collapse:collapse;background:white;border:1px solid #e5e7eb}th,td{padding:9px;border-bottom:1px solid #edf0f3;font-size:13px;text-align:left;vertical-align:top}
th{background:#f1f5f9}.badge{color:white;border-radius:4px;padding:3px 8px;font-weight:700}.cell-note{display:block;color:#475569;line-height:1.45;margin-top:4px;min-width:220px}
.stock-detail{background:white;border:1px solid #e5e7eb;border-radius:8px;margin-top:16px;padding:16px}.detail-head{display:flex;justify-content:space-between;gap:16px;align-items:flex-start;margin-bottom:10px}
.detail-head h3{margin:0;font-size:20px}.detail-head h3 span{color:#64748b;font-weight:500}.price-box{min-width:110px;text-align:right}.price-box b{display:block;color:#64748b;font-size:12px}.price-box span{font-size:24px;font-weight:700}
.trend-chart{width:100%;height:auto;border:1px solid #eef2f7;border-radius:6px;background:white}.axis{font-size:11px;fill:#64748b}.level-label{font-size:12px;font-weight:700}
.level-grid{display:grid;grid-template-columns:repeat(6,1fr);gap:10px;margin-top:12px}.level-grid div{background:#f8fafc;border:1px solid #e5e7eb;border-radius:6px;padding:10px}.level-grid b{display:block;color:#64748b;font-size:12px}.level-grid span{font-weight:700}
.pei-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin-top:12px}.pei-grid div{background:#fff;border:1px solid #e5e7eb;border-radius:6px;padding:10px}.pei-grid b{display:block;color:#475569;font-size:12px;margin-bottom:4px}.pei-grid p{margin:0;color:#1f2937;line-height:1.45}
.detail-note{margin:12px 0 0;color:#334155}.top-nav{margin:0 0 18px}.top-nav a{display:inline-block;background:white;border:1px solid #d8dee8;border-radius:6px;padding:8px 10px}
.summary-readiness{font-weight:700;color:#1f2937}.profile-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:18px 0}.profile-grid div{background:#fff;border:1px solid #e5e7eb;border-radius:8px;padding:12px}.profile-grid b{display:block;color:#64748b;font-size:12px;margin-bottom:5px}.profile-grid span{font-size:18px;font-weight:700}
.analysis-grid{display:grid;grid-template-columns:1.2fr 1fr;gap:14px;margin-top:16px}.analysis-panel{background:white;border:1px solid #e5e7eb;border-radius:8px;padding:14px}.analysis-panel h3{font-size:16px;margin:0 0 10px}.analysis-panel p{line-height:1.55;margin:8px 0;color:#263241}
.metric-strip{display:grid;grid-template-columns:repeat(5,1fr);gap:10px;margin-top:12px}.metric-strip div{background:#f8fafc;border:1px solid #e5e7eb;border-radius:6px;padding:10px}.metric-strip b{display:block;color:#64748b;font-size:12px}.metric-strip span{font-weight:700}
.readiness-block{background:white;border:1px solid #dbe3ee;border-radius:8px;padding:16px;margin:18px 0}.readiness-block h2{margin-top:0}.readiness-head{display:flex;align-items:flex-start;justify-content:space-between;gap:16px;margin-bottom:12px}.readiness-head b{display:block;font-size:20px}.readiness-head span{display:block;color:#64748b;margin-top:4px}.readiness-head p{flex:1;margin:2px 0;color:#334155}.readiness-counts{display:flex;gap:8px;white-space:nowrap}.readiness-counts span,.severity{display:inline-block;border:1px solid #d8dee8;background:#f8fafc;border-radius:6px;padding:5px 8px;font-weight:700}
@media(max-width:1000px){main{padding:14px}.cards{grid-template-columns:1fr 1fr}.level-grid,.pei-grid{grid-template-columns:1fr 1fr}table{display:block;overflow:auto}}
@media(max-width:1000px){.profile-grid,.metric-strip{grid-template-columns:1fr 1fr}.analysis-grid{grid-template-columns:1fr}}
@media(max-width:700px){.level-grid,.pei-grid,.profile-grid,.metric-strip{grid-template-columns:1fr}.detail-head{display:block}.price-box{text-align:left;margin-top:10px}}
"""


def linked_name(result):
    return f'<a href="{detail_filename(result["code"])}">{html.escape(result["name"])}</a>'


def fmt_money(value):
    if value is None:
        return ""
    abs_value = abs(value)
    if abs_value >= 100000000:
        return f"{value / 100000000:.2f}亿"
    if abs_value >= 10000:
        return f"{value / 10000:.2f}万"
    return fmt_num(value)


def readiness_summary(result):
    readiness = result.get("action_readiness") or ""
    if "数据不足" in readiness:
        return "数据不足，先补行情"
    if "非执行就绪" in readiness:
        return "需补证据后再执行"
    if "观察名单" in readiness:
        return "观察，不直接交易"
    if "可复盘" in readiness:
        return "可复盘，待价量确认"
    return readiness


def point_action_summary(result):
    support = fmt_num(result.get("support")) or "-"
    stop = fmt_num(result.get("stop")) or "-"
    pressure = fmt_num(result.get("pressure")) or "-"
    close = fmt_num(result.get("close")) or "-"
    if result.get("risk") == CN["data_missing"]:
        return f"现价 {close}；缺少历史行情，先补齐网络/本地数据，再生成支撑、风控和压力位。"
    status = result.get("status") or ""
    if status == u("\\u6301\\u4ed3"):
        return f"现价 {close}；跌破 {stop} 降低风险；反弹接近/突破 {pressure} 再复盘；支撑观察 {support}。"
    return f"现价 {close}；不追高；回踩 {support} 不破或放量突破 {pressure} 再复盘；跌破 {stop} 降级观察。"


def constraint_with_levels(result):
    constraint = result.get("binding_constraint") or ""
    stop = fmt_num(result.get("stop")) or "-"
    pressure = fmt_num(result.get("pressure")) or "-"
    if result.get("risk") == CN["data_missing"]:
        return f"{constraint}；缺少历史行情"
    return f"{constraint}；风控 {stop}；压力 {pressure}"


def parse_iso_date(value):
    if not value:
        return None
    text = str(value).strip()
    for pattern in (r"\d{4}-\d{1,2}-\d{1,2}", r"\d{4}/\d{1,2}/\d{1,2}"):
        match = re.search(pattern, text)
        if match:
            try:
                return datetime.strptime(match.group(0).replace("/", "-"), "%Y-%m-%d").date()
            except Exception:
                return None
    return None


def latest_history_date(history):
    dates = [parse_iso_date(row.get("date")) for row in history or []]
    dates = [d for d in dates if d]
    return max(dates) if dates else None


def catalyst_items(thesis):
    catalysts = (thesis or {}).get("catalysts") or []
    if isinstance(catalysts, str):
        return [{"text": x.strip()} for x in re.split(r"[;；\n]+", catalysts) if x.strip()]
    if isinstance(catalysts, list):
        out = []
        for item in catalysts:
            if isinstance(item, dict):
                text = item.get("event") or item.get("name") or item.get("text") or json.dumps(item, ensure_ascii=False)
                out.append({"text": text, "date": item.get("date") or item.get("expected_date") or item.get("as_of")})
            elif item:
                out.append({"text": str(item)})
        return out
    return [{"text": str(catalysts)}] if catalysts else []


def add_readiness_issue(rows, code, position, category, severity, reason, action, evidence=""):
    rows.append({
        "code": code,
        "name": position.get("name") or code,
        "status": u("\\u6301\\u4ed3") if position.get("is_holding") else u("\\u5173\\u6ce8"),
        "category": category,
        "severity": severity,
        "reason": reason,
        "action": action,
        "evidence": evidence,
    })


def build_readiness_brief(positions, thesis_data, workbook_histories, histories, market_by_code, errors, run_time, no_network=False):
    rows = []
    today = run_time.date()
    for code, position in sorted(positions.items()):
        history = histories.get(code) or []
        market = market_by_code.get(code) or {}
        thesis = thesis_data.get(code) or {}
        is_holding = bool(position.get("is_holding"))
        is_auto_thesis = bool(thesis.get("auto_generated"))
        if is_holding and (position.get("cost") is None or position.get("shares") is None):
            add_readiness_issue(rows, code, position, "输入完整性", "阻断", "持仓股缺少持仓成本或持仓份额，无法计算真实盈亏、仓位权重和止损损失。", "补齐持仓成本和持仓份额后再解读仓位风险。")
        if not history:
            reason = next((err for err in errors if err.startswith(f"{code}:")), "未取得可用历史行情")
            add_readiness_issue(rows, code, position, "行情数据", "阻断", "本次没有取得可用历史行情，无法生成支撑、止损、压力位和趋势判断。", "检查网络数据源或在 stock.xlsm 中补齐该股票历史行情。", reason)
        else:
            latest = latest_history_date(history)
            if latest and (today - latest).days > 7:
                add_readiness_issue(rows, code, position, "数据新鲜度", "警示", f"最新行情日期为 {latest.isoformat()}，距离执行日超过 7 天。", "优先刷新网络行情或确认停牌/节假日原因，再使用技术点位。", f"latest_history_date={latest.isoformat()}")
            if code not in market_by_code and code in workbook_histories:
                add_readiness_issue(rows, code, position, "数据来源", "提示", "本次主要使用 stock.xlsm 本地行情回退，网络快照未成功保存。", "可继续参考趋势，但公司信息、估值和行业字段需要重点复核。")
        if no_network:
            add_readiness_issue(rows, code, position, "数据来源", "提示", "本次执行参数主动跳过网络数据采集。", "若需要行业、估值、最新价和观察股行情，请去掉 --no-network 后重跑。")
        elif market.get("source") == "network_suspended":
            add_readiness_issue(rows, code, position, "数据来源", "警示", "本轮网络数据采集因连续失败已熔断，后续股票使用本地 Excel 回退。", "稍后重跑，或调大 --data-timeout / --data-retries；若仍失败，优先检查本机网络或数据源访问。", market.get("skipped_reason") or "")
        elif market.get("skipped"):
            add_readiness_issue(rows, code, position, "数据来源", "提示", "本次未执行该股票的网络数据采集。", "如需完整网络字段，请稍后重跑或检查数据源。", market.get("skipped_reason") or "")
        elif market and not market.get("fetch_ok"):
            add_readiness_issue(rows, code, position, "网络快照", "警示", "网络市场快照未成功获取，公司、行业、估值或最新价可能不完整。", "投资判断前复核网络数据源或手工补齐缺口字段。", market.get("error") or "")
        if is_auto_thesis:
            filled = "、".join(thesis.get("auto_missing_fields_filled") or [])
            add_readiness_issue(rows, code, position, "PEI证据链", "提示", f"本次使用自动生成的 PEI 草稿补齐字段：{filled or '部分字段'}。", "自动草稿只能作为复盘起点，正式交易前需要人工确认投资假设、估值锚、催化剂和失效条件。", "assumption_inferred")
        if not thesis.get("thesis"):
            add_readiness_issue(rows, code, position, "PEI证据链", "警示", "缺少投资假设。", "补充为什么关注/持有该股票，以及预期如何被验证。")
        if not thesis.get("thesis_break_trigger"):
            add_readiness_issue(rows, code, position, "PEI证据链", "警示", "缺少逻辑失效条件。", "补充什么事实发生时必须降级、减仓或退出。")
        if not thesis.get("valuation_anchor") and not is_fund_like(code, position.get("name") or ""):
            add_readiness_issue(rows, code, position, "PEI证据链", "提示", "缺少估值锚。", "补充 PE/PB/利润/现金流等估值参照，避免只看价格走势。")
        items = catalyst_items(thesis)
        if not items:
            add_readiness_issue(rows, code, position, "PEI证据链", "提示", "缺少催化剂。", "补充未来可能验证或证伪投资假设的事件。")
        for item in items:
            date_value = parse_iso_date(item.get("date") or item.get("text"))
            if date_value and 0 <= (date_value - today).days <= 30:
                add_readiness_issue(rows, code, position, "未来30天催化剂", "提示", f"{date_value.isoformat()}：{item.get('text')}", "在事件前后复盘价格、成交量和投资假设是否被验证。", f"days_to_event={(date_value - today).days}")
    severity_score = {"阻断": 20, "警示": 8, "提示": 3}
    counts = {level: sum(1 for row in rows if row["severity"] == level) for level in ("阻断", "警示", "提示")}
    score = max(0, 100 - sum(severity_score.get(row["severity"], 0) for row in rows))
    if counts["阻断"]:
        status = "不可直接执行"
        guidance = "先补齐阻断项，再解读报告中的交易点位和推荐候选。"
    elif counts["警示"]:
        status = "可分析但需复核"
        guidance = "可以阅读报告，但涉及买入、加仓、减仓前需要逐项复核警示项。"
    else:
        status = "准备度较好"
        guidance = "没有发现阻断项，仍需结合盘中价格和个人风险承受能力复盘。"
    return {"run_time": run_time.isoformat(timespec="seconds"), "status": status, "score": score, "guidance": guidance, "counts": counts, "items": rows}


def readiness_brief_html(brief):
    if not brief:
        return ""
    counts = brief.get("counts") or {}
    items = brief.get("items") or []
    body = []
    for row in items[:20]:
        body.append(
            "<tr>"
            f"<td>{html.escape(row.get('code') or '')}<br><span class='muted'>{html.escape(row.get('name') or '')}</span></td>"
            f"<td>{html.escape(row.get('category') or '')}</td>"
            f"<td><span class='severity'>{html.escape(row.get('severity') or '')}</span></td>"
            f"<td>{html.escape(row.get('reason') or '')}</td>"
            f"<td>{html.escape(row.get('action') or '')}</td>"
            "</tr>"
        )
    rows_html = f"<table><thead><tr><th>股票</th><th>类别</th><th>级别</th><th>发现的问题</th><th>操作含义</th></tr></thead><tbody>{''.join(body)}</tbody></table>" if body else "<p class='muted'>本次未发现阻断或明显数据准备缺口。</p>"
    more = f"<p class='muted'>仅展示前 20 条，完整明细见 readiness_brief.csv / readiness_brief.json。</p>" if len(items) > 20 else ""
    return (
        "<section class='readiness-block compact-block'>"
        "<h2>执行前数据准备度简报</h2>"
        f"<div class='readiness-head'><div><b>{html.escape(brief.get('status') or '')}</b><span>准备度 {brief.get('score')}</span></div>"
        f"<p>{html.escape(brief.get('guidance') or '')}</p>"
        f"<div class='readiness-counts'><span>阻断 {counts.get('阻断', 0)}</span><span>警示 {counts.get('警示', 0)}</span><span>提示 {counts.get('提示', 0)}</span></div></div>"
        f"<details><summary>展开明细</summary>{rows_html}{more}</details></section>"
    )


def history_source_for_code(run_dir, code):
    path = run_dir / "raw" / code / "kline_raw.json"
    if not path.exists():
        return "unknown", ""
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        return "unknown", str(exc)
    source = payload.get("source") or "unknown"
    if source in ("eastmoney_push2his", "akshare_stock_zh_a_hist", "akshare_fund_etf_hist_em", "tushare_daily", "baostock_history_k") and payload.get("raw"):
        return "network_latest", source
    if source == "workbook_fallback":
        return "workbook_fallback", source
    if source in ("network_skipped", "network_suspended"):
        return source, payload.get("source") or source
    return source, source


def source_label(value):
    labels = {
        "network_latest": "网络采集",
        "network_cache": "上次成功网络缓存",
        "workbook_fallback": "stock.xlsm本地历史",
        "network_skipped": "主动跳过网络",
        "network_suspended": "网络熔断回退",
        "network_failed": "网络采集失败",
        "missing": "缺失",
        "unknown": "未知",
    }
    return labels.get(value, value or "未知")


def build_data_source_audit(results, market_rows, histories, run_dir, run_time):
    market_by_code = {row.get("code"): row for row in market_rows}
    audit = []
    for result in results:
        code = result.get("code")
        history = histories.get(code) or []
        market = market_by_code.get(code) or {}
        market_ok = bool(market.get("fetch_ok"))
        if market_ok:
            market_source = "network_latest"
        elif market.get("source") == "network_cache" or market.get("cached") is True:
            market_source = "network_cache"
        elif market.get("source") == "network_skipped" or market.get("skipped") is True:
            market_source = market.get("source") or "network_skipped"
        elif market:
            market_source = "network_failed"
        else:
            market_source = "missing"
        history_source, history_evidence = history_source_for_code(run_dir, code)
        if history and history_source in ("network_skipped", "network_suspended", "workbook_fallback", "unknown"):
            history_source = "workbook_fallback"
        latest_date = latest_history_date(history)
        days_old = (run_time.date() - latest_date).days if latest_date else None
        if not history:
            impact_level = "高"
            impact = "缺少历史行情，趋势图、支撑位、止损位、压力位和短期策略不可直接使用。"
        elif history_source == "network_latest":
            impact_level = "低"
            impact = "历史行情来自网络采集，技术点位可正常参考；仍需结合盘中变化复核。"
        elif days_old is not None and days_old <= 4:
            impact_level = "中"
            impact = "历史行情来自 stock.xlsm，本地日期仍较近；技术点位可作复盘参考，但最新价、行业、估值和市值需要网络确认。"
        else:
            impact_level = "高"
            impact = "历史行情不是本次网络采集且日期偏旧，技术点位和短期策略可靠性下降。"
        if market_source != "network_latest" and history:
            impact += " 网络快照未成功时，公司/行业/估值/市值字段可能为空或来自旧数据。"
        audit.append({
            "code": code,
            "name": result.get("name"),
            "status": result.get("status"),
            "latest_trade_date": latest_date.isoformat() if latest_date else "",
            "history_source": history_source,
            "history_source_label": source_label(history_source),
            "market_snapshot_source": market_source,
            "market_snapshot_source_label": source_label(market_source),
            "market_fetch_ok": market_ok,
            "market_error": market.get("error") or market.get("skipped_reason") or "",
            "analysis_impact_level": impact_level,
            "analysis_impact": impact,
            "history_evidence": history_evidence,
        })
    return audit


def data_source_audit_html(rows):
    if not rows:
        return ""
    summary = {}
    impact = {}
    for row in rows:
        summary[row.get("market_snapshot_source_label") or "未知"] = summary.get(row.get("market_snapshot_source_label") or "未知", 0) + 1
        impact[row.get("analysis_impact_level") or "未知"] = impact.get(row.get("analysis_impact_level") or "未知", 0) + 1
    summary_html = "".join(f"<span>{html.escape(k)} {v}</span>" for k, v in summary.items())
    impact_html = "".join(f"<span>影响{html.escape(k)} {v}</span>" for k, v in impact.items())
    body = []
    for row in rows:
        body.append(
            "<tr>"
            f"<td>{html.escape(row.get('code') or '')}<br><span class='muted'>{html.escape(row.get('name') or '')}</span></td>"
            f"<td>{html.escape(row.get('history_source_label') or '')}<br><span class='muted'>{html.escape(row.get('latest_trade_date') or '')}</span></td>"
            f"<td>{html.escape(row.get('market_snapshot_source_label') or '')}<br><span class='muted'>{html.escape(row.get('market_error') or '')}</span></td>"
            f"<td><span class='severity'>{html.escape(row.get('analysis_impact_level') or '')}</span></td>"
            f"<td>{html.escape(row.get('analysis_impact') or '')}</td>"
            "</tr>"
        )
    return (
        "<section class='readiness-block compact-block'>"
        "<h2>数据来源审计</h2>"
        "<p class='muted'>区分本次网络采集、本地 stock.xlsm 回退、主动跳过网络、缓存和网络失败；完整明细见 data_source_audit.csv / json。</p>"
        f"<div class='readiness-counts'>{summary_html}{impact_html}</div>"
        f"<details><summary>展开明细</summary><table><thead><tr><th>股票</th><th>历史行情来源</th><th>网络快照来源</th><th>影响</th><th>对分析的含义</th></tr></thead><tbody>{''.join(body)}</tbody></table></details>"
        "</section>"
    )

def warehouse_quality_level(source):
    if source == "network_latest":
        return "high"
    if source in ("network_cache", "workbook_fallback"):
        return "medium"
    if source in ("network_failed", "network_suspended", "network_skipped", "missing"):
        return "low"
    return "unknown"


def warehouse_float(value):
    return as_float(value)


def init_warehouse(base_dir):
    base = Path(base_dir)
    base.mkdir(parents=True, exist_ok=True)
    db_path = base / "stock_analysis.db"
    conn = sqlite3.connect(db_path)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS market_snapshot (
            code TEXT NOT NULL,
            trade_date TEXT NOT NULL,
            run_id TEXT NOT NULL,
            source TEXT,
            name TEXT,
            latest_price REAL,
            prev_close REAL,
            market_cap REAL,
            float_market_cap REAL,
            industry TEXT,
            pe_dynamic REAL,
            pb REAL,
            turnover_rate REAL,
            change_pct REAL,
            amplitude REAL,
            roe REAL,
            market_status TEXT,
            fetch_ok INTEGER,
            skipped INTEGER,
            error TEXT,
            source_url TEXT,
            collected_at TEXT,
            PRIMARY KEY (code, trade_date, run_id, source)
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS kline_daily (
            code TEXT NOT NULL,
            trade_date TEXT NOT NULL,
            open REAL,
            close REAL,
            high REAL,
            low REAL,
            volume REAL,
            amount REAL,
            amplitude REAL,
            ma5 REAL,
            ma10 REAL,
            ma20 REAL,
            boll_upper REAL,
            boll_mid REAL,
            boll_lower REAL,
            ema5 REAL,
            ema10 REAL,
            ema20 REAL,
            rsi REAL,
            atr14 REAL,
            macd_dif REAL,
            macd_dea REAL,
            macd_hist REAL,
            obv REAL,
            volume_ma20 REAL,
            ma20_distance REAL,
            source TEXT,
            run_id TEXT,
            collected_at TEXT,
            PRIMARY KEY (code, trade_date, source)
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS source_ledger (
            run_id TEXT NOT NULL,
            code TEXT NOT NULL,
            field_group TEXT NOT NULL,
            source TEXT,
            source_label TEXT,
            is_latest INTEGER,
            is_cache INTEGER,
            quality_level TEXT,
            impact TEXT,
            error TEXT,
            collected_at TEXT,
            PRIMARY KEY (run_id, code, field_group)
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS analysis_result (
            run_id TEXT NOT NULL,
            code TEXT NOT NULL,
            name TEXT,
            status TEXT,
            trade_date TEXT,
            close REAL,
            cost REAL,
            shares REAL,
            market_value REAL,
            weight REAL,
            pnl REAL,
            pnl_pct REAL,
            risk TEXT,
            support REAL,
            stop REAL,
            pressure REAL,
            action_readiness TEXT,
            binding_constraint TEXT,
            technical_score REAL,
            position_score REAL,
            valuation_score REAL,
            liquidity_score REAL,
            atr14 REAL,
            atr_pct REAL,
            macd_dif REAL,
            macd_dea REAL,
            macd_hist REAL,
            obv REAL,
            volume_ma20 REAL,
            ma20_distance REAL,
            recommendation_rank INTEGER,
            recommendation_score REAL,
            recommendation_pool TEXT,
            pei_evidence_score REAL,
            pei_evidence_grade TEXT,
            strategy TEXT,
            ai_analysis TEXT,
            collected_at TEXT,
            PRIMARY KEY (run_id, code)
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS recommendation_signal (
            run_id TEXT NOT NULL,
            code TEXT NOT NULL,
            name TEXT,
            signal_date TEXT,
            recommendation_rank INTEGER,
            recommendation_score REAL,
            close REAL,
            risk TEXT,
            recommendation_pool TEXT,
            recommendation_reason TEXT,
            falsification_test TEXT,
            collected_at TEXT,
            PRIMARY KEY (run_id, code)
        )
        """
    )
    for table, columns in {
        "kline_daily": {
            "atr14": "REAL", "macd_dif": "REAL", "macd_dea": "REAL", "macd_hist": "REAL",
            "obv": "REAL", "volume_ma20": "REAL", "ma20_distance": "REAL",
        },
        "analysis_result": {
            "atr14": "REAL", "atr_pct": "REAL", "macd_dif": "REAL", "macd_dea": "REAL",
            "macd_hist": "REAL", "obv": "REAL", "volume_ma20": "REAL", "ma20_distance": "REAL",
            "pei_evidence_score": "REAL", "pei_evidence_grade": "TEXT",
        },
    }.items():
        existing = {row[1] for row in conn.execute(f"PRAGMA table_info({table})")}
        for column, ddl in columns.items():
            if column not in existing:
                conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} {ddl}")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_market_snapshot_code_date ON market_snapshot(code, trade_date)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_kline_daily_code_date ON kline_daily(code, trade_date)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_analysis_result_code_date ON analysis_result(code, trade_date)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_recommendation_signal_code_date ON recommendation_signal(code, signal_date)")
    return conn, db_path


def write_warehouse(base_dir, run_dir, run_time, enriched, recommendations, histories, market_rows, data_source_audit):
    conn, db_path = init_warehouse(base_dir)
    collected_at = run_time.isoformat(timespec="seconds")
    run_id = run_dir.name
    try:
        conn.executemany(
            """
            INSERT OR REPLACE INTO market_snapshot (
                code, trade_date, run_id, source, name, latest_price, prev_close, market_cap, float_market_cap,
                industry, pe_dynamic, pb, turnover_rate, change_pct, amplitude, roe, market_status,
                fetch_ok, skipped, error, source_url, collected_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    row.get("code"),
                    collected_at[:10],
                    run_id,
                    row.get("source") or "",
                    row.get("name"),
                    warehouse_float(row.get("latest_price")),
                    warehouse_float(row.get("prev_close")),
                    warehouse_float(row.get("market_cap")),
                    warehouse_float(row.get("float_market_cap")),
                    row.get("industry"),
                    warehouse_float(row.get("pe_dynamic")),
                    warehouse_float(row.get("pb")),
                    warehouse_float(row.get("turnover_rate")),
                    warehouse_float(row.get("change_pct")),
                    warehouse_float(row.get("amplitude")),
                    warehouse_float(row.get("roe")),
                    row.get("market_status"),
                    1 if row.get("fetch_ok") else 0,
                    1 if row.get("skipped") else 0,
                    row.get("error") or row.get("skipped_reason") or "",
                    row.get("source_url") or "",
                    collected_at,
                )
                for row in market_rows
                if row.get("code")
            ],
        )
        kline_rows = []
        for code, history in histories.items():
            history_source, _ = history_source_for_code(run_dir, code)
            for row in history:
                kline_rows.append((
                    code,
                    row.get("date"),
                    warehouse_float(row.get("open")),
                    warehouse_float(row.get("close")),
                    warehouse_float(row.get("high")),
                    warehouse_float(row.get("low")),
                    warehouse_float(row.get("volume")),
                    warehouse_float(row.get("amount")),
                    warehouse_float(row.get("amplitude")),
                    warehouse_float(row.get("ma5")),
                    warehouse_float(row.get("ma10")),
                    warehouse_float(row.get("ma20")),
                    warehouse_float(row.get("boll_upper")),
                    warehouse_float(row.get("boll_mid")),
                    warehouse_float(row.get("boll_lower")),
                    warehouse_float(row.get("ema5")),
                    warehouse_float(row.get("ema10")),
                    warehouse_float(row.get("ema20")),
                    warehouse_float(row.get("rsi")),
                    warehouse_float(row.get("atr14")),
                    warehouse_float(row.get("macd_dif")),
                    warehouse_float(row.get("macd_dea")),
                    warehouse_float(row.get("macd_hist")),
                    warehouse_float(row.get("obv")),
                    warehouse_float(row.get("volume_ma20")),
                    warehouse_float(row.get("ma20_distance")),
                    history_source,
                    run_id,
                    collected_at,
                ))
        conn.executemany(
            """
            INSERT OR REPLACE INTO kline_daily (
                code, trade_date, open, close, high, low, volume, amount, amplitude,
                ma5, ma10, ma20, boll_upper, boll_mid, boll_lower, ema5, ema10, ema20, rsi,
                atr14, macd_dif, macd_dea, macd_hist, obv, volume_ma20, ma20_distance,
                source, run_id, collected_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [row for row in kline_rows if row[0] and row[1]],
        )
        ledger_rows = []
        for row in data_source_audit:
            market_source = row.get("market_snapshot_source") or "unknown"
            history_source = row.get("history_source") or "unknown"
            ledger_rows.append((
                run_id, row.get("code"), "market_snapshot", market_source, row.get("market_snapshot_source_label"),
                1 if market_source == "network_latest" else 0,
                1 if market_source == "network_cache" else 0,
                warehouse_quality_level(market_source),
                row.get("analysis_impact") or "",
                row.get("market_error") or "",
                collected_at,
            ))
            ledger_rows.append((
                run_id, row.get("code"), "kline_daily", history_source, row.get("history_source_label"),
                1 if history_source == "network_latest" else 0,
                0,
                warehouse_quality_level(history_source),
                row.get("analysis_impact") or "",
                row.get("history_evidence") or "",
                collected_at,
            ))
        conn.executemany(
            """
            INSERT OR REPLACE INTO source_ledger (
                run_id, code, field_group, source, source_label, is_latest, is_cache, quality_level, impact, error, collected_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [row for row in ledger_rows if row[1]],
        )
        recommendation_rank_by_code = {row.get("code"): row for row in recommendations}
        analysis_rows = []
        for row in enriched:
            rank_row = recommendation_rank_by_code.get(row.get("code")) or row
            rank_value = rank_row.get("recommendation_rank")
            analysis_rows.append((
                run_id,
                row.get("code"),
                row.get("name"),
                row.get("status"),
                row.get("date"),
                warehouse_float(row.get("close")),
                warehouse_float(row.get("cost")),
                warehouse_float(row.get("shares")),
                warehouse_float(row.get("market_value")),
                warehouse_float(row.get("weight")),
                warehouse_float(row.get("pnl")),
                warehouse_float(row.get("pnl_pct")),
                row.get("risk"),
                warehouse_float(row.get("support")),
                warehouse_float(row.get("stop")),
                warehouse_float(row.get("pressure")),
                row.get("action_readiness"),
                row.get("binding_constraint"),
                warehouse_float(row.get("technical_score")),
                warehouse_float(row.get("position_score")),
                warehouse_float(row.get("valuation_score")),
                warehouse_float(row.get("liquidity_score")),
                warehouse_float(row.get("atr14")),
                warehouse_float(row.get("atr_pct")),
                warehouse_float(row.get("macd_dif")),
                warehouse_float(row.get("macd_dea")),
                warehouse_float(row.get("macd_hist")),
                warehouse_float(row.get("obv")),
                warehouse_float(row.get("volume_ma20")),
                warehouse_float(row.get("ma20_distance")),
                int(rank_value) if str(rank_value or "").isdigit() else None,
                warehouse_float(rank_row.get("recommendation_score")),
                rank_row.get("recommendation_pool") or "",
                warehouse_float(row.get("pei_evidence_score")),
                row.get("pei_evidence_grade") or "",
                row.get("strategy") or "",
                row.get("ai_analysis") or "",
                collected_at,
            ))
        conn.executemany(
            """
            INSERT OR REPLACE INTO analysis_result (
                run_id, code, name, status, trade_date, close, cost, shares, market_value, weight,
                pnl, pnl_pct, risk, support, stop, pressure, action_readiness, binding_constraint,
                technical_score, position_score, valuation_score, liquidity_score,
                atr14, atr_pct, macd_dif, macd_dea, macd_hist, obv, volume_ma20, ma20_distance,
                recommendation_rank,
                recommendation_score, recommendation_pool, pei_evidence_score, pei_evidence_grade,
                strategy, ai_analysis, collected_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [row for row in analysis_rows if row[1]],
        )
        signal_rows = []
        enriched_by_code = {row.get("code"): row for row in enriched}
        for row in recommendations:
            enriched_row = enriched_by_code.get(row.get("code")) or row
            rank_value = row.get("recommendation_rank")
            signal_rows.append((
                run_id,
                row.get("code"),
                row.get("name"),
                enriched_row.get("date") or collected_at[:10],
                int(rank_value) if str(rank_value or "").isdigit() else None,
                warehouse_float(row.get("recommendation_score")),
                warehouse_float(enriched_row.get("close")),
                row.get("risk"),
                row.get("recommendation_pool") or "",
                row.get("recommendation_reason") or "",
                row.get("falsification_test") or "",
                collected_at,
            ))
        conn.executemany(
            """
            INSERT OR REPLACE INTO recommendation_signal (
                run_id, code, name, signal_date, recommendation_rank, recommendation_score, close, risk,
                recommendation_pool, recommendation_reason, falsification_test, collected_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [row for row in signal_rows if row[1]],
        )
        conn.commit()
    finally:
        conn.close()
    return {
        "enabled": True,
        "path": str(db_path),
        "tables": ["market_snapshot", "kline_daily", "source_ledger", "analysis_result", "recommendation_signal"],
        "market_snapshot_rows": len(market_rows),
        "kline_rows": sum(len(v) for v in histories.values()),
        "analysis_rows": len(enriched),
        "recommendation_signal_rows": len(recommendations),
    }


def missing_input_rows(positions, results, errors):
    result_codes = {r["code"] for r in results}
    rows = []
    for code, pos in positions.items():
        if code in result_codes:
            continue
        reason = next((err for err in errors if err.startswith(f"{code}:")), f"{code}: no analyzable data")
        rows.append({
            "code": code,
            "name": pos.get("name") or code,
            "status": u("\\u6301\\u4ed3") if pos.get("is_holding") else u("\\u5173\\u6ce8"),
            "reason": reason.split(":", 1)[-1].strip(),
        })
    return rows


def data_gap_rows(results):
    rows = []
    for result in results:
        if result.get("risk") != CN["data_missing"]:
            continue
        rows.append({
            "code": result.get("code"),
            "name": result.get("name"),
            "status": result.get("status"),
            "reason": result.get("missing_evidence") or "数据不足",
        })
    return rows


def ai_prompt_payload(result):
    return {
        "code": result.get("code"),
        "name": result.get("name"),
        "status": result.get("status"),
        "industry": result.get("industry"),
        "close": result.get("close"),
        "cost": result.get("cost"),
        "shares": result.get("shares"),
        "pnl_pct": result.get("pnl_pct"),
        "risk": result.get("risk"),
        "risk_points": result.get("risk_points"),
        "technical_score": result.get("technical_score"),
        "position_score": result.get("position_score"),
        "valuation_score": result.get("valuation_score"),
        "liquidity_score": result.get("liquidity_score"),
        "support": result.get("support"),
        "stop": result.get("stop"),
        "pressure": result.get("pressure"),
        "r5": result.get("r5"),
        "r20": result.get("r20"),
        "rsi": result.get("rsi"),
        "pe_dynamic": result.get("pe_dynamic"),
        "pb": result.get("pb"),
        "thesis": result.get("thesis"),
        "valuation_anchor": result.get("valuation_anchor"),
        "catalysts": result.get("catalysts"),
        "action_rule": result.get("action_rule"),
        "missing_evidence": result.get("missing_evidence"),
        "strategy": result.get("strategy"),
    }


def extract_gemini_text(payload):
    if isinstance(payload, dict):
        parts = []
        for candidate in payload.get("candidates", []) or []:
            content = candidate.get("content") or {}
            for part in content.get("parts", []) or []:
                if part.get("text"):
                    parts.append(part["text"])
        if parts:
            return "\n".join(parts)
    return ""


def gemini_generate(api_key, model, prompt, max_tokens=1800, timeout=60):
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{urllib.parse.quote(model)}:generateContent?" + urllib.parse.urlencode({"key": api_key})
    body = {
        "systemInstruction": {
            "parts": [{"text": "你遵循 Public Equity Investing 框架，输出条件性分析，不构成投资建议。"}]
        },
        "contents": [{"role": "user", "parts": [{"text": prompt}]}],
        "generationConfig": {"maxOutputTokens": max_tokens, "temperature": 0.2},
    }
    req = urllib.request.Request(
        url,
        data=json.dumps(body).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def ai_error_code(exc):
    if isinstance(exc, urllib.error.HTTPError):
        return exc.code
    match = re.search(r"HTTP Error (\d+)", str(exc))
    return int(match.group(1)) if match else None


def retry_after_seconds(exc):
    if not isinstance(exc, urllib.error.HTTPError):
        return None
    value = exc.headers.get("Retry-After") if exc.headers else None
    if not value:
        return None
    seconds = as_float(value)
    if seconds is not None:
        return max(0.0, seconds)
    try:
        retry_at = datetime.strptime(value, "%a, %d %b %Y %H:%M:%S GMT")
        return max(0.0, (retry_at - datetime.utcnow()).total_seconds())
    except Exception:
        return None


def is_retryable_ai_error(exc):
    code = ai_error_code(exc)
    if code in (429, 500, 502, 503, 504):
        return True
    message = str(exc)
    return "Too Many Requests" in message or "rate" in message.lower() or "quota" in message.lower()


def is_rate_limit_error(exc):
    code = ai_error_code(exc)
    message = str(exc)
    return code == 429 or "Too Many Requests" in message or "rate" in message.lower() or "quota" in message.lower()


def backoff_delay(attempt, base_seconds, max_seconds, exc):
    server_wait = retry_after_seconds(exc)
    exponential = base_seconds * (2 ** attempt)
    jitter = random.uniform(0, max(base_seconds, exponential * 0.25))
    delay = exponential + jitter
    if server_wait is not None:
        delay = max(delay, server_wait)
    return min(max_seconds, delay)


def gemini_with_retry(api_key, model, prompt, retries, wait_seconds, max_wait_seconds, errors, label):
    last_exc = None
    for attempt in range(max(retries, 1)):
        try:
            return gemini_generate(api_key, model, prompt)
        except Exception as exc:
            last_exc = exc
            if attempt >= retries - 1 or not is_retryable_ai_error(exc):
                break
            sleep_for = backoff_delay(attempt, wait_seconds, max_wait_seconds, exc)
            errors.append(f"{label} ai retry {attempt + 1}/{retries}: {exc}; exponential backoff wait {sleep_for:.1f}s")
            time.sleep(sleep_for)
    raise last_exc


def parse_ai_batch_text(text):
    text = (text or "").strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    try:
        data = json.loads(text)
    except Exception:
        match = re.search(r"\[[\s\S]*\]", text)
        if not match:
            return []
        data = json.loads(match.group(0))
    if isinstance(data, dict):
        data = data.get("items") or data.get("results") or []
    return data if isinstance(data, list) else []


def apply_ai_text(row, text):
    row["ai_analysis"] = text


def apply_ai_analysis(rows, args, run_dir, errors):
    if not getattr(args, "ai_analysis", False):
        return
    api_key = os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")
    if not api_key:
        note = "AI analysis skipped: GEMINI_API_KEY or GOOGLE_API_KEY is not set."
        errors.append(note)
        for row in rows:
            row["ai_analysis"] = note
        return
    analyzable_rows = [row for row in rows if row.get("risk") != CN["data_missing"]]
    skipped_rows = [row for row in rows if row.get("risk") == CN["data_missing"]]
    skip_note = "AI analysis skipped: 数据不足，缺少可用于复盘的历史行情。"
    for row in skipped_rows:
        row["ai_analysis"] = skip_note
    model = getattr(args, "ai_model", "gemini-2.0-flash")
    batch_size = max(1, getattr(args, "ai_batch_size", 5))
    retries = max(1, getattr(args, "ai_retries", 3))
    wait_seconds = max(1.0, getattr(args, "ai_retry_wait", 12.0))
    max_wait_seconds = max(wait_seconds, getattr(args, "ai_max_retry_wait", 120.0))
    request_interval = max(0.0, getattr(args, "ai_request_interval", 8.0))
    ai_rows = [{"code": row["code"], "name": row["name"], "ai_analysis": skip_note, "skipped": True} for row in skipped_rows]
    last_request_at = 0.0

    def throttle_ai_request():
        nonlocal last_request_at
        elapsed = time.monotonic() - last_request_at
        if last_request_at and elapsed < request_interval:
            time.sleep(request_interval - elapsed)
        last_request_at = time.monotonic()

    for start in range(0, len(analyzable_rows), batch_size):
        batch = analyzable_rows[start:start + batch_size]
        payload_rows = [ai_prompt_payload(row) for row in batch]
        prompt = (
            "你是公共股票投资分析助手。请基于下列多只股票的结构化数据，为每只股票给出中文复盘结论。"
            "必须只返回 JSON 数组，不要返回 Markdown。数组每项格式："
            "{\"code\":\"股票代码\",\"analysis\":\"不超过180字，包含核心判断、需要补充的证据、下一次复盘的证伪条件；不要给确定性买卖指令\"}。"
            "数据如下："
            + json.dumps(payload_rows, ensure_ascii=False)
        )
        label = "batch " + ",".join(row["code"] for row in batch)
        try:
            throttle_ai_request()
            payload = gemini_with_retry(api_key, model, prompt, retries, wait_seconds, max_wait_seconds, errors, label)
            text = extract_gemini_text(payload) or ""
            parsed = parse_ai_batch_text(text)
            by_code = {
                normalize_code(item.get("code")): item.get("analysis")
                for item in parsed
                if isinstance(item, dict) and item.get("code") and item.get("analysis")
            }
            if len(by_code) < len(batch):
                raise ValueError("Gemini batch response missing one or more stock analyses.")
            for row in batch:
                analysis = by_code.get(row["code"]) or "Gemini analysis returned no text for this stock."
                apply_ai_text(row, analysis)
                ai_rows.append({"code": row["code"], "name": row["name"], "ai_analysis": analysis, "batch": label})
        except Exception as batch_exc:
            if is_rate_limit_error(batch_exc):
                text = f"AI analysis deferred: Gemini rate limit after exponential backoff ({batch_exc}). 请稍后重跑，或调大 --ai-request-interval / --ai-max-retry-wait。"
                errors.append(f"{label} ai rate limited after retries; skip per-stock fallback to avoid more RPM usage: {batch_exc}")
                for row in batch:
                    apply_ai_text(row, text)
                    ai_rows.append({"code": row["code"], "name": row["name"], "ai_analysis": text, "rate_limited": True, "batch": label})
                continue
            errors.append(f"{label} ai batch failed: {batch_exc}; fallback to per-stock retry")
            for row in batch:
                prompt = (
                    "你是公共股票投资分析助手。请基于给定结构化数据，用中文给出不超过180字的复盘结论，"
                    "必须包含：1）核心判断；2）需要补充的证据；3）下一次复盘的证伪条件。"
                    "不要给出确定性买卖指令。数据如下："
                    + json.dumps(ai_prompt_payload(row), ensure_ascii=False)
                )
                try:
                    throttle_ai_request()
                    payload = gemini_with_retry(api_key, model, prompt, retries, wait_seconds, max_wait_seconds, errors, row["code"])
                    analysis = extract_gemini_text(payload) or "Gemini analysis returned no text."
                    apply_ai_text(row, analysis)
                    ai_rows.append({"code": row["code"], "name": row["name"], "ai_analysis": analysis, "fallback": True})
                except Exception as exc:
                    text = f"AI analysis failed after batch and retry: {exc}"
                    apply_ai_text(row, text)
                    errors.append(f"{row['code']} ai: {exc}")
                    ai_rows.append({"code": row["code"], "name": row["name"], "ai_analysis": text, "fallback": True})
    write_json(run_dir / "ai_analysis.json", {
        "provider": "google_ai_studio_gemini",
        "model": model,
        "batch_size": batch_size,
        "retries": retries,
        "retry_wait": wait_seconds,
        "max_retry_wait": max_wait_seconds,
        "request_interval": request_interval,
        "backoff": "exponential_with_jitter_and_retry_after",
        "skipped_data_missing": len(skipped_rows),
        "items": ai_rows,
    })


def summary_table(rows, mode):
    if not rows:
        return "<p class='muted'>暂无可展示股票。</p>"
    body = []
    for r in rows:
        rec_rank = r.get("recommendation_rank") or ""
        rec_score = "" if r.get("recommendation_score") is None else str(r.get("recommendation_score"))
        rec_reason = r.get("recommendation_reason") or ""
        rec_pool = r.get("recommendation_pool") or ""
        key_level = f"支撑 {fmt_num(r.get('support')) or '-'} / 风控 {fmt_num(r.get('stop')) or '-'} / 压力 {fmt_num(r.get('pressure')) or '-'}"
        position_text = "-"
        if r.get("shares"):
            position_text = f"{fmt_num(r.get('shares'), 0)}股 / {fmt_pct(r.get('weight')) or '-'}"
        body.append(
            "<tr>"
            f"<td>{linked_name(r)}<br><span class='muted'>{html.escape(r['code'])}</span></td>"
            f"<td>{html.escape(r.get('status') or '')}</td>"
            f"<td>{html.escape(str(r.get('industry') or ''))}</td>"
            f"<td>{fmt_num(r.get('close'))}</td>"
            f"<td>{position_text}</td>"
            f"<td>{fmt_pct(r.get('pnl_pct'))}</td>"
            f"<td>{fmt_pct(r.get('r5'))}</td>"
            f"<td>{key_level}</td>"
            f"<td><span class='badge' style='background:{RISK_COLOR[r['risk']]}'>{html.escape(r['risk'])}</span></td>"
            f"<td>{r['technical_score']}/{r['position_score']}/{r['valuation_score']}/{r['liquidity_score']}</td>"
            f"<td><span class='summary-readiness'>{html.escape(readiness_summary(r))}</span></td>"
            f"<td>{html.escape(constraint_with_levels(r))}</td>"
            f"<td>{html.escape(point_action_summary(r))}</td>"
        )
        if mode == "recommendation":
            body.append(
                f"<td>{rec_rank}</td>"
                f"<td>{html.escape(rec_score)}</td>"
                f"<td>{html.escape(rec_pool)}</td>"
                f"<td>{html.escape(rec_reason)}</td>"
            )
        body.append("</tr>")
    extra_head = ""
    if mode == "recommendation":
        extra_head = "<th>推荐排序</th><th>推荐分</th><th>推荐来源</th><th>推荐理由</th>"
    return (
        "<table><thead><tr><th>名称</th><th>状态</th><th>行业</th><th>现价</th><th>持仓/权重</th>"
        "<th>浮盈亏</th><th>5D</th><th>关键点位</th><th>风险</th><th>技/仓/估/流</th><th>可执行性总结</th>"
        f"<th>主要约束</th><th>策略</th>{extra_head}</tr></thead><tbody>{''.join(body)}</tbody></table>"
    )


def missing_table(rows):
    if not rows:
        return ""
    body = []
    for row in rows:
        body.append(
            "<tr>"
            f"<td>{html.escape(row.get('code') or '')}</td>"
            f"<td>{html.escape(row.get('name') or '')}</td>"
            f"<td>{html.escape(row.get('status') or '')}</td>"
            f"<td>{html.escape(row.get('reason') or '')}</td>"
            "</tr>"
        )
    return (
        "<h2>数据不足的输入股票</h2>"
        "<p class='muted'>以下股票已在输入中出现，并已保留在报告中；但本次没有足够历史行情，因此暂不生成技术点位和完整策略。</p>"
        f"<table><thead><tr><th>代码</th><th>名称</th><th>输入状态</th><th>原因</th></tr></thead><tbody>{''.join(body)}</tbody></table>"
    )


def stock_detail_html(result, meta):
    title = f"{result['name']} {result['code']} - 股票详细分析"
    industry = result.get("industry") or "未获取"
    status = result.get("status") or ""
    market_cap = fmt_money(result.get("market_cap")) or "未获取"
    float_market_cap = fmt_money(result.get("float_market_cap")) or "未获取"
    pe_text = fmt_num(result.get("pe_dynamic")) or "未获取"
    pb_text = fmt_num(result.get("pb")) or "未获取"
    roe_text = fmt_pct(result.get("roe")) or "未获取"
    position_value = fmt_money(result.get("market_value")) or "-"
    weight_text = fmt_pct(result.get("weight")) or "-"
    pnl_text = fmt_money(result.get("pnl")) or "-"
    pnl_pct_text = fmt_pct(result.get("pnl_pct")) or "-"
    data_gap_fields = []
    if not result.get("industry"):
        data_gap_fields.append("行业")
    if result.get("market_cap") is None:
        data_gap_fields.append("总市值")
    if result.get("float_market_cap") is None:
        data_gap_fields.append("流通市值")
    if result.get("pe_dynamic") is None and not is_fund_like(result.get("code") or "", result.get("name") or ""):
        data_gap_fields.append("PE")
    if result.get("pb") is None and not is_fund_like(result.get("code") or "", result.get("name") or ""):
        data_gap_fields.append("PB")
    gap_note = f"本次仍缺少：{'、'.join(data_gap_fields)}，需要在做投资判断前补齐。" if data_gap_fields else ""
    company_note = (
        f"{result['name']}（{result['code']}）当前在本报告中归类为“{status}”。"
        f"行业信息为“{industry}”，总市值 {market_cap}，流通市值 {float_market_cap}，"
        f"动态 PE {pe_text}，PB {pb_text}，ROE {roe_text}。{gap_note}"
    )
    state_note = (
        f"当前风险等级为“{result['risk']}”，主要约束是“{result.get('binding_constraint') or '暂无明显单一约束'}”。"
        f"可执行性结论为“{result.get('action_readiness') or ''}”。{readiness_guidance(result)}"
    )
    recommendation_note = result.get("recommendation_reason") or "该股票不是本次每日推荐候选，主要用于持仓或观察复盘。"
    falsification_note = result.get("falsification_test") or "若价格跌破风控参考位、风险分上升，或投资假设/催化剂被证伪，应重新评估。"
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>{html.escape(title)}</title><style>{report_css()}</style></head>
<body><main>
<p class="top-nav"><a href="report.html">返回汇总页</a></p>
<h1>{html.escape(result["name"])} <span class="muted">{html.escape(result["code"])}</span></h1>
<div class="muted">执行时间: {meta['run_time']} | 最新交易日: {meta['latest_trade_date']} | 状态: {html.escape(status)}</div>
<div class="profile-grid">
<div><b>标的状态</b><span>{html.escape(status)}</span></div>
<div><b>行业</b><span>{html.escape(industry)}</span></div>
<div><b>风险等级</b><span>{html.escape(result["risk"])}</span></div>
<div><b>可执行性</b><span>{html.escape(readiness_summary(result))}</span></div>
<div><b>总市值</b><span>{market_cap}</span></div>
<div><b>流通市值</b><span>{float_market_cap}</span></div>
<div><b>PE / PB</b><span>{pe_text} / {pb_text}</span></div>
<div><b>ROE</b><span>{roe_text}</span></div>
<div><b>PEI证据分</b><span>{fmt_num(result.get("pei_evidence_score"), 1) or "-"}</span></div>
<div><b>证据等级</b><span>{html.escape(result.get("pei_evidence_grade") or "-")}</span></div>
</div>
<div class="profile-grid">
<div><b>持仓成本</b><span>{fmt_num(result.get("cost")) or "-"}</span></div>
<div><b>持仓份额</b><span>{fmt_num(result.get("shares"), 0) or "-"}</span></div>
<div><b>持仓市值</b><span>{position_value}</span></div>
<div><b>组合权重</b><span>{weight_text}</span></div>
<div><b>浮动盈亏</b><span>{pnl_text}</span></div>
<div><b>浮盈亏比例</b><span>{pnl_pct_text}</span></div>
<div><b>推荐排序</b><span>{result.get("recommendation_rank") or "-"}</span></div>
<div><b>推荐分</b><span>{"" if result.get("recommendation_score") is None else result.get("recommendation_score")}</span></div>
</div>
<div class="profile-grid">
<div><b>ATR14</b><span>{fmt_num(result.get("atr14")) or "-"}</span></div>
<div><b>ATR%</b><span>{fmt_pct(result.get("atr_pct")) or "-"}</span></div>
<div><b>MACD柱</b><span>{fmt_num(result.get("macd_hist")) or "-"}</span></div>
<div><b>OBV</b><span>{fmt_num(result.get("obv"), 0) or "-"}</span></div>
<div><b>量能MA20</b><span>{fmt_num(result.get("volume_ma20"), 0) or "-"}</span></div>
<div><b>MA20偏离</b><span>{fmt_pct(result.get("ma20_distance")) or "-"}</span></div>
</div>
<div class="analysis-grid">
<div class="analysis-panel"><h3>公司/标的情况</h3><p>{html.escape(company_note)}</p></div>
<div class="analysis-panel"><h3>当前状态解读</h3><p>{html.escape(state_note)}</p></div>
</div>
<section class="stock-detail">
<div class="detail-head"><div><h3>趋势与关键点位</h3><p class="muted">风险: {html.escape(result["risk"])} | 主要约束: {html.escape(result.get("binding_constraint") or "")}</p></div><div class="price-box"><b>当前</b><span>{fmt_num(result.get("close"))}</span></div></div>
{trend_chart_svg(result)}
<div class="metric-strip">
<div><b>1日涨跌</b><span>{fmt_pct(result.get("r1")) or "-"}</span></div>
<div><b>5日涨跌</b><span>{fmt_pct(result.get("r5")) or "-"}</span></div>
<div><b>20日回撤</b><span>{fmt_pct(result.get("drawdown20")) or "-"}</span></div>
<div><b>RSI</b><span>{fmt_num(result.get("rsi")) or "-"}</span></div>
<div><b>量比</b><span>{fmt_num(result.get("vol_ratio")) or "-"}</span></div>
</div>
<div class="level-grid">
<div><b>成本</b><span>{fmt_num(result.get("cost")) or "-"}</span></div>
<div><b>支撑</b><span>{fmt_num(result.get("support"))}</span></div>
<div><b>止损</b><span>{fmt_num(result.get("stop"))}</span></div>
<div><b>压力</b><span>{fmt_num(result.get("pressure"))}</span></div>
<div><b>止损组合损失</b><span>{fmt_pct(result.get("stop_loss_pct_of_portfolio")) or "-"}</span></div>
<div><b>压力场景损失</b><span>{fmt_pct(result.get("stress_loss_pct_of_portfolio")) or "-"}</span></div>
</div>
<div class="pei-grid">
<div><b>投资假设</b><p>{html.escape(result.get("thesis") or "未提供")}</p></div>
<div><b>估值锚</b><p>{html.escape(result.get("valuation_anchor") or "未提供")}</p></div>
<div><b>催化剂</b><p>{html.escape(result.get("catalysts") or "未提供")}</p></div>
<div><b>逻辑失效</b><p>{html.escape(result.get("thesis_break_trigger") or "未提供")}</p></div>
<div><b>行动规则</b><p>{html.escape(result.get("action_rule") or "未提供")}</p></div>
<div><b>可执行性</b><p><strong>{html.escape(result.get("action_readiness") or "")}</strong><br>{html.escape(readiness_guidance(result))}</p></div>
</div>
<p class="detail-note"><b>核心风险：</b>{html.escape(result.get("reasons") or "")}</p>
<p class="detail-note"><b>策略：</b>{html.escape(result.get("strategy") or "")}</p>
<p class="detail-note"><b>AI 复盘结论：</b>{html.escape(result.get("ai_analysis") or "未启用 AI 分析；如需启用，请配置 GEMINI_API_KEY 后增加 --ai-analysis。")}</p>
<p class="detail-note"><b>推荐理由：</b>{html.escape(recommendation_note)}</p>
<p class="detail-note"><b>证伪条件：</b>{html.escape(falsification_note)}</p>
</section>
</main></body></html>"""


def summary_report_html(input_results, recommendations, meta):
    title = "股票风险与 Public Equity Investing 策略报告"
    sorted_inputs = sorted(input_results, key=lambda x: (RISK_ORDER[x["risk"]], -x["risk_points"], x["status"]))
    sorted_recs = sorted(recommendations, key=lambda x: x.get("recommendation_rank") or 999)
    counts = {risk: sum(1 for r in input_results if r["risk"] == risk) for risk in RISK_ORDER}
    cards = "".join(f"<div><b>{html.escape(k)}</b><span>{v}</span></div>" for k, v in counts.items())
    holding_count = sum(1 for r in input_results if r["status"] == u("\\u6301\\u4ed3"))
    rec_note = (
        "每日推荐候选优先从 A 股候选池中预筛，再按 Public Equity Investing 结果排序；若全市场候选获取失败，则回退到本地候选或输入股票补足。"
        "推荐是未来一段时间优先研究/复盘候选，不是买入指令；请重点检查推荐来源、推荐理由、数据来源和证伪条件。"
    )
    if not sorted_recs:
        rec_note += " 当前没有输入之外的可分析候选。"
    missing_rows = meta.get("missing_inputs", [])
    gap_rows = meta.get("data_gaps", [])
    readiness_html = readiness_brief_html(meta.get("readiness_brief"))
    source_audit_html = data_source_audit_html(meta.get("data_source_audit") or [])
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>{title}</title><style>{report_css()}</style></head>
<body><main>
<h1>{title}</h1>
<div class="muted">执行时间: {meta['run_time']} | 最新交易日: {meta['latest_trade_date']} | 数据源: user input + Eastmoney + workbook fallback</div>
<div class="cards"><div><b>输入股票</b><span>{len(input_results)}</span></div><div><b>持仓</b><span>{holding_count}</span></div><div><b>推荐候选</b><span>{len(sorted_recs)}</span></div>{cards}</div>
<p class="muted">本报告按 Public Equity Investing 框架将技术面、持仓损益、估值、流动性、投资假设、催化剂和证伪条件纳入条件性风险提示，不构成投资建议。</p>
{readiness_html}
{source_audit_html}
<h2>输入股票汇总</h2>
{summary_table(sorted_inputs, "input")}
{missing_table(gap_rows or missing_rows)}
<h2>每日推荐候选</h2>
<p class="muted">{rec_note}</p>
{summary_table(sorted_recs, "recommendation")}
</main></body></html>"""


def write_html_reports(input_results, recommendations, meta, run_dir):
    all_rows = {}
    for row in input_results + recommendations:
        all_rows[row["code"]] = row
    for row in all_rows.values():
        (run_dir / detail_filename(row["code"])).write_text(stock_detail_html(row, meta), encoding="utf-8")
    (run_dir / "report.html").write_text(summary_report_html(input_results, recommendations, meta), encoding="utf-8")


def collect_data(codes, positions, workbook_histories, run_dir, no_network, history_days, request_interval=1.2, data_timeout=6.0, data_retries=2, max_consecutive_failures=6, prior_market_snapshots=None, providers=None, progress=None):
    market_rows, history_map, errors = [], {}, []
    prior_market_snapshots = prior_market_snapshots or {}
    providers = providers or ["eastmoney"]
    unique_codes = list(dict.fromkeys(codes))
    last_request_at = 0.0
    consecutive_failures = 0
    network_suspended = False

    def progress_log(message):
        if progress:
            progress(message)

    def throttle_data_request():
        nonlocal last_request_at
        interval = max(0.0, request_interval)
        elapsed = time.monotonic() - last_request_at
        if last_request_at and elapsed < interval:
            time.sleep(interval - elapsed)
        last_request_at = time.monotonic()

    progress_log(f"data collection started: codes={len(unique_codes)} providers={','.join(providers)} no_network={no_network}")
    for idx, code in enumerate(unique_codes, start=1):
        progress_log(f"[{idx}/{len(unique_codes)}] {code} start")
        stock_dir = run_dir / "raw" / code
        stock_dir.mkdir(parents=True, exist_ok=True)
        write_json(stock_dir / "input_position.json", positions.get(code, {"code": code}))
        market = {"code": code, "fetch_ok": False, "source": "network_skipped" if no_network else "eastmoney_push2", "skipped": bool(no_network)}
        history = workbook_histories.get(code, [])
        kline_raw = {"source": "workbook_fallback", "raw": None}
        if network_suspended:
            progress_log(f"[{idx}/{len(unique_codes)}] {code} network suspended, using fallback if available")
            market = {
                "code": code,
                "fetch_ok": False,
                "source": "network_suspended",
                "skipped": True,
                "skipped_reason": f"online collection suspended after {consecutive_failures} consecutive failures",
                "error": "network suspended for this run",
            }
            kline_raw = {"source": "network_suspended", "raw": None}
        elif not no_network:
            try:
                progress_log(f"[{idx}/{len(unique_codes)}] {code} market snapshot request")
                throttle_data_request()
                market = fetch_market_snapshot_by_providers(code, providers, timeout=data_timeout, retries=data_retries)
                progress_log(f"[{idx}/{len(unique_codes)}] {code} market snapshot ok source={market.get('source')}")
                consecutive_failures = 0
            except Exception as exc:
                cached = prior_market_snapshots.get(code)
                if cached:
                    market = dict(cached)
                    market["error"] = f"{exc}; using previous successful snapshot"
                    errors.append(f"{code} market: {exc}; using cached snapshot")
                    progress_log(f"[{idx}/{len(unique_codes)}] {code} market snapshot failed, cached fallback: {exc}")
                else:
                    market = {"code": code, "fetch_ok": False, "error": str(exc), "source": "eastmoney_push2"}
                    errors.append(f"{code} market: {exc}")
                    progress_log(f"[{idx}/{len(unique_codes)}] {code} market snapshot failed: {exc}")
                consecutive_failures += 1
            try:
                if consecutive_failures < max_consecutive_failures:
                    progress_log(f"[{idx}/{len(unique_codes)}] {code} kline request")
                    throttle_data_request()
                    history, kline_raw = fetch_kline_history_by_providers(code, providers, days=history_days, timeout=data_timeout, retries=data_retries)
                    progress_log(f"[{idx}/{len(unique_codes)}] {code} kline ok source={kline_raw.get('source')} rows={len(history)}")
                    consecutive_failures = 0
            except Exception as exc:
                errors.append(f"{code} kline: {exc}")
                progress_log(f"[{idx}/{len(unique_codes)}] {code} kline failed: {exc}")
                consecutive_failures += 1
            if consecutive_failures >= max_consecutive_failures:
                network_suspended = True
                errors.append(f"online data collection suspended after {consecutive_failures} consecutive failures")
                progress_log(f"online data collection suspended after {consecutive_failures} consecutive failures")
        else:
            kline_raw = {"source": "network_skipped", "raw": None}
            progress_log(f"[{idx}/{len(unique_codes)}] {code} network skipped")
        write_json(stock_dir / "market_snapshot_raw.json", market)
        market_rows.append(market)
        if not history:
            write_json(stock_dir / "kline_raw.json", kline_raw)
            errors.append(f"{code}: no history available")
            progress_log(f"[{idx}/{len(unique_codes)}] {code} no usable history")
            continue
        write_json(stock_dir / "kline_raw.json", kline_raw)
        write_csv(stock_dir / "history_prices.csv", history, [
            "code", "date", "open", "close", "high", "low", "volume", "amount", "amplitude",
            "ma5", "ma10", "ma20", "boll_upper", "boll_mid", "boll_lower", "ema5", "ema10", "ema20", "rsi",
            "atr14", "macd_dif", "macd_dea", "macd_hist", "obv", "volume_ma20", "ma20_distance",
        ])
        history_map[code] = history
        progress_log(f"[{idx}/{len(unique_codes)}] {code} done history_rows={len(history)} market_source={market.get('source')}")
    progress_log(f"data collection finished: market_rows={len(market_rows)} histories={len(history_map)} errors={len(errors)}")
    return market_rows, history_map, errors


def write_outputs(results, recommendation_results, histories, market_rows, positions, thesis_data, run_dir, run_time, errors, args=None, readiness_brief=None, auto_thesis_drafts=None):
    latest_trade_date = max(r["date"] for r in results)
    base = {
        "run_id": run_dir.name,
        "run_time": run_time.isoformat(timespec="seconds"),
        "latest_trade_date": latest_trade_date,
    }
    missing_rows = missing_input_rows(positions, results, errors)
    gap_rows = data_gap_rows(results)
    data_source_audit = build_data_source_audit(results, market_rows, histories, run_dir, run_time)
    html_meta = {**base, "missing_inputs": missing_rows, "data_gaps": gap_rows, "readiness_brief": readiness_brief, "data_source_audit": data_source_audit}
    rec_limit = getattr(args, "recommendation_limit", 5)
    recommendations = build_recommendations([r for r in recommendation_results if r.get("risk") != CN["data_missing"]], limit=rec_limit)
    for r in recommendations:
        r["recommendation_pool"] = "A股全市场预筛" if args and getattr(args, "recommendation_universe", "") == "a_share" else "输入外候选"
    if len(recommendations) < rec_limit:
        used_codes = {r["code"] for r in recommendations}
        fillers = build_recommendations(
            [r for r in results if r.get("risk") != CN["data_missing"] and r["code"] not in used_codes],
            limit=rec_limit - len(recommendations),
        )
        for filler in fillers:
            filler["recommendation_pool"] = "输入股票补足"
            filler["recommendation_rank"] = len(recommendations) + 1
            recommendations.append(filler)
    recommendation_map = {r["code"]: r for r in recommendations}
    enriched = []
    for r in results:
        row = dict(r)
        row.pop("sparkline", None)
        row["readiness_guidance"] = readiness_guidance(r)
        recommendation = recommendation_map.get(r["code"])
        if recommendation:
            row["recommendation_rank"] = recommendation["recommendation_rank"]
            row["recommendation_score"] = recommendation["recommendation_score"]
            row["recommendation_reason"] = recommendation["recommendation_reason"]
            row["falsification_test"] = recommendation["falsification_test"]
            row["recommendation_pool"] = recommendation.get("recommendation_pool")
        else:
            row["recommendation_rank"] = ""
            row["recommendation_score"] = ""
            row["recommendation_reason"] = ""
            row["falsification_test"] = ""
            row["recommendation_pool"] = ""
        row.update(base)
        enriched.append(row)
    fields = list(base) + [
        "code", "name", "status", "date", "industry", "close", "cost", "shares", "market_value", "weight", "pnl", "pnl_pct",
        "pe_dynamic", "pb", "roe", "market_cap", "float_market_cap", "turnover_rate", "risk", "risk_points",
        "technical_score", "position_score", "valuation_score", "liquidity_score", "r1", "r5", "r10", "r20",
        "rsi", "vol_ratio", "boll_pos", "drawdown20", "vol20", "atr14", "atr_pct", "macd_dif", "macd_dea",
        "macd_hist", "obv", "volume_ma20", "ma20_distance", "support", "stop", "pressure", "ma5", "ma10", "ma20",
        "stop_loss_amount", "stop_loss_pct_of_portfolio", "stress_move_pct", "stress_loss_amount", "stress_loss_pct_of_portfolio",
        "binding_constraint", "retained_exposure", "unwanted_risk", "action_readiness", "readiness_guidance",
        "pei_evidence_score", "pei_evidence_grade", "missing_evidence",
        "thesis", "intended_exposure", "thesis_break_trigger", "re_underwrite_trigger", "valuation_anchor",
        "catalysts", "add_rule", "trim_rule", "exit_rule", "action_rule",
        "recommendation_rank", "recommendation_score", "recommendation_reason", "falsification_test", "recommendation_pool",
        "ai_analysis", "reasons", "strategy",
    ]
    write_csv(run_dir / "stock_risk_strategy.csv", enriched, fields)
    write_jsonl(run_dir / "stock_risk_strategy.jsonl", enriched)
    recommendation_rows = []
    for r in recommendations:
        recommendation_rows.append({
            **base,
            "recommendation_rank": r["recommendation_rank"],
            "code": r["code"],
            "name": r["name"],
            "status": r["status"],
            "industry": r.get("industry"),
            "risk": r["risk"],
            "recommendation_score": r["recommendation_score"],
            "recommendation_reason": r["recommendation_reason"],
            "falsification_test": r["falsification_test"],
            "recommendation_pool": r.get("recommendation_pool"),
            "action_rule": r.get("action_rule"),
            "thesis": r.get("thesis"),
            "valuation_anchor": r.get("valuation_anchor"),
            "catalysts": r.get("catalysts"),
        })
    recommendation_fields = [
        *list(base), "recommendation_rank", "code", "name", "status", "industry", "risk",
        "recommendation_score", "recommendation_reason", "falsification_test", "recommendation_pool", "action_rule",
        "thesis", "valuation_anchor", "catalysts",
    ]
    write_csv(run_dir / "daily_recommendations.csv", recommendation_rows, recommendation_fields)
    write_jsonl(run_dir / "daily_recommendations.jsonl", recommendation_rows)
    backtest_rows = []
    result_by_code = {row.get("code"): row for row in enriched}
    for row in recommendations:
        result_row = result_by_code.get(row.get("code")) or row
        backtest_rows.append({
            **base,
            "signal_date": result_row.get("date") or latest_trade_date,
            "code": row.get("code"),
            "name": row.get("name"),
            "recommendation_rank": row.get("recommendation_rank"),
            "recommendation_score": row.get("recommendation_score"),
            "close": result_row.get("close"),
            "risk": row.get("risk"),
            "pei_evidence_score": result_row.get("pei_evidence_score"),
            "pei_evidence_grade": result_row.get("pei_evidence_grade"),
            "recommendation_pool": row.get("recommendation_pool"),
            "recommendation_reason": row.get("recommendation_reason"),
            "falsification_test": row.get("falsification_test"),
        })
    backtest_fields = [
        *list(base), "signal_date", "code", "name", "recommendation_rank", "recommendation_score",
        "close", "risk", "pei_evidence_score", "pei_evidence_grade", "recommendation_pool",
        "recommendation_reason", "falsification_test",
    ]
    write_csv(run_dir / "recommendation_backtest_seed.csv", backtest_rows, backtest_fields)
    write_jsonl(run_dir / "recommendation_backtest_seed.jsonl", backtest_rows)
    write_csv(run_dir / "missing_inputs.csv", missing_rows, ["code", "name", "status", "reason"])
    write_csv(run_dir / "data_gaps.csv", gap_rows, ["code", "name", "status", "reason"])
    readiness_items = (readiness_brief or {}).get("items", [])
    write_csv(run_dir / "readiness_brief.csv", readiness_items, ["code", "name", "status", "category", "severity", "reason", "action", "evidence"])
    write_json(run_dir / "readiness_brief.json", readiness_brief or {"items": []})
    write_csv(run_dir / "data_source_audit.csv", data_source_audit, [
        "code", "name", "status", "latest_trade_date", "history_source", "history_source_label",
        "market_snapshot_source", "market_snapshot_source_label", "market_fetch_ok", "market_error",
        "analysis_impact_level", "analysis_impact", "history_evidence",
    ])
    write_json(run_dir / "data_source_audit.json", {"items": data_source_audit})
    write_json(run_dir / "auto_thesis_drafts.json", {"securities": auto_thesis_drafts or {}})
    write_csv(run_dir / "network_market_snapshot.csv", market_rows, [
        "code", "source", "name", "latest_price", "prev_close", "market_cap", "float_market_cap", "industry",
        "pe_dynamic", "pb", "turnover_rate", "change_pct", "amplitude", "roe", "market_status", "fetch_ok", "skipped", "error", "source_url",
    ])
    history_rows = []
    for code, history in histories.items():
        for row in history:
            history_rows.append({"run_id": run_dir.name, **row})
    write_csv(run_dir / "history_prices.csv", history_rows, [
        "run_id", "code", "date", "open", "close", "high", "low", "volume", "amount", "amplitude",
        "ma5", "ma10", "ma20", "boll_upper", "boll_mid", "boll_lower", "ema5", "ema10", "ema20", "rsi",
        "atr14", "macd_dif", "macd_dea", "macd_hist", "obv", "volume_ma20", "ma20_distance",
    ])
    write_json(run_dir / "input_positions.json", {"positions": list(positions.values())})
    write_json(run_dir / "input_thesis.json", {"securities": thesis_data})
    warehouse_status = {"enabled": False}
    if args and not getattr(args, "no_warehouse", False):
        try:
            enriched_codes = {row.get("code") for row in enriched}
            warehouse_analysis_rows = enriched + [row for row in recommendation_rows if row.get("code") not in enriched_codes]
            warehouse_status = write_warehouse(
                getattr(args, "warehouse_dir", r"F:\dataStorage"),
                run_dir,
                run_time,
                warehouse_analysis_rows,
                recommendations,
                histories,
                market_rows,
                data_source_audit,
            )
        except Exception as exc:
            warehouse_status = {
                "enabled": True,
                "path": str(Path(getattr(args, "warehouse_dir", r"F:\dataStorage")) / "stock_analysis.db"),
                "error": str(exc),
            }
            errors.append(f"warehouse write failed: {exc}")
    summary = {
        **base,
        "security_count": len(results),
        "holding_count": sum(1 for r in results if r["status"] == u("\\u6301\\u4ed3")),
        "recommendation_source_count": len(recommendation_results),
        "missing_input_count": len(missing_rows),
        "missing_inputs": missing_rows,
        "data_gap_count": len(gap_rows),
        "data_gaps": gap_rows,
        "readiness_brief": readiness_brief,
        "data_source_audit": data_source_audit,
        "auto_thesis_draft_count": len(auto_thesis_drafts or {}),
        "risk_counts": {risk: sum(1 for r in results if r["risk"] == risk) for risk in RISK_ORDER},
        "recommendation_count": len(recommendations),
        "risk_budget_pct": getattr(args, "risk_budget_pct", None),
        "max_position_pct": getattr(args, "max_position_pct", None),
        "data_request_interval": getattr(args, "data_request_interval", None),
        "data_timeout": getattr(args, "data_timeout", None),
        "data_retries": getattr(args, "data_retries", None),
        "max_consecutive_data_failures": getattr(args, "max_consecutive_data_failures", None),
        "data_providers": provider_list(getattr(args, "data_providers", "")),
        "warehouse": warehouse_status,
        "errors": errors,
        "files": ["report.html", "stock_<code>.html", "stock_risk_strategy.csv", "stock_risk_strategy.jsonl", "daily_recommendations.csv", "daily_recommendations.jsonl", "recommendation_backtest_seed.csv", "recommendation_backtest_seed.jsonl", "readiness_brief.csv", "readiness_brief.json", "data_source_audit.csv", "data_source_audit.json", "auto_thesis_drafts.json", "missing_inputs.csv", "data_gaps.csv", "history_prices.csv", "network_market_snapshot.csv", "input_positions.json", "input_thesis.json", "ai_analysis.json", "raw/<code>/...", "warehouse: stock_analysis.db"],
    }
    write_json(run_dir / "report_summary.json", summary)
    write_html_reports(results, recommendations, html_meta, run_dir)


def main():
    args = parse_args()
    if getattr(args, "tushare_token", ""):
        os.environ["TUSHARE_TOKEN"] = args.tushare_token
    startup_log = Path(args.output_dir) / "analysis_startup.log"
    log_event(startup_log, "analysis startup: loading workbook and input", also_print=not args.quiet_log)
    sheets = load_workbook(args.workbook)
    workbook_holdings = read_holding_info(sheets.get(CN["holding_info"], []))
    positions = load_positions(args, workbook_holdings)
    log_event(startup_log, f"input loaded: positions={len(positions)}", also_print=not args.quiet_log)
    thesis_data = load_thesis_file(args.thesis)
    names = read_security_names(sheets)
    for code, name in read_prior_names(Path(args.output_dir)).items():
        names.setdefault(code, name)
    prior_market_snapshots = read_prior_market_snapshots(Path(args.output_dir))
    for code, position in positions.items():
        if not position.get("name") and names.get(code):
            position["name"] = names[code]
    if not positions:
        raise RuntimeError("No holdings/watchlist input. Use --holdings, --watchlist, --input, or run interactively.")
    workbook_histories = {
        name: read_history_from_workbook(name, rows)
        for name, rows in sheets.items()
        if re.fullmatch(r"\d{6}", name)
    }
    workbook_histories = {k: v for k, v in workbook_histories.items() if v}
    log_event(startup_log, f"workbook histories loaded: {len(workbook_histories)} securities", also_print=not args.quiet_log)
    input_codes = set(positions)
    pre_errors = []
    universe_candidates = []
    recommendation_positions = {}
    if args.recommendation_universe == "a_share" and not args.no_network:
        try:
            log_event(startup_log, f"a-share recommendation universe request: pool_size={args.recommendation_pool_size}", also_print=not args.quiet_log)
            universe_candidates = a_share_universe_candidates(limit=args.recommendation_pool_size, exclude_codes=input_codes)
            for item in universe_candidates:
                if item.get("name"):
                    names.setdefault(item["code"], item["name"])
            log_event(startup_log, f"a-share recommendation universe loaded: {len(universe_candidates)} candidates", also_print=not args.quiet_log)
        except Exception as exc:
            pre_errors.append(f"a_share universe failed: {exc}; fallback to workbook candidate pool")
            log_event(startup_log, f"a-share recommendation universe failed: {exc}", also_print=not args.quiet_log)
    if not universe_candidates and not recommendation_positions and args.recommendation_universe == "workbook":
        recommendation_positions = {
            code: {
                "code": code,
                "name": names.get(code),
                "cost": None,
                "shares": None,
                "is_holding": False,
                "is_recommendation_candidate": True,
            }
            for code in sorted(set(workbook_histories) - input_codes)
        }
    all_positions = {**positions, **recommendation_positions}
    run_dir, run_time = make_run_dir(Path(args.output_dir))
    progress_log = run_dir / "analysis_progress.log"
    log_event(progress_log, f"analysis run started: run_dir={run_dir}", also_print=not args.quiet_log)
    log_event(progress_log, f"inputs: holdings={sum(1 for p in positions.values() if p.get('is_holding'))} watchlist={sum(1 for p in positions.values() if not p.get('is_holding'))} recommendation_positions={len(recommendation_positions)}", also_print=not args.quiet_log)
    data_providers = provider_list(args.data_providers)
    log_event(progress_log, f"providers: {','.join(data_providers)}", also_print=not args.quiet_log)
    thesis_data, startup_thesis_drafts = update_thesis_input_at_start(
        args.thesis,
        positions,
        thesis_data,
        run_time,
        auto_enabled=not args.no_auto_thesis,
    )
    log_event(progress_log, f"startup PEI thesis drafts updated: {len(startup_thesis_drafts)}", also_print=not args.quiet_log)
    collection_order = list(positions) + [code for code in recommendation_positions if code not in positions]
    market_rows, histories, errors = collect_data(
        collection_order,
        all_positions,
        workbook_histories,
        run_dir,
        args.no_network,
        args.history_days,
        request_interval=args.data_request_interval,
        data_timeout=args.data_timeout,
        data_retries=args.data_retries,
        max_consecutive_failures=args.max_consecutive_data_failures,
        prior_market_snapshots=prior_market_snapshots,
        providers=data_providers,
        progress=lambda message: log_event(progress_log, message, also_print=not args.quiet_log),
    )
    errors = pre_errors + errors
    log_event(progress_log, f"data collection summary: market_rows={len(market_rows)} histories={len(histories)} errors={len(errors)}", also_print=not args.quiet_log)
    market_by_code = {row["code"]: row for row in market_rows}
    thesis_data, refreshed_thesis_drafts = refresh_auto_thesis_after_market(
        args.thesis,
        positions,
        thesis_data,
        market_by_code,
        run_time,
        auto_enabled=not args.no_auto_thesis,
    )
    log_event(progress_log, f"PEI thesis refreshed after market data: {len(refreshed_thesis_drafts)}", also_print=not args.quiet_log)
    thesis_data, runtime_thesis_drafts = complete_thesis_data(all_positions, thesis_data, market_by_code, auto_enabled=not args.no_auto_thesis, run_time=run_time)
    auto_thesis_drafts = {**startup_thesis_drafts, **refreshed_thesis_drafts, **runtime_thesis_drafts, **auto_generated_thesis_rows(thesis_data)}
    readiness_brief = build_readiness_brief(positions, thesis_data, workbook_histories, histories, market_by_code, errors, run_time, no_network=args.no_network)
    log_event(progress_log, f"readiness brief built: score={(readiness_brief or {}).get('score')} items={len((readiness_brief or {}).get('items', []))}", also_print=not args.quiet_log)
    total_holding_value = 0
    for code, pos in positions.items():
        if not pos.get("is_holding"):
            continue
        hist = histories.get(code)
        price = (market_by_code.get(code) or {}).get("latest_price") or (hist[-1].get("close") if hist else None)
        if pos.get("shares") and price:
            total_holding_value += pos["shares"] * price
    results = []
    for code, pos in positions.items():
        log_event(progress_log, f"analysis security start: {code}", also_print=not args.quiet_log)
        history = histories.get(code)
        if not history:
            reason = next((err for err in errors if err.startswith(f"{code}:")), f"{code}: no history available")
            results.append(missing_data_result(
                code,
                pos,
                market_by_code.get(code, {}),
                reason.split(":", 1)[-1].strip(),
                total_holding_value,
            ))
            log_event(progress_log, f"analysis security missing history: {code}", also_print=not args.quiet_log)
            continue
        results.append(analyze_one(
            code,
            pos,
            history,
            market_by_code.get(code, {}),
            total_holding_value,
            thesis=thesis_data.get(code),
            risk_budget_pct=args.risk_budget_pct,
            max_position_pct=args.max_position_pct,
        ))
        log_event(progress_log, f"analysis security done: {code}", also_print=not args.quiet_log)
    recommendation_results = [universe_candidate_result(item) for item in universe_candidates]
    log_event(progress_log, f"recommendation universe lightweight results: {len(recommendation_results)}", also_print=not args.quiet_log)
    for code, pos in recommendation_positions.items():
        history = histories.get(code)
        if not history:
            continue
        row = analyze_one(
            code,
            pos,
            history,
            market_by_code.get(code, {}),
            total_holding_value,
            thesis=thesis_data.get(code),
            risk_budget_pct=args.risk_budget_pct,
            max_position_pct=args.max_position_pct,
        )
        row["status"] = u("\\u63a8\\u8350\\u5019\\u9009")
        recommendation_results.append(row)
        log_event(progress_log, f"recommendation candidate analyzed: {code}", also_print=not args.quiet_log)
    if not results:
        raise RuntimeError("No analyzable securities after data collection.")
    log_event(progress_log, f"AI analysis stage start: enabled={bool(args.ai_analysis)} rows={len(results) + len(recommendation_results)}", also_print=not args.quiet_log)
    apply_ai_analysis(results + recommendation_results, args, run_dir, errors)
    log_event(progress_log, "AI analysis stage finished", also_print=not args.quiet_log)
    log_event(progress_log, "writing reports, csv/json, and warehouse records", also_print=not args.quiet_log)
    write_outputs(results, recommendation_results, histories, market_rows, positions, thesis_data, run_dir, run_time, errors, args=args, readiness_brief=readiness_brief, auto_thesis_drafts=auto_thesis_drafts)
    log_event(progress_log, f"analysis run finished: errors={len(errors)}", also_print=not args.quiet_log)
    for name in ["report.html", "stock_risk_strategy.csv", "stock_risk_strategy.jsonl", "daily_recommendations.csv", "daily_recommendations.jsonl", "recommendation_backtest_seed.csv", "recommendation_backtest_seed.jsonl", "readiness_brief.csv", "readiness_brief.json", "data_source_audit.csv", "data_source_audit.json", "auto_thesis_drafts.json", "missing_inputs.csv", "data_gaps.csv", "network_market_snapshot.csv", "history_prices.csv", "report_summary.json"]:
        print(f"created: {run_dir / name}")


if __name__ == "__main__":
    main()
