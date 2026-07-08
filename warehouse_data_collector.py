import argparse
import csv
import json
import os
import re
import sqlite3
import time
import traceback
from datetime import datetime
from pathlib import Path

import analyze_stock_xlsm as analyzer


DEFAULT_WAREHOUSE_DIR = r"F:\dataStorage"


def parse_args():
    parser = argparse.ArgumentParser(description="Startup market-data collector for the local stock analysis warehouse.")
    parser.add_argument("--warehouse-dir", default=DEFAULT_WAREHOUSE_DIR)
    parser.add_argument("--output-dir", default="collector_output")
    parser.add_argument("--workbook", default="stock.xlsm")
    parser.add_argument("--thesis", default="thesis_input.json")
    parser.add_argument("--history-days", type=int, default=260)
    parser.add_argument("--data-providers", default="eastmoney,akshare,tushare,baostock")
    parser.add_argument("--tushare-token", default=os.environ.get("TUSHARE_TOKEN", ""))
    parser.add_argument("--no-network", action="store_true")
    parser.add_argument("--data-request-interval", type=float, default=1.2)
    parser.add_argument("--data-timeout", type=float, default=8.0)
    parser.add_argument("--data-retries", type=int, default=2)
    parser.add_argument("--max-consecutive-data-failures", type=int, default=8)
    parser.add_argument("--retry-interval", type=int, default=300, help="Seconds to wait before retrying after a failed collection.")
    parser.add_argument("--max-attempts", type=int, default=0, help="0 means retry forever until success.")
    parser.add_argument("--min-success-ratio", type=float, default=1.0, help="Required ratio of codes with usable history and market snapshot.")
    parser.add_argument("--allow-output-bootstrap", action="store_true", help="If warehouse has no codes, bootstrap codes from prior analysis_output reports.")
    parser.add_argument("--once", action="store_true", help="Run once and exit even if collection is incomplete.")
    parser.add_argument("--no-auto-thesis", action="store_true")
    parser.add_argument("--quiet-log", action="store_true", help="Write progress logs without printing progress lines.")
    return parser.parse_args()


def normalize_code(value):
    return analyzer.normalize_code(value)


def warehouse_db_path(warehouse_dir):
    return Path(warehouse_dir) / "stock_analysis.db"


def codes_from_warehouse(warehouse_dir):
    db_path = warehouse_db_path(warehouse_dir)
    if not db_path.exists():
        return []
    tables = ["market_snapshot", "kline_daily", "analysis_result", "recommendation_signal"]
    codes = set()
    conn = sqlite3.connect(db_path)
    try:
        existing_tables = {
            row[0]
            for row in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")
        }
        for table in tables:
            if table not in existing_tables:
                continue
            for row in conn.execute(f"SELECT DISTINCT code FROM {table} WHERE code IS NOT NULL AND code <> ''"):
                code = normalize_code(row[0])
                if re.fullmatch(r"\d{6}", code):
                    codes.add(code)
    finally:
        conn.close()
    return sorted(codes)


def codes_from_prior_reports(output_dir):
    codes = set()
    for path in Path(output_dir).glob("**/stock_risk_strategy.csv"):
        try:
            with path.open(encoding="utf-8-sig", newline="") as f:
                for row in csv.DictReader(f):
                    code = normalize_code(row.get("code"))
                    if re.fullmatch(r"\d{6}", code):
                        codes.add(code)
        except Exception:
            continue
    return sorted(codes)


def load_workbook_histories(workbook):
    sheets = analyzer.load_workbook(workbook)
    histories = {
        name: analyzer.read_history_from_workbook(name, rows)
        for name, rows in sheets.items()
        if re.fullmatch(r"\d{6}", name)
    }
    return sheets, {k: v for k, v in histories.items() if v}


def make_positions(codes, names):
    return {
        code: {
            "code": code,
            "name": names.get(code),
            "cost": None,
            "shares": None,
            "is_holding": False,
            "is_warehouse_collection": True,
        }
        for code in codes
    }


def write_collector_json(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2, default=str), encoding="utf-8")


def write_collector_csv(path, rows, fields):
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows({k: row.get(k) for k in fields} for row in rows)


def log_progress(log_path, message, also_print=True):
    text = f"{datetime.now().isoformat(timespec='seconds')} {message}"
    log_path = Path(log_path)
    log_path.parent.mkdir(parents=True, exist_ok=True)
    with log_path.open("a", encoding="utf-8") as f:
        f.write(text + "\n")
    if also_print:
        print(text)


def market_success(row):
    return bool(row.get("fetch_ok")) or row.get("source") == "network_cache" or row.get("cached") is True


def collection_ratio(codes, market_rows, histories):
    market_by_code = {row.get("code"): row for row in market_rows}
    ok = []
    for code in codes:
        ok.append(bool(histories.get(code)) and market_success(market_by_code.get(code) or {}))
    return (sum(1 for item in ok if item) / len(codes)) if codes else 0.0


def run_collection_once(args, attempt):
    if args.tushare_token:
        os.environ["TUSHARE_TOKEN"] = args.tushare_token

    warehouse_dir = Path(args.warehouse_dir)
    analyzer.init_warehouse(warehouse_dir)
    codes = codes_from_warehouse(warehouse_dir)
    startup_log = Path(args.output_dir) / "collector_startup.log"
    log_progress(startup_log, f"attempt={attempt} warehouse={warehouse_db_path(warehouse_dir)} existing_codes={len(codes)}", also_print=not args.quiet_log)
    if not codes and args.allow_output_bootstrap:
        codes = codes_from_prior_reports("analysis_output")
        log_progress(startup_log, f"attempt={attempt} bootstrap from analysis_output codes={len(codes)}", also_print=not args.quiet_log)
    if not codes:
        raise RuntimeError(f"No stock codes found in warehouse: {warehouse_db_path(warehouse_dir)}")

    log_progress(startup_log, f"attempt={attempt} loading workbook fallback", also_print=not args.quiet_log)
    sheets, workbook_histories = load_workbook_histories(args.workbook)
    names = analyzer.read_security_names(sheets)
    for code, name in analyzer.read_prior_names(Path("analysis_output")).items():
        names.setdefault(code, name)

    positions = make_positions(codes, names)
    run_dir, run_time = analyzer.make_run_dir(Path(args.output_dir))
    progress_log = run_dir / "collector_progress.log"
    log_progress(progress_log, f"collector run started: attempt={attempt} codes={len(codes)} run_dir={run_dir}", also_print=not args.quiet_log)
    log_progress(progress_log, f"workbook fallback histories={len(workbook_histories)}", also_print=not args.quiet_log)
    thesis_data = analyzer.load_thesis_file(args.thesis)
    thesis_data, startup_drafts = analyzer.update_thesis_input_at_start(
        args.thesis,
        positions,
        thesis_data,
        run_time,
        auto_enabled=not args.no_auto_thesis,
    )
    log_progress(progress_log, f"startup PEI thesis drafts updated={len(startup_drafts)}", also_print=not args.quiet_log)

    prior_market_snapshots = analyzer.read_prior_market_snapshots(Path("analysis_output"))
    data_providers = analyzer.provider_list(args.data_providers)
    log_progress(progress_log, f"providers={','.join(data_providers)} no_network={args.no_network}", also_print=not args.quiet_log)
    market_rows, histories, errors = analyzer.collect_data(
        codes,
        positions,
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
        progress=lambda message: log_progress(progress_log, message, also_print=not args.quiet_log),
    )
    log_progress(progress_log, f"data collection finished: market_rows={len(market_rows)} histories={len(histories)} errors={len(errors)}", also_print=not args.quiet_log)

    market_by_code = {row.get("code"): row for row in market_rows}
    thesis_data, refreshed_drafts = analyzer.refresh_auto_thesis_after_market(
        args.thesis,
        positions,
        thesis_data,
        market_by_code,
        run_time,
        auto_enabled=not args.no_auto_thesis,
    )
    log_progress(progress_log, f"PEI thesis refreshed after market data={len(refreshed_drafts)}", also_print=not args.quiet_log)
    thesis_data, runtime_drafts = analyzer.complete_thesis_data(
        positions,
        thesis_data,
        market_by_code,
        auto_enabled=not args.no_auto_thesis,
        run_time=run_time,
    )

    results = []
    for code in codes:
        log_progress(progress_log, f"analysis snapshot start: {code}", also_print=not args.quiet_log)
        position = positions[code]
        history = histories.get(code)
        if history:
            results.append(analyzer.analyze_one(code, position, history, market_by_code.get(code, {}), 0, thesis=thesis_data.get(code)))
            log_progress(progress_log, f"analysis snapshot done: {code}", also_print=not args.quiet_log)
        else:
            reason = next((err for err in errors if err.startswith(f"{code}:")), f"{code}: no history available")
            results.append(analyzer.missing_data_result(code, position, market_by_code.get(code, {}), reason, 0))
            log_progress(progress_log, f"analysis snapshot missing history: {code}", also_print=not args.quiet_log)

    data_source_audit = analyzer.build_data_source_audit(results, market_rows, histories, run_dir, run_time)
    log_progress(progress_log, f"source audit built: rows={len(data_source_audit)}", also_print=not args.quiet_log)
    warehouse_status = analyzer.write_warehouse(
        warehouse_dir,
        run_dir,
        run_time,
        results,
        [],
        histories,
        market_rows,
        data_source_audit,
    )
    log_progress(progress_log, f"warehouse write finished: {warehouse_status}", also_print=not args.quiet_log)

    readiness_brief = analyzer.build_readiness_brief(
        positions,
        thesis_data,
        workbook_histories,
        histories,
        market_by_code,
        errors,
        run_time,
        no_network=args.no_network,
    )
    auto_drafts = {
        **startup_drafts,
        **refreshed_drafts,
        **runtime_drafts,
        **analyzer.auto_generated_thesis_rows(thesis_data),
    }
    success_ratio = collection_ratio(codes, market_rows, histories)
    log_progress(progress_log, f"readiness built: score={(readiness_brief or {}).get('score')} success_ratio={success_ratio:.2%}", also_print=not args.quiet_log)
    summary = {
        "run_id": run_dir.name,
        "run_time": run_time.isoformat(timespec="seconds"),
        "attempt": attempt,
        "warehouse_dir": str(warehouse_dir),
        "warehouse": warehouse_status,
        "code_count": len(codes),
        "success_ratio": success_ratio,
        "min_success_ratio": args.min_success_ratio,
        "success": success_ratio >= args.min_success_ratio,
        "data_providers": data_providers,
        "errors": errors,
    }

    write_collector_json(run_dir / "collector_summary.json", summary)
    write_collector_json(run_dir / "input_positions.json", {"positions": list(positions.values())})
    write_collector_json(run_dir / "input_thesis.json", {"securities": thesis_data})
    write_collector_json(run_dir / "auto_thesis_drafts.json", {"securities": auto_drafts})
    write_collector_json(run_dir / "readiness_brief.json", readiness_brief)
    write_collector_json(run_dir / "data_source_audit.json", {"items": data_source_audit})
    write_collector_csv(run_dir / "network_market_snapshot.csv", market_rows, [
        "code", "source", "name", "latest_price", "prev_close", "market_cap", "float_market_cap", "industry",
        "pe_dynamic", "pb", "turnover_rate", "change_pct", "amplitude", "roe", "market_status", "fetch_ok", "skipped", "error", "source_url",
    ])
    write_collector_csv(run_dir / "data_source_audit.csv", data_source_audit, [
        "code", "name", "status", "latest_trade_date", "history_source", "history_source_label",
        "market_snapshot_source", "market_snapshot_source_label", "market_fetch_ok", "market_error",
        "analysis_impact_level", "analysis_impact", "history_evidence",
    ])
    history_rows = []
    for code, history in histories.items():
        for row in history:
            history_rows.append({"run_id": run_dir.name, **row})
    write_collector_csv(run_dir / "history_prices.csv", history_rows, [
        "run_id", "code", "date", "open", "close", "high", "low", "volume", "amount", "amplitude",
        "ma5", "ma10", "ma20", "boll_upper", "boll_mid", "boll_lower", "ema5", "ema10", "ema20", "rsi",
        "atr14", "macd_dif", "macd_dea", "macd_hist", "obv", "volume_ma20", "ma20_distance",
    ])
    return summary


def append_run_log(output_dir, message):
    log_dir = Path(output_dir)
    log_dir.mkdir(parents=True, exist_ok=True)
    with (log_dir / "collector_startup.log").open("a", encoding="utf-8") as f:
        f.write(message.rstrip() + "\n")


def main():
    args = parse_args()
    attempt = 1
    startup_log = Path(args.output_dir) / "collector_startup.log"
    log_progress(startup_log, f"collector process started: max_attempts={args.max_attempts} retry_interval={args.retry_interval}s min_success_ratio={args.min_success_ratio}", also_print=not args.quiet_log)
    while True:
        try:
            summary = run_collection_once(args, attempt)
            append_run_log(args.output_dir, f"{datetime.now().isoformat(timespec='seconds')} attempt={attempt} success={summary['success']} ratio={summary['success_ratio']:.2%}")
            if summary["success"] or args.once:
                log_progress(startup_log, f"collector process exiting: attempt={attempt} success={summary['success']} ratio={summary['success_ratio']:.2%}", also_print=not args.quiet_log)
                print(json.dumps(summary, ensure_ascii=False, indent=2, default=str))
                return 0 if summary["success"] else 2
            log_progress(startup_log, f"attempt={attempt} incomplete ratio={summary['success_ratio']:.2%}; retry in {args.retry_interval}s", also_print=not args.quiet_log)
        except Exception as exc:
            append_run_log(args.output_dir, f"{datetime.now().isoformat(timespec='seconds')} attempt={attempt} failed={exc}\n{traceback.format_exc()}")
            log_progress(startup_log, f"attempt={attempt} failed: {exc}", also_print=not args.quiet_log)
            if args.once:
                raise
        if args.max_attempts and attempt >= args.max_attempts:
            log_progress(startup_log, f"collector process exiting: max_attempts reached ({args.max_attempts})", also_print=not args.quiet_log)
            return 3
        attempt += 1
        log_progress(startup_log, f"sleeping before retry: {args.retry_interval}s", also_print=not args.quiet_log)
        time.sleep(max(1, args.retry_interval))


if __name__ == "__main__":
    raise SystemExit(main())
