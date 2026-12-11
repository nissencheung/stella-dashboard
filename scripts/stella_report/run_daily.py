#!/usr/bin/env python3
"""Copy dated Stella boss report and print a JSON summary for the routine reporter."""
import json
import shutil
from datetime import date, datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook
from openpyxl.chart.data_source import NumRef, StrRef

TZ = ZoneInfo("Asia/Shanghai")
BASE = Path("/workspace/stella_report")
WORK = BASE / "Stella看板业务汇报.xlsx"
# User-visible section names, aligned with Stella dashboard tabs.
SHEET_CSE = "Taboola-CSE搜索"
SHEET_TEST = "Flymobi-CSE搜索"
SHEET_FEED = "Taboola-信息流"
SHEET_AFS = "AFS"
EXPECTED = ["AFS vs CSE", "收益对比", SHEET_CSE, SHEET_TEST, SHEET_FEED, SHEET_AFS]


def ref_text(obj):
    if obj is None:
        return None
    if isinstance(obj, (NumRef, StrRef)):
        return obj.f
    for attr in ("numRef", "strRef"):
        inner = getattr(obj, attr, None)
        if inner is not None and getattr(inner, "f", None):
            return inner.f
    return None


def col_map(ws, header_row=3):
    return {ws.cell(header_row, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(header_row, c).value}


def parse_date(v):
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    return None


def rows_by_date(ws, header_row=3):
    out = {}
    for r in range(header_row + 1, ws.max_row + 1):
        d = parse_date(ws.cell(r, 1).value)
        if not d:
            break
        out[d] = r
    return out


def row_vals(ws, r, cmap):
    return {str(h): ws.cell(r, c).value for h, c in cmap.items()}


def money(v):
    return None if v is None else round(float(v), 2)


def change_block(name, y, p):
    if y is None:
        return {"name": name, "yesterday": None, "prev": p, "delta": None, "pct": None, "status": "missing"}
    if p is None:
        return {"name": name, "yesterday": y, "prev": None, "delta": None, "pct": None, "status": "ok_no_prev"}
    return {
        "name": name,
        "yesterday": y,
        "prev": p,
        "delta": round(y - p, 2),
        "pct": round((y - p) / p, 4) if p else None,
        "status": "ok",
    }


def main():
    today = datetime.now(TZ).date()
    yesterday = today - timedelta(days=1)
    prev_day = yesterday - timedelta(days=1)
    dated = BASE / f"Stella看板业务汇报-{yesterday.month}.{yesterday.day}.xlsx"

    wb = load_workbook(WORK, data_only=False)
    if wb.sheetnames != EXPECTED:
        raise SystemExit(f"sheet order mismatch: {wb.sheetnames}")

    formula_hits = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    formula_hits.append(f"{ws.title}!{c.coordinate}:{v}")
    if formula_hits:
        raise SystemExit("unexpected formulas: " + "; ".join(formula_hits[:8]))

    value_refs, title_refs, cat_refs = [], [], []
    for ws in wb.worksheets:
        for ch in ws._charts:
            for s in ch.series:
                t = None
                if s.title is not None:
                    t = ref_text(s.title) or getattr(getattr(s.title, "strRef", None), "f", None)
                v = ref_text(getattr(s, "val", None))
                c = ref_text(getattr(s, "cat", None))
                if t:
                    title_refs.append(t)
                if v:
                    value_refs.append(v)
                if c:
                    cat_refs.append(c)

    all_refs = value_refs + title_refs + cat_refs
    if any(("tbl_" in r) or ("rng_" in r) for r in all_refs):
        raise SystemExit(f"table/name chart refs: {all_refs}")
    if not value_refs:
        raise SystemExit("no chart value refs")
    bad_values = [r for r in value_refs + cat_refs if "$" not in r or ":" not in r]
    if bad_values:
        raise SystemExit(f"non-range value/cat refs: {bad_values}")

    for title in EXPECTED:
        if today.isoformat() in rows_by_date(wb[title]):
            raise SystemExit(f"{title} contains today {today}")

    info = {}
    for title in EXPECTED:
        ws = wb[title]
        cmap = col_map(ws)
        by = rows_by_date(ws)
        dates = sorted(by)
        recs = {d: row_vals(ws, by[d], cmap) for d in dates}
        info[title] = {"dates": dates, "latest": dates[-1] if dates else None, "n": len(dates), "charts": len(ws._charts), "recs": recs}

    cse_dates = info[SHEET_CSE]["dates"]
    cse_last = cse_dates[-1] if cse_dates else None
    missing_cse = []
    if cse_last:
        d0 = date.fromisoformat(cse_last) + timedelta(days=1)
        while d0 <= yesterday:
            missing_cse.append(d0.isoformat())
            d0 += timedelta(days=1)

    shutil.copy2(WORK, dated)

    y, p = yesterday.isoformat(), prev_day.isoformat()
    blocks = [
        change_block(SHEET_CSE, money((info[SHEET_CSE]["recs"].get(y) or {}).get("收入")), money((info[SHEET_CSE]["recs"].get(p) or {}).get("收入"))),
        change_block(SHEET_TEST, money((info[SHEET_TEST]["recs"].get(y) or {}).get("收入")), money((info[SHEET_TEST]["recs"].get(p) or {}).get("收入"))),
        change_block(SHEET_FEED, money((info[SHEET_FEED]["recs"].get(y) or {}).get("收入")), money((info[SHEET_FEED]["recs"].get(p) or {}).get("收入"))),
        change_block(SHEET_AFS, money((info[SHEET_AFS]["recs"].get(y) or {}).get("收入")), money((info[SHEET_AFS]["recs"].get(p) or {}).get("收入"))),
    ]
    feed_dates = info[SHEET_FEED]["dates"]
    summary = {
        "today": today.isoformat(),
        "yesterday": y,
        "prev_day": p,
        "range": [info["收益对比"]["dates"][0] if info["收益对比"]["dates"] else None, info["收益对比"]["dates"][-1] if info["收益对比"]["dates"] else None],
        "work_file": str(WORK),
        "dated_file": str(dated),
        "dated_bytes": dated.stat().st_size,
        "sheets": wb.sheetnames,
        "chart_count": sum(len(ws._charts) for ws in wb.worksheets),
        "value_refs": value_refs,
        "blocks": blocks,
        "gaps": {
            "CSE搜索_latest": cse_last,
            "CSE搜索_missing_through_yesterday": missing_cse,
            "测试CSE_latest": info[SHEET_TEST]["latest"],
            "首页信息流_latest_official": info[SHEET_FEED]["latest"],
            "首页信息流_yesterday_official": y in feed_dates,
            "观星AFS_latest": info[SHEET_AFS]["latest"],
            "观星AFS_yesterday": y in info[SHEET_AFS]["dates"],
        },
        "complete_yesterday_blocks": [b["name"] for b in blocks if b["status"] != "missing"],
        "row_counts": {t: info[t]["n"] for t in EXPECTED},
        "latest_by_sheet": {t: info[t]["latest"] for t in EXPECTED},
        "test_cse_yesterday": info[SHEET_TEST]["recs"].get(y),
        "test_cse_prev": info[SHEET_TEST]["recs"].get(p),
        "cse_last_row": info[SHEET_CSE]["recs"].get(cse_last) if cse_last else None,
        "cse_last_date": cse_last,
        "feed_last_row": info[SHEET_FEED]["recs"].get(info[SHEET_FEED]["latest"]) if info[SHEET_FEED]["latest"] else None,
        "feed_last_date": info[SHEET_FEED]["latest"],
    }
    print("SUMMARY_JSON_BEGIN")
    print(json.dumps(summary, ensure_ascii=False, default=str, indent=2))
    print("SUMMARY_JSON_END")


if __name__ == "__main__":
    main()
