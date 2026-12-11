#!/usr/bin/env python3
"""Weekday 信息流 + 观星 AFS sync fire. Prints one RESULT= JSON line. No secrets."""
import json
import os
import re
import subprocess
import sys
from datetime import date, datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

TZ = ZoneInfo("Asia/Shanghai")
# Official 2026 mainland China public holidays (国办发明电〔2025〕7号).
HOLIDAYS = {
    "2026-01-01", "2026-01-02", "2026-01-03",
    "2026-02-15", "2026-02-16", "2026-02-17", "2026-02-18", "2026-02-19",
    "2026-02-20", "2026-02-21", "2026-02-22", "2026-02-23",
    "2026-04-04", "2026-04-05", "2026-04-06",
    "2026-05-01", "2026-05-02", "2026-05-03", "2026-05-04", "2026-05-05",
    "2026-06-19", "2026-06-20", "2026-06-21",
    "2026-09-25", "2026-09-26", "2026-09-27",
    "2026-10-01", "2026-10-02", "2026-10-03", "2026-10-04",
    "2026-10-05", "2026-10-06", "2026-10-07",
}
DATA = Path("/workspace/cse_deploy/api/feed/data.json")
DAY_XLS = Path("/workspace/sve_feed/day.xls")
LAST_NOTIFIED = Path("/workspace/sve_feed/last_notified_official_day.txt")
LAST_BOSS = Path("/workspace/stella_report/last_boss_send.txt")
LAST_ANOMALY = Path("/workspace/stella_report/last_anomaly_check.txt")
LAST_HANDOFF = Path("/workspace/sve_feed/last_official_export_handoff.txt")
REPORT_DIR = Path("/workspace/stella_report")
LOG = Path("/tmp/sve_feed_routine_fire.log")


def now():
    return datetime.now(TZ)


def read_text(p: Path) -> str:
    try:
        return p.read_text(encoding="utf-8").strip()
    except FileNotFoundError:
        return ""


def write_text(p: Path, s: str) -> None:
    p.write_text(s.strip() + "\n", encoding="utf-8")


def sanitize(s: str) -> str:
    if not s:
        return ""
    s = re.sub(r"STELLAR_AFS_APP_KEY\s*[=:]\s*\S+", "STELLAR_AFS_APP_KEY=[redacted]", s)
    s = re.sub(r"app[_-]?key[\"\s:=]+[^\s\"',}]+", "app_key=[redacted]", s, flags=re.I)
    s = re.sub(r"signature[\"\s:=]+[^\s\"',}]+", "signature=[redacted]", s, flags=re.I)
    s = re.sub(r"token[\"\s:=]+[^\s]+", "token=[redacted]", s, flags=re.I)
    return s[-4000:]


def run_cmd(cmd, cwd="/workspace/sve_feed", timeout=180):
    try:
        p = subprocess.run(
            cmd, cwd=cwd, capture_output=True, text=True, timeout=timeout, env=os.environ.copy()
        )
        out = sanitize((p.stdout or "") + "\n" + (p.stderr or ""))
        return p.returncode, out
    except Exception as e:
        return 1, sanitize(str(e))


def xls_export_date():
    ts = datetime.fromtimestamp(DAY_XLS.stat().st_mtime, TZ)
    return ts.date(), ts


def is_official(row, day, export_date) -> bool:
    if not row:
        return False
    src = row.get("source") or ""
    ok_src = (
        src == "backstage.sve.cc"
        or src.startswith("backstage.sve.cc")
        or src in ("后台导出", "backstage_export")
    )
    return ok_src and row.get("partial") is False and export_date > day


def latest_official(rows, export_date):
    best = None
    for r in rows:
        d = date.fromisoformat(r["date"])
        if is_official(r, d, export_date):
            if best is None or r["date"] > best["date"]:
                best = r
    return best


def error_code(text: str) -> str:
    m = re.search(r"\b(4000[0-9]|400[0-9]{2})\b", text or "")
    if m:
        return m.group(1)
    m = re.search(r"(signature|permission|auth|denied|timeout|HTTP\s*\d+)", text or "", re.I)
    return (m.group(0) if m else "unknown")[:80]


def parse_summary(raw: str):
    m = re.search(r"SUMMARY_JSON_BEGIN\n(.*)\nSUMMARY_JSON_END", raw, re.S)
    if not m:
        return None
    return json.loads(m.group(1))



def pull_test_cse():
    """Fresh Flymobi-CSE搜索 before building 看板业务汇报. Retry once; never print the token."""
    code, text = run_cmd(["/workspace/gofinds/sync.sh"], cwd="/workspace/gofinds", timeout=180)
    if code != 0:
        code, text = run_cmd(["/workspace/gofinds/sync.sh"], cwd="/workspace/gofinds", timeout=180)
    if code != 0:
        return error_code(text) or "gofinds_sync_failed"
    return None


def generate_report(yesterday: date):
    code, text = run_cmd(
        ["python3", "update_report.py", "--end-date", yesterday.isoformat()],
        cwd=str(REPORT_DIR),
        timeout=180,
    )
    if code != 0:
        return None, "report:" + error_code(text)
    code, text = run_cmd(["python3", "run_daily.py"], cwd=str(REPORT_DIR), timeout=120)
    # run_daily prints SUMMARY_JSON; sanitize may not affect it
    p = subprocess.run(
        ["python3", "run_daily.py"],
        cwd=str(REPORT_DIR),
        capture_output=True,
        text=True,
        timeout=120,
        env=os.environ.copy(),
    )
    if p.returncode != 0:
        return None, "report_summary:" + error_code(sanitize((p.stdout or "") + (p.stderr or "")))
    summary = parse_summary(p.stdout or "")
    if not summary:
        return None, "report_summary:parse"
    return summary, None


def emit(obj):
    print("RESULT=" + json.dumps(obj, ensure_ascii=False, default=str))


def main():
    n = now()
    today = n.date()
    yesterday = today - timedelta(days=1)
    if today.isoformat() in HOLIDAYS or today.weekday() >= 5:
        emit({"skip": True, "today": today.isoformat(), "reason": "holiday" if today.isoformat() in HOLIDAYS else "weekend"})
        return

    out = {
        "today": today.isoformat(),
        "now": n.strftime("%Y-%m-%d %H:%M:%S %Z"),
        "yesterday": yesterday.isoformat(),
        "yesterday_official": False,
        "need_export_handoff": False,
        "need_boss_report": False,
        "need_boss_report_after_export": False,
        "need_refill_notice": False,
        "new_official_day": None,
        "latest_official_day": None,
        "anomaly": None,
        "afs_error": None,
        "sync_error": None,
        "deploy_error": None,
        "test_cse_error": None,
        "report_summary": None,
        "dated_file": None,
        "last_notified": read_text(LAST_NOTIFIED) or None,
        "last_boss_send": read_text(LAST_BOSS) or None,
        "handoff_at": read_text(LAST_HANDOFF) or None,
        "after_9am": n.hour >= 9,
        "weekday": today.weekday() < 5,
        "yesterday_row": None,
        "xls_export_date": None,
    }

    code, text = run_cmd(["/workspace/sve_feed/sync.sh", "--no-deploy"])
    if code != 0:
        code, text = run_cmd(["/workspace/sve_feed/sync.sh", "--no-deploy"])
    if code != 0:
        out["sync_error"] = error_code(text) or "sync_failed"
        LOG.write_text(sanitize(text), encoding="utf-8")

    code, text = run_cmd(["python3", "/workspace/afs/api/sync_afs_api.py"])
    if code != 0:
        code, text = run_cmd(["python3", "/workspace/afs/api/sync_afs_api.py"])
    if code != 0:
        out["afs_error"] = error_code(text)
        LOG.write_text(sanitize(text), encoding="utf-8")

    rows = []
    export_date = today
    yrow = None
    try:
        rows = json.loads(DATA.read_text())
        export_date, _ = xls_export_date()
        yrow = next((r for r in rows if r.get("date") == yesterday.isoformat()), None)
        out["yesterday_official"] = is_official(yrow, yesterday, export_date)
        out["yesterday_row"] = None if not yrow else {
            "date": yrow.get("date"),
            "revenue": yrow.get("revenue"),
            "source": yrow.get("source"),
            "partial": yrow.get("partial"),
        }
        out["xls_export_date"] = export_date.isoformat()
        latest = latest_official(rows, export_date)
        out["latest_official_day"] = latest["date"] if latest else None
    except Exception as e:
        out["sync_error"] = out["sync_error"] or ("parse_data:" + type(e).__name__)

    code, text = run_cmd(
        ["surge", "/workspace/cse_deploy", "nissen-cse-avswrw.surge.sh"], timeout=180
    )
    if code != 0:
        code, text = run_cmd(
            ["surge", "/workspace/cse_deploy", "nissen-cse-avswrw.surge.sh"], timeout=180
        )
    if code != 0:
        out["deploy_error"] = error_code(text) or "deploy_failed"
        LOG.write_text(sanitize(text), encoding="utf-8")

    after_9 = n.hour >= 9
    weekday = today.weekday() < 5
    official = bool(out["yesterday_official"])

    if (not official) and after_9:
        last_ho = read_text(LAST_HANDOFF)
        too_soon = False
        if last_ho:
            try:
                ts = datetime.fromisoformat(last_ho)
                if ts.tzinfo is None:
                    ts = ts.replace(tzinfo=TZ)
                too_soon = (n - ts) < timedelta(hours=4)
            except Exception:
                too_soon = False
        if too_soon:
            out["need_export_handoff"] = False
            out["handoff_suppressed"] = True
        else:
            out["need_export_handoff"] = True
            if weekday and out["last_boss_send"] != today.isoformat():
                out["need_boss_report_after_export"] = True

    if official and after_9 and yrow is not None:
        prev = read_text(LAST_ANOMALY)
        if not prev.startswith(today.isoformat()):
            complete = [
                r
                for r in rows
                if r.get("date") < yesterday.isoformat()
                and is_official(r, date.fromisoformat(r["date"]), export_date)
            ]
            complete = sorted(complete, key=lambda r: r["date"])[-7:]
            if len(complete) == 7:
                mean = sum(float(r["revenue"]) for r in complete) / 7.0
                rev = float(yrow.get("revenue") or 0)
                kind = None
                if rev == 0:
                    kind = "zero"
                elif mean > 0 and rev < 0.5 * mean:
                    kind = "drop"
                if kind:
                    out["anomaly"] = {
                        "yesterday_rev": round(rev, 2),
                        "prior7_mean": round(mean, 2),
                        "kind": kind,
                    }
                write_text(
                    LAST_ANOMALY,
                    f"{today.isoformat()} notified={1 if kind else 0} rev={rev} mean={round(mean, 2)}",
                )

    if weekday and after_9 and official and out["last_boss_send"] != today.isoformat():
        tce = pull_test_cse()
        if tce:
            out["test_cse_error"] = tce
        summary, err = generate_report(yesterday)
        if err:
            out["sync_error"] = out["sync_error"] or err
        elif summary:
            out["report_summary"] = summary
            out["dated_file"] = summary.get("dated_file")
            out["need_boss_report"] = True
            new_day = out.get("latest_official_day")
            filled_new = bool(new_day and (not out["last_notified"] or new_day > out["last_notified"]))
            out["need_refill_notice"] = filled_new
            out["new_official_day"] = new_day if filled_new else None
            write_text(LAST_BOSS, today.isoformat())
            if new_day:
                write_text(LAST_NOTIFIED, str(new_day))
                out["last_notified"] = new_day
            out["last_boss_send"] = today.isoformat()
    elif official:
        new_day = out.get("latest_official_day")
        if new_day and (not out["last_notified"] or new_day > out["last_notified"]):
            if new_day <= yesterday.isoformat():
                tce = pull_test_cse()
                if tce:
                    out["test_cse_error"] = tce
                summary, err = generate_report(yesterday)
                if err:
                    out["sync_error"] = out["sync_error"] or err
                elif summary:
                    out["report_summary"] = summary
                    out["dated_file"] = summary.get("dated_file")
                    out["need_refill_notice"] = True
                    out["new_official_day"] = new_day
                    write_text(LAST_NOTIFIED, str(new_day))
                    out["last_notified"] = new_day

    emit(out)


if __name__ == "__main__":
    main()
