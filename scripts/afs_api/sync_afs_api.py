#!/usr/bin/env python3
"""Pull Xiaomi Stellar AFS data via API and import it into the Stella dashboard.

Default: last 7 days through yesterday (Asia/Shanghai). Does not deploy;
the existing feed/CSE sync flow deploys cse_dash + cse_deploy together.

Usage:
  python3 /workspace/afs/api/sync_afs_api.py
  python3 /workspace/afs/api/sync_afs_api.py --days 7
  python3 /workspace/afs/api/sync_afs_api.py --start 2026-11-02 --end 2026-11-29
  python3 /workspace/afs/api/sync_afs_api.py --deploy   # only when an explicit deploy is wanted

Requires STELLAR_AFS_APP_KEY in the environment. Never prints, logs, or writes the key.
"""
import argparse, csv, os, sys, tempfile, datetime as dt

HERE = os.path.dirname(os.path.abspath(__file__))
IMPORT_DIR = "/workspace/afs_feed"
RAW = os.path.join(IMPORT_DIR, "raw")
TZ8 = dt.timezone(dt.timedelta(hours=8))
CSV_FIELDS = [
    "日期", "产品", "地区", "渠道号", "渠道名",
    "收入", "eCPM", "展示次数", "点击次数", "点击率", "广告覆盖率", "CPC", "更新时间",
]

sys.path.insert(0, HERE)
sys.path.insert(0, IMPORT_DIR)
import stellar_afs  # noqa: E402
import import_afs  # noqa: E402


def yesterday(now=None):
    now = now or dt.datetime.now(TZ8)
    return (now.date() - dt.timedelta(days=1))


def default_range(days):
    end = yesterday()
    start = end - dt.timedelta(days=max(int(days), 1) - 1)
    return start.isoformat(), end.isoformat()


def item_to_csv_row(item):
    return {
        "日期": stellar_afs.parse_api_date(item.get("date")),
        "产品": str(item.get("app_name") or "").strip(),
        "地区": str(item.get("country") or "").strip(),
        "渠道号": str(item.get("channel_id") or "").strip(),
        "渠道名": str(item.get("channel_name") or "").strip(),
        "收入": item.get("revenue") or 0,
        "eCPM": item.get("ecpm") or 0,
        "展示次数": item.get("imp_cnt") or 0,
        "点击次数": item.get("click_cnt") or 0,
        "点击率": item.get("ctr") or 0,
        "广告覆盖率": item.get("matched_rate") or 0,
        "CPC": item.get("cpc") or 0,
        "更新时间": str(item.get("update_time") or "").strip(),
    }


def write_csv(rows, start, end):
    os.makedirs(RAW, exist_ok=True)
    ts = dt.datetime.now(TZ8).strftime("%Y%m%d_%H%M")
    path = os.path.join(RAW, f"api_{start.replace('-', '')}_{end.replace('-', '')}_{ts}.csv")
    i = 1
    while os.path.exists(path):
        path = os.path.join(RAW, f"api_{start.replace('-', '')}_{end.replace('-', '')}_{ts}_{i}.csv")
        i += 1
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=CSV_FIELDS)
        w.writeheader()
        w.writerows(rows)
    return path


def parse_args(argv):
    p = argparse.ArgumentParser(description="Import Xiaomi Stellar AFS via API (no deploy by default)")
    p.add_argument("--days", type=int, default=7, help="Number of days ending yesterday (default 7)")
    p.add_argument("--start", help="Start date yyyy-MM-dd (inclusive)")
    p.add_argument("--end", help="End date yyyy-MM-dd (inclusive, default yesterday)")
    p.add_argument("--threshold", type=int, default=10000, help="API page size, max 10000")
    p.add_argument("--deploy", action="store_true", help="Also deploy cse_deploy to surge")
    return p.parse_args(argv)


def main(argv=None):
    args = parse_args(argv if argv is not None else sys.argv[1:])
    if args.start or args.end:
        end = args.end or yesterday().isoformat()
        start = args.start or end
    else:
        start, end = default_range(args.days)
    if start > end:
        sys.exit(f"invalid range: {start} > {end}")
    if not os.environ.get("STELLAR_AFS_APP_KEY"):
        sys.exit("STELLAR_AFS_APP_KEY is not set")

    print(f"AFS API pull {start}..{end}")
    items = stellar_afs.fetch_items(start, end, threshold=args.threshold)
    rows = [item_to_csv_row(it) for it in items]
    rows = [r for r in rows if r["日期"]]
    if not rows:
        sys.exit(f"AFS API returned no rows for {start}..{end}")
    rows.sort(key=lambda r: (r["日期"], r["渠道号"], r["地区"], r["产品"]))
    src = write_csv(rows, start, end)
    print(f"converted {len(rows)} API rows -> {src}")
    result = import_afs.import_csv(src, deploy=args.deploy)
    return 0 if result else 1


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as e:
        # Do not include request URLs (they carry a sign).
        print(f"AFS API sync failed: {type(e).__name__}: {e}", file=sys.stderr)
        raise
