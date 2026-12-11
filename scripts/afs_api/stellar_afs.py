#!/usr/bin/env python3
"""Xiaomi Stellar H5 AFS data client. Auth via STELLAR_AFS_APP_KEY (never log or write it)."""
import os, sys, json, hashlib, time, urllib.parse, urllib.request
from datetime import datetime, timedelta
from email.utils import parsedate_to_datetime
from urllib.error import HTTPError, URLError

APP_ID = "APP39EBFD7D806F955A"
USER_ID = "64569931"
BASE = "https://www.stellar.intl.miui.com/api/external/data"


def _app_key():
    k = os.environ.get("STELLAR_AFS_APP_KEY")
    if not k:
        raise RuntimeError("STELLAR_AFS_APP_KEY is not set")
    return k


def parse_api_date(value):
    """Convert API date (HTTP date or yyyy-MM-dd) to yyyy-MM-dd. Do not shift the calendar day."""
    if value is None:
        return ""
    s = str(value).strip()
    if len(s) >= 10 and s[4] == "-" and s[7] == "-":
        return s[:10]
    try:
        return parsedate_to_datetime(s).date().isoformat()
    except (TypeError, ValueError, IndexError):
        return s[:10]


def fetch(start, end, retries=6, **extra):
    """GET one date range. Retries with backoff on 429 / code 42900."""
    q = {
        "app_id": APP_ID,
        "user_id": USER_ID,
        "p": "h5_afs",
        "t": "cps",
        "startDate": start,
        "endDate": end,
    }
    q.update({k: str(v) for k, v in extra.items() if v is not None})
    sign_src = "&".join(f"{k}={q[k]}" for k in sorted(q)) + "&app_key=" + _app_key()
    q["sign"] = hashlib.md5(sign_src.encode("utf-8")).hexdigest()
    url = BASE + "?" + urllib.parse.urlencode(q)
    last_err = None
    for i in range(retries):
        try:
            try:
                with urllib.request.urlopen(url, timeout=30) as r:
                    d = json.loads(r.read().decode())
            except HTTPError as e:
                body = e.read().decode() if e.fp else ""
                try:
                    d = json.loads(body) if body else {}
                except json.JSONDecodeError:
                    d = {}
                if e.code == 429 or d.get("code") == 42900:
                    d["code"] = 42900
                else:
                    raise RuntimeError(
                        f"HTTP {e.code} code={d.get('code')} msg={d.get('msg') or d.get('message') or ''}"
                    ) from None
        except URLError as e:
            last_err = e
            time.sleep(min(2 ** i, 32))
            continue
        if d.get("code") == 42900:
            last_err = RuntimeError("42900 rate limited")
            time.sleep(min(2 ** i, 32))
            continue
        return d
    raise RuntimeError(f"AFS API still rate-limited after {retries} retries: {last_err}")


def fetch_items(start, end, threshold=10000):
    """Return all items for [start, end]. If the response is truncated, split by day and retry."""
    d = fetch(start, end, threshold=threshold)
    if d.get("code") != 20000:
        raise RuntimeError(f"AFS API error code={d.get('code')} msg={d.get('msg') or d.get('message')}")
    data = d.get("data") or {}
    total = int(data.get("total") or 0)
    actual = int(data.get("actual_total") or 0)
    items = list(data.get("items") or [])
    if actual <= total:
        return items
    start_d = datetime.strptime(start, "%Y-%m-%d").date()
    end_d = datetime.strptime(end, "%Y-%m-%d").date()
    if start_d == end_d:
        raise RuntimeError(
            f"AFS API truncated even for a single day {start}: actual_total={actual} total={total}"
        )
    items = []
    cur = start_d
    while cur <= end_d:
        day = cur.isoformat()
        items.extend(fetch_items(day, day, threshold=threshold))
        cur += timedelta(days=1)
    return items


if __name__ == "__main__":
    d = fetch(sys.argv[1], sys.argv[2], threshold=10000)
    out = sys.argv[3] if len(sys.argv) > 3 else None
    if out:
        json.dump(d, open(out, "w"), ensure_ascii=False, indent=1)
    print("code", d.get("code"), "msg", d.get("msg") or d.get("message"))
    data = d.get("data") or {}
    print("total", data.get("total"), "actual", data.get("actual_total"))
    print("columns", [c.get("name") for c in d.get("columns") or []])
