#!/usr/bin/env python3
"""Stella Dashboard 业务汇报：对比页 + 各板块独立看板。"""
import argparse
import json
import re
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.series import Series, SeriesLabel
from openpyxl.chart.data_source import AxDataSource, NumDataSource, NumRef, StrRef
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.table import Table, TableFormula, TableStyleInfo

BASE = Path("/workspace/cse_deploy/api")
OUTPUT = Path("/workspace/stella_report/Stella看板业务汇报.xlsx")
TZ = ZoneInfo("Asia/Shanghai")
NAVY = "1F4E79"
TEAL = "2E75B6"
ORANGE = "C45911"
GRID = "D0D7DE"

# User-visible section names, aligned with Stella dashboard tabs.
LABEL_CSE = "Taboola-CSE搜索"
LABEL_TEST = "Flymobi-CSE搜索"
LABEL_FEED = "Taboola-信息流"
LABEL_AFS = "AFS"

# Internal keys (unchanged): CSE "RPM" = 收入/广告展示*1000 ; CSE "eCPM" = 收入/请求*1000
# Display labels (2026-12-09, industry convention): per 1000 impressions -> eCPM (千次曝光收益);
# per 1000 requests -> RPM (千次请求收益). See DISPLAY_HEADERS.
# AFS 只用观星真实字段，不做估算、不自造请求：eCPM = 收入/展示次数*1000（观星口径）；点击率 = 点击/展示；CPC = 收入/点击。
# 广告覆盖率按各行展示次数加权汇总（仅展示>0的行）。
TABLES = {
    "tbl_CSE": ["日期", "请求", "展示", "点击", "收入", "CSE1收入", "CSE2收入", "CTR", "RPM", "eCPM"],
    "tbl_TestCSE": ["日期", "请求", "匹配请求", "展示", "点击", "收入", "匹配率", "CTR", "RPM", "eCPM"],
    "tbl_Feed": ["日期", "PV", "含广告PV", "点击", "收入", "CTR", "RPM"],
    "tbl_AFS": ["日期", "收入", "eCPM", "展示次数", "点击次数", "点击率", "广告覆盖率", "CPC"],
}
CALC = {
    "tbl_CSE": {
        "CTR": 'IF(OR([@[展示]]="",[@[展示]]=0),"",[@[点击]]/[@[展示]])',
        "RPM": 'IF(OR([@[展示]]="",[@[展示]]=0),"",[@[收入]]/[@[展示]]*1000)',
        "eCPM": 'IF(OR([@[请求]]="",[@[请求]]=0),"",[@[收入]]/[@[请求]]*1000)',
    },
    "tbl_TestCSE": {
        "匹配率": 'IF(OR([@[请求]]="",[@[请求]]=0),"",[@[匹配请求]]/[@[请求]])',
        "CTR": 'IF(OR([@[展示]]="",[@[展示]]=0),"",[@[点击]]/[@[展示]])',
        "RPM": 'IF(OR([@[展示]]="",[@[展示]]=0),"",[@[收入]]/[@[展示]]*1000)',
        "eCPM": 'IF(OR([@[请求]]="",[@[请求]]=0),"",[@[收入]]/[@[请求]]*1000)',
    },
    "tbl_Feed": {
        "CTR": 'IF(OR([@[含广告PV]]="",[@[含广告PV]]=0),"",[@[点击]]/[@[含广告PV]])',
        "RPM": 'IF(OR([@[含广告PV]]="",[@[含广告PV]]=0),"",[@[收入]]/[@[含广告PV]]*1000)',
    },
    "tbl_AFS": {
        "eCPM": 'IF(OR([@[展示次数]]="",[@[展示次数]]=0),"",[@[收入]]/[@[展示次数]]*1000)',
        "点击率": 'IF(OR([@[展示次数]]="",[@[展示次数]]=0),"",[@[点击次数]]/[@[展示次数]])',
        "CPC": 'IF(OR([@[点击次数]]="",[@[点击次数]]=0),"",[@[收入]]/[@[点击次数]])',
    },
}

# Display-only renaming of column headers (internal dict keys stay the same).
DISPLAY_HEADERS = {
    "tbl_CSE": {"RPM": "eCPM", "eCPM": "RPM"},
    "tbl_TestCSE": {"RPM": "eCPM", "eCPM": "RPM"},
}


def disp(table_name, h):
    return DISPLAY_HEADERS.get(table_name, {}).get(h, h)


def read(rel):
    return json.loads((BASE / rel).read_text(encoding="utf-8"))


def money(v):
    return float(Decimal(str(v)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def source_index(rows, end):
    out = {}
    for row in rows:
        d = date.fromisoformat(row["date"])
        if d > end or row.get("partial"):
            continue
        out[row["date"]] = row
    return out


def this_row(table, formula):
    return re.sub(r"\[@\[([^\]]+)\]\]", lambda m: f"{table}[[#This Row],[{m.group(1)}]]", formula)


def previous(path):
    old = {name: {} for name in TABLES}
    if not path.exists():
        return old
    wb = load_workbook(path, data_only=True)
    structure = load_workbook(path, data_only=False)
    aliases = {"tbl_TestCSE_UTC8": "tbl_TestCSE"}
    for ws in structure:
        for table in ws.tables.values():
            name = aliases.get(table.name, table.name)
            if name not in old:
                continue
            c1, r1, c2, r2 = range_boundaries(table.ref)
            headers = [ws.cell(r1, c).value for c in range(c1, c2 + 1)]
            for vals in wb[ws.title].iter_rows(min_row=r1 + 1, max_row=r2, min_col=c1, max_col=c2, values_only=True):
                d = vals[0]
                if isinstance(d, datetime):
                    d = d.date()
                if isinstance(d, date):
                    d = d.isoformat()
                if not (isinstance(d, str) and len(d) == 10):
                    continue
                raw = {}
                for h, v in zip(headers[1:], vals[1:]):
                    if h in CALC.get(name, {}):
                        continue
                    raw[h] = v
                if any(v is not None for v in raw.values()):
                    old[name][d] = raw
    return old


def load_source(end):
    combined = source_index(read("cse/summary_date.json"), end)
    channels = read("cse/summary_date_channel.json")
    cse1 = source_index([r for r in channels if r.get("product_id") == "CSE1"], end)
    cse2 = source_index([r for r in channels if r.get("product_id") == "CSE2"], end)
    test = source_index(read("test_cse/summary_date.json"), end)
    # 老板汇报只用默认产品官方汇总，不用子产品加总覆盖或填补
    feed = source_index(
        [r for r in read("feed/data.json") if r.get("source") != "子产品汇总"],
        end,
    )
    data = {name: {} for name in TABLES}
    for d, row in combined.items():
        if d in cse1 and d in cse2:
            data["tbl_CSE"][d] = {
                "请求": row["requests"],
                "展示": row["impressions"],
                "点击": row["clicks"],
                "收入": money(row["revenue"]),
                "CSE1收入": money(cse1[d]["revenue"]),
                "CSE2收入": money(cse2[d]["revenue"]),
            }
    for d, row in test.items():
        data["tbl_TestCSE"][d] = {
            "请求": row["totalRequests"],
            "匹配请求": row["matchingRequests"],
            "展示": row["impressions"],
            "点击": row["clicks"],
            "收入": money(row["revenue"]),
        }
    for d, row in feed.items():
        data["tbl_Feed"][d] = {
            "PV": row["page_views"],
            "含广告PV": row["views_with_ads"],
            "点击": row["clicks"],
            "收入": money(row["revenue"]),
        }
    afs_path = BASE / "afs/summary_date.json"
    if afs_path.exists():
        afs = source_index(read("afs/summary_date.json"), end)
        for d, row in afs.items():
            # 观星真实字段；覆盖率已是按行展示次数加权（仅展示>0）
            data["tbl_AFS"][d] = {
                "收入": money(row["revenue"]),
                "展示次数": row["impressions"],
                "点击次数": row["clicks"],
                "广告覆盖率": row.get("coverage"),
            }
    return data


def merge_old(data, old, dates):
    for name in TABLES:
        raw_headers = [h for h in TABLES[name][1:] if h not in CALC[name]]
        for d in dates:
            if d in data[name]:
                continue
            if d in old.get(name, {}) and old[name][d].get(raw_headers[0]) is not None:
                data[name][d] = old[name][d]
    return data


def style_title(ws, text):
    ws.sheet_view.showGridLines = False
    ws["A1"] = text
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color=NAVY)
    ws.row_dimensions[1].height = 22


def computed(table_name, raw):
    """Write ready-to-view rates as values (Feishu cannot parse Excel table formulas)."""
    out = dict(raw)
    if table_name == "tbl_CSE":
        req, imp, clk, rev = raw.get("请求") or 0, raw.get("展示") or 0, raw.get("点击") or 0, raw.get("收入") or 0
        out["CTR"] = (clk / imp) if imp else None
        out["RPM"] = (rev / imp * 1000) if imp else None
        out["eCPM"] = (rev / req * 1000) if req else None
    elif table_name == "tbl_TestCSE":
        req, match, imp, clk, rev = raw.get("请求") or 0, raw.get("匹配请求") or 0, raw.get("展示") or 0, raw.get("点击") or 0, raw.get("收入") or 0
        out["匹配率"] = (match / req) if req else None
        out["CTR"] = (clk / imp) if imp else None
        out["RPM"] = (rev / imp * 1000) if imp else None
        out["eCPM"] = (rev / req * 1000) if req else None
    elif table_name == "tbl_Feed":
        ads, clk, rev = raw.get("含广告PV") or 0, raw.get("点击") or 0, raw.get("收入") or 0
        out["CTR"] = (clk / ads) if ads else None
        out["RPM"] = (rev / ads * 1000) if ads else None
    elif table_name == "tbl_AFS":
        imp, clk, rev = raw.get("展示次数") or 0, raw.get("点击次数") or 0, raw.get("收入") or 0
        out["eCPM"] = (rev / imp * 1000) if imp else None
        out["点击率"] = (clk / imp) if imp else None
        out["CPC"] = (rev / clk) if clk else None
    return out


def write_sheet(wb, title, table_name, start, end, rows, subtitle=None):
    headers = TABLES[table_name]
    ws = wb.create_sheet(title)
    style_title(ws, f"{title}    {start} 至 {end}")
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = Font(name="Calibri", size=8, italic=True, color="666666")
        ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[2].height = 28

    header_row = 3
    first = header_row + 1
    ordered = sorted(rows)
    last = header_row + max(len(ordered), 1)
    thin = Border(*(Side(style="thin", color=GRID) for _ in range(4)))
    head_fill = PatternFill("solid", fgColor=NAVY)
    head_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="222222")

    for j, h in enumerate(headers, 1):
        cell = ws.cell(header_row, j, disp(table_name, h))
        cell.font = head_font
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    calc_idx = {headers.index(h): formula for h, formula in CALC[table_name].items()}
    for i, d in enumerate(ordered):
        r = first + i
        raw = computed(table_name, rows[d])
        ws.cell(r, 1, date.fromisoformat(d))
        ws.cell(r, 1).number_format = "yyyy-mm-dd"
        for j, h in enumerate(headers[1:], 2):
            cell = ws.cell(r, j)
            cell.value = raw.get(h)
            cell.font = body_font
            cell.border = thin
            cell.alignment = Alignment(horizontal="right", vertical="center")
            if h in ("CTR", "匹配率", "广告覆盖率", "点击率"):
                cell.number_format = "0.00%"
            elif h == "CPC":
                cell.number_format = "0.000"
            elif h in ("RPM", "eCPM"):
                cell.number_format = "0.00"
            elif "收入" in h:
                cell.number_format = "$#,##0.00"
            else:
                cell.number_format = "#,##0"
        ws.cell(r, 1).font = body_font
        ws.cell(r, 1).border = thin
        ws.cell(r, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[r].height = 20

    if not ordered:
        last = first
        ws.cell(first, 1, "")

    ref = f"A{header_row}:{get_column_letter(len(headers))}{last}"
    table = Table(displayName=table_name, ref=ref)
    table._initialise_columns()
    for j, col in enumerate(table.tableColumns):
        col.name = disp(table_name, headers[j])
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "B4"
    ws.column_dimensions["A"].width = 13
    for j, h in enumerate(headers[1:], 2):
        ws.column_dimensions[get_column_letter(j)].width = 14 if ("估" in h or len(h) >= 5) else 12
    return ws, last


# Feishu cannot bind charts to Excel table/name refs; pre-extend cell ranges
# so newly pasted rows (below current data) are already inside the series.
CHART_RESERVE_ROW = 200


def add_line_chart(ws, title, value_cols, last_row, anchor, header_row=3, width=18, height=9, colors=None, y_num_fmt="$#,##0.00"):
    """Cell-range charts (not named ranges) so Feishu can render them."""
    first = header_row + 1
    if last_row < first:
        return
    chart_last = max(last_row, CHART_RESERVE_ROW)
    chart = LineChart()
    chart.title = title
    chart.style = 10
    chart.y_axis.title = None
    chart.x_axis.title = None
    chart.y_axis.numFmt = y_num_fmt
    chart.width = width
    chart.height = height
    chart.legend.position = "b"
    chart.display_blanks = "gap"
    if isinstance(value_cols, int):
        value_cols = [value_cols]
    min_col, max_col = min(value_cols), max(value_cols)
    data = Reference(ws, min_col=min_col, min_row=header_row, max_col=max_col, max_row=chart_last)
    cats = Reference(ws, min_col=1, min_row=first, max_row=chart_last)
    chart.add_data(data, titles_from_data=True, from_rows=False)
    chart.set_categories(cats)
    palette = colors or [NAVY, TEAL, ORANGE]
    for i, series in enumerate(chart.series):
        color = palette[i % len(palette)]
        series.graphicalProperties.line.solidFill = color
        series.graphicalProperties.line.width = 22000
        series.marker.symbol = "circle"
        series.marker.size = 5
        series.marker.graphicalProperties.solidFill = color
        series.marker.graphicalProperties.line.solidFill = color
    ws.add_chart(chart, anchor)


def write_compare_sheet(wb, start, end, dates, cse_rows, test_rows, index=1):
    ws = wb.create_sheet("收益对比", index)
    style_title(ws, f"{LABEL_CSE} vs {LABEL_TEST}    {start} 至 {end}")
    headers = ["日期", LABEL_CSE, LABEL_TEST, f"{LABEL_CSE} eCPM", f"{LABEL_TEST} eCPM", f"{LABEL_CSE} RPM", f"{LABEL_TEST} RPM"]
    formats = ["yyyy-mm-dd", "$#,##0.00", "$#,##0.00", "0.00", "0.00", "0.00", "0.00"]
    header_row = 3
    thin = Border(*(Side(style="thin", color=GRID) for _ in range(4)))
    for j, h in enumerate(headers, 1):
        cell = ws.cell(header_row, j, h)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for i, d in enumerate(dates):
        r = header_row + 1 + i
        cse = computed("tbl_CSE", cse_rows[d]) if d in cse_rows else {}
        tes = computed("tbl_TestCSE", test_rows[d]) if d in test_rows else {}
        values = [
            date.fromisoformat(d),
            cse.get("收入"), tes.get("收入"),
            cse.get("RPM"), tes.get("RPM"),
            cse.get("eCPM"), tes.get("eCPM"),
        ]
        for j, (val, fmt) in enumerate(zip(values, formats), 1):
            cell = ws.cell(r, j, val)
            cell.number_format = fmt
            cell.font = Font(name="Calibri", size=10)
            cell.border = thin
            cell.alignment = Alignment(horizontal="center" if j == 1 else "right", vertical="center")
        ws.row_dimensions[r].height = 20
    last = header_row + max(len(dates), 1)
    widths = [13, 20, 20, 22, 22, 24, 24]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    add_line_chart(ws, f"{LABEL_CSE}与{LABEL_TEST}收益趋势", [2, 3], last, "I3", width=18, height=9)
    add_line_chart(ws, f"{LABEL_CSE}与{LABEL_TEST} eCPM对比", [4, 5], last, "I18", width=18, height=9, y_num_fmt="0.00")
    add_line_chart(ws, f"{LABEL_CSE}与{LABEL_TEST} RPM对比", [6, 7], last, "I33", width=18, height=9, y_num_fmt="0.00")
    return ws


def _cse_metrics(req, imp, clk, rev):
    return {
        "请求": req,
        "展示": imp,
        "点击": clk,
        "收入": rev,
        "eCPM": (rev / req * 1000) if req else None,
        "RPM": (rev / imp * 1000) if imp else None,
        "CTR": (clk / imp) if imp else None,
        "CPC": (rev / clk) if clk else None,
    }


def combine_cse_search_test(cse_raw, test_raw):
    """CSE搜索 + 测试CSE 绝对值加总后再重算比率。缺一路则用已有那一路，两路都缺才返回 None。"""
    if not cse_raw and not test_raw:
        return None
    req = (cse_raw.get("请求") or 0 if cse_raw else 0) + (test_raw.get("请求") or 0 if test_raw else 0)
    imp = (cse_raw.get("展示") or 0 if cse_raw else 0) + (test_raw.get("展示") or 0 if test_raw else 0)
    clk = (cse_raw.get("点击") or 0 if cse_raw else 0) + (test_raw.get("点击") or 0 if test_raw else 0)
    rev = (cse_raw.get("收入") or 0 if cse_raw else 0) + (test_raw.get("收入") or 0 if test_raw else 0)
    return _cse_metrics(req, imp, clk, rev)


def cse_combine_note(d, cse_rows, test_rows):
    has_c, has_t = d in cse_rows, d in test_rows
    if has_c and has_t:
        return None
    if has_t and not has_c:
        return f"仅{LABEL_TEST}，缺{LABEL_CSE}"
    if has_c and not has_t:
        return f"仅{LABEL_CSE}，缺{LABEL_TEST}"
    return f"缺{LABEL_CSE}与{LABEL_TEST}"



def write_afs_channel_breakdown(ws, end, start_row=38):
    """Per-channel rows under the daily totals / charts on 观星AFS. Includes 词库, labelled."""
    path = BASE / "afs/summary_date_channel.json"
    if not path.exists():
        return
    raw = read("afs/summary_date_channel.json")
    rows = []
    for row in raw:
        d = row.get("date") or ""
        if not d or date.fromisoformat(d) > end or row.get("partial"):
            continue
        rows.append(row)
    rows.sort(key=lambda r: (r["date"], 0 if r.get("kind") == "渠道" else 1, r.get("channel") or ""))
    title_row = start_row
    ws.cell(title_row, 1, "按渠道明细（渠道计入上方日合计；词库仅展示，不计入合计）")
    ws.cell(title_row, 1).font = Font(name="Calibri", size=12, bold=True, color=NAVY)
    ws.merge_cells(start_row=title_row, start_column=1, end_row=title_row, end_column=12)
    ws.cell(title_row + 1, 1, "渠道列含渠道号与渠道名。类型=渠道/词库。eCPM=收入/展示次数×1000；点击率=点击/展示；CPC=收入/点击（点击为0时留空）。")
    ws.cell(title_row + 1, 1).font = Font(name="Calibri", size=8, italic=True, color="666666")
    ws.merge_cells(start_row=title_row + 1, start_column=1, end_row=title_row + 1, end_column=12)

    headers = ["日期", "域名", "渠道号", "渠道名", "类型", "收入", "eCPM", "展示次数", "点击次数", "点击率", "广告覆盖率", "CPC"]
    header_row = title_row + 2
    first = header_row + 1
    last = header_row + max(len(rows), 1)
    thin = Border(*(Side(style="thin", color=GRID) for _ in range(4)))
    head_fill = PatternFill("solid", fgColor=NAVY)
    head_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="222222")
    for j, h in enumerate(headers, 1):
        cell = ws.cell(header_row, j, h)
        cell.font = head_font
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for i, row in enumerate(rows):
        r = first + i
        imp, clk, rev = row.get("impressions") or 0, row.get("clicks") or 0, money(row.get("revenue") or 0)
        values = [
            date.fromisoformat(row["date"]),
            row.get("product") or "",
            row.get("channel") or "",
            row.get("channel_name") or "",
            row.get("kind") or "",
            rev,
            (rev / imp * 1000) if imp else None,
            imp,
            clk,
            (clk / imp) if imp else None,
            row.get("coverage"),
            (rev / clk) if clk else None,
        ]
        formats = [
            "yyyy-mm-dd", "@", "@", "@", "@",
            "$#,##0.00", "0.00", "#,##0", "#,##0", "0.00%", "0.00%", "0.000",
        ]
        for j, (val, fmt) in enumerate(zip(values, formats), 1):
            cell = ws.cell(r, j, val)
            cell.font = body_font
            cell.border = thin
            cell.number_format = fmt
            cell.alignment = Alignment(horizontal="center" if j <= 5 else "right", vertical="center")
        ws.row_dimensions[r].height = 20
    if not rows:
        ws.cell(first, 1, "")
    ref = f"A{header_row}:{get_column_letter(len(headers))}{last}"
    table = Table(displayName="tbl_AFS_CH", ref=ref)
    table._initialise_columns()
    for j, col in enumerate(table.tableColumns):
        col.name = headers[j]
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    widths = [13, 22, 12, 42, 8, 12, 10, 12, 12, 10, 12, 10]
    for j, w in enumerate(widths, 1):
        cur = ws.column_dimensions[get_column_letter(j)].width or 0
        ws.column_dimensions[get_column_letter(j)].width = max(cur, w)


def write_afs_compare_sheet(wb, cse_rows, test_rows, afs_rows, index=0):
    """First sheet: date-aligned AFS vs CSE合计(搜索+测试). Only dates with AFS data."""
    cmp_dates = sorted(d for d in afs_rows if d)
    ws = wb.create_sheet("AFS vs CSE", index)
    if cmp_dates:
        title_range = f"{cmp_dates[0]} 至 {cmp_dates[-1]}"
    else:
        title_range = "暂无AFS数据"
    style_title(ws, f"AFS vs CSE合计（{LABEL_CSE}+{LABEL_TEST}）    {title_range}")
    ws["A2"] = (
        "币种：美元。AFS只使用观星后台真实字段，不做估算、不自造请求。AFS日数为渠道合计（不含词库，避免与渠道重复计算）。"
        f"CSE合计（{LABEL_CSE}+{LABEL_TEST}）={LABEL_CSE}与{LABEL_TEST}的请求、广告展示、点击、收入直接加总，再重算"
        "CSE RPM=收入/请求×1000（千次请求收益）、CSE eCPM=收入/广告展示×1000（千次曝光收益）、CSE CTR=点击/广告展示、CSE合计CPC=CSE合计收入/CSE合计点击。"
        f"两路都有则合计；缺一路时CSE侧改用已有那一路，备注写「仅{LABEL_TEST}，缺{LABEL_CSE}」或「仅{LABEL_CSE}，缺{LABEL_TEST}」；两路都缺才留空。"
        "AFS eCPM=收入/展示次数×1000（千次曝光收益，观星口径）；CSE RPM=收入/请求×1000（千次请求收益）。两者分母不同，差值=AFS eCPM−CSE合计RPM。"
        "AFS CPC=AFS收入/AFS点击次数（与观星CPC同口径）；CPC差=AFS CPC−CSE合计CPC。点击为0时CPC与CPC差留空。"
        "AFS点击率=点击次数/展示次数；广告覆盖率按各行展示次数加权。AFS/CSE收入用CSE合计。"
    )
    ws.merge_cells("A2:T2")
    ws["A2"].font = Font(name="Calibri", size=8, italic=True, color="666666")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[2].height = 52

    headers = [
        "日期", "CSE合计请求", "CSE合计广告展示", "CSE合计点击",
        "AFS展示次数", "AFS点击次数", "CSE合计收入", "AFS收入", "AFS/CSE收入",
        "CSE合计RPM", "AFS eCPM", "差值", "CSE合计CPC", "AFS CPC", "CPC差",
        "CSE合计eCPM", "CSE合计CTR", "AFS点击率", "AFS广告覆盖率", "备注",
    ]
    formats = [
        "yyyy-mm-dd", "#,##0", "#,##0", "#,##0",
        "#,##0", "#,##0", "$#,##0.00", "$#,##0.00", "0.00%",
        "0.00", "0.00", "0.00", "0.000", "0.000", "0.000",
        "0.00", "0.00%", "0.00%", "0.00%", "@",
    ]
    header_row = 3
    thin = Border(*(Side(style="thin", color=GRID) for _ in range(4)))
    for j, h in enumerate(headers, 1):
        cell = ws.cell(header_row, j, h)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[header_row].height = 28

    for i, d in enumerate(cmp_dates):
        r = header_row + 1 + i
        cse = combine_cse_search_test(
            cse_rows.get(d), test_rows.get(d),
        )
        afs = computed("tbl_AFS", afs_rows[d]) if d in afs_rows else {}
        cse = cse or {}
        cse_rev, afs_rev = cse.get("收入"), afs.get("收入")
        cse_ecpm, afs_ecpm = cse.get("eCPM"), afs.get("eCPM")
        cse_cpc, afs_cpc = cse.get("CPC"), afs.get("CPC")
        rev_share = (afs_rev / cse_rev) if (afs_rev is not None and cse_rev) else None
        ecpm_diff = (afs_ecpm - cse_ecpm) if (afs_ecpm is not None and cse_ecpm is not None) else None
        cpc_diff = (afs_cpc - cse_cpc) if (afs_cpc is not None and cse_cpc is not None) else None
        values = [
            date.fromisoformat(d),
            cse.get("请求"), cse.get("展示"), cse.get("点击"),
            afs.get("展示次数"), afs.get("点击次数"),
            cse_rev, afs_rev, rev_share,
            cse_ecpm, afs_ecpm, ecpm_diff,
            cse_cpc, afs_cpc, cpc_diff,
            cse.get("RPM"), cse.get("CTR"),
            afs.get("点击率"), afs.get("广告覆盖率"),
            cse_combine_note(d, cse_rows, test_rows),
        ]
        for j, (val, fmt) in enumerate(zip(values, formats), 1):
            cell = ws.cell(r, j, val)
            cell.number_format = fmt
            cell.font = Font(name="Calibri", size=10)
            cell.border = thin
            cell.alignment = Alignment(horizontal="center" if j == 1 else "right", vertical="center")
        ws.row_dimensions[r].height = 20

    last = header_row + max(len(cmp_dates), 1)
    if not cmp_dates:
        ws.cell(header_row + 1, 1, "")
    widths = [13, 13, 16, 13, 13, 13, 13, 12, 13, 13, 12, 11, 13, 12, 11, 13, 13, 12, 16, 32]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"
    # Charts below the table. 收入=G/H(7/8), eCPM=J/K(10/11)
    chart_row = last + 3
    add_line_chart(
        ws, f"AFS与CSE合计（{LABEL_CSE}+{LABEL_TEST}）收入对比", [7, 8], last, f"A{chart_row}",
        width=18, height=9, colors=[NAVY, ORANGE],
    )
    add_line_chart(
        ws, "AFS eCPM与CSE合计RPM对比（各平台口径）", [10, 11], last, f"I{chart_row}",
        width=18, height=9, colors=[NAVY, ORANGE], y_num_fmt="0.00",
    )
    return ws, last


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--end-date", type=date.fromisoformat)
    ap.add_argument("--start-date", type=date.fromisoformat)
    ap.add_argument("--output", type=Path, default=OUTPUT)
    args = ap.parse_args()
    today = datetime.now(TZ).date()
    yesterday = today - timedelta(days=1)
    end = args.end_date or yesterday
    if end >= today:
        ap.error("不含今天")
    old = previous(args.output)
    old_dates = [date.fromisoformat(d) for rows in old.values() for d in rows if date.fromisoformat(d) <= end]
    start = args.start_date or (min(old_dates) if old_dates else end - timedelta(days=6))
    if start > end:
        ap.error("start-date must not exceed end-date")
    dates = [(start + timedelta(days=i)).isoformat() for i in range((end - start).days + 1)]

    data = merge_old(load_source(end), old, dates)
    cse_rows = {d: data["tbl_CSE"][d] for d in dates if d in data["tbl_CSE"]}
    test_rows = {d: data["tbl_TestCSE"][d] for d in dates if d in data["tbl_TestCSE"]}
    feed_rows = {d: data["tbl_Feed"][d] for d in dates if d in data["tbl_Feed"]}
    afs_rows = {d: data["tbl_AFS"][d] for d in dates if d in data["tbl_AFS"]}

    wb = Workbook()
    wb.remove(wb.active)
    wb.calculation = CalcProperties(calcId=191029, fullCalcOnLoad=True)
    cse_ws, cse_last = write_sheet(wb, LABEL_CSE, "tbl_CSE", start, end, cse_rows)
    test_ws, test_last = write_sheet(wb, LABEL_TEST, "tbl_TestCSE", start, end, test_rows)
    feed_ws, feed_last = write_sheet(wb, LABEL_FEED, "tbl_Feed", start, end, feed_rows)
    afs_start = date.fromisoformat(min(afs_rows)) if afs_rows else start
    afs_end = date.fromisoformat(max(afs_rows)) if afs_rows else end
    afs_ws, afs_last = write_sheet(
        wb, LABEL_AFS, "tbl_AFS", afs_start, afs_end, afs_rows,
        subtitle="美元；观星（newsglideway.com、huntgo2025.com）。日合计仅含渠道，词库（抽样/行业词/精确词）为同一流量的另一套拆分，不计入合计以免重复。字段与观星后台一致，不做估算、不自造请求。eCPM=收入/展示次数×1000（观星口径）；点击率=点击次数/展示次数；CPC=收入/点击次数（点击为0时留空）；广告覆盖率按各行展示次数加权汇总。渠道明细见本表下方，含渠道号、渠道名、类型。",
    )

    write_afs_compare_sheet(wb, cse_rows, test_rows, afs_rows, index=0)
    write_compare_sheet(wb, start, end, dates, cse_rows, test_rows, index=1)
    add_line_chart(cse_ws, f"{LABEL_CSE}收入趋势", 5, cse_last, "L3")
    add_line_chart(test_ws, f"{LABEL_TEST}收入趋势", 6, test_last, "L3")
    add_line_chart(feed_ws, f"{LABEL_FEED}收入趋势", 5, feed_last, "I3")
    add_line_chart(afs_ws, f"{LABEL_AFS}收入趋势", 2, afs_last, "J3", colors=[ORANGE])
    add_line_chart(afs_ws, f"{LABEL_AFS} eCPM趋势", 3, afs_last, "J18", colors=[NAVY], y_num_fmt="0.00")
    write_afs_channel_breakdown(afs_ws, end, start_row=max(afs_last + 3, 38))

    args.output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(args.output)
    print(json.dumps({
        "file": str(args.output),
        "sheets": wb.sheetnames,
        "range": [str(start), str(end)],
        "afs_range": [str(afs_start), str(afs_end)] if afs_rows else None,
        "rows": {
            "CSE搜索": list(cse_rows),
            "测试CSE": list(test_rows),
            "首页信息流": list(feed_rows),
            "观星AFS": list(afs_rows),
        },
        "revenue": {
            "CSE搜索": sum(r["收入"] for r in cse_rows.values()),
            "测试CSE": sum(r["收入"] for r in test_rows.values()),
            "首页信息流": sum(r["收入"] for r in feed_rows.values()),
            "观星AFS": sum(r["收入"] for r in afs_rows.values()),
        },
        "formulas": {
            "CSE_eCPM": "收入/广告展示*1000（千次曝光收益）",
            "CSE_RPM": "收入/请求*1000（千次请求收益）",
            "AFS_eCPM": "收入/展示次数*1000（观星口径）",
            "AFS_点击率": "点击次数/展示次数",
            "AFS_coverage": "按各行展示次数加权，只统计展示次数>0的行",
        },
        "currency": "USD",
    }, ensure_ascii=False, default=str))


if __name__ == "__main__":
    main()
