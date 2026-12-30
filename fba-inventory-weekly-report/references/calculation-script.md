# Calculation script

Extract the code block with the command in SKILL.md, step 3, and run it as it is. Commands: `find`, `top`, `build`, `check`.

```python
#!/usr/bin/env python3
"""FBA inventory weekly report helper.

  find   <dir>                          list usable reports and pick this week / last week per market
  top    <report.csv> [-n 25]           best sellers in a report (helps choose the SKU list)
  build  --config C --dir D --out X     build the workbook (add --remarks R.json)
         [--tw US=file] [--lw US=file] [--forecast US=file]   override automatic picks
  check  <workbook.xlsx>                recalculate with LibreOffice and look for formula errors
"""
import argparse, csv, datetime as dt, glob, json, os, re, shutil, subprocess, sys, tempfile, warnings as _w

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

_w.filterwarnings("ignore", module="openpyxl")

NEEDED = ["snapshot-date", "sku", "asin", "available", "fc-transfer", "units-shipped-t7",
          "units-shipped-t30", "units-shipped-t60", "units-shipped-t90", "days-of-supply",
          "inbound-working", "inbound-shipped", "inbound-received", "marketplace"]
FORECAST_WEEKS = 8


# ---------- reading ----------
def read_table(path, head_only=False):
    for enc in ("utf-8-sig", "cp1252"):
        try:
            with open(path, encoding=enc, newline="") as f:
                first = f.readline()
                f.seek(0)
                rd = csv.DictReader(f, delimiter="\t" if first.count("\t") > first.count(",") else ",")
                if head_only:
                    return rd.fieldnames or [], next(rd, None)
                return rd.fieldnames or [], list(rd)
        except UnicodeDecodeError:
            continue
    raise ValueError("cannot decode " + path)


def num(v):
    v = str(v if v is not None else "").replace(",", "").strip()
    try:
        return int(round(float(v)))
    except ValueError:
        return None


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    for fmt in ("%Y-%m-%d", "%m/%d/%Y"):
        try:
            return dt.datetime.strptime(str(v).strip()[:10], fmt).date()
        except ValueError:
            pass
    raise ValueError("unknown date format: %r" % (v,))


def scan(folder):
    reports, forecasts, skipped = [], [], []
    for path in sorted(glob.glob(os.path.join(folder, "**", "*"), recursive=True)):
        ext = os.path.splitext(path)[1].lower()
        name = os.path.basename(path)
        if name.startswith("~$"):
            continue
        try:
            if ext in (".csv", ".txt"):
                cols, row = read_table(path, head_only=True)
                missing = [c for c in NEEDED if c not in cols]
                if not missing and row:
                    reports.append({"market": row["marketplace"].strip(), "file": path,
                                    "snapshot": to_date(row["snapshot-date"])})
                elif "sku" in cols and "asin" in cols and any("fulfillable" in c for c in cols):
                    skipped.append(name + ": Manage FBA Inventory export (no sales columns), "
                                   "the FBA Inventory report is needed")
            elif ext == ".xlsx" and "forecast" in name.lower():
                ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
                it = ws.iter_rows(max_row=2, values_only=True)
                head, row = list(next(it, ())), next(it, None)
                if row and "Forecast Type" in head and "Country Code" in head:
                    forecasts.append({"market": row[head.index("Country Code")], "file": path,
                                      "created": to_date(row[head.index("Forecast Created At")])})
        except Exception as e:                      # one unreadable file must not stop the scan
            skipped.append("%s: %s" % (name, e))
    return reports, forecasts, skipped


def pick(reports, forecasts, market):
    rs = sorted((r for r in reports if r["market"] == market), key=lambda r: r["snapshot"])
    if not rs:
        return None, None, None
    tw = rs[-1]
    older = [r for r in rs if r["snapshot"] < tw["snapshot"]]
    lw = min(older, key=lambda r: abs((tw["snapshot"] - r["snapshot"]).days - 7)) if older else None
    fs = sorted((f for f in forecasts if f["market"] == market), key=lambda f: f["created"])
    return tw, lw, (fs[-1] if fs else None)


def load_report(path):
    cols, rows = read_table(path)
    missing = [c for c in NEEDED if c not in cols]
    if missing:
        sys.exit("Not an FBA Inventory report: %s (missing %s)" % (path, ", ".join(missing)))
    if not rows:
        sys.exit("Report is empty: " + path)
    snaps = {r["snapshot-date"] for r in rows}
    if len(snaps) > 1:
        sys.exit("Several snapshot dates in %s: %s" % (path, sorted(snaps)))
    by = {}
    for r in rows:
        by.setdefault(r["sku"].strip(), []).append(r)
    return {"file": os.path.basename(path), "snapshot": to_date(rows[0]["snapshot-date"]),
            "market": rows[0]["marketplace"].strip(), "cols": cols, "by": by}


def load_forecast(path):
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = list(next(it))
    wk = [i for i, h in enumerate(head) if h and re.match(r"Forecast Wk \d+", str(h))][:FORECAST_WEEKS]
    period = [re.search(r"\((.*?)-(.*?)\)", str(head[i])) for i in (wk[0], wk[-1])]
    a, t = head.index("ASIN"), head.index("Forecast Type")
    data = {r[a]: sum(float(r[i] or 0) for i in wk) for r in it if r[t] == "MEAN"}
    span = "%s to %s" % (period[0].group(1), period[1].group(2)) if all(period) else ""
    return {"file": os.path.basename(path), "data": data, "days": 7 * len(wk), "span": span}


# ---------- workbook ----------
BLUE, GREY, WHITE = Font(color="0000FF"), Font(color="595959", italic=True), Font(color="FFFFFF", bold=True)
HEAD = PatternFill("solid", fgColor="1F4E78")
RED, AMBER, GREEN = (PatternFill("solid", fgColor=c) for c in ("F8CBAD", "FFE699", "C6E0B4"))
_s = Side(style="thin", color="BFBFBF")
BOX = Border(left=_s, right=_s, top=_s, bottom=_s)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
INT = r"#,##0;\-#,##0;0"


def header(ws, row, names):
    for c, n in enumerate(names, 1):
        x = ws.cell(row, c, n)
        x.fill, x.font, x.alignment, x.border = HEAD, WHITE, CENTER, BOX
    ws.row_dimensions[row].height = 45


def lines_needed(text, width):
    return sum(-(-max(len(p), 1) // max(width - 3, 1)) for p in str(text or "").split("\n"))


def values(rep, sku, warnings):
    """Numbers for one SKU, or None if it is not in the report."""
    rows = rep["by"].get(sku)
    if not rows:
        return None
    if len(rows) > 1:
        warnings.append("%s %s: %d rows in %s, quantities were added up"
                        % (rep["market"], sku, len(rows), rep["file"]))
    keys = ["available", "fc-transfer", "inbound-working", "inbound-shipped", "inbound-received",
            "units-shipped-t7", "units-shipped-t30", "units-shipped-t60", "units-shipped-t90"]
    out = {}
    for k in keys:
        got = [n for n in (num(r[k]) for r in rows) if n is not None]
        out[k] = sum(got) if got else (None if k.startswith("units") else 0)   # blank sales stay blank
    out["dos"] = num(rows[0]["days-of-supply"])
    out["asin"] = rows[0]["asin"]
    out["name"] = rows[0].get("product-name", "")
    return out


def cover(stock, units, days):
    return stock * days / units if units else None


def eta(snapshot, stock, units, days):
    if stock <= 0:
        return "OOS"
    c = cover(stock, units or 0, days)
    if c is None:
        return "no sales"
    return "> 1 year" if c > 365 else (snapshot + dt.timedelta(days=int(c))).isoformat()


def market_sheet(wb, m, cfg, mcfg, tw, lw, remarks, note, summary, warnings):
    ws = wb.create_sheet(m)
    ws["A1"] = "Amazon %s – %s: FBA inventory & inbound status (weekly)" % (m, cfg["report_name"])
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"], ws["A3"] = "Last week snapshot (LW)", "This week snapshot (TW)"
    for cell, rep in (("C2", lw), ("C3", tw)):
        ws[cell] = dt.datetime.combine(rep["snapshot"], dt.time())
        ws[cell].font, ws[cell].number_format = BLUE, "yyyy-mm-dd"
    ws["E2"] = 'Source LW: Amazon FBA Inventory report "%s"' % lw["file"]
    ws["E3"] = 'Source TW: Amazon FBA Inventory report "%s"' % tw["file"]
    gap = (tw["snapshot"] - lw["snapshot"]).days
    ws["E4"] = ("Est. stock-out = snapshot date + (available + FC transfer) ÷ daily units shipped (7d or 30d). "
                "No promo uplift. TW snapshot is %d days after LW." % gap)
    ws["E5"] = note or "A SKU that is not in a report is shown with 0 stock and blank sales."
    for c in ("E2", "E3", "E4", "E5"):
        ws[c].font = GREY
    lwd, twd = lw["snapshot"].strftime("%m-%d"), tw["snapshot"].strftime("%m-%d")
    header(ws, 7, ["SKU", "ASIN", "Product", "Available\nLW (%s)" % lwd, "Available\nTW (%s)" % twd,
                   "Δ Available", "FC transfer\nLW", "FC transfer\nTW", "Inbound\nworking", "Inbound\nshipped",
                   "Inbound\nreceiving", "Inbound\ntotal", "Units 7d\nLW", "Units 7d\nTW", "Daily avg\n7d TW",
                   "Units 30d\nLW", "Units 30d\nTW", "Daily avg\n30d TW", "Units 60d\nTW", "Daily avg\n60d TW",
                   "Units 90d\nTW", "Daily avg\n90d TW", "Est. stock-out\nLW (7d rate)",
                   "Est. stock-out\nTW (7d rate)", "Est. stock-out\nTW (30d rate)", "Amazon DoS\nLW",
                   "Amazon DoS\nTW", "Shipments / status / remarks"])
    red, amber = cfg["red_days"], cfg["amber_days"]

    def so(r, a, b, u, days, snap):
        s = "%s%d+%s%d" % (a, r, b, r)
        q = "(%s)/(%s%d/%d)" % (s, u, r, days)
        return ('=IF(%s<=0,"OOS",IF(N(%s%d)>0,IF(%s>365,"> 1 year",%s+INT(%s)),"no sales"))'
                % (s, u, r, q, snap, q))

    for r, item in enumerate(mcfg["skus"], 8):
        sku = item["sku"]
        t, l = values(tw, sku, warnings), values(lw, sku, warnings)
        if t is None and l is None:
            warnings.append("%s %s: in neither report – out of stock, or a typo in the SKU list" % (m, sku))
        elif t is None:
            warnings.append("%s %s: not in this week's report, shown as out of stock" % (m, sku))
        ref = t or l or {}
        g = lambda d, k: d[k] if d else None
        z = lambda d, k: d[k] if d else 0
        vals = {1: sku, 2: item.get("asin") or ref.get("asin"), 3: item.get("product") or ref.get("name", "")[:60],
                4: z(l, "available"), 5: z(t, "available"), 7: z(l, "fc-transfer"), 8: z(t, "fc-transfer"),
                9: z(t, "inbound-working"), 10: z(t, "inbound-shipped"), 11: z(t, "inbound-received"),
                13: g(l, "units-shipped-t7"), 14: g(t, "units-shipped-t7"), 16: g(l, "units-shipped-t30"),
                17: g(t, "units-shipped-t30"), 19: g(t, "units-shipped-t60"), 21: g(t, "units-shipped-t90"),
                26: g(l, "dos"), 27: g(t, "dos"), 28: remarks.get(sku, "")}
        calc = {6: "=E%d-D%d" % (r, r), 12: "=I%d+J%d+K%d" % (r, r, r),
                23: so(r, "D", "G", "M", 7, "$C$2"), 24: so(r, "E", "H", "N", 7, "$C$3"),
                25: so(r, "E", "H", "Q", 30, "$C$3")}
        for col, src, days in ((15, "N", 7), (18, "Q", 30), (20, "S", 60), (22, "U", 90)):
            calc[col] = '=IF(%s%d="","",%s%d/%d)' % (src, r, src, r, days)
        for c in range(1, 29):
            x = ws.cell(r, c, calc.get(c, vals.get(c)))
            x.border, x.alignment = BOX, WRAP
            if c in calc:
                x.number_format = "yyyy-mm-dd" if c >= 23 else (INT if c in (6, 12) else "0.0")
            elif 4 <= c <= 27:
                x.font, x.number_format = BLUE, INT
        stock = z(t, "available") + z(t, "fc-transfer")
        cv = cover(stock, z(t, "units-shipped-t7") or 0, 7)
        ws.cell(r, 1).fill = (RED if stock <= 0 or (cv is not None and cv < red)
                              else AMBER if cv is not None and cv <= amber else GREEN)
        ws.cell(r, 1).font = Font(bold=True)
        ws.row_dimensions[r].height = 15 * max(lines_needed(vals[3], 26), lines_needed(vals[28], 95), 1) + 3
        summary.append({"market": m, "sku": sku, "asin": vals[2], "product": vals[3],
                        "available_lw": vals[4], "available": vals[5], "fc_transfer": vals[8],
                        "receiving": vals[11], "working": vals[9], "shipped": vals[10],
                        "units_7d_lw": vals[13], "units_7d": vals[14], "units_30d": vals[17],
                        "units_60d": vals[19], "units_90d": vals[21],
                        "stockout_7d": eta(tw["snapshot"], stock, vals[14], 7),
                        "stockout_30d": eta(tw["snapshot"], stock, vals[17], 30),
                        "remark": vals[28]})
    end = 9 + len(mcfg["skus"])
    ws.cell(end, 1, "Legend: SKU cell red = out of stock or < %d days of cover (7d rate); amber = %d–%d days; "
            "green = more, or stock without sales. Blue = report values, black = formulas."
            % (red, red, amber)).font = GREY
    widths = [18, 14, 26, 11, 11, 9, 10, 10] + [9] * 14 + [13, 13, 13, 10, 10, 95]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = "D8"
    page(ws, 7)


def page(ws, head_row):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "%d:%d" % (head_row, head_row)


def low_sheet(wb, cfg, summary, fc, snaps, remarks, warnings):
    lim = cfg["low_cover_days"]
    rows = []
    for s in summary:
        f = fc.get(s["market"])
        units = f["data"].get(s["asin"]) if f else None
        if units:
            basis, days = "Amazon forecast", f["days"]
        else:
            basis, days, units = "30d sales", 30, s["units_30d"] or 0
            if not units:
                basis = "no demand data"
            if f:
                warnings.append("%s %s: no Amazon forecast, cover basis: %s" % (s["market"], s["sku"], basis))
        stock = s["available"] + s["fc_transfer"] + s["receiving"]
        cv = cover(stock, units, days)
        s.update(stock_at_amazon=stock, demand_basis=basis, demand_per_day=round(units / days, 1),
                 cover_days=None if cv is None else round(cv),
                 cover_incl_inbound=None if not units else round((stock + s["working"] + s["shipped"]) * days / units))
        if stock <= 0 or (cv is not None and cv < lim):
            rows.append((s["working"] + s["shipped"] > 0, cv or 0, s, basis, units, days))
    rows.sort(key=lambda x: x[:2])
    ws = wb.create_sheet("Low cover <%dd" % lim)
    ws["A1"] = "%s with less than %d days of cover at Amazon – for replenishment control" % (cfg["report_name"], lim)
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = ("Stock at Amazon = available + FC transfer + receiving. Demand = Amazon inventory planning forecast "
                "(MEAN, first %d weeks) where available, otherwise units shipped in the last 30 days." % FORECAST_WEEKS)
    ws["A3"] = ("If a SKU has inbound (working + shipped) it waits for check-in; without inbound, replenishment is "
                "needed. Red = no inbound, amber = inbound exists. Forecast: "
                + ("; ".join("%s %s (%s)" % (m, f["file"], f["span"]) for m, f in fc.items() if f) or "none"))
    ws["A2"].font = ws["A3"].font = GREY
    header(ws, 5, ["Market", "SKU", "ASIN", "Product", "Snapshot", "Available", "FC transfer", "Receiving",
                   "Stock at Amazon", "Demand basis", "Demand\n(units)", "Demand\n(days)", "Demand\nper day",
                   "Cover (days)", "Est. stock-out", "Units 7d", "Cover (days)\n7d rate", "Inbound\nworking",
                   "Inbound\nshipped", "Inbound\ntotal", "Cover incl.\ninbound (days)", "Status",
                   "Inbound shipments / remarks"])
    for r, (has_in, _, s, basis, units, days) in enumerate(rows, 6):
        rem = remarks.get(s["market"], {}).get(s["sku"], s["remark"])
        row = [s["market"], s["sku"], s["asin"], s["product"],
               dt.datetime.combine(snaps[s["market"]], dt.time()), s["available"], s["fc_transfer"], s["receiving"],
               "=F{0}+G{0}+H{0}", basis, units, days, "=K{0}/L{0}", '=IF(M{0}>0,I{0}/M{0},"")',
               '=IF(I{0}<=0,"OOS",IF(M{0}>0,E{0}+INT(I{0}/M{0}),""))', s["units_7d"] or 0,
               '=IF(P{0}>0,I{0}/(P{0}/7),"no sales")', s["working"], s["shipped"], "=R{0}+S{0}",
               '=IF(M{0}>0,(I{0}+T{0})/M{0},"")',
               '=IF(T{0}>0,"Inbound – waiting for check-in","No inbound – replenishment needed")', rem]
        fmt = {5: "yyyy-mm-dd", 13: "0.0", 14: "0", 15: "yyyy-mm-dd", 17: "0", 21: "0"}
        for c, v in enumerate(row, 1):
            f_ = isinstance(v, str) and v.startswith("=") and c != 23
            x = ws.cell(r, c, v.format(r) if f_ else v)
            x.border, x.alignment = BOX, WRAP
            x.number_format = fmt.get(c, "#,##0")
            if not f_ and 5 <= c <= 19 and c != 10:
                x.font = BLUE
        ws.cell(r, 22).fill = AMBER if has_in else RED
        ws.row_dimensions[r].height = 15 * max(lines_needed(s["product"], 26), lines_needed(rem, 60), 2) + 3
    if not rows:
        ws["A6"] = "No SKU below %d days." % lim
    for i, w in enumerate([8, 18, 14, 26, 11, 10, 11, 10, 10, 16, 10, 9, 9, 9, 12, 9, 12, 10, 10, 10, 12, 30, 60], 1):
        ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = "C6"
    page(ws, 5)
    return [s["market"] + " " + s["sku"] for _, _, s, *_ in rows]


# ---------- commands ----------
def load_config(path):
    cfg = json.load(open(path, encoding="utf-8-sig"))
    for k, d in (("report_name", "core SKUs"), ("low_cover_days", 60), ("red_days", 14), ("amber_days", 30)):
        cfg.setdefault(k, d)
    if not cfg.get("markets"):
        sys.exit("Config has no markets")
    for m, mc in cfg["markets"].items():
        skus = [i["sku"] for i in mc.get("skus", [])]
        if not skus:
            sys.exit("Config: market %s has no SKUs" % m)
        if len(set(skus)) != len(skus):
            sys.exit("Config: duplicate SKU in market " + m)
    return cfg


def cmd_find(a):
    reports, forecasts, skipped = scan(a.dir)
    out = {"markets": {}, "skipped": skipped}
    for m in sorted({r["market"] for r in reports}):
        tw, lw, f = pick(reports, forecasts, m)
        out["markets"][m] = {
            "this_week": [tw["file"], tw["snapshot"].isoformat()],
            "last_week": [lw["file"], lw["snapshot"].isoformat()] if lw else None,
            "days_between": (tw["snapshot"] - lw["snapshot"]).days if lw else None,
            "forecast": [f["file"], "created " + f["created"].isoformat()] if f else None}
    print(json.dumps(out, indent=1, ensure_ascii=False))


def cmd_top(a):
    rep = load_report(a.report)
    w = []
    rows = sorted(((values(rep, s, w), s) for s in rep["by"]), key=lambda x: -(x[0]["units-shipped-t30"] or 0))
    print("%s, snapshot %s, %d SKUs" % (rep["market"], rep["snapshot"], len(rows)))
    for v, s in rows[:a.n]:
        print("%-24s %-11s 30d=%-6d available=%-6d %s" % (s, v["asin"], v["units-shipped-t30"] or 0, v["available"], v["name"][:60]))


def cmd_build(a):
    cfg = load_config(a.config)
    rem = json.load(open(a.remarks, encoding="utf-8-sig")) if a.remarks else {}
    over = {k: dict(x.split("=", 1) for x in getattr(a, k)) for k in ("tw", "lw", "forecast")}
    reports, forecasts, skipped = scan(a.dir) if a.dir else ([], [], [])
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    summary, warnings, fc, snaps = [], list(skipped), {}, {}
    for m, mc in cfg["markets"].items():
        tw, lw, f = pick(reports, forecasts, m)
        tp = over["tw"].get(m) or (tw and tw["file"])
        lp = over["lw"].get(m) or (lw and lw["file"])
        fp = over["forecast"].get(m) or (f and f["file"])
        if not tp or not lp:
            sys.exit("%s: %s report not found" % (m, "this week's" if not tp else "last week's"))
        T, W = load_report(tp), load_report(lp)
        if T["market"] != m or W["market"] != m:
            sys.exit("%s: report is for another marketplace (%s / %s)" % (m, T["market"], W["market"]))
        gap = (T["snapshot"] - W["snapshot"]).days
        if gap <= 0:
            sys.exit("%s: last week's snapshot is not older than this week's" % m)
        if not 6 <= gap <= 8:
            warnings.append("%s: snapshots are %d days apart, not 7" % (m, gap))
        new, gone = [c for c in T["cols"] if c not in W["cols"]], [c for c in W["cols"] if c not in T["cols"]]
        if new or gone:
            warnings.append("%s: report columns changed (new: %s; removed: %s)" % (m, new, gone))
        if abs(len(T["by"]) - len(W["by"])) > 0.1 * len(W["by"]):
            warnings.append("%s: SKU count changed from %d to %d" % (m, len(W["by"]), len(T["by"])))
        fc[m], snaps[m] = (load_forecast(fp) if fp else None), T["snapshot"]
        if not fp:
            warnings.append("%s: no Amazon forecast file, cover uses 30d sales" % m)
        known = {i["sku"] for i in mc["skus"]} & (set(T["by"]) | set(W["by"]))
        for s in rem.get("remarks", {}).get(m, {}):
            if s not in {i["sku"] for i in mc["skus"]}:
                warnings.append("%s: remark for unknown SKU %s ignored" % (m, s))
        market_sheet(wb, m, cfg, mc, T, W, rem.get("remarks", {}).get(m, {}), rem.get("notes", {}).get(m), summary, warnings)
        asins = {}
        for s, rs in T["by"].items():
            asins.setdefault(rs[0]["asin"], []).append((s, (num(rs[0]["available"]) or 0) + (num(rs[0]["fc-transfer"]) or 0)))
        for s in known:
            asin = (T["by"].get(s) or W["by"].get(s))[0]["asin"]
            oth = [x for x in asins.get(asin, []) if x[0] != s and x[1] > 0]
            if oth and fc[m]:
                warnings.append("%s %s: other SKUs with stock on the same ASIN %s – Amazon forecast is per ASIN" % (m, s, oth))
    low = low_sheet(wb, cfg, summary, fc, snaps, rem.get("low_cover_remarks", {}), warnings)
    wb.calculation.fullCalcOnLoad = True
    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    wb.save(a.out)
    print(json.dumps({"saved": a.out, "warnings": warnings, "low_cover": low, "skus": summary},
                     indent=1, ensure_ascii=False, default=str))


def cmd_check(a):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        sys.exit("LibreOffice not found – formulas were not recalculated")
    with tempfile.TemporaryDirectory() as d:
        subprocess.run([exe, "--headless", "--convert-to", "xlsx", "--outdir", d, a.workbook],
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        wb = openpyxl.load_workbook(os.path.join(d, os.path.basename(a.workbook)), data_only=True)
        bad = ["%s!%s %s" % (ws.title, c.coordinate, c.value) for ws in wb for r in ws.iter_rows() for c in r
               if isinstance(c.value, str) and re.match(r"#(REF|DIV/0|VALUE|NAME|N/A|NUM)", c.value)]
    print("formula errors: %d" % len(bad), *bad, sep="\n")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    s = p.add_subparsers(dest="cmd", required=True)
    x = s.add_parser("find"); x.add_argument("dir"); x.set_defaults(f=cmd_find)
    x = s.add_parser("top"); x.add_argument("report"); x.add_argument("-n", type=int, default=25); x.set_defaults(f=cmd_top)
    x = s.add_parser("build"); x.set_defaults(f=cmd_build)
    x.add_argument("--config", required=True); x.add_argument("--dir"); x.add_argument("--out", required=True)
    x.add_argument("--remarks")
    for k in ("tw", "lw", "forecast"):
        x.add_argument("--" + k, action="append", default=[], metavar="MARKET=FILE")
    x = s.add_parser("check"); x.add_argument("workbook"); x.set_defaults(f=cmd_check)
    a = p.parse_args()
    a.f(a)
```
