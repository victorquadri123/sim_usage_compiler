import calendar
import csv
import gc
import math
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

import pandas as pd

MASTER_FOLDER = "DAILY SIM USAGE"
OUTPUT_FOLDER = "OUTPUT SIM USAGE"
SIM_COL = "msisdn"
USAGE_COL = "DA_data_usage_byte"
HEADER = "data_usage"
WORK_FOLDER = ".working"

HOME = os.path.expanduser("~")
SEARCH_IN = [
    os.path.dirname(os.path.abspath(__file__)),
    os.path.join(HOME, "Desktop"),
    os.path.join(HOME, "Documents"),
    os.path.join(HOME, "Downloads"),
    HOME,
]

MONTH_RE = re.compile(r"([A-Za-z]+)_(\d{4})_(\d{2})")
NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def find_master_folder():
    for place in SEARCH_IN:
        folder = os.path.join(place, MASTER_FOLDER)
        if os.path.isdir(folder):
            return folder
    sys.exit(f"could not find '{MASTER_FOLDER}' on this laptop")


def month_folders(master):
    found = []
    if not os.path.isdir(master):
        return found
    for raw_name in os.listdir(master):
        clean_name = raw_name.strip()
        m = MONTH_RE.fullmatch(clean_name)
        if m and os.path.isdir(os.path.join(master, raw_name)):
            found.append((int(m.group(2)), int(m.group(3)), clean_name, raw_name))
    return sorted(found)


def read_xlsx_fast(path, allowed_cols=None):
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            sheets = sorted(n for n in names if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
            if not sheets:
                raise ValueError("no worksheet xml")

            ss = []
            if "xl/sharedStrings.xml" in names:
                for _, el in ET.iterparse(z.open("xl/sharedStrings.xml")):
                    if el.tag == NS_MAIN + "si":
                        ss.append("".join(t.text or "" for t in el.iter(NS_MAIN + "t")))
                        el.clear()

            header_map = {}
            data = {}
            row_idx = 0

            for _, el in ET.iterparse(z.open(sheets[0])):
                if el.tag != NS_MAIN + "row":
                    continue
                row_idx += 1
                row_vals = {}
                for c in el.findall(NS_MAIN + "c"):
                    ref = c.get("r") or ""
                    col_let = "".join(ch for ch in ref if ch.isalpha())
                    t = c.get("t")
                    v = c.find(NS_MAIN + "v")
                    val = v.text if v is not None else None
                    if t == "s" and val is not None:
                        val = ss[int(val)]
                    elif t == "inlineStr":
                        val = "".join(x.text or "" for x in c.iter(NS_MAIN + "t"))
                    row_vals[col_let] = val

                if row_idx == 1:
                    for col_let, col_name in row_vals.items():
                        if not col_name:
                            continue
                        col_name = str(col_name).strip()
                        if allowed_cols is None or col_name in allowed_cols:
                            header_map[col_let] = col_name
                            data[col_name] = []
                else:
                    for col_let, col_name in header_map.items():
                        data[col_name].append(row_vals.get(col_let))
                el.clear()

            return pd.DataFrame(data)
    except Exception:
        if allowed_cols is not None:
            return pd.read_excel(path, dtype={SIM_COL: str}, usecols=lambda c: c in allowed_cols)
        return pd.read_excel(path, dtype={SIM_COL: str})


def clean_filename(path):
    base = os.path.basename(path)
    base = re.sub(r"^(base_|\d{3}_)", "", base)
    return base


def read_report(path):
    cols = {SIM_COL, USAGE_COL, "eventdate"}
    try:
        if path.lower().endswith(".csv"):
            df = pd.read_csv(path, dtype={SIM_COL: str}, usecols=lambda c: c in cols)
        else:
            df = read_xlsx_fast(path, allowed_cols=cols)
    except Exception:
        raise ValueError(f"This file is not compatible: '{clean_filename(path)}' could not be read as a valid Excel or CSV report.")

    missing_cols = [c for c in (SIM_COL, USAGE_COL) if c not in df.columns]
    if missing_cols:
        raise ValueError(
            f"This file is not compatible: '{clean_filename(path)}' is not a valid daily SIM usage report "
            f"(missing required column: {', '.join(missing_cols)})."
        )
    return df


def read_existing_table(path):
    try:
        if path.lower().endswith(".csv"):
            df = pd.read_csv(path, dtype={SIM_COL: str})
        else:
            df = read_xlsx_fast(path)
    except Exception:
        raise ValueError(f"This file is not compatible: '{clean_filename(path)}' could not be read as a valid Excel or CSV file.")

    if SIM_COL not in df.columns:
        raise ValueError(
            f"This file is not compatible: '{clean_filename(path)}' is not a valid compiled SIM usage file "
            f"(missing '{SIM_COL}' column)."
        )

    day_cols = sorted(c for c in df.columns if c.startswith(HEADER + "_"))
    if not day_cols:
        raise ValueError(
            f"This file is not compatible: '{clean_filename(path)}' is not a compiled monthly SIM usage workbook "
            f"(no '{HEADER}_YYYY-MM-DD' columns found)."
        )

    df[SIM_COL] = df[SIM_COL].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    df = df[(df[SIM_COL] != "") & (df[SIM_COL] != "nan") & (df[SIM_COL] != "None")]
    out = df[[SIM_COL] + day_cols].copy()
    for c in day_cols:
        out[c] = pd.to_numeric(out[c], errors="coerce").round().astype("Int64")
    return out


def get_date(path, df):
    m = re.search(r"(\d{4}-\d{2}-\d{2})", os.path.basename(path))
    if m:
        return m.group(1)

    if "eventdate" in df.columns:
        d = df["eventdate"].dropna()
        if len(d):
            d = d.iloc[0]
            try:
                num = float(d)
                d = pd.Timestamp("1899-12-30") + pd.Timedelta(days=num)
                return d.strftime("%Y-%m-%d")
            except (ValueError, TypeError):
                pass
            if pd.api.types.is_number(d):
                d = pd.Timestamp("1899-12-30") + pd.Timedelta(days=d)
            return pd.to_datetime(d, dayfirst=True).strftime("%Y-%m-%d")

    return None


def clean(df):
    df = df[[SIM_COL, USAGE_COL]].copy()
    df[SIM_COL] = df[SIM_COL].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    df = df[(df[SIM_COL] != "") & (df[SIM_COL] != "nan") & (df[SIM_COL] != "None")]
    df[USAGE_COL] = pd.to_numeric(df[USAGE_COL], errors="coerce")
    df = df.groupby(SIM_COL, sort=False, as_index=False)[USAGE_COL].max()
    return df


def add_day(table, day, col):
    day = day.rename(columns={USAGE_COL: col})
    if table is None:
        return day, 0

    new_sims = day[~day[SIM_COL].isin(table[SIM_COL])]
    table = table.merge(day, on=SIM_COL, how="left")
    return pd.concat([table, new_sims], ignore_index=True), len(new_sims)


def load_log(path):
    log = {}
    if os.path.exists(path):
        with open(path, newline="") as fh:
            for row in csv.DictReader(fh):
                log[row["file"]] = row
    return log


def save_log(path, log):
    with open(path, "w", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=["file", "modified", "date"])
        w.writeheader()
        for row in log.values():
            w.writerow(row)


def infer_month_info(name_hint, day_cols):
    if name_hint:
        m = MONTH_RE.search(name_hint.strip())
        if m:
            mon_name = m.group(1).upper()
            year = int(m.group(2))
            mon = int(m.group(3))
            clean = f"{mon_name}_{year}_{mon:02d}"
            return year, mon, clean

    if day_cols:
        latest = sorted(day_cols)[-1][-10:]
        year = int(latest[:4])
        mon = int(latest[5:7])
        mon_name = calendar.month_name[mon].upper()
        return year, mon, f"{mon_name}_{year}_{mon:02d}"

    return 2026, 11, "NOVEMBER_2026_11"


def build_analytics(table, year, mon, month_name, added_days=None, new_sims_added=0, skipped_files=None):
    days_in_month = calendar.monthrange(year, mon)[1]
    month_prefix = f"{year}-{mon:02d}"
    day_cols = sorted(c for c in table.columns if c != SIM_COL)
    if added_days is None:
        added_list = [c[-10:] for c in day_cols]
    else:
        added_list = sorted(added_days)
    skipped_list = skipped_files or []

    active_days_series = table[day_cols].notna().sum(axis=1)
    total_sims = int(len(table))
    sims_with_usage = int((active_days_series > 0).sum())
    zero_usage_sims = total_sims - sims_with_usage
    consistent_sims = int((active_days_series == len(day_cols)).sum()) if day_cols else 0

    counts = active_days_series.value_counts().sort_index()
    frequency_rows = [
        {
            "label": f"{int(d)}/{days_in_month}",
            "days": int(d),
            "count": int(c),
            "pct_of_total": round((int(c) / total_sims * 100), 2) if total_sims else 0.0,
            "pct_of_active": round((int(c) / sims_with_usage * 100), 2) if (sims_with_usage and int(d) > 0) else 0.0,
        }
        for d, c in counts.items()
    ]

    daily_rows = []
    seen_sims_mask = None
    prev_active_mask = None
    prev_bytes = None
    prev_active_count = None

    for idx, col in enumerate(day_cols):
        date_str = col[-10:]
        series = pd.to_numeric(table[col], errors="coerce")
        active_mask = series.notna()
        active_count = int(active_mask.sum())
        total_bytes = int(series.fillna(0).sum())
        total_mb = round(total_bytes / (1024 * 1024), 2)
        total_gb = round(total_bytes / (1024 * 1024 * 1024), 4)
        avg_kb = round((total_bytes / 1024) / active_count, 2) if active_count else 0.0

        if prev_active_mask is None:
            newly_active = 0
            stopped_sims = 0
            active_diff = 0
        else:
            newly_active = int((active_mask & ~prev_active_mask).sum())
            stopped_sims = int((~active_mask & prev_active_mask).sum())
            active_diff = active_count - prev_active_count

        if prev_bytes is None or prev_bytes == 0:
            usage_pct_change = 0.0
        else:
            usage_pct_change = round(((total_bytes - prev_bytes) / prev_bytes) * 100, 2)

        if seen_sims_mask is None:
            seen_sims_mask = active_mask.copy()
            first_time_active = active_count
        else:
            first_time_active = int((active_mask & ~seen_sims_mask).sum())
            seen_sims_mask = seen_sims_mask | active_mask

        daily_rows.append({
            "date": date_str,
            "day": date_str[-2:],
            "active_sims": active_count,
            "active_diff": active_diff,
            "newly_active": newly_active,
            "first_time_active": first_time_active,
            "stopped_sims": stopped_sims,
            "total_bytes": total_bytes,
            "total_mb": total_mb,
            "total_gb": total_gb,
            "avg_kb_per_sim": avg_kb,
            "usage_pct_change": usage_pct_change,
        })

        prev_active_mask = active_mask
        prev_bytes = total_bytes
        prev_active_count = active_count

    total_bytes_all = sum(r["total_bytes"] for r in daily_rows)
    total_mb_all = round(total_bytes_all / (1024 * 1024), 2)
    total_gb_all = round(total_bytes_all / (1024 * 1024 * 1024), 3)
    num_days = len(daily_rows)
    avg_daily_bytes = total_bytes_all / num_days if num_days else 0
    avg_daily_mb = round(avg_daily_bytes / (1024 * 1024), 2)
    avg_daily_gb = round(avg_daily_bytes / (1024 * 1024 * 1024), 3)

    if daily_rows:
        peak_day = max(daily_rows, key=lambda r: r["total_bytes"])
        low_day = min(daily_rows, key=lambda r: r["total_bytes"])
    else:
        peak_day = None
        low_day = None

    # Slope & trend calculation (linear regression on daily MB)
    slope_mb_per_day = 0.0
    period_pct_change = 0.0
    trend_direction = "Stable"
    if num_days >= 2:
        xs = list(range(num_days))
        ys = [r["total_mb"] for r in daily_rows]
        x_mean = sum(xs) / num_days
        y_mean = sum(ys) / num_days
        denom = sum((x - x_mean) ** 2 for x in xs)
        if denom > 0:
            slope_mb_per_day = round(sum((x - x_mean) * (y - y_mean) for x, y in zip(xs, ys)) / denom, 2)
        first_mb = daily_rows[0]["total_mb"]
        last_mb = daily_rows[-1]["total_mb"]
        if first_mb > 0:
            period_pct_change = round(((last_mb - first_mb) / first_mb) * 100, 2)

        rel_slope = (slope_mb_per_day / y_mean * 100) if y_mean > 0 else 0.0
        if rel_slope > 1.0:
            trend_direction = "Upward Trend"
        elif rel_slope < -1.0:
            trend_direction = "Downward Trend"
        else:
            trend_direction = "Stable Pattern"

    # Flag anomalies / spikes / drops on daily rows
    if num_days >= 2:
        mb_vals = [r["total_mb"] for r in daily_rows]
        mean_mb = sum(mb_vals) / num_days
        variance = sum((v - mean_mb) ** 2 for v in mb_vals) / num_days
        std_mb = math.sqrt(variance)
        for r in daily_rows:
            if peak_day and r["date"] == peak_day["date"] and num_days > 1:
                r["status"] = "Peak Usage"
            elif low_day and r["date"] == low_day["date"] and num_days > 1:
                r["status"] = "Lowest Usage"
            elif std_mb > 0 and (r["total_mb"] - mean_mb) > 1.5 * std_mb:
                r["status"] = "High Spike"
            elif std_mb > 0 and (mean_mb - r["total_mb"]) > 1.5 * std_mb:
                r["status"] = "Low Drop"
            else:
                r["status"] = "Normal"
    elif num_days == 1:
        daily_rows[0]["status"] = "Baseline Day"

    # Forecasting (monthly, quarterly, yearly)
    projected_month_mb = round(avg_daily_mb * days_in_month, 2)
    projected_month_gb = round(projected_month_mb / 1024, 2)
    projected_quarter_gb = round((avg_daily_mb * 91.25) / 1024, 2)
    projected_year_gb = round((avg_daily_mb * 365) / 1024, 2)

    # Trend-adjusted full-month projection
    if num_days >= 2:
        remaining = max(0, days_in_month - num_days)
        last_val = daily_rows[-1]["total_mb"]
        proj_remaining = sum(max(0.0, last_val + slope_mb_per_day * (i + 1)) for i in range(remaining))
        trend_month_gb = round((total_mb_all + proj_remaining) / 1024, 2)
    else:
        trend_month_gb = projected_month_gb

    have = [c[-10:] for c in day_cols]
    last_day = int(max(have)[-2:]) if have else 0
    missing = [
        f"{d:02d}" for d in range(1, last_day + 1)
        if f"{month_prefix}-{d:02d}" not in have
    ]

    return {
        "month_name": month_name,
        "year": year,
        "month": mon,
        "days_in_month": days_in_month,
        "days_compiled": num_days,
        "days_ratio": f"{num_days}/{days_in_month}",
        "added_days": added_list,
        "skipped_files": skipped_list,
        "missing_days": missing,
        "compiled_dates": have,
        "total_sims": total_sims,
        "sims_with_usage": sims_with_usage,
        "zero_usage_sims": zero_usage_sims,
        "consistent_sims": consistent_sims,
        "new_sims_added": int(new_sims_added),
        "active_rate_pct": round((sims_with_usage / total_sims * 100), 2) if total_sims else 0.0,
        "zero_rate_pct": round((zero_usage_sims / total_sims * 100), 2) if total_sims else 0.0,
        "total_bytes": total_bytes_all,
        "total_mb": total_mb_all,
        "total_gb": total_gb_all,
        "avg_daily_mb": avg_daily_mb,
        "avg_daily_gb": avg_daily_gb,
        "peak_day": peak_day,
        "low_day": low_day,
        "trend": {
            "direction": trend_direction,
            "slope_mb_per_day": slope_mb_per_day,
            "period_pct_change": period_pct_change,
        },
        "forecast": {
            "monthly_mb": projected_month_mb,
            "monthly_gb": projected_month_gb,
            "trend_monthly_gb": trend_month_gb,
            "quarterly_gb": projected_quarter_gb,
            "yearly_gb": projected_year_gb,
        },
        "frequency_table": frequency_rows,
        "daily_table": daily_rows,
    }


def save_report(table, path, days_in_month, analytics=None):
    out = table.copy()
    day_cols = [c for c in out.columns if c != SIM_COL]

    active_days = out[day_cols].notna().sum(axis=1)
    out["total"] = active_days.astype(str) + f"/{days_in_month}"
    out[SIM_COL] = out[SIM_COL].map(lambda s: int(s) if str(s).isdigit() else s)

    counts = active_days.value_counts().sort_index()
    rows = [
        {"Days With Usage": f"{d}/{days_in_month}", "Number of SIMs": int(c)}
        for d, c in counts.items()
    ]
    rows.append({"Days With Usage": "Grand Total", "Number of SIMs": int(len(out))})
    summary = pd.DataFrame(rows)

    with pd.ExcelWriter(
        path,
        engine="xlsxwriter",
        engine_kwargs={"options": {"strings_to_urls": False}},
    ) as writer:
        out.to_excel(writer, sheet_name="SIM_Usage", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)

        wb = writer.book
        ws = writer.sheets["Summary"]
        ws.set_column(0, 1, 18)

        # Build daily consumption rows (from analytics if provided, otherwise directly from table)
        if analytics and analytics.get("daily_table"):
            daily_source = analytics["daily_table"]
        else:
            year_i, mon_i, name_i = infer_month_info("", day_cols)
            daily_source = build_analytics(table, year_i, mon_i, name_i)["daily_table"]

        if daily_source:
            daily_df = pd.DataFrame([
                {
                    "Date": r["date"],
                    "Active SIMs": r["active_sims"],
                    "New Active SIMs": r["newly_active"],
                    "Stopped SIMs": r["stopped_sims"],
                    "Total Usage (MB)": r["total_mb"],
                    "Daily Change (%)": r["usage_pct_change"],
                }
                for r in daily_source
            ])
            daily_df.to_excel(writer, sheet_name="Summary", startrow=0, startcol=3, index=False)
            ws.set_column(3, 8, 18)

            n_daily = len(daily_df)
            if n_daily >= 1:
                trend_chart = wb.add_chart({"type": "line"})
                trend_chart.add_series({
                    "name": "Daily Data Usage (MB)",
                    "categories": ["Summary", 1, 3, n_daily, 3],
                    "values": ["Summary", 1, 7, n_daily, 7],
                    "marker": {"type": "circle", "size": 6},
                    "data_labels": {"value": True},
                    "line": {"color": "#1E40AF", "width": 2.25},
                })
                trend_chart.set_title({"name": "Daily Data Consumption Trend (MB)"})
                trend_chart.set_x_axis({"name": "Date"})
                trend_chart.set_y_axis({"name": "Usage (MB)"})
                trend_chart.set_size({"width": 540, "height": 300})
                ws.insert_chart(max(len(rows), n_daily) + 2, 3, trend_chart)

        # Frequency chart (1/30 .. N/30 active SIMs)
        n_freq = len(rows) - 1  # exclude Grand Total
        start_freq_row = 2 if (n_freq > 1 and rows[0]["Days With Usage"].startswith("0/")) else 1
        if n_freq >= start_freq_row:
            freq_chart = wb.add_chart({"type": "column"})
            freq_chart.add_series({
                "name": "Number of Active SIMs",
                "categories": ["Summary", start_freq_row, 0, n_freq, 0],
                "values": ["Summary", start_freq_row, 1, n_freq, 1],
                "data_labels": {"value": True},
                "fill": {"color": "#1E40AF"},
            })
            freq_chart.set_title({"name": "Active SIMs by Days With Usage"})
            freq_chart.set_x_axis({"name": "Days With Usage"})
            freq_chart.set_y_axis({"name": "Number of SIMs"})
            freq_chart.set_size({"width": 500, "height": 300})
            ws.insert_chart(len(rows) + 2, 0, freq_chart)


def main():
    master = find_master_folder()
    months = month_folders(master)
    if not months:
        sys.exit(f"no month folders (like NOVEMBER_2026_11) found in {master}")

    if len(sys.argv) > 1:
        target = sys.argv[1].strip().lower()
        picked = [m for m in months if m[2].lower() == target]
        if not picked:
            sys.exit(f"month folder not found: {sys.argv[1]}")
        year, mon, name, raw_name = picked[0]
    else:
        year, mon, name, raw_name = months[-1]

    month_folder = os.path.join(master, raw_name)
    month_prefix = f"{year}-{mon:02d}"
    days_in_month = calendar.monthrange(year, mon)[1]

    work = os.path.join(month_folder, WORK_FOLDER)
    os.makedirs(work, exist_ok=True)
    data_file = os.path.join(work, "data.csv")
    log_file = os.path.join(work, "files_read.csv")

    out_dir = os.path.join(master, OUTPUT_FOLDER)
    os.makedirs(out_dir, exist_ok=True)
    out_name = f"{name}.xlsx"
    out_file = os.path.join(out_dir, out_name)

    files = sorted(f for f in os.listdir(month_folder)
                   if f.lower().endswith((".xlsx", ".csv"))
                   and not f.startswith(("~$", "."))
                   and f != out_name)
    if not files:
        sys.exit(f"no report files in {month_folder}")

    print(f"master folder : {master}")
    print(f"month         : {name} ({len(files)} files)")
    print(f"output file   : {out_file}")
    print()

    log = load_log(log_file)
    table = None
    if log and os.path.exists(data_file):
        table = pd.read_csv(data_file, dtype={SIM_COL: str})
    else:
        log = {}

    changed = [f for f in log
               if f not in files
               or str(os.path.getmtime(os.path.join(month_folder, f))) != log[f]["modified"]]
    if changed:
        print(f"changed or removed since last run: {', '.join(changed)}")
        print("rebuilding the month from scratch")
        print()
        log = {}
        table = None

    new_files = [f for f in files if f not in log]
    if (not new_files
            and os.path.exists(out_file)
            and os.path.getmtime(out_file) >= os.path.getmtime(__file__)):
        print("no new reports, the file is up to date")
        return

    added = []
    total_new_sims = 0
    for f in new_files:
        path = os.path.join(month_folder, f)
        print(f"reading {f} ...")
        raw = read_report(path)
        date = get_date(path, raw)
        entry = {"file": f, "modified": str(os.path.getmtime(path)), "date": "skipped"}
        log[f] = entry

        if date is None or not date.startswith(month_prefix):
            print(f"  skipped, date {date} is not in {name}")
            continue

        col = f"{HEADER}_{date}"
        if table is not None and col in table.columns:
            print(f"  skipped, {date} was already added from another file")
            continue

        day = clean(raw)
        with_usage = int(day[USAGE_COL].notna().sum())
        table, new_count = add_day(table, day, col)
        total_new_sims += new_count
        entry["date"] = date
        added.append(date)

        print(f"  sims in file   : {len(day)}")
        print(f"  with usage     : {with_usage}")
        print(f"  new sims added : {new_count}")

    if table is None:
        sys.exit("nothing to compile")

    day_cols = sorted(c for c in table.columns if c != SIM_COL)
    table = table[[SIM_COL] + day_cols]
    for c in day_cols:
        table[c] = pd.to_numeric(table[c], errors="coerce").round().astype("Int64")

    analytics = build_analytics(table, year, mon, name, added_days=added, new_sims_added=total_new_sims)

    print()
    print(f"writing {out_name} ...")
    save_report(table, out_file, days_in_month, analytics=analytics)

    table.to_csv(data_file, index=False)
    save_log(log_file, log)

    print()
    print(f"saved {out_file}")
    print(f"  days added now : {', '.join(d[-2:] for d in sorted(added)) or 'none'}")
    print(f"  new sims added : {total_new_sims}")
    print(f"  total sims     : {analytics['total_sims']}")
    print(f"  sims with usage: {analytics['sims_with_usage']}")
    print(f"  days in file   : {len(day_cols)}/{days_in_month}")
    if analytics["missing_days"]:
        print(f"  missing days   : {', '.join(analytics['missing_days'])}")
    if len(day_cols) == days_in_month:
        print("  all days are in, the month is complete.")


if __name__ == "__main__":
    main()
