import calendar
import gc
import json
import os
import re
import shutil
import tempfile
import threading
import time
import traceback
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

try:
    import cgi
except ImportError:
    cgi = None

import pandas as pd

import sim_usage as su

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_ROOT = os.path.join(BASE_DIR, ".data")
STATIC_DIR = os.path.join(BASE_DIR, "static")
os.makedirs(DATA_ROOT, exist_ok=True)
os.makedirs(STATIC_DIR, exist_ok=True)

JOB_LOCK = threading.Lock()
JOB_STATE = {
    "status": "idle",        # idle | running | done | error
    "progress": 0,
    "message": "Ready",
    "active_month": "NOVEMBER_2026_11",
    "output_format": "xlsx",
    "terminal_log": [],
    "error": None,
    "updated_at": time.time(),
}


def set_job(**kwargs):
    with JOB_LOCK:
        JOB_STATE.update(kwargs)
        JOB_STATE["updated_at"] = time.time()


def get_job():
    with JOB_LOCK:
        return dict(JOB_STATE)


def month_dir(month_name):
    p = os.path.join(DATA_ROOT, month_name)
    os.makedirs(p, exist_ok=True)
    return p


def list_months():
    found = []
    if os.path.isdir(DATA_ROOT):
        for name in sorted(os.listdir(DATA_ROOT)):
            m_dir = os.path.join(DATA_ROOT, name)
            if os.path.isdir(m_dir) and os.path.exists(os.path.join(m_dir, "analytics.json")):
                found.append(name)
    return found


def save_csv_output(table, path, days_in_month):
    out = table.copy()
    day_cols = [c for c in out.columns if c != su.SIM_COL]
    active_days = out[day_cols].notna().sum(axis=1)
    out["total"] = active_days.astype(str) + f"/{days_in_month}"
    out.to_csv(path, index=False)


def ensure_initial_cache():
    for name in sorted(os.listdir(DATA_ROOT)):
        m_dir = os.path.join(DATA_ROOT, name)
        if not os.path.isdir(m_dir):
            continue
        data_csv = os.path.join(m_dir, "data.csv")
        analytics_path = os.path.join(m_dir, "analytics.json")
        xlsx_path = os.path.join(m_dir, f"{name}.xlsx")
        csv_out_path = os.path.join(m_dir, f"{name}_output.csv")
        if os.path.exists(data_csv) and not os.path.exists(analytics_path):
            try:
                table = pd.read_csv(data_csv, dtype={su.SIM_COL: str})
                day_cols = sorted(c for c in table.columns if c != su.SIM_COL)
                for c in day_cols:
                    table[c] = pd.to_numeric(table[c], errors="coerce").round().astype("Int64")
                year, mon, clean_name = su.infer_month_info(name, day_cols)
                days_in_month = calendar.monthrange(year, mon)[1]
                added = [c[-10:] for c in day_cols]
                analytics = su.build_analytics(table, year, mon, clean_name, added_days=added, new_sims_added=0)
                analytics["terminal_lines"] = format_terminal_lines(clean_name, len(day_cols), f"{clean_name}.xlsx", analytics, [])
                with open(analytics_path, "w") as fh:
                    json.dump(analytics, fh)
                if not os.path.exists(xlsx_path):
                    su.save_report(table, xlsx_path, days_in_month, analytics=analytics)
                if not os.path.exists(csv_out_path):
                    save_csv_output(table, csv_out_path, days_in_month)
                set_job(active_month=clean_name)
            except Exception as exc:
                print("Initial cache load warning:", exc)


def format_terminal_lines(month_name, file_count, out_filename, analytics, per_file_logs):
    lines = [
        f"month         : {month_name} ({file_count} files)",
        f"output file   : {out_filename}",
        "",
    ]
    for item in per_file_logs:
        lines.append(f"reading {item['file']} ...")
        if item.get("skipped"):
            lines.append(f"  skipped ({item['reason']})")
        else:
            lines.append(f"  sims in file   : {item['sims_in_file']}")
            lines.append(f"  with usage     : {item['with_usage']}")
            lines.append(f"  new sims added : {item['new_sims']}")
    lines.extend([
        "",
        f"writing {out_filename} ...",
        "",
        f"saved {out_filename}",
        f"  days added now : {', '.join(d[-2:] for d in analytics.get('added_days', [])) or 'none'}",
        f"  new sims added : {analytics.get('new_sims_added', 0)}",
        f"  total sims     : {analytics.get('total_sims', 0)}",
        f"  sims with usage: {analytics.get('sims_with_usage', 0)}",
        f"  days in file   : {analytics.get('days_ratio', '0/30')}",
    ])
    if analytics.get("missing_days"):
        lines.append(f"  missing days   : {', '.join(analytics['missing_days'])}")
    if analytics.get("days_compiled") == analytics.get("days_in_month"):
        lines.append("  all days are in, the month is complete.")
    return lines


def try_sync_desktop_output(out_filename, src_path):
    try:
        desktop_out = os.path.join(os.path.expanduser("~"), "Desktop", su.MASTER_FOLDER, su.OUTPUT_FOLDER)
        if os.path.isdir(desktop_out):
            shutil.copy2(src_path, os.path.join(desktop_out, out_filename))
    except Exception:
        pass


def process_upload_job(temp_dir, mode, folder_hint, output_format, base_file_info, daily_files_info):
    try:
        set_job(status="running", progress=5, message="Checking uploaded files...", output_format=output_format, error=None)
        table = None
        existing_days = set()
        per_file_logs = []

        if mode == "append" and base_file_info:
            base_name, base_path = base_file_info
            set_job(progress=12, message=f"Reading existing file {base_name}...")
            table = su.read_existing_table(base_path)
            existing_days = {c[-10:] for c in table.columns if c.startswith(su.HEADER + "_")}
            if not folder_hint:
                folder_hint = os.path.splitext(base_name)[0]

        daily_files_info = sorted(daily_files_info, key=lambda x: x[0])

        inferred_dates = []
        for fname, _ in daily_files_info:
            m = re.search(r"(\d{4}-\d{2}-\d{2})", fname)
            if m:
                inferred_dates.append(f"{su.HEADER}_{m.group(1)}")

        _, _, preliminary_month = su.infer_month_info(
            folder_hint,
            inferred_dates or (list(table.columns) if table is not None else []),
        )
        m_dir = month_dir(preliminary_month)
        cached_csv = os.path.join(m_dir, "data.csv")

        # Fast path if cached data.csv already has some or all of the dates in folder mode
        if mode == "folder" and table is None and os.path.exists(cached_csv):
            try:
                cached_df = pd.read_csv(cached_csv, dtype={su.SIM_COL: str})
                cached_dates = {c[-10:] for c in cached_df.columns if c.startswith(su.HEADER + "_")}
                upload_dates = {c[-10:] for c in inferred_dates}
                if cached_dates and cached_dates.issubset(upload_dates):
                    table = cached_df
                    existing_days = set(cached_dates)
                    for fname, _ in daily_files_info:
                        md = re.search(r"(\d{4}-\d{2}-\d{2})", fname)
                        if md and md.group(1) in cached_dates:
                            col_c = f"{su.HEADER}_{md.group(1)}"
                            u_cnt = int(pd.to_numeric(table[col_c], errors="coerce").notna().sum()) if col_c in table.columns else 0
                            per_file_logs.append({
                                "file": fname,
                                "skipped": False,
                                "sims_in_file": int(len(table)),
                                "with_usage": u_cnt,
                                "new_sims": 0,
                            })
            except Exception:
                table = None
                existing_days = set()
                per_file_logs = []

        added = []
        total_new_sims = 0
        total_files = max(1, len(daily_files_info))

        for idx, (fname, fpath) in enumerate(daily_files_info):
            pct = 15 + int(((idx + 1) / total_files) * 60)
            m_date = re.search(r"(\d{4}-\d{2}-\d{2})", fname)
            if m_date and m_date.group(1) in existing_days:
                if mode == "append":
                    per_file_logs.append({
                        "file": fname,
                        "skipped": True,
                        "reason": f"{m_date.group(1)} already in file",
                    })
                continue

            set_job(progress=pct, message=f"Reading {fname} ({idx + 1}/{total_files})...")
            raw = su.read_report(fpath)
            date = su.get_date(fpath, raw)
            if not date:
                raise ValueError(
                    f"This file is not compatible: '{fname}' does not have a valid date in its file name or 'eventdate' column."
                )

            col = f"{su.HEADER}_{date}"
            if table is not None and col in table.columns:
                per_file_logs.append({
                    "file": fname,
                    "skipped": True,
                    "reason": f"{date} already in file",
                })
                continue

            day = su.clean(raw)
            del raw
            gc.collect()
            with_usage = int(day[su.USAGE_COL].notna().sum())
            table, new_count = su.add_day(table, day, col)
            del day
            gc.collect()
            total_new_sims += new_count
            existing_days.add(date)
            added.append(date)

            per_file_logs.append({
                "file": fname,
                "skipped": False,
                "sims_in_file": int(len(day)),
                "with_usage": with_usage,
                "new_sims": int(new_count),
            })

        if table is None:
            raise ValueError("No valid SIM usage report files were found. Please check the uploaded folder or files.")

        day_cols = sorted(c for c in table.columns if c != su.SIM_COL)
        table = table[[su.SIM_COL] + day_cols]
        for c in day_cols:
            table[c] = pd.to_numeric(table[c], errors="coerce").round().astype("Int64")

        year, mon, clean_month = su.infer_month_info(folder_hint, day_cols)
        days_in_month = calendar.monthrange(year, mon)[1]
        m_dir = month_dir(clean_month)
        xlsx_path = os.path.join(m_dir, f"{clean_month}.xlsx")
        csv_out_path = os.path.join(m_dir, f"{clean_month}_output.csv")
        csv_cache_path = os.path.join(m_dir, "data.csv")
        analytics_path = os.path.join(m_dir, "analytics.json")

        set_job(progress=80, message=f"Calculating summary for {clean_month}...")
        skipped_files = [item for item in per_file_logs if item.get("skipped")]
        analytics = su.build_analytics(
            table,
            year,
            mon,
            clean_month,
            added_days=added if mode == "append" else (added if added else [c[-10:] for c in day_cols]),
            new_sims_added=total_new_sims,
            skipped_files=skipped_files,
        )

        ext = "csv" if output_format == "csv" else "xlsx"
        out_filename = f"{clean_month}.{ext}"
        set_job(progress=88, message=f"Writing {out_filename}...")

        if output_format == "csv":
            save_csv_output(table, csv_out_path, days_in_month)
            try_sync_desktop_output(out_filename, csv_out_path)
            if not os.path.exists(xlsx_path):
                su.save_report(table, xlsx_path, days_in_month, analytics=analytics)
        else:
            su.save_report(table, xlsx_path, days_in_month, analytics=analytics)
            save_csv_output(table, csv_out_path, days_in_month)
            try_sync_desktop_output(out_filename, xlsx_path)

        table.to_csv(csv_cache_path, index=False)

        terminal_lines = format_terminal_lines(
            clean_month,
            len(day_cols),
            out_filename,
            analytics,
            per_file_logs,
        )
        analytics["terminal_lines"] = terminal_lines
        analytics["output_format"] = ext
        analytics["output_filename"] = out_filename

        with open(analytics_path, "w") as fh:
            json.dump(analytics, fh)

        set_job(
            status="done",
            progress=100,
            message=f"Saved {out_filename}",
            active_month=clean_month,
            output_format=ext,
            terminal_log=terminal_lines,
        )
    except Exception as exc:
        traceback.print_exc()
        set_job(status="error", progress=100, message=str(exc), error=str(exc))
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


class AppHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        return

    def _send_json(self, payload, status=200):
        raw = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        if path in ("/", "/index.html"):
            index_file = os.path.join(STATIC_DIR, "index.html")
            if not os.path.exists(index_file):
                self._send_json({"error": "UI not found"}, 404)
                return
            with open(index_file, "rb") as fh:
                content = fh.read()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(content)))
            self.end_headers()
            self.wfile.write(content)
            return

        if path == "/api/job":
            self._send_json(get_job())
            return

        if path == "/api/state":
            months = list_months()
            job = get_job()
            requested = qs.get("month", [None])[0] or job.get("active_month")
            if requested not in months and months:
                requested = months[-1]
            analytics = None
            if requested:
                a_path = os.path.join(DATA_ROOT, requested, "analytics.json")
                if os.path.exists(a_path):
                    with open(a_path) as fh:
                        analytics = json.load(fh)
            self._send_json({
                "months": months,
                "active_month": requested,
                "analytics": analytics,
                "job": job,
            })
            return

        if path == "/api/download":
            months = list_months()
            job = get_job()
            requested = qs.get("month", [None])[0] or job.get("active_month")
            fmt = (qs.get("format", [None])[0] or job.get("output_format") or "xlsx").lower()
            if requested not in months and months:
                requested = months[-1]
            if not requested:
                self._send_json({"error": "No compiled file available yet."}, 404)
                return

            m_dir = os.path.join(DATA_ROOT, requested)
            if fmt == "csv":
                target_path = os.path.join(m_dir, f"{requested}_output.csv")
                if not os.path.exists(target_path):
                    data_csv = os.path.join(m_dir, "data.csv")
                    if os.path.exists(data_csv):
                        df = pd.read_csv(data_csv, dtype={su.SIM_COL: str})
                        y, m_num, _ = su.infer_month_info(requested, [c for c in df.columns if c != su.SIM_COL])
                        save_csv_output(df, target_path, calendar.monthrange(y, m_num)[1])
                dl_name = f"{requested}.csv"
                ctype = "text/csv; charset=utf-8"
            else:
                target_path = os.path.join(m_dir, f"{requested}.xlsx")
                dl_name = f"{requested}.xlsx"
                ctype = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

            if not os.path.exists(target_path):
                self._send_json({"error": "Output file not found."}, 404)
                return

            file_size = os.path.getsize(target_path)
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Disposition", f'attachment; filename="{dl_name}"')
            self.send_header("Content-Length", str(file_size))
            self.end_headers()
            with open(target_path, "rb") as fh:
                shutil.copyfileobj(fh, self.wfile)
            return

        self._send_json({"error": "Not found"}, 404)

    def do_POST(self):
        parsed = urlparse(self.path)
        if parsed.path != "/api/process":
            self._send_json({"error": "Not found"}, 404)
            return

        job = get_job()
        if job.get("status") == "running":
            self._send_json({"error": "A compilation is already running. Please wait."}, 409)
            return

        temp_dir = tempfile.mkdtemp(prefix="sim_upload_")
        try:
            form = cgi.FieldStorage(
                fp=self.rfile,
                headers=self.headers,
                environ={
                    "REQUEST_METHOD": "POST",
                    "CONTENT_TYPE": self.headers.get("Content-Type", ""),
                },
            )

            mode = form.getvalue("mode") or "folder"
            folder_hint = (form.getvalue("folder_name") or "").strip()
            output_format = (form.getvalue("output_format") or "xlsx").strip().lower()

            base_file_info = None
            if "base_file" in form:
                bf = form["base_file"]
                if getattr(bf, "filename", None):
                    bname = os.path.basename(bf.filename)
                    bpath = os.path.join(temp_dir, "base_" + bname)
                    with open(bpath, "wb") as out_f:
                        shutil.copyfileobj(bf.file, out_f)
                    base_file_info = (bname, bpath)

            daily_files_info = []
            if "files" in form:
                items = form["files"]
                if not isinstance(items, list):
                    items = [items]
                for idx, item in enumerate(items):
                    raw_filename = getattr(item, "filename", None)
                    if not raw_filename:
                        continue
                    norm_path = raw_filename.replace("\\", "/")
                    parts = [p.strip() for p in norm_path.split("/") if p.strip()]
                    if not parts:
                        continue
                    # Ignore any file inside hidden folders like .working
                    if any(p.startswith(".") for p in parts):
                        continue
                    if len(parts) > 1 and not folder_hint:
                        folder_hint = parts[0]
                    bname = parts[-1]
                    if bname.startswith(("~$", ".")):
                        continue
                    if not bname.lower().endswith((".xlsx", ".csv")):
                        continue
                    # Ignore previously compiled output files inside the month folder
                    low_bname = bname.lower()
                    if low_bname in ("data.csv", "files_read.csv") or low_bname.startswith("sim_usage_"):
                        continue
                    if folder_hint and os.path.splitext(low_bname)[0] == folder_hint.lower():
                        continue

                    dst = os.path.join(temp_dir, f"{idx:03d}_{bname}")
                    with open(dst, "wb") as out_f:
                        shutil.copyfileobj(item.file, out_f)
                    daily_files_info.append((bname, dst))

            if not daily_files_info:
                shutil.rmtree(temp_dir, ignore_errors=True)
                self._send_json({"error": "No valid daily report files (.xlsx or .csv) found in your selection."}, 400)
                return

            if mode == "append" and not base_file_info:
                shutil.rmtree(temp_dir, ignore_errors=True)
                self._send_json({"error": "Please choose the existing Excel/CSV file to append to."}, 400)
                return

            set_job(status="running", progress=2, message="Starting...", output_format=output_format, error=None)
            t = threading.Thread(
                target=process_upload_job,
                args=(temp_dir, mode, folder_hint, output_format, base_file_info, daily_files_info),
                daemon=True,
            )
            t.start()
            self._send_json({"ok": True, "status": "running"})
        except Exception as exc:
            shutil.rmtree(temp_dir, ignore_errors=True)
            self._send_json({"error": str(exc)}, 500)


def main():
    ensure_initial_cache()
    port = int(os.environ.get("PORT", "8050"))
    server = ThreadingHTTPServer(("0.0.0.0", port), AppHandler)
    print(f"SIM Usage Analytics Server running at http://localhost:{port}")
    server.serve_forever()


if __name__ == "__main__":
    main()
