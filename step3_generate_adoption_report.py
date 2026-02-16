import re
import shutil
from copy import copy
from pathlib import Path
from datetime import date, timedelta, datetime

import pandas as pd
from openpyxl import load_workbook


BASE = Path(__file__).resolve().parent
EXPORTS_DIR = BASE / "exports"
REPORTS_DIR = BASE / "reports"
REPORTS_DIR.mkdir(exist_ok=True)

KEEP_ONLY_NEW_SHEET = True


# -----------------------------
# Helpers
# -----------------------------
def norm(s: str) -> str:
    s = str(s or "").strip().lower()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def is_real_xlsx(path: Path) -> bool:
    try:
        with open(path, "rb") as f:
            return f.read(2) == b"PK"
    except Exception:
        return False


def find_template_file() -> Path:
    # Prefer template.xlsx
    p1 = BASE / "template.xlsx"
    if p1.exists() and p1.is_file():
        return p1

    # Else: any Adoption Report*.xlsx in folder
    for p in sorted(BASE.glob("Adoption Report*.xlsx")) + sorted(BASE.glob("Adoption Report*.xlsm")):
        if p.exists() and p.is_file():
            return p

    raise FileNotFoundError(
        "Template file not found.\n"
        "Put your template in this folder as 'template.xlsx' OR keep it as 'Adoption Report ... .xlsx' here."
    )


def latest_file_by_prefix(prefix: str, suffixes=(".csv", ".xlsx", ".xls")) -> Path | None:
    if not EXPORTS_DIR.exists():
        return None
    files = [p for p in EXPORTS_DIR.iterdir()
             if p.is_file()
             and p.name.startswith(prefix)
             and p.suffix.lower() in suffixes
             and p.stat().st_size > 0]
    if not files:
        return None
    return max(files, key=lambda p: p.stat().st_mtime)


def read_export_any(path: Path) -> pd.DataFrame:
    suf = path.suffix.lower()
    if suf == ".csv":
        return pd.read_csv(path)

    # Real xlsx starts with PK (zip)
    with open(path, "rb") as f:
        sig2 = f.read(2)

    if sig2 == b"PK":
        return pd.read_excel(path, engine="openpyxl")

    # Maybe HTML saved as .xls/.xlsx
    try:
        tables = pd.read_html(path)
        if tables:
            return tables[0]
    except Exception:
        pass

    return pd.read_csv(path)


def pick_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    cols = list(df.columns)
    ncols = {c: norm(c) for c in cols}

    for cand in candidates:
        cn = norm(cand)
        for c, nc in ncols.items():
            if cn == nc:
                return c

    for cand in candidates:
        cn = norm(cand)
        for c, nc in ncols.items():
            if cn in nc:
                return c

    return None


def parse_calls_completed(x: str) -> int:
    m = re.search(r"(\d+)\s*/\s*(\d+)", str(x))
    return int(m.group(1)) if m else 0


def parse_duration_minutes(x: str) -> int:
    s = str(x).lower()
    hrs = 0
    mins = 0
    mh = re.search(r"(\d+)\s*hr", s)
    mm = re.search(r"(\d+)\s*min", s)
    if mh:
        hrs = int(mh.group(1))
    if mm:
        mins = int(mm.group(1))
    return hrs * 60 + mins


def mins_to_excel_style(total_mins: int) -> str:
    h = total_mins // 60
    m = total_mins % 60
    return f"{h}hrs {m} mins"


def week_range_for(d: date) -> tuple[str, str]:
    week_start = d - timedelta(days=d.weekday())
    week_end = week_start + timedelta(days=6)
    return week_start.strftime("%d %b %Y"), week_end.strftime("%d %b %Y")


def sheet_name_for(d: date) -> str:
    yy = str(d.year)[2:]
    return f"{d.day}.{d.month}.{yy}"


def find_metrics_header_row(ws) -> int:
    for r in range(1, 400):
        a = ws.cell(r, 1).value
        b = ws.cell(r, 2).value
        if norm(a) == "metric" and norm(b) == "total":
            return r
    raise RuntimeError("Could not find 'Metric | Total' block in template sheet.")


def copy_row_style(ws, src_row: int, dst_row: int, max_col: int):
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for col in range(1, max_col + 1):
        s = ws.cell(src_row, col)
        t = ws.cell(dst_row, col)
        t.font = copy(s.font)
        t.border = copy(s.border)
        t.fill = copy(s.fill)
        t.number_format = s.number_format
        t.protection = copy(s.protection)
        t.alignment = copy(s.alignment)


def report_name_for(d: date) -> str:
    return f"Adoption Report Darwix x ABHI {d.strftime('%d.%m.%y')}.xlsx"


def nudges_report_name_for(d: date) -> str:
    # keep it easy for Step 4 attachment
    return f"Live Nudges {d.strftime('%d.%m.%y')}.csv"


# -----------------------------
# Main
# -----------------------------
def main():
    print("BASE:", BASE)

    template_path = find_template_file()
    print("✅ Template:", template_path.name)

    if not is_real_xlsx(template_path):
        raise RuntimeError("template.xlsx is not a real Excel .xlsx file (must start with PK).")

    # The report date is TODAY (because you export at 7:30 PM for today’s data)
    report_date = date.today()
    d_str = report_date.strftime("%d %b %Y")
    ws_start, ws_end = week_range_for(report_date)

    # 1) Pick the latest Cur8 export (NOT nudges)
    cur8_export = latest_file_by_prefix("cur8_export_")
    if not cur8_export:
        raise FileNotFoundError("No Cur8 export found in exports/ (expected file starting with cur8_export_)")

    print("✅ Using Cur8 export:", cur8_export.name)

    # 2) Also pick the latest nudges export (for copying to reports/)
    nudges_export = latest_file_by_prefix("nudges_")
    if nudges_export:
        print("✅ Found nudges export:", nudges_export.name)
    else:
        print("⚠️ No nudges export found (nudges_...) — continuing without it.")

    # Read Cur8 export
    df = read_export_any(cur8_export)

    # Detect columns (Cur8)
    col_agent = pick_col(df, ["Agent Name", "Agent", "Name"])
    col_calls = pick_col(df, ["Calls Today/Target", "Calls Completed Today/ Daily Target", "Calls Completed Today", "Calls"])
    col_dur = pick_col(df, ["Total Duration", "Duration"])
    col_weekly = pick_col(df, ["Weekly Calls Completed", "Weekly Calls"])
    col_nudges = pick_col(df, ["Nudges Generated", "Nudges"])

    missing = [("Agent", col_agent), ("Calls", col_calls), ("Duration", col_dur), ("Weekly", col_weekly), ("Nudges", col_nudges)]
    missing = [name for name, col in missing if col is None]
    if missing:
        print("\n❌ Missing required columns from Cur8 export:", missing)
        print("Cur8 export columns:")
        for c in df.columns:
            print(" -", c)
        raise SystemExit(1)

    out = pd.DataFrame({
        "Agent Name": df[col_agent].astype(str),
        "Calls": df[col_calls].astype(str),
        "Duration": df[col_dur].astype(str),
        "Weekly": pd.to_numeric(df[col_weekly], errors="coerce").fillna(0).astype(int),
        "Nudges": pd.to_numeric(df[col_nudges], errors="coerce").fillna(0).astype(int),
    })

    total_calls = int(out["Calls"].apply(parse_calls_completed).sum())
    total_mins = int(out["Duration"].apply(parse_duration_minutes).sum())

    metrics = {
        "total agents live": int(out["Agent Name"].nunique()),
        "total calls analyzed": total_calls,
        "total nudges observed": int(out["Nudges"].sum()),
        "total call duration": mins_to_excel_style(total_mins),
    }

    # Build Adoption Report from template
    wb = load_workbook(template_path)
    template_ws = wb[wb.sheetnames[-1]]
    new_ws = wb.copy_worksheet(template_ws)
    new_ws.title = sheet_name_for(report_date)

    if KEEP_ONLY_NEW_SHEET:
        for sname in list(wb.sheetnames):
            if sname != new_ws.title:
                del wb[sname]

    metrics_header_row = find_metrics_header_row(new_ws)

    # Update header cells (Row 1)
    new_ws.cell(1, 2).value = f"Calls Completed Today/ Daily Target\n {d_str}"
    new_ws.cell(1, 3).value = f"Total Duration\n {d_str}"
    new_ws.cell(1, 4).value = f"Weekly Calls Completed\n {ws_start} - {ws_end}"

    # Data area
    data_start = 2
    data_end = metrics_header_row - 2
    capacity = max(0, data_end - data_start + 1)
    needed = len(out)

    if needed > capacity:
        extra = needed - capacity
        insert_at = metrics_header_row
        new_ws.insert_rows(insert_at, amount=extra)

        style_src_row = insert_at - 1
        for r in range(insert_at, insert_at + extra):
            copy_row_style(new_ws, style_src_row, r, max_col=5)

        metrics_header_row = find_metrics_header_row(new_ws)
        data_end = metrics_header_row - 2

    # Clear & write data
    for r in range(data_start, data_end + 1):
        for c in range(1, 6):
            new_ws.cell(r, c).value = None

    for i, row in out.iterrows():
        r = data_start + i
        new_ws.cell(r, 1).value = row["Agent Name"]
        new_ws.cell(r, 2).value = row["Calls"]
        new_ws.cell(r, 3).value = row["Duration"]
        new_ws.cell(r, 4).value = int(row["Weekly"])
        new_ws.cell(r, 5).value = int(row["Nudges"])

    # Metrics block
    label_to_row = {}
    for r in range(metrics_header_row + 1, metrics_header_row + 30):
        lbl = new_ws.cell(r, 1).value
        if lbl:
            label_to_row[norm(lbl)] = r

    for k_norm, val in metrics.items():
        if k_norm in label_to_row:
            rr = label_to_row[k_norm]
            new_ws.cell(rr, 2).value = val

    # Save Adoption Report
    out_path = REPORTS_DIR / report_name_for(report_date)
    wb.save(out_path)
    print(f"\n✅ Adoption Report XLSX generated: {out_path}")

    # Copy nudges CSV into reports folder (so Step 4 can attach it tomorrow)
    if nudges_export:
        nudges_out = REPORTS_DIR / nudges_report_name_for(report_date)
        shutil.copyfile(nudges_export, nudges_out)
        print(f"✅ Nudges CSV copied to reports: {nudges_out}")


if __name__ == "__main__":
    main()
