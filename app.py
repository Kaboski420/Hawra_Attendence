import os
import io
from datetime import datetime, time as dt_time
from typing import List, Optional, Tuple

import gradio as gr
import pandas as pd


# Optional: PDF -> image logo conversion
def render_pdf_logo_to_png(pdf_path: str, output_png_path: str) -> Optional[str]:
    """Render first page of a PDF to PNG using PyMuPDF if available.

    Returns the output path if successful, else None.
    """
    try:
        import fitz  # PyMuPDF
    except Exception:
        return None

    if not os.path.exists(pdf_path):
        return None
    try:
        doc = fitz.open(pdf_path)
        if len(doc) == 0:
            return None
        page = doc.load_page(0)
        pix = page.get_pixmap(dpi=180)
        os.makedirs(os.path.dirname(output_png_path), exist_ok=True)
        pix.save(output_png_path)
        return output_png_path
    except Exception:
        return None


# Storage locations
DATA_DIR = os.path.join(os.path.dirname(__file__), "data")
os.makedirs(DATA_DIR, exist_ok=True)
REG_PATH = os.path.join(os.path.dirname(__file__), "registrations.xlsx")
ATTEND_PATH = os.path.join(os.path.dirname(__file__), "attendance.xlsx")
MONTHLY_PATH = os.path.join(os.path.dirname(__file__), "monthly_attendance.xlsx")


def load_or_init_excel(path: str, columns: List[str]) -> pd.DataFrame:
    if os.path.exists(path):
        try:
            return pd.read_excel(path)
        except Exception:
            # Fallback to CSV attempt if Excel is corrupt
            try:
                return pd.read_csv(path)
            except Exception:
                pass
    df = pd.DataFrame(columns=columns)
    df.to_excel(path, index=False)
    return df


def save_df_excel(path: str, df: pd.DataFrame) -> None:
    # Write atomically to avoid corrupt files under concurrency
    base_dir = os.path.dirname(path) or "."
    tmp_path = os.path.join(base_dir, "._write_tmp.xlsx")
    # Ensure parent exists
    os.makedirs(base_dir, exist_ok=True)
    # Write with openpyxl engine due to xlsx
    with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")
        # Get the worksheet and format student_id column as text
        worksheet = writer.sheets["Sheet1"]
        # Format student_id column (column B, index 1) as text
        if "student_id" in df.columns:
            col_idx = list(df.columns).index("student_id") + 1  # Excel is 1-indexed
            col_letter = worksheet.cell(row=1, column=col_idx).column_letter
            # Set format to text for entire column (skip header)
            from openpyxl.styles import NamedStyle
            text_style = NamedStyle(name="text_style", number_format="@")
            for row in range(2, len(df) + 2):  # Start from row 2 (skip header)
                cell = worksheet.cell(row=row, column=col_idx)
                cell.number_format = "@"  # @ means text format in Excel
    os.replace(tmp_path, path)


def ensure_registration_schema(df: pd.DataFrame) -> pd.DataFrame:
    expected_cols = ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"]
    for col in expected_cols:
        if col not in df.columns:
            df[col] = pd.NA
    # Cast to consistent types - handle NaN/empty carefully
    df["name"] = df["name"].fillna("").astype(str).map(lambda s: s.strip() if pd.notna(s) and s != "" else "")
    # Convert student_id to string, removing .0 from floats
    df["student_id"] = df["student_id"].fillna("").astype(str).map(lambda s: s.rstrip('.0') if '.' in s and s.endswith('.0') else s.strip() if pd.notna(s) and s != "" else "")
    df["registered_at"] = df["registered_at"].fillna("").astype(str).map(lambda s: s.strip() if pd.notna(s) and s != "" else "")
    for col in ["latitude", "longitude", "accuracy_m"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    # Remove any rows where name and student_id are both empty (corrupted data)
    df = df[~(df["name"].eq("") & df["student_id"].eq(""))].copy()
    # Reorder columns
    return df[expected_cols].copy()


def ensure_attendance_schema(df: pd.DataFrame) -> pd.DataFrame:
    expected_cols = ["name", "student_id", "timestamp", "status", "note", "latitude", "longitude", "accuracy_m"]
    for col in expected_cols:
        if col not in df.columns:
            df[col] = pd.NA
    df["name"] = df["name"].fillna("").astype(str).map(lambda s: s.strip() if pd.notna(s) and s != "" else "")
    df["student_id"] = df["student_id"].fillna("").astype(str).map(lambda s: s.rstrip('.0') if '.' in s and s.endswith('.0') else s.strip() if pd.notna(s) and s != "" else "")
    df["timestamp"] = df["timestamp"].fillna("").astype(str).map(lambda s: s.strip() if pd.notna(s) and s != "" else "")
    df["status"] = df["status"].fillna("").astype(str).map(lambda s: s.strip().upper() if pd.notna(s) else "")
    df["note"] = df["note"].fillna("").astype(str)
    for col in ["latitude", "longitude", "accuracy_m"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df = df[~(df["name"].eq("") & df["student_id"].eq(""))].copy()
    return df[expected_cols].copy()


# Allowed attendance windows in local time (24h). Two sessions: morning and afternoon
ATTENDANCE_WINDOWS: List[Tuple[dt_time, dt_time]] = [
    (dt_time(8, 0), dt_time(8, 10)),   # Morning session: 8:00-8:10
    (dt_time(13, 0), dt_time(14, 10)), # Afternoon session: 13:00-13:10
]


def within_allowed_window(now: Optional[datetime] = None) -> bool:
    now = now or datetime.now()
    current = now.time()
    for start, end in ATTENDANCE_WINDOWS:
        if start <= current <= end:
            return True
    return False


def register_student(name: str, student_id: str, lat: Optional[float] = None, lon: Optional[float] = None, acc_m: Optional[float] = None) -> str:
    name = (name or "").strip()
    student_id = (student_id or "").strip()
    if not name or not student_id:
        return "Please provide both Name and ID."

    df = load_or_init_excel(REG_PATH, ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"])
    df = ensure_registration_schema(df)

    # Check for existing by student_id (normalize both for comparison)
    normalized_id = str(student_id).strip()
    if not df.empty and (df["student_id"].str.strip() == normalized_id).any():
        return "This ID is already registered."

    # Create new row with exact column order - use df columns order
    expected_cols = ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"]
    new_row_data = {
        "name": str(name).strip(),
        "student_id": str(student_id).strip(),
        "registered_at": datetime.now().isoformat(timespec="seconds"),
        "latitude": float(lat) if lat is not None and pd.notna(lat) else pd.NA,
        "longitude": float(lon) if lon is not None and pd.notna(lon) else pd.NA,
        "accuracy_m": float(acc_m) if acc_m is not None and pd.notna(acc_m) else pd.NA,
    }
    # Create DataFrame and reindex to match exact column order
    new_row_df = pd.DataFrame([new_row_data])
    new_row_df = new_row_df.reindex(columns=expected_cols)
    df = pd.concat([df, new_row_df], ignore_index=True)
    df = ensure_registration_schema(df)
    save_df_excel(REG_PATH, df)
    # Ensure monthly sheet includes this student
    update_monthly_sheet()
    return "Registration successful."


def lookup_student(name_or_id: str) -> Optional[Tuple[str, str]]:
    key = (name_or_id or "").strip()
    if not key:
        return None
    df = load_or_init_excel(REG_PATH, ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"])
    df = ensure_registration_schema(df)
    if df.empty:
        return None
    
    # Normalize the search key (remove .0 if present, handle empty)
    normalized_key = key.rstrip('.0') if '.' in key and key.endswith('.0') else key
    if not normalized_key:
        return None
    
    # Filter out rows with missing name or student_id
    df = df[(df["name"].astype(str).str.strip() != "") & (df["student_id"].astype(str).str.strip() != "")]
    
    # Try by exact ID match first (normalize IDs for comparison)
    df_ids_normalized = df["student_id"].astype(str).map(
        lambda s: s.rstrip('.0').strip() if '.' in s and s.endswith('.0') else str(s).strip()
    )
    m_id = df[df_ids_normalized == normalized_key]
    if not m_id.empty:
        r = m_id.iloc[0]
        return str(r["name"]).strip(), str(r["student_id"]).strip()
    
    # Then try by case-insensitive name match
    df_names_normalized = df["name"].astype(str).map(lambda s: s.strip())
    m_name = df[df_names_normalized.str.casefold() == normalized_key.casefold()]
    if not m_name.empty:
        r = m_name.iloc[0]
        return str(r["name"]).strip(), str(r["student_id"]).strip()
    
    return None


def mark_attendance(name_or_id: str, status_code: str, note_text: str, lat: Optional[float], lon: Optional[float], acc_m: Optional[float]) -> str:
    if not within_allowed_window():
        now = datetime.now().time()
        win_text = " or ".join([f"{s.strftime('%H:%M')}-{e.strftime('%H:%M')}" for s, e in ATTENDANCE_WINDOWS])
        return f"Attendance is closed. Current time: {now.strftime('%H:%M')}. Allowed windows: {win_text}"

    match = lookup_student(name_or_id)
    if not match:
        # Try to provide helpful debug info
        df_check = load_or_init_excel(REG_PATH, ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"])
        df_check = ensure_registration_schema(df_check)
        if df_check.empty:
            return f"Not found: '{name_or_id}'. No students registered yet."
        else:
            sample_ids = df_check["student_id"].astype(str).tolist()[:3]
            return f"Not found: '{name_or_id}'. Registered IDs (sample): {', '.join(sample_ids)}"

    name, student_id = match

    df = load_or_init_excel(ATTEND_PATH, [
        "name", "student_id", "timestamp", "status", "note", "latitude", "longitude", "accuracy_m"
    ])
    df = ensure_attendance_schema(df)

    # Create new row with exact column order
    expected_cols = ["name", "student_id", "timestamp", "status", "note", "latitude", "longitude", "accuracy_m"]
    new_row_data = {
        "name": str(name).strip(),
        "student_id": str(student_id).strip(),
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "status": (status_code or "0").strip().upper() if status_code in ["0", "M"] else "0",
        "note": (note_text or "").strip(),
        "latitude": float(lat) if lat is not None and pd.notna(lat) else pd.NA,
        "longitude": float(lon) if lon is not None and pd.notna(lon) else pd.NA,
        "accuracy_m": float(acc_m) if acc_m is not None and pd.notna(acc_m) else pd.NA,
    }
    # Create DataFrame and reindex to match exact column order
    new_row_df = pd.DataFrame([new_row_data])
    new_row_df = new_row_df.reindex(columns=expected_cols)
    df = pd.concat([df, new_row_df], ignore_index=True)
    df = ensure_attendance_schema(df)
    save_df_excel(ATTEND_PATH, df)
    # Update monthly after each mark
    update_monthly_sheet()
    return f"Attendance marked for {name} (ID: {student_id})."


JS_GEO_FOR_ATTEND = """
async function(attKey, statusVal, noteVal, lat, lon, acc) {
  function getPosition(options) {
    return new Promise((resolve) => {
      if (!navigator.geolocation) {
        resolve([null, null, null]);
        return;
      }
      navigator.geolocation.getCurrentPosition(
        (pos) => resolve([pos.coords.latitude, pos.coords.longitude, pos.coords.accuracy]),
        () => resolve([null, null, null]),
        options || { enableHighAccuracy: true, timeout: 8000, maximumAge: 0 }
      );
    });
  }
  const [lt, lg, ac] = await getPosition();
  // Return array MUST match the inputs order: [attKey, status, note, lat, lon, acc]
  return [attKey, statusVal, noteVal, lt, lg, ac];
}
"""

JS_GEO_FOR_REGISTER = """
async function(name, studentId, lat, lon, acc) {
  function getPosition(options) {
    return new Promise((resolve) => {
      if (!navigator.geolocation) {
        resolve([null, null, null]);
        return;
      }
      navigator.geolocation.getCurrentPosition(
        (pos) => resolve([pos.coords.latitude, pos.coords.longitude, pos.coords.accuracy]),
        () => resolve([null, null, null]),
        options || { enableHighAccuracy: true, timeout: 8000, maximumAge: 0 }
      );
    });
  }
  const [lt, lg, ac] = await getPosition();
  // Return array MUST match inputs order: [name, studentId, lat, lon, acc]
  return [name, studentId, lt, lg, ac];
}
"""


def refresh_registrations():
    df = load_or_init_excel(REG_PATH, ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"])
    df = ensure_registration_schema(df)
    return df


def refresh_attendance():
    df = load_or_init_excel(ATTEND_PATH, ["name", "student_id", "timestamp", "status", "note", "latitude", "longitude", "accuracy_m"])
    df = ensure_attendance_schema(df)
    return df


def update_monthly_sheet() -> None:
    """Recompute monthly_attendance.xlsx from registrations and attendance logs.

    Columns follow the requested template.
    Manual columns (no app logic) are preserved across recomputes:
      company name, NAME A, DAT and Birth, phone, Start Date, Bank, IBAN Num, E-mail
    Then IDENT columns used by the app: NAME, Saudi National ID
    Then per-day columns, total_absent, note
    Day values: 0 present, 1 absent, M medical.
    Absent (1) is assigned for past days with no present/medical record.
    Future days remain blank.
    """
    try:
        regs = load_or_init_excel(REG_PATH, ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"])  # seed
        regs = ensure_registration_schema(regs)
        logs = load_or_init_excel(ATTEND_PATH, ["name", "student_id", "timestamp", "status", "note", "latitude", "longitude", "accuracy_m"])  # seed
        logs = ensure_attendance_schema(logs)

        # Define manual columns expected in the monthly sheet (kept for human editing)
        manual_cols = [
            "company name",
            "NAME A",
            "DAT and Birth",
            "phone",
            "Start Date",
            "Bank",
            "IBAN Num",
            "E-mail",
        ]

        # Try to load existing monthly to preserve any manual values users have entered
        existing_monthly: Optional[pd.DataFrame] = None
        if os.path.exists(MONTHLY_PATH):
            try:
                existing_monthly = pd.read_excel(MONTHLY_PATH)
            except Exception:
                existing_monthly = None

        if regs.empty:
            # Create empty monthly with header for current month using date columns MM.DD
            now = datetime.now()
            if now.month == 12:
                next_month = datetime(now.year + 1, 1, 1)
            else:
                next_month = datetime(now.year, now.month + 1, 1)
            days = (next_month - datetime(now.year, now.month, 1)).days
            date_cols = [f"{now.month:02d}.{d:02d}" for d in range(1, days + 1)]
            cols = manual_cols + ["NAME", "Saudi National ID"] + date_cols + ["total_absent", "note"]
            pd.DataFrame(columns=cols).to_excel(MONTHLY_PATH, index=False)
            return

        now = datetime.now()
        year = now.year
        month = now.month
        # Days in month
        if month == 12:
            next_month = datetime(year + 1, 1, 1)
        else:
            next_month = datetime(year, month + 1, 1)
        days_in_month = (next_month - datetime(year, month, 1)).days

        # Prepare result df with date columns MM.DD
        day_cols = [f"{month:02d}.{d:02d}" for d in range(1, days_in_month + 1)]
        out_cols = manual_cols + ["NAME", "Saudi National ID"] + day_cols + ["total_absent", "note"]
        rows = []

        # Preprocess logs: by date and student
        def date_key(ts: str) -> Optional[datetime]:
            try:
                return datetime.fromisoformat(ts)
            except Exception:
                return None

        logs["_dt"] = logs["timestamp"].map(date_key)
        logs = logs.dropna(subset=["_dt"])  # keep valid dates

        # Build an index from existing monthly by ID to preserve manual fields
        prev_by_id = None
        if existing_monthly is not None and "Saudi National ID" in existing_monthly.columns:
            try:
                prev_by_id = existing_monthly.set_index(existing_monthly["Saudi National ID"].astype(str).str.strip())
            except Exception:
                prev_by_id = None

        for _, r in regs.iterrows():
            name = str(r["name"]).strip()
            sid = str(r["student_id"]).strip()
            row = {"NAME": name, "Saudi National ID": sid, "total_absent": 0, "note": ""}

            # Carry over any existing manual column values for this student id
            if prev_by_id is not None and sid in prev_by_id.index:
                prev_row = prev_by_id.loc[sid]
                for mc in manual_cols:
                    if mc in prev_row.index:
                        row[mc] = prev_row[mc]
            else:
                for mc in manual_cols:
                    row[mc] = ""

            notes_accum: list[str] = []
            for d in range(1, days_in_month + 1):
                day_date = datetime(year, month, d)
                col_name = f"{month:02d}.{d:02d}"
                # Filter logs for this student and date
                day_logs = logs[(logs["student_id"].astype(str).str.strip() == sid) & (logs["_dt"].dt.date == day_date.date())]
                mark = ""
                # Skip weekends: Saturday (5) and Sunday (6) are not marked and not counted
                if day_date.weekday() in (5, 6):
                    row[col_name] = ""
                    continue
                if not day_logs.empty:
                    # Determine day's mark: M if any medical, else 0 (present)
                    if (day_logs["status"].astype(str).str.upper() == "M").any():
                        mark = "M"
                    else:
                        mark = "0"
                    # Accumulate notes for this date from all logs regardless of status
                    notes = day_logs["note"].astype(str).str.strip()
                    notes_accum.extend([f"{day_date.strftime('%Y-%m-%d')}: {n}" for n in notes if n])
                else:
                    # No logs; mark absent only if day has fully passed (not future, not today before window end)
                    last_end = max((end for start, end in ATTENDANCE_WINDOWS), default=dt_time(23, 59))
                    if day_date.date() < now.date() or (day_date.date() == now.date() and now.time() > last_end):
                        mark = "1"
                row[col_name] = mark

            # total_absent count
            row["total_absent"] = sum(1 for d in day_cols if row.get(d, "") == "1")
            row["note"] = "; ".join(notes_accum)
            rows.append(row)

        out_df = pd.DataFrame(rows, columns=out_cols)
        save_df_excel(MONTHLY_PATH, out_df)
    except Exception:
        # Do not break main flow if monthly update fails
        pass


def build_ui() -> gr.Blocks:
    # Attempt to render logo from provided PDF
    logo_pdf = os.path.join(os.path.dirname(__file__), "TECHNICAL TRAINING INSTITUTE.pdf")
    logo_png = os.path.join(DATA_DIR, "tti_logo.png")
    logo_path = render_pdf_logo_to_png(logo_pdf, logo_png)

    with gr.Blocks(title="Technical Training Institute - Registration & Attendance", theme=gr.themes.Soft(primary_hue="indigo", neutral_hue="slate")) as demo:
        # Compact styles and right-aligned instruction card next to the logo
        gr.HTML("""
        <style>
          .tti-compact-card {background:#fff;border:1px solid #e5e7eb;border-radius:12px;padding:14px 16px;}
          .tti-compact-card .tti-title {margin:0 0 8px 0;font-size:32px;font-weight:900;color:#111827;letter-spacing:0.3px}
          .tti-compact-card .tti-subtitle {margin:0 0 12px 0;font-size:18px;font-weight:800;color:#374151}
          .tti-compact-card ul {margin:0 0 0 20px;padding:0}
          .tti-compact-card li {padding:3px 0;font-size:14px;color:#4b5563}
        </style>
        """)
        with gr.Row():
            with gr.Column(scale=1):
                if logo_path and os.path.exists(logo_path):
                    gr.Image(logo_path, label="", show_label=False, show_download_button=False, height=340)
                else:
                    gr.Markdown("**TECHNICAL TRAINING INSTITUTE**")
            with gr.Column(scale=3):
                gr.HTML("""
                <div class="tti-compact-card">
                  <div class="tti-title">TECHNICAL TRAINING INSTITUTE</div>
                  <div class="tti-subtitle">Student Registration and Attendance</div>
                  <ul>
                    <li>Register once with your Name and ID.</li>
                    <li>Mark attendance during the allowed session times.</li>
                    <li>Location is captured automatically if permitted.</li>
                  </ul>
                </div>
                """)

        with gr.Tabs():
            with gr.TabItem("Register"):
                reg_name = gr.Textbox(label="Full Name")
                reg_id = gr.Textbox(label="Student ID")
                reg_btn = gr.Button("Register", variant="primary")
                reg_status = gr.Markdown(visible=True)
                # Hidden inputs for GPS
                reg_lat = gr.Number(label="lat", visible=False)
                reg_lon = gr.Number(label="lon", visible=False)
                reg_acc = gr.Number(label="accuracy", visible=False)

                # On registration, show status
                reg_btn.click(
                    fn=register_student,
                    inputs=[reg_name, reg_id, reg_lat, reg_lon, reg_acc],
                    outputs=[reg_status],
                    js=JS_GEO_FOR_REGISTER,
                )

            with gr.TabItem("Attendance"):
                att_key = gr.Textbox(label="Enter Name or Student ID")
                att_status_sel = gr.Radio(["0 - Present", "M - Medical"], value="0 - Present", label="Status")
                att_note = gr.Textbox(label="Note (required for Medical)", placeholder="Reason if Medical (M)")
                att_btn = gr.Button("Mark Attendance", variant="primary")
                att_status = gr.Markdown(visible=True)

                # We add three dummy inputs that will be filled by JS (lat, lon, acc)
                lat_in = gr.Number(label="lat", visible=False)
                lon_in = gr.Number(label="lon", visible=False)
                acc_in = gr.Number(label="accuracy", visible=False)

                # Click will run client JS to obtain geolocation and pass as extra inputs
                def _status_val(s: str) -> str:
                    # Be robust to non-string inputs (e.g., None/float from UI)
                    try:
                        return "M" if str(s).strip().upper().startswith("M") else "0"
                    except Exception:
                        return "0"

                att_btn.click(
                    fn=lambda key, status, note, a, b, c: mark_attendance(key, _status_val(status), note, a, b, c),
                    inputs=[att_key, att_status_sel, att_note, lat_in, lon_in, acc_in],
                    outputs=[att_status],
                    js=JS_GEO_FOR_ATTEND,
                )

        with gr.Row():
            # Helpful info
            win_text = " or ".join([f"{s.strftime('%H:%M')}-{e.strftime('%H:%M')}" for s, e in ATTENDANCE_WINDOWS])
            gr.Markdown(f"**Attendance windows:** {win_text}")

    return demo


# Expose top-level app object for hosting platforms (e.g., Hugging Face Spaces)
app = build_ui()

if __name__ == "__main__":
    demo = app
    # Set server_name to 0.0.0.0 for LAN access and enable share unless overridden.
    # Prefer Render's PORT if available, else fall back to GRADIO_SERVER_PORT
    port_env = os.getenv("PORT") or os.getenv("GRADIO_SERVER_PORT")
    server_port = int(port_env) if port_env else None
    share_env = os.getenv("GRADIO_SHARE")
    share_val = True if share_env is None else (share_env.lower() == "true")
    demo.launch(server_name="0.0.0.0", server_port=server_port, share=share_val, show_error=True)


