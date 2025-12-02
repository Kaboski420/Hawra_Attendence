import os
import io
import math
import json
import calendar
import subprocess
from subprocess import CalledProcessError
from datetime import datetime, time as dt_time, timedelta
from typing import List, Optional, Tuple, Dict, Any
import pytz  # Includes the Timezone Fix

import gradio as gr
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter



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


# --- Storage Locations (THIS IS THE DATA-SAVING FIX) ---
# App code directory
APP_DIR = os.path.dirname(__file__)
# Persistent data directory (use production path if available, otherwise local)
if os.path.exists("/var/data/hawra") and os.access("/var/data/hawra", os.W_OK):
    DATA_DIR = "/var/data/hawra"
else:
    # Local development: use data directory in project root
    DATA_DIR = os.path.join(APP_DIR, "data")
os.makedirs(DATA_DIR, exist_ok=True)

# Excel file paths (now point to persistent data)
# Excel file paths (now point to persistent data)
REG_PATH = os.path.join(DATA_DIR, "registrations.xlsx")
ATTEND_PATH = os.path.join(DATA_DIR, "attendance.xlsx")
LEAVES_PATH = os.path.join(DATA_DIR, "leaves.xlsx")
# MONTHLY_PATH is deprecated in favor of separate monthly files in reports/
REPORTS_DIR = os.path.join(DATA_DIR, "reports")
os.makedirs(REPORTS_DIR, exist_ok=True)

# Config file path (also in persistent data)
CONFIG_PATH = os.path.join(DATA_DIR, "config.json")

# Logo path (in the app directory)
LOGO_PDF_PATH = os.path.join(APP_DIR, "TECHNICAL TRAINING INSTITUTE.pdf")
LOGO_PNG_PATH = os.path.join(APP_DIR, "data", "tti_logo.png")


# --- Config Handling ---
def get_default_config() -> Dict[str, str]:
    """Returns a default config if the JSON file is missing or corrupt."""
    return {
      "student_pin": "3919",
      "admin_pin": "23409",
      "session_1_start": "08:00",
      "session_1_end": "08:10",
      "session_2_start": "17:00",
      "session_2_end": "17:10"
    }

def load_config() -> Dict[str, str]:
    """Loads settings from the JSON config file."""
    if not os.path.exists(CONFIG_PATH):
        save_config(get_default_config())
        return get_default_config()
    try:
        with open(CONFIG_PATH, "r") as f:
            return json.load(f)
    except (json.JSONDecodeError, FileNotFoundError):
        return get_default_config()

def save_config(config_data: Dict[str, str]) -> None:
    """Saves settings to the JSON config file."""
    with open(CONFIG_PATH, "w") as f:
        json.dump(config_data, f, indent=2)


# --- Excel & Data Handling ---
def load_or_init_excel(path: str, columns: List[str]) -> pd.DataFrame:
    if os.path.exists(path) and os.path.getsize(path) > 0:
        try:
            return pd.read_excel(path)
        except Exception:
            pass

    # Create new using openpyxl directly to ensure valid xlsx
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(columns)
        wb.save(path)
        return pd.DataFrame(columns=columns)
    except Exception as e:
        print(f"Error creating {path}: {e}")
        return pd.DataFrame(columns=columns)

def save_df_excel(path: str, df: pd.DataFrame) -> None:
    base_dir = os.path.dirname(path) or "."
    tmp_path = os.path.join(base_dir, "._write_tmp.xlsx")
    os.makedirs(base_dir, exist_ok=True)
    with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")
        worksheet = writer.sheets["Sheet1"]
        if "student_id" in df.columns:
            col_idx = list(df.columns).index("student_id") + 1
            from openpyxl.styles import NamedStyle
            text_style = NamedStyle(name="text_style", number_format="@")
            for row in range(2, len(df) + 2):
                cell = worksheet.cell(row=row, column=col_idx)
                cell.number_format = "@"
    os.replace(tmp_path, path)

def ensure_registration_schema(df: pd.DataFrame) -> pd.DataFrame:
    expected_cols = ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"]
    for col in expected_cols:
        if col not in df.columns:
            df[col] = pd.NA
    df["name"] = df["name"].fillna("").astype(str).map(lambda s: s.strip() if pd.notna(s) and s != "" else "")
    df["student_id"] = df["student_id"].fillna("").astype(str).map(lambda s: s.rstrip('.0') if '.' in s and s.endswith('.0') else s.strip() if pd.notna(s) and s != "" else "")
    df["registered_at"] = df["registered_at"].fillna("").astype(str).map(lambda s: s.strip() if pd.notna(s) and s != "" else "")
    for col in ["latitude", "longitude", "accuracy_m"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df = df[~(df["name"].eq("") & df["student_id"].eq(""))].copy()
    return df[expected_cols].copy()

def ensure_attendance_schema(df: pd.DataFrame) -> pd.DataFrame:
    """Ensures attendance DataFrame has all required columns."""
    required_cols = ["name", "student_id", "timestamp", "status", "note", "latitude", "longitude", "accuracy_m", "approval_status"]
    for col in required_cols:
        if col not in df.columns:
            df[col] = pd.NA
            # Default approval_status to 'approved' for existing records to avoid breaking old data
            if col == "approval_status":
                df[col] = "approved"
    df["name"] = df["name"].fillna("").astype(str).map(lambda s: s.strip() if pd.notna(s) and s != "" else "")
    df["student_id"] = df["student_id"].fillna("").astype(str).map(lambda s: s.rstrip('.0') if '.' in s and s.endswith('.0') else s.strip() if pd.notna(s) and s != "" else "")
    df["timestamp"] = df["timestamp"].fillna("").astype(str).map(lambda s: s.strip() if pd.notna(s) and s != "" else "")
    df["status"] = df["status"].fillna("").astype(str).map(lambda s: s.strip().upper() if pd.notna(s) else "")
    df["note"] = df["note"].fillna("").astype(str)
    for col in ["latitude", "longitude", "accuracy_m"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df = df[~(df["name"].eq("") & df["student_id"].eq(""))].copy()
    return df[required_cols].copy()


# --- Location & Time Logic ---
INSTITUTE_LAT = 48.23421096801758
INSTITUTE_LON = 16.3480167388916
# You can change this back to 500.0 when done testing
MAX_ALLOWED_DISTANCE_METERS = 500.0

def _parse_coordinates(lat: Optional[float], lon: Optional[float]) -> Tuple[Optional[float], Optional[float]]:
    try:
        lat_val = float(lat)
        lon_val = float(lon)
    except (TypeError, ValueError):
        return None, None
    if math.isnan(lat_val) or math.isnan(lon_val):
        return None, None
    return lat_val, lon_val

def haversine_distance_meters(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    R = 6371000.0
    phi1 = math.radians(lat1)
    phi2 = math.radians(lat2)
    d_phi = math.radians(lat2 - lat1)
    d_lambda = math.radians(lon2 - lon1)
    a = math.sin(d_phi / 2) ** 2 + math.cos(phi1) * math.cos(phi2) * math.sin(d_lambda / 2) ** 2
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))
    return R * c

def check_within_institute_radius(
    lat: Optional[float], lon: Optional[float]
) -> Tuple[bool, Optional[float], Optional[float], Optional[float], Optional[str]]:
    lat_val, lon_val = _parse_coordinates(lat, lon)
    if lat_val is None or lon_val is None:
        return False, None, None, None, ("Unable to detect your location. Please enable location services.")
    distance = haversine_distance_meters(lat_val, lon_val, INSTITUTE_LAT, INSTITUTE_LON)
    if distance > MAX_ALLOWED_DISTANCE_METERS:
        return False, lat_val, lon_val, distance, (f"You must be within {int(MAX_ALLOWED_DISTANCE_METERS)} meters of the institute. Current distance: {distance:.0f} meters.")
    return True, lat_val, lon_val, distance, None


def get_allowed_windows() -> Tuple[List[Tuple[dt_time, dt_time, str]], str]:
    """
    Reads dynamic sessions from config.
    Returns: ([(start, end, session_id), ...], "HH:MM-HH:MM, ...")
    """
    config = load_config()
    sessions = config.get("sessions", [])
    
    # Fallback for old config format
    if not sessions and "session_1_start" in config:
        sessions = [
            {"id": "s1", "start": config.get("session_1_start", "08:00"), "end": config.get("session_1_end", "12:00"), "active": True},
            {"id": "s2", "start": config.get("session_2_start", "13:00"), "end": config.get("session_2_end", "16:00"), "active": True}
        ]

    windows = []
    desc_parts = []
    
    for sess in sessions:
        # Check active status (default to True if missing for backward compat)
        if not sess.get("active", True):
            continue
            
        try:
            s_str = sess.get("start", "00:00")
            e_str = sess.get("end", "00:00")
            s_id = sess.get("id", "")
            
            # Generate ID if missing on read (shouldn't happen with new saves)
            if not s_id:
                import uuid
                s_id = str(uuid.uuid4())[:8]

            s_time = dt_time.fromisoformat(s_str)
            e_time = dt_time.fromisoformat(e_str)
            
            windows.append((s_time, e_time, s_id))
            desc_parts.append(f"{s_str}-{e_str}")
        except ValueError:
            continue
            
    return windows, ", ".join(desc_parts)


def within_allowed_window(now: Optional[datetime] = None) -> bool:
    """Checks if the current time is within any dynamic window."""

    # --- Timezone Fix ---
    sa_tz = pytz.timezone("Asia/Riyadh")
    now = now or datetime.now(sa_tz)
    current = now.time()
    print(f"DEBUG: within_allowed_window now={now}, current={current}, type(current)={type(current)}")
    # --- End Fix ---

    windows, _ = get_allowed_windows()

    for start, end, _ in windows:
        if start <= current <= end:
            return True
    return False

# --- Core App Logic ---
def register_student(name: str, student_id: str, lat: Optional[float] = None, lon: Optional[float] = None, acc_m: Optional[float] = None) -> str:
    name = (name or "").strip()
    student_id = (student_id or "").strip()
    if not name or not student_id:
        return "Please provide both Name and ID."

    within_range, lat_val, lon_val, distance, error_msg = check_within_institute_radius(lat, lon)
    if not within_range:
        return error_msg or "Location validation failed. Please try again."

    # This function now uses the correct REG_PATH
    df = load_or_init_excel(REG_PATH, ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"])
    df = ensure_registration_schema(df)

    normalized_id = str(student_id).strip()
    if not df.empty and (df["student_id"].str.strip() == normalized_id).any():
        return "This ID is already registered."

    expected_cols = ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"]
    new_row_data = {
        "name": str(name).strip(),
        "student_id": str(student_id).strip(),
        "registered_at": datetime.now().isoformat(timespec="seconds"),
        "latitude": lat_val if lat_val is not None else pd.NA,
        "longitude": lon_val if lon_val is not None else pd.NA,
        "accuracy_m": float(acc_m) if acc_m is not None and pd.notna(acc_m) else pd.NA,
    }
    new_row_df = pd.DataFrame([new_row_data])
    new_row_df = new_row_df.reindex(columns=expected_cols)
    df = pd.concat([df, new_row_df], ignore_index=True)
    df = ensure_registration_schema(df)
    save_df_excel(REG_PATH, df) # Saves to the correct REG_PATH
    generate_monthly_report()
    return "Registration successful."

def lookup_student(name_or_id: str) -> Optional[Tuple[str, str]]:
    key = (name_or_id or "").strip()
    if not key:
        return None
    df = load_or_init_excel(REG_PATH, ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"])
    df = ensure_registration_schema(df)
    if df.empty:
        return None

    normalized_key = key.rstrip('.0') if '.' in key and key.endswith('.0') else key
    if not normalized_key:
        return None

    df = df[(df["name"].astype(str).str.strip() != "") & (df["student_id"].astype(str).str.strip() != "")]

    df_ids_normalized = df["student_id"].astype(str).map(
        lambda s: s.rstrip('.0').strip() if '.' in s and s.endswith('.0') else str(s).strip()
    )
    m_id = df[df_ids_normalized == normalized_key]
    if not m_id.empty:
        r = m_id.iloc[0]
        return str(r["name"]).strip(), str(r["student_id"]).strip()

    df_names_normalized = df["name"].astype(str).map(lambda s: s.strip())
    m_name = df[df_names_normalized.str.casefold() == normalized_key.casefold()]
    if not m_name.empty:
        r = m_name.iloc[0]
        return str(r["name"]).strip(), str(r["student_id"]).strip()

    return None

def mark_attendance(name_or_id: str, status_code: str, note_text: str, lat: Optional[float], lon: Optional[float], acc_m: Optional[float]) -> str:
    if not within_allowed_window():
        now = datetime.now(pytz.timezone("Asia/Riyadh"))
        _, win_text = get_allowed_windows()
        return f"Attendance is closed. Current time: {now.strftime('%H:%M')}. Allowed windows: {win_text}"

    normalized_note = (note_text or "").strip()
    if status_code in ("M", "G") and not normalized_note:
        return "Please provide a reason for Medical or General Excuse."

    within_range, lat_val, lon_val, distance, error_msg = check_within_institute_radius(lat, lon)
    if not within_range:
        return error_msg or "Location validation failed. Please try again."

    match = lookup_student(name_or_id)
    if not match:
        df_check = load_or_init_excel(REG_PATH, ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"])
        df_check = ensure_registration_schema(df_check)
        if df_check.empty:
            return f"Not found: '{name_or_id}'. No students registered yet."
        else:
            sample_ids = df_check["student_id"].astype(str).tolist()[:3]
            return f"Not found: '{name_or_id}'. Registered IDs (sample): {', '.join(sample_ids)}"

    name, student_id = match

    # 3. Check for duplicate attendance in THIS session
    # We know we are in a valid window, so find WHICH window.
    sa_tz = pytz.timezone("Asia/Riyadh")
    now = datetime.now(sa_tz)
    current_time = now.time()
    
    windows, _ = get_allowed_windows()
    current_session_id = None
    
    for start, end, s_id in windows:
        if start <= current_time <= end:
            current_session_id = s_id
            break
            
    # Determine Status
    status_val = (status_code or "0").strip().upper()
    if status_val not in ["0", "M", "G"]:
        status_val = "0"

    # --- HANDLE LEAVES (M/G) ---
    if status_val in ["M", "G"]:
        # Check for duplicate leave request for today?
        # Or just allow multiple? Let's check duplicate for today to be safe.
        df_leaves = load_or_init_excel(LEAVES_PATH, ["student_id", "name", "date", "type", "status", "note", "timestamp"])
        # Filter for today
        today_str = now.strftime("%Y-%m-%d")
        # Check if already requested for today
        # We can allow multiple if different types? Or just one per day?
        # User said "Leave Requests (Medical and General) with fields: student_id, date, type, status"
        # Usually one leave per day covers the day.
        
        existing = df_leaves[
            (df_leaves["student_id"].astype(str).str.strip() == str(student_id).strip()) &
            (df_leaves["date"] == today_str)
        ]
        if not existing.empty:
            return "⚠️ A leave request for today already exists."

        new_leave = {
            "student_id": str(student_id).strip(),
            "name": str(name).strip(),
            "date": today_str,
            "type": status_val,
            "status": "pending",
            "note": normalized_note,
            "timestamp": datetime.now().isoformat(timespec="seconds")
        }
        df_leaves = pd.concat([df_leaves, pd.DataFrame([new_leave])], ignore_index=True)
        save_df_excel(LEAVES_PATH, df_leaves)
        return f"Leave request ({status_val}) submitted for Admin approval."

    # --- HANDLE ATTENDANCE (0 - Present) ---
    if current_session_id:
        # Load logs to check for duplicates
        df = load_or_init_excel(ATTEND_PATH, ["name", "student_id", "timestamp", "status", "note", "approval_status", "session_id"])
        df["_dt"] = pd.to_datetime(df["timestamp"], errors='coerce')
        
        # Filter for today and this student
        today_logs = df[
            (df["student_id"].astype(str).str.strip() == str(student_id).strip()) & 
            (df["_dt"].dt.date == now.date())
        ]
        
        # Check if session_id already exists
        if "session_id" in today_logs.columns:
             if str(current_session_id) in today_logs["session_id"].astype(str).values:
                 return "⚠️ Attendance already marked for this session."

    # Save to Excel
    df = load_or_init_excel(ATTEND_PATH, ["name", "student_id", "timestamp", "status", "note", "latitude", "longitude", "accuracy_m", "approval_status", "session_id"])
    df = ensure_attendance_schema(df)
    if "session_id" not in df.columns: df["session_id"] = ""

    expected_cols = ["name", "student_id", "timestamp", "status", "note", "latitude", "longitude", "accuracy_m", "approval_status", "session_id"]
    
    # Present is always approved
    approval_status = "approved"

    new_row_data = {
        "name": str(name).strip(),
        "student_id": str(student_id).strip(),
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "status": status_val,
        "note": normalized_note,
        "latitude": lat_val if lat_val is not None else pd.NA,
        "longitude": lon_val if lon_val is not None else pd.NA,
        "accuracy_m": float(acc_m) if acc_m is not None and pd.notna(acc_m) else pd.NA,
        "approval_status": approval_status,
        "session_id": current_session_id if current_session_id else ""
    }
    new_row_df = pd.DataFrame([new_row_data])
    df = ensure_attendance_schema(df) 
    new_row_df = new_row_df.reindex(columns=expected_cols)
    
    df = pd.concat([df, new_row_df], ignore_index=True)
    save_df_excel(ATTEND_PATH, df)
    generate_monthly_report()
    
    return f"Attendance marked for {name} (ID: {student_id})."

# --- Monthly Sheet Logic ---
# --- Monthly Sheet Logic ---
def generate_monthly_report(target_date: Optional[datetime] = None) -> str:
    """
    Generates the monthly Excel report with specific formatting.
    Target path: reports/Attendance_Month_Year.xlsx
    """
    try:
        # 1. Determine Month/Year
        sa_tz = pytz.timezone("Asia/Riyadh")
        now = target_date if target_date else datetime.now(sa_tz)
        year = now.year
        month = now.month
        month_name = calendar.month_name[month]
        
        # Calculate days in month
        _, days_in_month = calendar.monthrange(year, month)
        
        filename = f"Attendance_{month_name}_{year}.xlsx"
        file_path = os.path.join(REPORTS_DIR, filename)

        # 2. Load Data
        regs = load_or_init_excel(REG_PATH, ["name", "student_id", "registered_at", "latitude", "longitude", "accuracy_m"])
        regs = ensure_registration_schema(regs)
        
        # Load Attendance (Present logs)
        logs = load_or_init_excel(ATTEND_PATH, ["name", "student_id", "timestamp", "status", "note", "latitude", "longitude", "accuracy_m", "approval_status", "session_id"])
        logs["_dt"] = pd.to_datetime(logs["timestamp"], errors='coerce')
        
        # Load Leaves (Approved M/G)
        leaves_df = load_or_init_excel(LEAVES_PATH, ["student_id", "name", "date", "type", "status", "note", "timestamp"])
        # Filter for approved leaves in this month
        leaves_df["_date"] = pd.to_datetime(leaves_df["date"], errors='coerce')
        approved_leaves = leaves_df[
            (leaves_df["status"] == "approved") & 
            (leaves_df["_date"].dt.month == month) & 
            (leaves_df["_date"].dt.year == year)
        ]

        # 3. Prepare Data Structures
        # Static Columns as requested
        static_headers = [
            "company name", "NAME A", "NAME", "Saudi National ID", 
            "DAT and Birth", "phone", "Start Date", "Bank", 
            "IBAN Num", "E-mail", "Monthly Salary (SAR)", "Net Salary (SAR)"
        ]
        # Map internal keys to these headers
        # We need to preserve manual data. We'll try to load the *latest* previous report to get manual data.
        manual_data_map = {} # {student_id: {col: value}}
        
        # Try to find the most recent report to copy manual data from
        existing_reports = sorted([f for f in os.listdir(REPORTS_DIR) if f.endswith(".xlsx")])
        if existing_reports:
            last_report = os.path.join(REPORTS_DIR, existing_reports[-1])
            try:
                # Read with pandas to easily get data
                prev_df = pd.read_excel(last_report, header=7) # Assuming header is at row 8 (index 7)
                # Clean up column names (strip spaces)
                prev_df.columns = [str(c).strip() for c in prev_df.columns]
                
                if "Saudi National ID" in prev_df.columns:
                    for _, row in prev_df.iterrows():
                        sid = str(row["Saudi National ID"]).strip()
                        if sid and sid != "nan":
                            manual_data_map[sid] = {}
                            for col in static_headers:
                                if col in ["NAME", "Saudi National ID", "Net Salary (SAR)"]: continue # Skip identity & calc cols
                                if col in prev_df.columns:
                                    manual_data_map[sid][col] = row[col]
            except Exception:
                pass

        # 4. Create Workbook with OpenPyXL
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = f"{month_name} {year}"
        
        # --- Styles ---
        green_fill = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid") # Header Green
        grey_fill = PatternFill(start_color="808080", end_color="808080", fill_type="solid") # Weekend Grey (Darker)
        light_green_fill = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid") # Day Num Green
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        header_font = Font(bold=True, color="000000") 
        
        # --- Top Section (Logo, Title, Legend) ---
        # Logo
        logo_path = os.path.join(DATA_DIR, "tti_logo.png")
        if os.path.exists(logo_path):
            try:
                img = openpyxl.drawing.image.Image(logo_path)
                img.height = 80
                img.width = 250
                ws.add_image(img, 'A1')
                
                # Right side logo (approx col 15)
                img2 = openpyxl.drawing.image.Image(logo_path)
                img2.height = 80
                img2.width = 250
                ws.add_image(img2, 'O1')
            except Exception:
                pass

        # Title
        ws.merge_cells('E4:L4')
        title_cell = ws['E4']
        title_cell.value = "Attendance and absence of the month"
        title_cell.font = Font(size=16, bold=True)
        title_cell.alignment = Alignment(horizontal='center')

        # Legend (Rows 2-4)
        # M
        ws['M2'] = "M"
        ws['M2'].font = Font(color="FF0000", bold=True)
        ws['M2'].border = thin_border
        ws['M2'].alignment = Alignment(horizontal='center', vertical='center')
        
        ws.merge_cells('N2:R2')
        ws['N2'] = "medical report"
        ws['N2'].font = Font(color="000000", bold=True)
        ws['N2'].border = thin_border
        ws['N2'].alignment = Alignment(horizontal='left', vertical='center')
        
        # 1
        ws['M3'] = "1"
        ws['M3'].font = Font(color="FF0000", bold=True)
        ws['M3'].border = thin_border
        ws['M3'].alignment = Alignment(horizontal='center', vertical='center')
        
        ws.merge_cells('N3:R3')
        ws['N3'] = "Means the absence of a full day"
        ws['N3'].font = Font(color="000000", bold=True)
        ws['N3'].border = thin_border
        ws['N3'].alignment = Alignment(horizontal='left', vertical='center')
        
        # 0
        ws['M4'] = "0"
        ws['M4'].font = Font(color="0000FF", bold=True)
        ws['M4'].border = thin_border
        ws['M4'].alignment = Alignment(horizontal='center', vertical='center')
        
        ws.merge_cells('N4:R4')
        ws['N4'] = "Present"
        ws['N4'].font = Font(color="000000", bold=True)
        ws['N4'].border = thin_border
        ws['N4'].alignment = Alignment(horizontal='left', vertical='center')

        # H (Half Leave)
        ws['M5'] = "H"
        ws['M5'].font = Font(color="FF0000", bold=True)
        ws['M5'].border = thin_border
        ws['M5'].alignment = Alignment(horizontal='center', vertical='center')
        
        ws.merge_cells('N5:R5')
        ws['N5'] = "Half Leave"
        ws['N5'].font = Font(color="000000", bold=True)
        ws['N5'].border = thin_border
        ws['N5'].alignment = Alignment(horizontal='left', vertical='center')

        # --- Image Embedding (Logo) ---
        img_path = None
        for ext in [".png", ".jpg", ".jpeg"]:
            check_path = os.path.join(APP_DIR, f"image{ext}")
            if os.path.exists(check_path):
                img_path = check_path
                break
        
        if img_path:
            try:
                # Top-left image (A3:C5)
                # Merge cells for cleaner look
                ws.merge_cells('A3:C5')
                img = openpyxl.drawing.image.Image(img_path)
                # Resize to fit roughly 3 rows (approx 60-80px height)
                img.height = 80
                img.width = 150 # Aspect ratio might be skewed, but fits the box
                ws.add_image(img, 'A3')
            except Exception:
                pass

        # --- Legend ---
        # Place Legend at Row 6, spanning across
        end_col_letter = get_column_letter(days_in_month + 4 + 4)
        ws.merge_cells(f'A6:{end_col_letter}6') # Span wide
        legend_text = "Legend:  M = Medical Excuse  |  G = General Excuse  |  0 = Present  |  1 = Absent  |  H = Half Leave"
        cell_legend = ws.cell(row=6, column=1, value=legend_text)
        cell_legend.font = Font(bold=True, size=10, color="555555")
        cell_legend.alignment = Alignment(horizontal='left', vertical='center')

        # --- Table Headers (Rows 7 & 8) ---
        
        # Static Headers
        for col_idx, header in enumerate(static_headers, 1):
            cell = ws.cell(row=8, column=col_idx, value=header)
            cell.fill = green_fill
            cell.font = header_font
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            ws.column_dimensions[get_column_letter(col_idx)].width = 15

        # Date Headers
        date_start_col = len(static_headers) + 1
        
        for day in range(1, days_in_month + 1):
            current_col = date_start_col + (day - 1)
            date_obj = datetime(year, month, day)
            day_name = date_obj.strftime("%A")
            
            # Row 7: Day Name
            cell_day = ws.cell(row=7, column=current_col, value=day_name)
            cell_day.alignment = Alignment(text_rotation=90, horizontal='center', vertical='bottom')
            cell_day.border = thin_border
            
            # Row 8: Day Number
            cell_num = ws.cell(row=8, column=current_col, value=day)
            cell_num.alignment = Alignment(horizontal='center', vertical='center')
            cell_num.border = thin_border
            cell_num.fill = light_green_fill
            
            # Weekend Styling
            if date_obj.weekday() in (4, 5): # Fri/Sat
                cell_day.fill = grey_fill
                cell_num.fill = grey_fill

            ws.column_dimensions[get_column_letter(current_col)].width = 4

        # Summary Columns
        summary_start_col = date_start_col + days_in_month
        headers_suffix = ["total absent", "Monthly Salary (SAR)", "Net Salary (SAR)", "note"]
        
        for i, h in enumerate(headers_suffix):
            cell = ws.cell(row=8, column=summary_start_col + i, value=h)
            cell.fill = green_fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            ws.column_dimensions[get_column_letter(summary_start_col + i)].width = 15
        
        # --- Data Population ---
        logs["_dt"] = pd.to_datetime(logs["timestamp"], errors='coerce')
        logs = logs.dropna(subset=["_dt"])
        
        # Filter: Only include APPROVED logs in the report
        if "approval_status" in logs.columns:
            logs = logs[logs["approval_status"].astype(str).str.lower() == "approved"]
        
        attendance_windows, _ = get_allowed_windows()
        
        current_row = 9
        for _, reg in regs.iterrows():
            name = str(reg["name"]).strip()
            sid = str(reg["student_id"]).strip()
            
            row_data = {
                "NAME": name,
                "Saudi National ID": sid,
                "company name": "الوطنية",
                "Start Date": "4/1/2024",
                "Monthly Salary (SAR)": 4000 # Default
            }
            if sid in manual_data_map:
                for k, v in manual_data_map[sid].items():
                    if pd.notna(v): row_data[k] = v
            
            # Write Static Data
            for col_idx, header in enumerate(static_headers, 1):
                val = row_data.get(header, "")
                cell = ws.cell(row=current_row, column=col_idx, value=val)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center')

            full_absent_count = 0.0
            notes_list = []
            
            for day in range(1, days_in_month + 1):
                date_obj = datetime(year, month, day)
                current_col = date_start_col + (day - 1)
                
                # Weekend Check
                if date_obj.weekday() in (4, 5): # Fri/Sat
                    ws.cell(row=current_row, column=current_col).fill = grey_fill
                    ws.cell(row=current_row, column=current_col).border = thin_border
                    continue

                # Check for Approved Leave First
                leave_record = approved_leaves[
                    (approved_leaves["student_id"].astype(str).str.strip() == str(sid).strip()) &
                    (approved_leaves["_date"].dt.day == day)
                ]
                
                mark = ""
                
                if not leave_record.empty:
                    # Priority: Medical > General
                    # If multiple, take first
                    l_type = str(leave_record.iloc[0]["type"]).strip().upper()
                    mark = l_type if l_type in ["M", "G"] else "G"
                    # No deduction for M/G
                    if not pd.isna(leave_record.iloc[0]["note"]):
                        n = str(leave_record.iloc[0]["note"]).strip()
                        if n: notes_list.append(f"{day}/{month}: {n}")
                else:
                    # Check Attendance Logs
                    day_logs = logs[
                        (logs["student_id"].astype(str).str.strip() == str(sid).strip()) & 
                        (logs["_dt"].dt.day == day) &
                        (logs["_dt"].dt.month == month) &
                        (logs["_dt"].dt.year == year)
                    ]
                    
                    # Determine Active Sessions for this day (Day of week)
                    # Currently sessions are same for all days, but we check config
                    # We use the global attendance_windows we fetched earlier
                    
                    if not day_logs.empty:
                        # Map logs to sessions
                        attended_session_ids = set()
                        for _, entry in day_logs.iterrows():
                            sid_log = str(entry.get("session_id", "")).strip()
                            if sid_log and sid_log != "nan":
                                attended_session_ids.add(sid_log)
                            else:
                                # Fallback: Infer from time
                                t = entry["_dt"].time()
                                for s_start, s_end, s_id in attendance_windows:
                                    if s_start <= t <= s_end:
                                        attended_session_ids.add(s_id)
                                        break
                        
                        missed_sessions = 0
                        for _, _, s_id in attendance_windows:
                            if s_id not in attended_session_ids:
                                missed_sessions += 1
                        
                        total_sessions = len(attendance_windows)
                        if total_sessions > 0:
                            if missed_sessions == 0:
                                mark = "0"
                            elif missed_sessions == total_sessions:
                                mark = "1"
                                full_absent_count += 1
                            else:
                                mark = "H"
                                full_absent_count += 0.5
                        else:
                            mark = "0" # No sessions defined
                            
                        for n in day_logs["note"].dropna().astype(str):
                            if n.strip(): notes_list.append(f"{day}/{month}: {n}")
                    else:
                        # No logs
                        # Check if future date
                        last_end = max((w[1] for w in attendance_windows), default=dt_time(23, 59))
                        if date_obj.date() < now.date() or (date_obj.date() == now.date() and now.time() > last_end):
                            # Check if weekend? User said "Official Weekends... treated as present for Net Salary"
                            # But for "Mark", usually we don't mark weekends as Absent?
                            # User said "Full Day Absence (1): Deduct".
                            # If it's a weekend, we shouldn't mark "1".
                            # Let's assume Friday/Saturday are weekends in Saudi (Asia/Riyadh).
                            # 4=Friday, 5=Saturday (in python weekday 0=Mon, 4=Fri, 5=Sat, 6=Sun)
                            # Wait, Saudi weekend is Fri-Sat.
                            wd = date_obj.weekday()
                            if wd == 4 or wd == 5:
                                mark = "" # Leave empty or "-"
                            else:
                                mark = "1"
                                full_absent_count += 1
                        else:
                            mark = "" # Future

                cell = ws.cell(row=current_row, column=current_col, value=mark)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center')
                
                # Text Colors
                if mark == "1":
                    cell.font = Font(color="FF0000", bold=True)
                elif mark == "0":
                    cell.font = Font(color="0000FF", bold=True)
                elif mark in ["M", "G", "H"]:
                    cell.font = Font(color="FF0000", bold=True)

            # Calculate Net Salary
            # Formula: Net = 4000 - ((FullAbsent + 0.5 * HalfAbsent) * (4000/DaysInMonth))
            # full_absent_count already includes 0.5 for H
            
            monthly_salary = 4000
            daily_rate = monthly_salary / days_in_month
            deduction = full_absent_count * daily_rate
            net_salary = monthly_salary - deduction
            
            # Write Salary Columns
            # 1. Total Absent
            ws.cell(row=current_row, column=summary_start_col, value=full_absent_count).alignment = Alignment(horizontal='center')
            ws.cell(row=current_row, column=summary_start_col).border = thin_border

            # 2. Monthly Salary (SAR)
            ws.cell(row=current_row, column=summary_start_col+1, value=monthly_salary).alignment = Alignment(horizontal='center')
            ws.cell(row=current_row, column=summary_start_col+1).border = thin_border
            
            # 3. Net Salary (SAR)
            ws.cell(row=current_row, column=summary_start_col+2, value=round(net_salary, 2)).alignment = Alignment(horizontal='center')
            ws.cell(row=current_row, column=summary_start_col+2).border = thin_border
            
            # 4. Notes
            if notes_list:
                ws.cell(row=current_row, column=summary_start_col+3, value="; ".join(notes_list)).border = thin_border
            else:
                ws.cell(row=current_row, column=summary_start_col+3, value="").border = thin_border

            current_row += 1

        wb.save(file_path)
        return file_path

    except Exception as e:
        print(f"Error generating report: {e}")
        return ""



def get_pending_requests() -> List[List[str]]:
    """
    Returns a list of pending requests for the admin UI.
    Format: [Name, ID, Date, Time, Type, Note, Timestamp_Key]
    """
    try:
        df = load_or_init_excel(LEAVES_PATH, ["student_id", "name", "date", "type", "status", "note", "timestamp"])
        if "status" not in df.columns:
            return []
        
        pending = df[df["status"] == "pending"].copy()
        if pending.empty:
            return []
        
        # Sort by timestamp desc
        pending["_dt"] = pd.to_datetime(pending["timestamp"], errors='coerce')
        pending = pending.sort_values("_dt", ascending=False)
        
        out = []
        for _, row in pending.iterrows():
            ts_str = str(row["timestamp"])
            dt_obj = pd.to_datetime(ts_str)
            date_str = str(row["date"])
            time_str = dt_obj.strftime("%H:%M")
            
            out.append([
                str(row["name"]),
                str(row["student_id"]),
                date_str,
                time_str,
                str(row["type"]), # M or G
                str(row["note"]),
                ts_str # Hidden key for identification
            ])
        return out
    except Exception:
        return []

def update_request_status(student_id: str, timestamp_key: str, new_status: str) -> str:
    """
    Updates the approval status of a specific leave record.
    """
    try:
        df = load_or_init_excel(LEAVES_PATH, ["student_id", "name", "date", "type", "status", "note", "timestamp"])
        
        # Find the row
        mask = (df["student_id"].astype(str).str.strip() == str(student_id).strip()) & \
               (df["timestamp"].astype(str).str.strip() == str(timestamp_key).strip())
        
        if not mask.any():
            return "❌ Request not found."
            
        df.loc[mask, "status"] = new_status
        save_df_excel(LEAVES_PATH, df)
        
        # Regenerate report to reflect changes
        generate_monthly_report()
        
        return f"✅ Request {new_status}."
    except Exception as e:
        return f"❌ Error updating status: {e}"

# --- Gradio UI & Event Handlers ---

PRIMARY_COLOR = "#DF614A"
SECONDARY_COLOR = "#964176"
TERTIARY_COLOR = "#783585"
BACKGROUND_COLOR = PRIMARY_COLOR
LIGHT_NEUTRAL = "#F7F3F6"
CARD_BORDER_COLOR = "rgba(247, 243, 246, 0.35)"
CARD_SHADOW = "0 12px 30px rgba(0, 0, 0, 0.18)"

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
  return [name, studentId, lt, lg, ac];
}
"""

def _handle_login(pin: Optional[str]) -> Tuple[str, str]:
    """Checks PIN and returns auth status."""
    entered = (pin or "").strip()
    config = load_config()

    if not entered:
        return ("none", "Please enter a PIN.")
    if entered == config.get("student_pin", "0000"):
        return ("student", "✅ Student access granted. Loading...")
    if entered == config.get("admin_pin", "9999"):
        return ("admin", "✅ Admin access granted. Loading dashboard...")

    return ("none", "❌ Incorrect PIN. Please try again.")

def _toggle_sections(auth_status: str):
    """Shows/hides UI sections based on login status."""
    if auth_status == "student":
        return (gr.update(visible=False), gr.update(visible=True), gr.update(visible=False), gr.update(value=""))
    elif auth_status == "admin":
        return (gr.update(visible=False), gr.update(visible=False), gr.update(visible=True), gr.update(value=""))
    else: # "none"
        return (gr.update(visible=True), gr.update(visible=False), gr.update(visible=False), gr.update(value=""))

def _handle_save_times(df: pd.DataFrame) -> str:
    """Saves new dynamic sessions from admin panel to config.json."""
    try:
        new_sessions = []
        # df columns: ["ID", "Start Time", "End Time", "Active"]
        if df is None or df.empty:
             return "❌ No sessions provided."

        for _, row in df.iterrows():
            # Handle potential different column names if gradio changes them, but usually they match headers
            # We expect 4 columns
            if len(row) < 4: continue
            
            s_id = str(row.iloc[0]).strip()
            s_str = str(row.iloc[1]).strip()
            e_str = str(row.iloc[2]).strip()
            active_val = row.iloc[3] # boolean or string
            
            if not s_str or not e_str: continue

            # Validate Times
            dt_time.fromisoformat(s_str)
            dt_time.fromisoformat(e_str)
            
            # Generate ID if missing
            if not s_id:
                import uuid
                s_id = str(uuid.uuid4())[:8]
            
            # Normalize Active
            is_active = True
            if isinstance(active_val, str):
                is_active = active_val.lower() in ("true", "yes", "1", "on")
            elif isinstance(active_val, (bool, int)):
                is_active = bool(active_val)
            
            new_sessions.append({
                "id": s_id,
                "start": s_str,
                "end": e_str,
                "active": is_active
            })
            
        if not new_sessions:
            return "❌ No valid sessions found. Please enter at least one session."
            
        config = load_config()
        config["sessions"] = new_sessions
        # Remove old keys if present
        for k in ["session_1_start", "session_1_end", "session_2_start", "session_2_end"]:
            config.pop(k, None)
            
        save_config(config)
        return "✅ Settings saved successfully. The app will use these sessions immediately."
    except ValueError:
        return "❌ Invalid time format. Use HH:MM (24-hour)."

def _handle_refresh_requests() -> Tuple[pd.DataFrame, gr.Dropdown, List[List[str]]]:
    """Refreshes the pending requests list."""
    raw_data = get_pending_requests()
    # Format for display: Name, ID, Date, Time, Type, Note
    display_data = []
    dropdown_choices = []
    
    for row in raw_data:
        # row: [Name, ID, Date, Time, Type, Note, Timestamp_Key]
        display_data.append(row[:6])
        # Choice format: "Name (ID) - Date - Type"
        choice = f"{row[0]} ({row[1]}) - {row[2]} - {row[4]}"
        dropdown_choices.append(choice)
        
    df = pd.DataFrame(display_data, columns=["Name", "Student ID", "Date", "Time", "Type", "Note"])
    return (df, gr.update(choices=dropdown_choices, value=None), raw_data)

def _handle_process_request(action: str, selection: str, raw_data: List[List[str]]) -> Tuple[str, pd.DataFrame, gr.Dropdown, List[List[str]]]:
    """Approves or Rejects a selected request."""
    if not selection or not raw_data:
        return ("⚠️ Please select a request first.", gr.skip(), gr.skip(), gr.skip())
    
    # Find the selected item in raw_data
    target_row = None
    for row in raw_data:
        choice = f"{row[0]} ({row[1]}) - {row[2]} - {row[4]}"
        if choice == selection:
            target_row = row
            break
            
    if not target_row:
        return ("❌ Error: Selected request not found in current list. Please refresh.", gr.skip(), gr.skip(), gr.skip())
    
    student_id = target_row[1]
    timestamp_key = target_row[6]
    
    new_status = "approved" if action == "approve" else "rejected"
    result_msg = update_request_status(student_id, timestamp_key, new_status)
    
    # Refresh list
    df, dd, new_raw = _handle_refresh_requests()
    
    return (result_msg, df, dd, new_raw)

def _handle_approve_request(selection: str, raw_data: List[List[str]]) -> Tuple[str, pd.DataFrame, gr.Dropdown, List[List[str]]]:
    return _handle_process_request("approve", selection, raw_data)

def _handle_reject_request(selection: str, raw_data: List[List[str]]) -> Tuple[str, pd.DataFrame, gr.Dropdown, List[List[str]]]:
    return _handle_process_request("reject", selection, raw_data)
def _handle_refresh_reports() -> Tuple[gr.Dropdown, gr.File, str]:
    """
    Lists all generated monthly reports and updates the dropdown.
    """
    msg = "✅ List refreshed."
    try:
        # Generate current month's report to ensure it's up to date
        generate_monthly_report()
    except Exception as e:
        msg = f"⚠️ Report generation warning: {e}"

    # List files in REPORTS_DIR
    files = []
    if os.path.exists(REPORTS_DIR):
        files = [f for f in os.listdir(REPORTS_DIR) if f.endswith(".xlsx") and f.startswith("Attendance_")]
    
    # Sort by modification time (newest first)
    files.sort(key=lambda x: os.path.getmtime(os.path.join(REPORTS_DIR, x)), reverse=True)
    
    if not files:
        return (gr.update(choices=[], value=None), gr.update(value=None), "❌ No reports found.")
    
    # Return update for dropdown (choices) and clear file
    return (
        gr.update(choices=files, value=files[0], visible=True),
        gr.update(value=None, visible=True),
        msg
    )

def _handle_file_selection(filename: str) -> str:
    if not filename:
        return None
    return os.path.join(REPORTS_DIR, filename)


def build_ui() -> gr.Blocks:
    logo_path = render_pdf_logo_to_png(LOGO_PDF_PATH, LOGO_PNG_PATH)

    custom_css = f"""
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;600;700&display=swap');
    
    html, body {{
        background: linear-gradient(135deg, {BACKGROUND_COLOR} 0%, #eef2f3 100%);
        color: {LIGHT_NEUTRAL};
        min-height: 100%;
        font-family: 'Inter', sans-serif;
    }}
    .gradio-container {{
        background: transparent !important;
        max-width: 1200px !important;
        margin: 0 auto;
        padding-top: 2rem;
    }}
    
    /* Glassmorphism Card */
    .tti-card, .gradio-row, .gradio-group, .tabs {{
        background: rgba(255, 255, 255, 0.75) !important;
        backdrop-filter: blur(12px);
        -webkit-backdrop-filter: blur(12px);
        border: 1px solid rgba(255, 255, 255, 0.5);
        border-radius: 20px !important;
        box-shadow: 0 8px 32px 0 rgba(31, 38, 135, 0.1);
        padding: 24px !important;
        margin-bottom: 24px;
    }}
    }}

    /* Glassmorphism Cards */
    .glass-card {{
        background: rgba(255, 255, 255, 0.7);
        backdrop-filter: blur(10px);
        -webkit-backdrop-filter: blur(10px);
        border-radius: 16px;
        border: 1px solid rgba(255, 255, 255, 0.3);
        box-shadow: 0 8px 32px 0 rgba(31, 38, 135, 0.07);
        padding: 24px;
        margin-bottom: 20px;
    }}

    /* Headers */
    h1, h2, h3 {{
        color: #2c3e50;
        font-weight: 600;
    }}

    /* Tabs */
    .tabs {{
        border-bottom: none !important;
    }}
    .tab-nav {{
        border-bottom: 1px solid rgba(0,0,0,0.1);
        margin-bottom: 16px;
    }}
    .tab-nav button {{
        font-weight: 600;
        color: #555;
        border-radius: 8px 8px 0 0;
    }}
    .tab-nav button.selected {{
        color: #2980b9;
        border-bottom: 2px solid #2980b9;
        background: rgba(255,255,255,0.5);
    }}

    /* Buttons */
    button.primary {{
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%) !important;
        border: none !important;
        color: white !important;
        font-weight: 600;
        border-radius: 8px !important;
        transition: transform 0.1s, box-shadow 0.2s;
    }}
    button.primary:hover {{
        transform: translateY(-1px);
        box-shadow: 0 4px 12px rgba(118, 75, 162, 0.3);
    }}
    button.secondary {{
        background: rgba(255,255,255,0.8) !important;
        border: 1px solid #ddd !important;
        color: #555 !important;
        border-radius: 8px !important;
    }}

    /* Inputs & Tables */
    input, textarea, select {{
        border-radius: 8px !important;
        border: 1px solid #e0e0e0 !important;
        background: rgba(255,255,255,0.9) !important;
    }}
    .table-wrap {{
        border-radius: 12px;
        overflow: hidden;
        border: 1px solid rgba(0,0,0,0.05);
    }}
    
    /* Custom Classes */
    .stat-box {{
        text-align: center;
        padding: 16px;
        background: rgba(255,255,255,0.6);
        border-radius: 12px;
    }}
    }}
    
    /* Dataframe */
    .dataframe {{
        border-radius: 12px !important;
        overflow: hidden;
        border: 1px solid #eee;
    }}
    
    .gradio-container .tab-nav button {{
        border-radius: 999px !important;
        color: #1b1523 !important;
        font-weight: 700;
        background: rgba(0, 0, 0, 0.12);
    }}
    .gradio-container .tab-nav button.selected {{
        background: linear-gradient(135deg, {SECONDARY_COLOR}, {TERTIARY_COLOR}) !important;
        color: #1b1523 !important;
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.22);
    }}
    .tti-compact-card {{
        background: linear-gradient(135deg, {SECONDARY_COLOR}, {TERTIARY_COLOR});
        border: 1px solid {CARD_BORDER_COLOR};
        border-radius: 22px;
        padding: 22px 24px;
        box-shadow: 0 10px 30px rgba(0, 0, 0, 0.15);
        color: #1b1523;
        text-align: center;
        margin-bottom: 24px;
    }}
    """

    with gr.Blocks(
        title="Technical Training Institute - Registration & Attendance",
        theme=gr.themes.Soft(primary_hue="orange", neutral_hue="gray"),
        css=custom_css,
    ) as demo:

        auth_state = gr.State("none") # "none", "student", or "admin"

        # --- LOGIN SECTION (Visible by default) ---
        with gr.Column(visible=True, elem_id="login-section") as login_section:
            if logo_path and os.path.exists(logo_path):
                gr.Image(logo_path, label="", show_label=False, show_download_button=False, show_fullscreen_button=False, interactive=False, height=280, elem_classes=["tti-logo"])
            else:
                gr.Markdown("**TECHNICAL TRAINING INSTITUTE**")

            gr.HTML("""
            <div class="tti-compact-card">
              <div class="tti-title">Secure Access Portal</div>
              <div class="tti-subtitle">Enter the institute PIN to continue</div>
            </div>
            """)
            pin_input = gr.Textbox(label="Institute PIN", type="password", placeholder="Enter your PIN", max_lines=1)
            login_button = gr.Button("Unlock Dashboard", variant="primary")
            login_message = gr.Markdown(visible=True)

        # --- STUDENT SECTION (Hidden by default) ---
        with gr.Column(visible=False, elem_id="main-section") as student_section:
            with gr.Row():
                with gr.Column(scale=1):
                    if logo_path and os.path.exists(logo_path):
                        gr.Image(logo_path, label="", show_label=False, show_download_button=False, show_fullscreen_button=False, height=340, interactive=False, elem_classes=["tti-logo"])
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
                      </ul>
                    </div>
                    """)

            with gr.Tabs():
                with gr.TabItem("Register"):
                    reg_name = gr.Textbox(label="Full Name")
                    reg_id = gr.Textbox(label="Student ID")
                    reg_btn = gr.Button("Register", variant="primary")
                    reg_status = gr.Markdown(visible=True)
                    reg_lat = gr.Number(label="lat", visible=False)
                    reg_lon = gr.Number(label="lon", visible=False)
                    reg_acc = gr.Number(label="accuracy", visible=False)
                    reg_btn.click(fn=register_student, inputs=[reg_name, reg_id, reg_lat, reg_lon, reg_acc], outputs=[reg_status], js=JS_GEO_FOR_REGISTER)

                with gr.TabItem("Attendance"):
                    att_key = gr.Textbox(label="Enter Name or Student ID")
                    att_status_sel = gr.Radio(["0 - Present", "M - Medical", "G - General Excuse"], value="0 - Present", label="Status")
                    att_note = gr.Textbox(label="Note (required for Medical / General Excuse)", placeholder="Explain the reason")
                    att_btn = gr.Button("Mark Attendance", variant="primary")
                    att_status = gr.Markdown(visible=True)
                    lat_in = gr.Number(label="lat", visible=False)
                    lon_in = gr.Number(label="lon", visible=False)
                    acc_in = gr.Number(label="accuracy", visible=False)

                    def _status_val(s: str) -> str:
                        try: val = str(s).strip().upper()
                        except Exception: return "0"
                        if val.startswith("M"): return "M"
                        if val.startswith("G"): return "G"
                        return "0"

                    att_btn.click(fn=lambda key, status, note, a, b, c: mark_attendance(key, _status_val(status), note, a, b, c), inputs=[att_key, att_status_sel, att_note, lat_in, lon_in, acc_in], outputs=[att_status], js=JS_GEO_FOR_ATTEND)

            with gr.Row():
                window_display = gr.Markdown(f"**Attendance windows:**")

        # --- ADMIN SECTION (Hidden by default) ---
        with gr.Column(visible=False, elem_id="admin-section") as admin_section:
            gr.Markdown("# Admin Dashboard")
            with gr.Tabs():
                with gr.TabItem("Institute Settings"):
                    gr.Markdown("### Attendance Sessions")
                    gr.Markdown("Configure daily attendance windows. Use 24-hour format (HH:MM).")
                    
                    # Load current sessions for default value
                    curr_conf = load_config()
                    curr_sessions = curr_conf.get("sessions", [])
                    if not curr_sessions and "session_1_start" in curr_conf:
                         # Fallback for display
                         curr_sessions = [
                            {"id": "s1", "start": curr_conf.get("session_1_start", "08:00"), "end": curr_conf.get("session_1_end", "12:00"), "active": True},
                            {"id": "s2", "start": curr_conf.get("session_2_start", "13:00"), "end": curr_conf.get("session_2_end", "16:00"), "active": True}
                        ]
                    
                    # Prepare data for dataframe
                    # Columns: ID, Start, End, Active
                    session_data = []
                    for s in curr_sessions:
                        s_id = s.get("id", "")
                        if not s_id:
                            import uuid
                            s_id = str(uuid.uuid4())[:8]
                        session_data.append([
                            s_id,
                            s.get("start", ""),
                            s.get("end", ""),
                            s.get("active", True)
                        ])
                    
                    sessions_df = gr.Dataframe(
                        headers=["ID", "Start Time", "End Time", "Active"],
                        value=session_data,
                        label="Daily Sessions",
                        interactive=True,
                        col_count=(4, "fixed"),
                        row_count=(2, "dynamic")
                    )
                    
                    save_times_btn = gr.Button("Save Settings", variant="primary")
                    save_message = gr.Textbox(label="Status", interactive=False)
                    
                    save_times_btn.click(
                        fn=_handle_save_times,
                        inputs=[sessions_df],
                        outputs=[save_message]
                    )

                with gr.TabItem("Leave Requests"):
                    gr.Markdown("### Pending Leave Requests")
                    gr.Markdown("Approve or Reject Medical (M) and General (G) excuses.")
                    
                    refresh_req_btn = gr.Button("🔄 Refresh Requests")
                    requests_df = gr.Dataframe(
                        headers=["Name", "Student ID", "Date", "Time", "Type", "Note"],
                        interactive=False
                    )
                    
                    gr.Markdown("---")
                    gr.Markdown("**Process Request**")
                    request_dropdown = gr.Dropdown(label="Select Request to Process", choices=[], interactive=True)
                    
                    with gr.Row():
                        approve_btn = gr.Button("✅ Approve", variant="primary")
                        reject_btn = gr.Button("❌ Reject", variant="stop")
                    
                    req_status_msg = gr.Textbox(label="Status", interactive=False)
                    raw_requests_state = gr.State([])

                    # Events
                    refresh_req_btn.click(
                        fn=_handle_refresh_requests,
                        inputs=[],
                        outputs=[requests_df, request_dropdown, raw_requests_state]
                    )
                    
                    approve_btn.click(
                        fn=_handle_approve_request,
                        inputs=[request_dropdown, raw_requests_state],
                        outputs=[req_status_msg, requests_df, request_dropdown, raw_requests_state]
                    )
                    
                    reject_btn.click(
                        fn=_handle_reject_request,
                        inputs=[request_dropdown, raw_requests_state],
                        outputs=[req_status_msg, requests_df, request_dropdown, raw_requests_state]
                    )

                with gr.TabItem("Download Reports"):
                    gr.Markdown("### Monthly Attendance Reports")
                    gr.Markdown("Click **Refresh List** to see the latest generated reports.")
                    
                    with gr.Row():
                        refresh_reports_btn = gr.Button("🔄 Refresh Report List", variant="primary")
                    
                    report_status_msg = gr.Textbox(label="Status", interactive=False)
                    report_dropdown = gr.Dropdown(label="Select Monthly Report", interactive=True)
                    download_file = gr.File(label="Download Selected Report", interactive=False)
                    
                    refresh_reports_btn.click(
                        fn=_handle_refresh_reports,
                        inputs=[],
                        outputs=[report_dropdown, download_file, report_status_msg]
                    )
                    
                    report_dropdown.change(
                        fn=_handle_file_selection,
                        inputs=[report_dropdown],
                        outputs=[download_file]
                    )
                    
                    gr.Markdown("---")
                    with gr.Accordion("Raw Data Files (Advanced)", open=False):
                        gr.Markdown("Download raw system files for backup or debugging.")
                        gr.File(value=ATTEND_PATH, label="Raw Attendance Log (attendance.xlsx)", interactive=False)
                        gr.File(value=REG_PATH, label="Student Registrations (registrations.xlsx)", interactive=False)

        # --- Helper for dynamic text ---
        def get_window_text():
            """Helper to load and format the window text dynamically."""
            _, win_text = get_allowed_windows()
            return f"**Attendance windows:** {win_text}"

        # --- Event Handlers (FIXED) ---
        login_button.click(
            fn=_handle_login,
            inputs=[pin_input],
            outputs=[auth_state, login_message]
        ).then(
            fn=_toggle_sections,
            inputs=[auth_state],
            outputs=[login_section, student_section, admin_section, pin_input]
        ).then(
            # FIX: Load student window text if student logs in
            fn=lambda auth: get_window_text() if auth == "student" else gr.update(),
            inputs=[auth_state],
            outputs=[window_display],
        )

    return demo


app = build_ui()

if __name__ == "__main__":
    demo = app
    port_env = os.getenv("PORT") or os.getenv("GRADIO_SERVER_PORT")
    server_port = int(port_env) if port_env else None
    share_env = os.getenv("GRADIO_SHARE")
    share_val = True if share_env is None else (share_env.lower() == "true")

    # --- CRITICAL: DO NOT REMOVE root_path ---
    # --- THIS IS THE FIX (added allowed_paths) ---
    demo.launch(
        server_name="0.0.0.0",
        server_port=server_port,
        share=share_val,
        show_error=True,
        root_path="/attendance",
        allowed_paths=["/var/data/hawra"]
    )
    # --- END FIX
