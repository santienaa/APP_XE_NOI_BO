# ==============================================================================
# AUTOCARE FLEET PRO - STREAMLIT + GITHUB + GOOGLE SHEETS
# Quản lý vận hành, bảo dưỡng, sửa chữa đội xe nội bộ (4 - 45 chỗ)
# Hỗ trợ đăng nhập Email & Phân quyền (Xem / Tạo / Điều chỉnh / Quản trị)
# ==============================================================================
import json
import uuid
import hashlib
from datetime import datetime, date
from dateutil.relativedelta import relativedelta
from io import BytesIO

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

# Kết nối Google Sheets
try:
    import gspread
    from google.oauth2.service_account import Credentials
    HAS_GSPREAD = True
except ImportError:
    HAS_GSPREAD = False

# ==============================================================================
# 1. CẤU HÌNH TRANG & CSS
# ==============================================================================
st.set_page_config(
    page_title="AutoCare Fleet Pro - Quản lý đội xe",
    page_icon="🚗",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    .kpi-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 14px;
        padding: 1rem 1.2rem;
        box-shadow: 0 1px 3px rgba(15,23,42,0.06);
    }
    .kpi-title { font-size: 0.78rem; color: #64748b; font-weight: 600; text-transform: uppercase; }
    .kpi-val { font-size: 1.85rem; font-weight: 800; color: #0f172a; margin-top: 0.15rem; }
    .badge-overdue { background:#fee2e2; color:#b91c1c; padding:2px 8px; border-radius:999px; font-weight:700; font-size:0.75rem; }
    .badge-soon { background:#fef3c7; color:#92400e; padding:2px 8px; border-radius:999px; font-weight:700; font-size:0.75rem; }
    .badge-ok { background:#d1fae5; color:#047857; padding:2px 8px; border-radius:999px; font-weight:700; font-size:0.75rem; }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# 2. DỮ LIỆU MẶC ĐỊNH (DÙNG KHI KHỞI TẠO GOOGLE SHEETS HOẶC CHẠY DEMO)
# ==============================================================================
def hash_pw(pw: str) -> str:
    return hashlib.sha256(pw.encode("utf-8")).hexdigest()

DEFAULT_USERS = [
    {
        "email": "admin@congty.vn",
        "name": "Quản trị hệ thống",
        "password_hash": hash_pw("admin123"),
        "role": "Admin",
        "can_view": "TRUE",
        "can_create": "TRUE",
        "can_edit": "TRUE",
        "can_admin": "TRUE",
        "active": "TRUE",
    },
    {
        "email": "kythuat@congty.vn",
        "name": "Kỹ thuật đội xe",
        "password_hash": hash_pw("123456"),
        "role": "Kỹ thuật",
        "can_view": "TRUE",
        "can_create": "TRUE",
        "can_edit": "TRUE",
        "can_admin": "FALSE",
        "active": "TRUE",
    },
    {
        "email": "laixe@congty.vn",
        "name": "Lái xe",
        "password_hash": hash_pw("123456"),
        "role": "Lái xe",
        "can_view": "TRUE",
        "can_create": "TRUE",
        "can_edit": "FALSE",
        "can_admin": "FALSE",
        "active": "TRUE",
    },
    {
        "email": "viewer@congty.vn",
        "name": "Ban lãnh đạo (Chỉ xem)",
        "password_hash": hash_pw("123456"),
        "role": "Chỉ xem",
        "can_view": "TRUE",
        "can_create": "FALSE",
        "can_edit": "FALSE",
        "can_admin": "FALSE",
        "active": "TRUE",
    },
]

DEFAULT_CUSTOM_FIELDS = [
    {"id": "cf_bh_tnds", "label": "Hạn bảo hiểm TNDS", "type": "date"},
    {"id": "cf_driver", "label": "Tài xế phụ trách", "type": "text"},
]

DEFAULT_CATEGORIES = [
    {"id": "c1", "parentId": "", "level": 1, "name": "1. Hệ thống Động cơ", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c1_1", "parentId": "c1", "level": 2, "name": "Bôi trơn", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c1_1_1", "parentId": "c1_1", "level": 3, "name": "Nhớt động cơ", "defaultKm": 5000, "defaultMonths": 6, "isAdHoc": "FALSE"},
    {"id": "c1_1_2", "parentId": "c1_1", "level": 3, "name": "Lọc nhớt động cơ", "defaultKm": 10000, "defaultMonths": 12, "isAdHoc": "FALSE"},
    {"id": "c1_2", "parentId": "c1", "level": 2, "name": "Làm mát", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c1_2_1", "parentId": "c1_2", "level": 3, "name": "Nước làm mát", "defaultKm": 40000, "defaultMonths": 24, "isAdHoc": "FALSE"},
    {"id": "c1_3", "parentId": "c1", "level": 2, "name": "Nhiên liệu & Nạp/Xả", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c1_3_1", "parentId": "c1_3", "level": 3, "name": "Lọc gió động cơ", "defaultKm": 20000, "defaultMonths": 12, "isAdHoc": "FALSE"},
    {"id": "c1_3_4", "parentId": "c1_3", "level": 3, "name": "Dây curoa cam / tổng", "defaultKm": 80000, "defaultMonths": 48, "isAdHoc": "FALSE"},

    {"id": "c2", "parentId": "", "level": 1, "name": "2. Hệ thống Truyền động", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c2_1", "parentId": "c2", "level": 2, "name": "Hộp số & Ly hợp", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c2_1_1", "parentId": "c2_1", "level": 3, "name": "Nhớt hộp số", "defaultKm": 40000, "defaultMonths": 24, "isAdHoc": "FALSE"},

    {"id": "c3", "parentId": "", "level": 1, "name": "3. Hệ thống Khung gầm, Phanh & Lái", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c3_1", "parentId": "c3", "level": 2, "name": "Phanh", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c3_1_1", "parentId": "c3_1", "level": 3, "name": "Má phanh / Bố thắng", "defaultKm": 30000, "defaultMonths": 18, "isAdHoc": "FALSE"},
    {"id": "c3_1_4", "parentId": "c3_1", "level": 3, "name": "Bầu hơi & van chia hơi (xe 29-45 chỗ)", "defaultKm": 50000, "defaultMonths": 12, "isAdHoc": "FALSE"},
    {"id": "c3_3", "parentId": "c3", "level": 2, "name": "Lái & Lốp", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c3_3_3", "parentId": "c3_3", "level": 3, "name": "Lốp xe / Đảo lốp", "defaultKm": 10000, "defaultMonths": 6, "isAdHoc": "FALSE"},

    {"id": "c4", "parentId": "", "level": 1, "name": "4. Hệ thống Điện & Khởi động", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c4_1", "parentId": "c4", "level": 2, "name": "Nguồn điện", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c4_1_1", "parentId": "c4_1", "level": 3, "name": "Bình ắc quy", "defaultKm": 50000, "defaultMonths": 24, "isAdHoc": "FALSE"},

    {"id": "c5", "parentId": "", "level": 1, "name": "5. Hệ thống Điều hòa (Hệ thống lạnh)", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c5_1", "parentId": "c5", "level": 2, "name": "Làm mát cabin", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c5_1_1", "parentId": "c5_1", "level": 3, "name": "Lọc gió điều hòa", "defaultKm": 1000, "defaultMonths": 12, "isAdHoc": "FALSE"},
    {"id": "c5_1_2", "parentId": "c5_1", "level": 3, "name": "Gas lạnh & dầu lạnh", "defaultKm": 30000, "defaultMonths": 18, "isAdHoc": "FALSE"},

    {"id": "c6", "parentId": "", "level": 1, "name": "6. Thân vỏ & Nội thất", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c6_1", "parentId": "c6", "level": 2, "name": "Ngoại thất & Cabin", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c6_1_1", "parentId": "c6_1", "level": 3, "name": "Sơn gò hàn", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "TRUE"},

    {"id": "c7", "parentId": "", "level": 1, "name": "7. Hạng mục khác (Phi kỹ thuật / Pháp lý)", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c7_1", "parentId": "c7", "level": 2, "name": "Thiết bị & Pháp lý", "defaultKm": 0, "defaultMonths": 0, "isAdHoc": "FALSE"},
    {"id": "c7_1_1", "parentId": "c7_1", "level": 3, "name": "Gắn / gia hạn GPS", "defaultKm": 0, "defaultMonths": 12, "isAdHoc": "FALSE"},
    {"id": "c7_1_2", "parentId": "c7_1", "level": 3, "name": "Đăng kiểm", "defaultKm": 0, "defaultMonths": 12, "isAdHoc": "FALSE"},
]

DEFAULT_VEHICLES = [
    {
        "id": "v1", "licensePlate": "51H-123.45", "type": "7 chỗ", "brandModel": "Toyota Innova 2.0E",
        "vin": "RL4XW42G5N1234567", "engineNo": "1TR-FE-88991", "currentKm": 25800,
        "purchaseDate": "2022-03-15", "disposalDate": "", "inspectionDue": "2027-01-10",
        "status": "Đang hoạt động",
        "customFields": json.dumps({"cf_bh_tnds": "2027-03-15", "cf_driver": "Nguyễn Văn An"}, ensure_ascii=False),
    },
    {
        "id": "v2", "licensePlate": "51B-456.78", "type": "16 chỗ", "brandModel": "Ford Transit Luxury",
        "vin": "RL0FDT456P9876543", "engineNo": "DURATORQ-44552", "currentKm": 86500,
        "purchaseDate": "2020-06-20", "disposalDate": "", "inspectionDue": "2027-01-05",
        "status": "Đang hoạt động",
        "customFields": json.dumps({"cf_bh_tnds": "2027-06-20", "cf_driver": "Trần Minh Bình"}, ensure_ascii=False),
    },
    {
        "id": "v3", "licensePlate": "51B-999.88", "type": "45 chỗ", "brandModel": "Hyundai Universe Noble",
        "vin": "KMJ45UNV99881122", "engineNo": "D6CB-77331", "currentKm": 152000,
        "purchaseDate": "2019-11-10", "disposalDate": "", "inspectionDue": "2027-05-18",
        "status": "Đang hoạt động",
        "customFields": json.dumps({"cf_bh_tnds": "2027-11-10", "cf_driver": "Lê Hoàng Cường"}, ensure_ascii=False),
    },
]

DEFAULT_LOGS = [
    {
        "id": "l1", "voucherNo": "0001/2025", "vehicleId": "v1", "categoryId": "c5_1_1",
        "date": "2025-01-01", "odometer": 25236, "intervalKm": 1000, "intervalMonths": 12,
        "nextKm": 26236, "nextDate": "2026-01-01", "cost": 350000,
        "garage": "Xưởng nội bộ", "notes": "Thay lọc gió điều hòa định kỳ (mẫu)", "createdBy": "admin@congty.vn",
    },
    {
        "id": "l2", "voucherNo": "0002/2026", "vehicleId": "v2", "categoryId": "c3_1_1",
        "date": "2025-11-01", "odometer": 55000, "intervalKm": 30000, "intervalMonths": 18,
        "nextKm": 85000, "nextDate": "2027-05-01", "cost": 2400000,
        "garage": "Ford Bến Thành", "notes": "Thay bố thắng trước sau", "createdBy": "kythuat@congty.vn",
    },
]

# ==============================================================================
# 3. KẾT NỐI GOOGLE SHEETS (HOẶC CHẾ ĐỘ DEMO NẾU CHƯA CẤU HÌNH SECRETS)
# ==============================================================================
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

SHEET_NAMES = {
    "vehicles": ["id", "licensePlate", "type", "brandModel", "vin", "engineNo", "currentKm", "purchaseDate", "disposalDate", "inspectionDue", "fuelNorm", "status", "customFields"],
    "custom_fields": ["id", "label", "type"],
    "categories": ["id", "parentId", "level", "name", "defaultKm", "defaultMonths", "isAdHoc"],
    "logs": ["id", "voucherNo", "vehicleId", "categoryId", "date", "odometer", "intervalKm", "intervalMonths", "nextKm", "nextDate", "cost", "garage", "notes", "createdBy"],
    "vouchers": ["voucherNo", "vehicleId", "driverName", "date", "time", "odometer", "garage", "notes", "content", "totalCost", "itemsJson", "createdBy"],
    "users": ["email", "name", "password_hash", "role", "can_view", "can_create", "can_edit", "can_admin", "active"],
    "catalogs": ["id", "group", "code", "name", "note"],
}

DEFAULT_CATALOGS = [
    {"id": "cat_drv_1", "group": "Tài xế", "code": "TX01", "name": "Nguyễn Văn An", "note": "0901234567 - Hạng D"},
    {"id": "cat_drv_2", "group": "Tài xế", "code": "TX02", "name": "Trần Minh Bình", "note": "0912345678 - Hạng E"},
    {"id": "cat_drv_3", "group": "Tài xế", "code": "TX03", "name": "Lê Hoàng Cường", "note": "0987654321 - Hạng E"},
    {"id": "cat_gar_1", "group": "Gara", "code": "GR01", "name": "Xưởng nội bộ", "note": "Bảo dưỡng định kỳ nội bộ"},
    {"id": "cat_gar_2", "group": "Gara", "code": "GR02", "name": "Toyota An Sương", "note": "Đại lý chính hãng"},
    {"id": "cat_gar_3", "group": "Gara", "code": "GR03", "name": "Ford Bến Thành", "note": "Đại lý chính hãng"},
]

def safe_plate_text(val) -> str:
    """Chuẩn hóa biển số về dạng text thuần túy, tránh lỗi số khoa học / inf."""
    if val is None:
        return ""
    s = str(val).strip()
    if s.startswith("'"):
        s = s[1:].strip()
    if s.lower() in ("nan", "none", "null", "inf", "-inf"):
        return ""
    return s

@st.cache_resource(show_spinner=False)
def get_gsheet_client():
    """Khởi tạo kết nối gspread từ st.secrets['gcp_service_account'] và cache lại."""
    if not HAS_GSPREAD:
        return None, None
    try:
        if "gcp_service_account" not in st.secrets or "spreadsheet_url" not in st.secrets:
            return None, None
        creds = Credentials.from_service_account_info(
            dict(st.secrets["gcp_service_account"]), scopes=SCOPES
        )
        gc = gspread.authorize(creds)
        sh = gc.open_by_url(st.secrets["spreadsheet_url"])
        return gc, sh
    except Exception as e:
        st.sidebar.error(f"Lỗi kết nối Google Sheets: {e}")
        return None, None

def ensure_worksheet(sh, name, headers, defaults=None):
    try:
        ws = sh.worksheet(name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=name, rows=1000, cols=max(10, len(headers)))
        ws.append_row(headers)
        if defaults:
            rows = [[str(item.get(h, "")) for h in headers] for item in defaults]
            ws.append_rows(rows)
    return ws

@st.cache_data(ttl=120, show_spinner=False)
def _load_gsheet_cached():
    """Cache dữ liệu Google Sheets trong 120 giây để chuyển tab/bấm nút cực mượt."""
    _, sh = get_gsheet_client()
    if sh is None:
        return None
    defaults_map = {
        "vehicles": DEFAULT_VEHICLES,
        "custom_fields": DEFAULT_CUSTOM_FIELDS,
        "categories": DEFAULT_CATEGORIES,
        "logs": DEFAULT_LOGS,
        "vouchers": [],
        "users": DEFAULT_USERS,
        "catalogs": DEFAULT_CATALOGS,
    }
    data = {}
    for sname, headers in SHEET_NAMES.items():
        ws = ensure_worksheet(sh, sname, headers, defaults_map.get(sname, []))
        vals = ws.get_all_values()
        if not vals:
            records = []
        else:
            hdrs = vals[0]
            records = []
            for row in vals[1:]:
                if not any(cell.strip() for cell in row):
                    continue
                rec = {hdrs[i]: (row[i] if i < len(hdrs) else "") for i in range(len(hdrs))}
                if sname == "vehicles" and "licensePlate" in rec:
                    rec["licensePlate"] = safe_plate_text(rec["licensePlate"])
                records.append(rec)
        data[sname] = records
    data["_mode"] = "gsheet"
    return data

def load_all_data():
    """Đọc toàn bộ bảng dữ liệu từ cache Google Sheets (hoặc session demo)."""
    cached = _load_gsheet_cached()
    if cached is not None:
        return cached

    if "demo_db" not in st.session_state:
        st.session_state.demo_db = {
            "vehicles": [dict(x) for x in DEFAULT_VEHICLES],
            "custom_fields": [dict(x) for x in DEFAULT_CUSTOM_FIELDS],
            "categories": [dict(x) for x in DEFAULT_CATEGORIES],
            "logs": [dict(x) for x in DEFAULT_LOGS],
            "vouchers": [],
            "users": [dict(x) for x in DEFAULT_USERS],
            "catalogs": [dict(x) for x in DEFAULT_CATALOGS],
            "_mode": "demo",
        }
    return st.session_state.demo_db

def save_table(name: str, records: list):
    """Ghi đè toàn bộ 1 sheet (hoặc bảng demo) và làm mới cache ngay lập tức."""
    headers = SHEET_NAMES[name]
    _, sh = get_gsheet_client()
    if sh is not None:
        ws = ensure_worksheet(sh, name, headers)
        ws.clear()
        rows = [headers]
        for r in records:
            row_vals = []
            for h in headers:
                val = r.get(h, "")
                if name == "vehicles" and h == "licensePlate":
                    val = safe_plate_text(val)
                row_vals.append(str(val))
            rows.append(row_vals)
        ws.update(values=rows, range_name="A1", value_input_option="USER_ENTERED")
        if name == "vehicles" and "licensePlate" in headers:
            col_idx = headers.index("licensePlate") + 1
            col_letter = gspread.utils.rowcol_to_a1(1, col_idx)[0]
            ws.format(f"{col_letter}2:{col_letter}{max(2, len(rows))}", {"numberFormat": {"type": "TEXT"}})
        _load_gsheet_cached.clear()
    else:
        st.session_state.demo_db[name] = records

def to_bool(val) -> bool:
    return str(val).strip().upper() in ("TRUE", "1", "YES", "X")

def fmt_num(n) -> str:
    try:
        return f"{int(float(n)):,}".replace(",", ".")
    except Exception:
        return "0"

def fmt_vnd(n) -> str:
    return fmt_num(n) + " đ"

def fmt_date_vn(iso_str: str) -> str:
    if not iso_str:
        return "-"
    try:
        return datetime.strptime(str(iso_str)[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        return str(iso_str)

def add_months_iso(iso_str: str, months: int) -> str:
    if not iso_str or not months:
        return ""
    try:
        d = datetime.strptime(str(iso_str)[:10], "%Y-%m-%d").date()
        return (d + relativedelta(months=int(months))).strftime("%Y-%m-%d")
    except Exception:
        return ""

def diff_days_today(iso_str: str):
    if not iso_str:
        return None
    try:
        d = datetime.strptime(str(iso_str)[:10], "%Y-%m-%d").date()
        return (d - date.today()).days
    except Exception:
        return None

def eval_status(log: dict, vehicle: dict) -> dict:
    if not log or not vehicle:
        return {"code": "none", "label": "Chưa ghi nhận", "reason": "-"}
    int_km = int(float(log.get("intervalKm") or 0))
    int_m = int(float(log.get("intervalMonths") or 0))
    if int_km == 0 and int_m == 0:
        return {"code": "ok", "label": "Phát sinh", "reason": "Không theo định mức"}

    cur_km = int(float(vehicle.get("currentKm") or 0))
    next_km = int(float(log.get("nextKm") or 0))
    km_rem = (next_km - cur_km) if int_km > 0 else 10**9
    d_rem = diff_days_today(log.get("nextDate", "")) if int_m > 0 else 10**9
    if d_rem is None:
        d_rem = 10**9

    if (int_km > 0 and cur_km >= next_km) or (int_m > 0 and d_rem <= 0):
        reason = f"Quá {fmt_num(abs(km_rem))} km" if (int_km > 0 and cur_km >= next_km) else f"Quá {abs(d_rem)} ngày"
        return {"code": "overdue", "label": "Quá hạn", "reason": reason}

    if (int_km > 0 and km_rem <= max(500, int_km * 0.1)) or (int_m > 0 and d_rem <= 15):
        reason = f"Còn {fmt_num(km_rem)} km" if (int_km > 0 and km_rem <= max(500, int_km * 0.1)) else f"Còn {d_rem} ngày"
        return {"code": "soon", "label": "Sắp đến hạn", "reason": reason}

    return {"code": "ok", "label": "Bình thường", "reason": "Trong định mức"}

def get_next_voucher_no(vouchers: list, iso_date: str) -> str:
    year = str(iso_date)[:4] if iso_date else str(date.today().year)
    seq = len(vouchers) + 1
    return f"{seq:04d}/{year}"

def render_voucher_print_html(voucher: dict, vehicle: dict, items: list) -> str:
    """Xuất HTML chuẩn mẫu PHIẾU YÊU CẦU BẢO TRÌ VÀ SỬA CHỮA (Saigontourist)."""
    d_str = str(voucher.get("date", date.today().strftime("%Y-%m-%d")))[:10]
    parts = d_str.split("-")
    yyyy, mm, dd = (parts[0], parts[1], parts[2]) if len(parts) == 3 else ("", "", "")
    brand_type = f"{vehicle.get('brandModel', '')} ({vehicle.get('type', '')})".strip()

    history_html = ""
    for it in items:
        prev = it.get("prevLog")
        if prev:
            history_html += (
                f'<div class="dotline">• {it["categoryName"]} kỳ trước vào ngày '
                f'<b>{fmt_date_vn(prev.get("date"))}</b> tại KM <b>{fmt_num(prev.get("odometer"))}</b> '
                f'chi phí <b>{fmt_num(prev.get("cost"))}</b> đ</div>'
            )
        else:
            history_html += f'<div class="dotline">• {it["categoryName"]} kỳ trước: <i>Chưa có lịch sử ghi nhận</i></div>'

    return f"""
    <html><head><style>
        body {{ font-family: 'Times New Roman', serif; padding: 18px; color: #000; font-size: 14px; line-height: 1.5; }}
        .dotline {{ border-bottom: 1px dotted #444; min-height: 24px; padding-top: 2px; }}
        .grid2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 0 24px; }}
        .grid3 {{ display: grid; grid-template-columns: 1fr 1fr 1fr; text-align: center; margin-top: 28px; font-weight: bold; }}
        .no-print {{ margin-bottom: 12px; text-align: right; }}
        @media print {{ .no-print {{ display: none; }} }}
    </style></head><body>
        <div class="no-print">
            <button onclick="window.print()" style="padding:8px 16px;background:#2563eb;color:#fff;border:none;border-radius:8px;cursor:pointer;font-weight:bold;">🖨️ In phiếu / Xuất PDF</button>
        </div>
        <div style="text-align:left; font-size:12px; font-weight:bold;">
            <div style="display:inline-block; text-align:center;">
                CÔNG TY TNHH MTV DVLH SAIGONTOURIST<br/>
                PHÒNG VẬN CHUYỂN<br/>---oOo---
            </div>
        </div>
        <div style="text-align:center; margin:14px 0 10px 0;">
            <div style="font-size:19px; font-weight:bold; text-transform:uppercase;">PHIẾU YÊU CẦU BẢO TRÌ VÀ SỬA CHỮA</div>
            <div style="font-weight:bold; margin-top:4px;">Số : {voucher.get("voucherNo", "")}</div>
        </div>
        <p style="margin:10px 0 4px 0;"><b>I- ĐỀ XUẤT</b> <i>(Lái xe ghi)</i></p>
        <div class="grid2" style="padding-left:10px;">
            <div class="dotline">Họ và tên : <b>{voucher.get("driverName", "")}</b></div>
            <div class="dotline">Số xe : <b>{safe_plate_text(vehicle.get("licensePlate", ""))}</b></div>
            <div class="dotline">Đồng hồ km : <b>{fmt_num(voucher.get("odometer", 0))}</b></div>
            <div class="dotline">Hiệu/loại xe : <b>{brand_type}</b></div>
        </div>
        <div class="dotline" style="padding-left:10px;">Lúc : <b>{voucher.get("time", "......")}</b>, ngày <b>{dd}</b> tháng <b>{mm}</b> năm <b>{yyyy}</b></div>
        <div style="padding-left:10px;">
            <div class="dotline">Nội dung : {voucher.get("content", "")}</div>
            <div class="dotline"></div>
        </div>
        <p style="margin:14px 0 4px 0;"><b>II- ĐÁNH GIÁ VÀ THỰC HIỆN</b> <i>(Kỹ thuật ghi lại tiểu sử xe, đánh giá và thực hiện)</i></p>
        <div style="padding-left:10px;">
            {history_html}
            <div class="dotline"></div>
            <div class="dotline"></div>
            <div class="dotline"></div>
            <div class="dotline"></div>
        </div>
        <p style="margin:14px 0 4px 0;"><b>III- NGHIỆM THU</b> <i>(Lái xe xác nhận các hạng mục đã thực hiện hoàn tất đã sửa chữa xong)</i></p>
        <div style="padding-left:10px;">
            <div class="dotline">Lúc : .................., ngày ............ tháng ............ năm {yyyy}</div>
            <div class="dotline"></div>
        </div>
        <div class="grid3">
            <div>Trưởng phòng<br/><br/><br/><br/></div>
            <div>Kỹ thuật đội xe<br/><br/><br/><br/></div>
            <div>Lái xe<br/><br/><br/><span style="font-weight:normal;">{voucher.get("driverName", "")}</span></div>
        </div>
    </body></html>
    """

# ==============================================================================
# 4. ĐĂNG NHẬP & KIỂM TRA PHÂN QUYỀN
# ==============================================================================
db = load_all_data()
is_gsheet = db.get("_mode") == "gsheet"

if "user" not in st.session_state:
    st.session_state.user = None

def login_screen():
    col1, col2, col3 = st.columns([1, 1.3, 1])
    with col2:
        st.markdown("## 🚗 AutoCare Fleet Pro")
        st.caption("Hệ thống quản lý bảo dưỡng đội xe nội bộ (4–45 chỗ) • Đăng nhập bằng Email")
        if is_gsheet:
            st.success("✅ Đã kết nối Google Sheets dùng chung")
        else:
            st.info("ℹ️ Đang chạy chế độ Demo (chưa cấu hình `st.secrets` Google Sheets).")

        with st.form("login_form"):
            email = st.text_input("Email đăng nhập", placeholder="vd: admin@congty.vn").strip().lower()
            pw = st.text_input("Mật khẩu", type="password")
            submitted = st.form_submit_button("Đăng nhập", type="primary", use_container_width=True)
            if submitted:
                users = db.get("users", [])
                match = next((u for u in users if str(u.get("email", "")).strip().lower() == email), None)
                if not match:
                    st.error("Email không tồn tại trong hệ thống!")
                elif not to_bool(match.get("active", "TRUE")):
                    st.error("Tài khoản này đã bị khóa!")
                elif str(match.get("password_hash", "")) != hash_pw(pw):
                    st.error("Mật khẩu không chính xác!")
                else:
                    st.session_state.user = {
                        "email": match["email"],
                        "name": match.get("name", email),
                        "role": match.get("role", "User"),
                        "can_view": to_bool(match.get("can_view", "TRUE")),
                        "can_create": to_bool(match.get("can_create", "FALSE")),
                        "can_edit": to_bool(match.get("can_edit", "FALSE")),
                        "can_admin": to_bool(match.get("can_admin", "FALSE")),
                    }
                    st.rerun()

        with st.expander("🔑 Tài khoản mẫu để dùng thử"):
            st.markdown("""
            - **Admin:** `admin@congty.vn` / `admin123` (Xem, Tạo, Sửa, Quản trị)
            - **Kỹ thuật:** `kythuat@congty.vn` / `123456` (Xem, Tạo, Sửa)
            - **Lái xe:** `laixe@congty.vn` / `123456` (Xem, Tạo phiếu)
            - **Chỉ xem:** `viewer@congty.vn` / `123456` (Chỉ Xem)
            """)

if not st.session_state.user:
    login_screen()
    st.stop()

USER = st.session_state.user
if not USER["can_view"]:
    st.error("Tài khoản của bạn chưa được cấp quyền Xem ứng dụng.")
    if st.button("Đăng xuất"):
        st.session_state.user = None
        st.rerun()
    st.stop()

# ==============================================================================
# 5. SIDEBAR MENU
# ==============================================================================
with st.sidebar:
    st.markdown("### 🚗 AutoCare Fleet Pro")
    st.markdown(f"**{USER['name']}**  \n`{USER['email']}` • *{USER['role']}*")
    perms = []
    if USER["can_view"]: perms.append("Xem")
    if USER["can_create"]: perms.append("Tạo")
    if USER["can_edit"]: perms.append("Sửa")
    if USER["can_admin"]: perms.append("Admin")
    st.caption("Quyền: " + " | ".join(perms))
    st.divider()

    menu_items = [
        "📊 Tổng quan",
        "🚐 Đội xe (4–45 chỗ)",
        "🌳 Cây phụ tùng & Bảo dưỡng",
        "📝 Lập phiếu bảo dưỡng",
        "📋 Lịch sử & In phiếu",
        "📚 Danh mục",
        "⚙️ Cài đặt & Import/Export",
    ]
    if USER["can_admin"]:
        menu_items.append("👥 Quản lý tài khoản & Phân quyền")

    choice = st.radio("Điều hướng", menu_items, label_visibility="collapsed")
    st.divider()
    st.caption("Nguồn dữ liệu: " + ("🟢 Google Sheets" if is_gsheet else "🟡 Demo nội bộ"))
    if st.button("🔄 Làm mới dữ liệu", use_container_width=True):
        _load_gsheet_cached.clear()
        st.rerun()
    if st.button("🚪 Đăng xuất", use_container_width=True):
        st.session_state.user = None
        st.rerun()

vehicles = db["vehicles"]
custom_fields = db["custom_fields"]
categories = db["categories"]
logs = db["logs"]
vouchers = db["vouchers"]
users_list = db["users"]
catalogs = db.get("catalogs", [])

def get_cat_name(cid):
    c = next((x for x in categories if str(x.get("id")) == str(cid)), None)
    return c["name"] if c else "Hạng mục khác"

def get_catalog_options(label: str) -> list:
    """Lấy danh sách giá trị từ tab Danh mục khớp với tên chỉ số xe (VD: Tài xế phụ trách -> nhóm Tài xế)."""
    lbl_low = str(label).strip().lower()
    matched = []
    for x in catalogs:
        grp = str(x.get("group", "")).strip()
        grp_low = grp.lower()
        name = str(x.get("name", "")).strip()
        if not name:
            continue
        if grp_low == lbl_low or (lbl_low and grp_low and (grp_low in lbl_low or lbl_low in grp_low)):
            if name not in matched:
                matched.append(name)
    return matched

def get_vehicle(vid):
    return next((v for v in vehicles if str(v.get("id")) == str(vid)), None)

def get_latest_log(vid, cid, before_date=None):
    lst = [
        l for l in logs
        if str(l.get("vehicleId")) == str(vid)
        and str(l.get("categoryId")) == str(cid)
        and (not before_date or str(l.get("date", "")) < str(before_date))
    ]
    if not lst:
        return None
    return sorted(lst, key=lambda x: (str(x.get("date", "")), int(float(x.get("odometer") or 0))), reverse=True)[0]

# ==============================================================================
# 6. CÁC MÀN HÌNH CHỨC NĂNG
# ==============================================================================

# ---------- 6.1 TỔNG QUAN ----------
if choice == "📊 Tổng quan":
    st.title("📊 Tổng quan đội xe")
    active_v = [v for v in vehicles if v.get("status") != "Đã thanh lý"]
    overdue, soon = [], []
    seen = set()
    for l in logs:
        key = (str(l.get("vehicleId")), str(l.get("categoryId")))
        if key in seen:
            continue
        seen.add(key)
        latest = get_latest_log(*key)
        v = get_vehicle(key[0])
        if not v or v.get("status") == "Đã thanh lý":
            continue
        st_info = eval_status(latest, v)
        if st_info["code"] == "overdue":
            overdue.append((latest, v, st_info))
        elif st_info["code"] == "soon":
            soon.append((latest, v, st_info))

    exp_insp = []
    for v in active_v:
        insp_log = get_latest_log(v["id"], "c7_1_2")
        due_iso = insp_log.get("nextDate") if insp_log else v.get("inspectionDue", "")
        d_rem = diff_days_today(due_iso)
        if d_rem is not None and d_rem <= 30:
            exp_insp.append(v)

    c1, c2, c3, c4 = st.columns(4)
    c1.markdown(f'<div class="kpi-card"><div class="kpi-title">Xe đang hoạt động</div><div class="kpi-val">{len(active_v)}</div></div>', unsafe_allow_html=True)
    c2.markdown(f'<div class="kpi-card"><div class="kpi-title" style="color:#dc2626">Hạng mục quá hạn</div><div class="kpi-val" style="color:#dc2626">{len(overdue)}</div></div>', unsafe_allow_html=True)
    c3.markdown(f'<div class="kpi-card"><div class="kpi-title" style="color:#d97706">Sắp đến hạn</div><div class="kpi-val" style="color:#d97706">{len(soon)}</div></div>', unsafe_allow_html=True)
    c4.markdown(f'<div class="kpi-card"><div class="kpi-title">Sắp hết đăng kiểm</div><div class="kpi-val">{len(exp_insp)}</div></div>', unsafe_allow_html=True)

    st.subheader("🚨 Hạng mục cần xử lý ưu tiên")
    combined = overdue + soon
    if not combined:
        st.success("Tuyệt vời! Hiện chưa có hạng mục nào quá hạn hoặc sắp đến hạn.")
    else:
        rows = []
        for l, v, s in combined:
            rows.append({
                "Trạng thái": "🔴 " + s["label"] if s["code"] == "overdue" else "🟡 " + s["label"],
                "Biển số": safe_plate_text(v["licensePlate"]),
                "Loại xe": v["type"],
                "Hạng mục": get_cat_name(l["categoryId"]),
                "KM hiện tại": fmt_num(v["currentKm"]),
                "Mốc KM kế": fmt_num(l["nextKm"]) if int(float(l.get("intervalKm") or 0)) > 0 else "-",
                "Ngày kế": fmt_date_vn(l.get("nextDate")) if int(float(l.get("intervalMonths") or 0)) > 0 else "-",
                "Lý do": s["reason"],
            })
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

# ---------- 6.2 ĐỘI XE ----------
elif choice == "🚐 Đội xe (4–45 chỗ)":
    st.title("🚐 Quản lý Đội xe (4–45 chỗ)")
    if vehicles:
        df_v = pd.DataFrame([{
            "BIỂN SỐ XE": safe_plate_text(v.get("licensePlate", "")),
            "NHÃN HIỆU / DÒNG XE": str(v.get("brandModel", "")),
            "SỐ KHUNG": str(v.get("vin", "")),
            "SỐ MÁY": str(v.get("engineNo", "")),
            "NGÀY MUA MỚI": fmt_date_vn(v.get("purchaseDate", "")),
            "NGÀY THANH LÝ": fmt_date_vn(v.get("disposalDate", "")) if v.get("disposalDate") else "",
            "ĐỊNH MỨC NHIÊN LIỆU": str(v.get("fuelNorm", "")),
            "Trạng thái": str(v.get("status", "Đang hoạt động")),
            **{cf["label"]: str(json.loads(v.get("customFields") or "{}").get(cf["id"], "")) for cf in custom_fields},
        } for v in vehicles])
        df_v["BIỂN SỐ XE"] = df_v["BIỂN SỐ XE"].astype(str)
        st.dataframe(
            df_v,
            use_container_width=True,
            hide_index=True,
            column_config={"BIỂN SỐ XE": st.column_config.TextColumn("BIỂN SỐ XE")},
        )

    # Cập nhật giá trị chỉ số mở rộng (droplist từ Danh mục) & định mức nhiên liệu cho xe hiện có
    if USER["can_edit"] and vehicles:
        with st.expander("✏️ Cập nhật nhanh thông tin & chỉ số mở rộng (chọn droplist từ Danh mục)", expanded=False):
            plate_opts = [safe_plate_text(v["licensePlate"]) for v in vehicles]
            sel_edit_plate = st.selectbox("Chọn xe cần cập nhật", plate_opts, key="edit_veh_sel")
            ev = next(v for v in vehicles if safe_plate_text(v["licensePlate"]) == sel_edit_plate)
            ev_cf = json.loads(ev.get("customFields") or "{}")
            with st.form("edit_veh_cf_form"):
                new_fuel = st.text_input("ĐỊNH MỨC NHIÊN LIỆU (VD: 10L/100km)", value=str(ev.get("fuelNorm", "")))
                new_status = st.selectbox(
                    "Trạng thái xe",
                    ["Đang hoạt động", "Đang bảo dưỡng", "Đã thanh lý"],
                    index=["Đang hoạt động", "Đang bảo dưỡng", "Đã thanh lý"].index(ev.get("status", "Đang hoạt động"))
                    if ev.get("status", "Đang hoạt động") in ["Đang hoạt động", "Đang bảo dưỡng", "Đã thanh lý"] else 0,
                )
                updated_cf = dict(ev_cf)
                for cf in custom_fields:
                    opts = get_catalog_options(cf["label"])
                    cur_val = str(ev_cf.get(cf["id"], ""))
                    if opts:
                        all_opts = [""] + opts
                        idx = all_opts.index(cur_val) if cur_val in all_opts else 0
                        updated_cf[cf["id"]] = st.selectbox(f"{cf['label']} (Danh mục)", all_opts, index=idx, key=f"ed_cf_{ev['id']}_{cf['id']}")
                    else:
                        updated_cf[cf["id"]] = st.text_input(cf["label"], value=cur_val, key=f"ed_cf_{ev['id']}_{cf['id']}")
                if st.form_submit_button("💾 Lưu cập nhật", type="primary"):
                    ev["fuelNorm"] = new_fuel.strip()
                    ev["status"] = new_status
                    if new_status == "Đã thanh lý" and not ev.get("disposalDate"):
                        ev["disposalDate"] = str(date.today())
                    elif new_status != "Đã thanh lý":
                        ev["disposalDate"] = ""
                    ev["customFields"] = json.dumps(updated_cf, ensure_ascii=False)
                    save_table("vehicles", vehicles)
                    st.success(f"Đã cập nhật thông tin xe {sel_edit_plate}!")
                    st.rerun()

    if USER["can_create"]:
        with st.expander("➕ Thêm xe mới", expanded=False):
            with st.form("add_vehicle_form"):
                col_f1, col_f2 = st.columns(2)
                with col_f1:
                    plate = safe_plate_text(st.text_input("Biển số xe *").upper())
                    vtype = st.selectbox("Loại xe / Số chỗ", ["4 chỗ", "7 chỗ", "16 chỗ", "29 chỗ", "45 chỗ"])
                    model = st.text_input("Nhãn hiệu / Dòng xe")
                    fuel_norm = st.text_input("Định mức nhiên liệu (VD: 10L/100km)")
                    km = st.number_input("Số KM hiện tại", min_value=0, value=0)
                with col_f2:
                    vin = st.text_input("Số khung (VIN)").upper().strip()
                    eng = st.text_input("Số máy").upper().strip()
                    p_date = st.date_input("Ngày mua mới", value=date.today())
                    st.caption("Ngày thanh lý sẽ để trống khi xe đang hoạt động.")
                cf_vals = {}
                for cf in custom_fields:
                    opts = get_catalog_options(cf["label"])
                    if opts:
                        cf_vals[cf["id"]] = st.selectbox(
                            f"{cf['label']} (chọn từ Danh mục)",
                            [""] + opts,
                            key=f"new_cf_{cf['id']}",
                        )
                    elif cf["type"] == "date":
                        cf_vals[cf["id"]] = str(st.date_input(cf["label"], value=date.today(), key=f"new_cf_{cf['id']}"))
                    else:
                        cf_vals[cf["id"]] = st.text_input(cf["label"], key=f"new_cf_{cf['id']}")
                if st.form_submit_button("Lưu xe mới", type="primary") and plate:
                    vehicles.append({
                        "id": "v_" + uuid.uuid4().hex[:8],
                        "licensePlate": plate, "type": vtype, "brandModel": model,
                        "vin": vin, "engineNo": eng, "currentKm": km,
                        "purchaseDate": str(p_date), "disposalDate": "",
                        "inspectionDue": "", "fuelNorm": fuel_norm.strip(),
                        "status": "Đang hoạt động",
                        "customFields": json.dumps(cf_vals, ensure_ascii=False),
                    })
                    save_table("vehicles", vehicles)
                    st.success(f"Đã thêm xe {plate}!")
                    st.rerun()
    else:
        st.caption("🔒 Bạn không có quyền thêm xe mới.")

    # Quản lý thêm/bớt chỉ số mở rộng cho xe (liên kết trực tiếp từ tab Danh mục)
    if USER["can_edit"]:
        with st.expander("🧩 Thêm / Bớt chỉ số mở rộng cho xe (lấy từ tab Danh mục)", expanded=False):
            c_idx1, c_idx2 = st.columns(2)
            with c_idx1:
                cat_groups = list(dict.fromkeys([str(x.get("group", "")).strip() for x in catalogs if x.get("group")]))
                existing_cf_labels = {str(cf.get("label", "")).strip().lower() for cf in custom_fields}
                available_groups = [g for g in cat_groups if g.lower() not in existing_cf_labels]
                if available_groups:
                    with st.form("add_cf_from_catalog_form"):
                        sel_grp_cf = st.selectbox("Chọn chỉ số (nhóm đã tạo bên Danh mục)", available_groups)
                        cf_t = st.selectbox("Kiểu dữ liệu", ["text", "date", "number"])
                        if st.form_submit_button("➕ Thêm chỉ số vào hồ sơ xe", type="primary"):
                            custom_fields.append({"id": "cf_" + uuid.uuid4().hex[:6], "label": sel_grp_cf, "type": cf_t})
                            save_table("custom_fields", custom_fields)
                            st.success(f"Đã thêm chỉ số '{sel_grp_cf}' vào hồ sơ xe!")
                            st.rerun()
                else:
                    st.info("Tất cả các nhóm bên **tab Danh mục** đều đã được gắn làm chỉ số xe. Hãy qua tab **📚 Danh mục** tạo nhóm mới trước.")
            with c_idx2:
                if custom_fields:
                    st.markdown("**Các chỉ số mở rộng hiện có:**")
                    del_cf_label = st.selectbox("Chọn chỉ số muốn bớt", [cf["label"] for cf in custom_fields], key="del_cf_veh_sel")
                    if st.button("🗑️ Xóa chỉ số này", key="btn_del_cf_veh"):
                        custom_fields = [cf for cf in custom_fields if cf["label"] != del_cf_label]
                        save_table("custom_fields", custom_fields)
                        st.success(f"Đã bớt chỉ số '{del_cf_label}' khỏi hồ sơ xe!")
                        st.rerun()
                else:
                    st.caption("Chưa có chỉ số mở rộng nào.")

# ---------- 6.3 CÂY PHỤ TÙNG ----------
elif choice == "🌳 Cây phụ tùng & Bảo dưỡng":
    st.title("🌳 Cây phụ tùng 3 cấp & Theo dõi định mức")
    if not vehicles:
        st.warning("Chưa có xe nào trong hệ thống.")
    else:
        v_map = {f"{safe_plate_text(v['licensePlate'])} — {v['type']} ({fmt_num(v['currentKm'])} km)": v for v in vehicles}
        sel_v = v_map[st.selectbox("Chọn xe cần kiểm tra", list(v_map.keys()))]
        l1_list = [c for c in categories if int(c.get("level") or 0) == 1]
        for l1 in l1_list:
            with st.expander(f"**{l1['name']}**", expanded=(l1["id"] == "c5")):
                l2_list = [c for c in categories if str(c.get("parentId")) == str(l1["id"])]
                for l2 in l2_list:
                    st.markdown(f"##### ↳ {l2['name']}")
                    l3_list = [c for c in categories if str(c.get("parentId")) == str(l2["id"])]
                    rows = []
                    for l3 in l3_list:
                        latest = get_latest_log(sel_v["id"], l3["id"])
                        st_info = eval_status(latest, sel_v)
                        rows.append({
                            "Hạng mục chi tiết": l3["name"],
                            "Trạng thái": st_info["label"],
                            "Lần gần nhất": f"{fmt_date_vn(latest['date'])} ({fmt_num(latest['odometer'])} km)" if latest else "-",
                            "Định mức": f"{fmt_num(latest['intervalKm'])} km / {latest['intervalMonths']} tháng" if latest else (
                                "Phát sinh" if to_bool(l3.get("isAdHoc")) else f"{fmt_num(l3.get('defaultKm', 0))} km / {l3.get('defaultMonths', 0)} tháng"
                            ),
                            "Mốc kế tiếp": f"{fmt_num(latest['nextKm'])} km hoặc {fmt_date_vn(latest['nextDate'])}" if latest else "-",
                        })
                    if rows:
                        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

# ---------- 6.4 LẬP PHIẾU BẢO DƯỠNG ĐA HẠNG MỤC ----------
elif choice == "📝 Lập phiếu bảo dưỡng":
    st.title("📝 Lập phiếu bảo dưỡng / sửa chữa (Đa hạng mục)")
    if not USER["can_create"]:
        st.warning("🔒 Tài khoản của bạn không có quyền tạo phiếu mới.")
        st.stop()
    if not vehicles:
        st.warning("Chưa có xe để lập phiếu.")
        st.stop()

    v_map = {f"{safe_plate_text(v['licensePlate'])} ({v['type']})": v for v in vehicles}
    col1, col2, col3 = st.columns(3)
    with col1:
        sel_v = v_map[st.selectbox("Chọn xe *", list(v_map.keys()))]
    with col2:
        driver_default = json.loads(sel_v.get("customFields") or "{}").get("cf_driver", "")
        driver_opts = get_catalog_options("Tài xế")
        if driver_opts:
            opts_with_empty = [""] + driver_opts
            def_idx = opts_with_empty.index(driver_default) if driver_default in opts_with_empty else 0
            driver_name = st.selectbox("Họ và tên lái xe (từ Danh mục)", opts_with_empty, index=def_idx)
        else:
            driver_name = st.text_input("Họ và tên lái xe", value=driver_default)
    with col3:
        odo = st.number_input("Số KM lúc thực hiện *", min_value=0, value=int(float(sel_v.get("currentKm") or 0)))

    c4, c5, c6 = st.columns(3)
    with c4:
        log_date = st.date_input("Ngày thực hiện *", value=date.today())
    with c5:
        log_time = st.text_input("Giờ thực hiện", value=datetime.now().strftime("%H:%M"))
    with c6:
        garage_opts = get_catalog_options("Gara")
        if garage_opts:
            garage = st.selectbox("Gara / Nơi thực hiện (từ Danh mục)", [""] + garage_opts)
        else:
            garage = st.text_input("Gara / Nơi thực hiện", placeholder="VD: Xưởng nội bộ, Gara ABC...")

    voucher_no_preview = get_next_voucher_no(vouchers, str(log_date))
    st.info(f"🔢 Số hiệu phiếu dự kiến: **{voucher_no_preview}** (tự động tăng XXXX/YYYY)")

    if "draft_items" not in st.session_state:
        st.session_state.draft_items = [{"cat_id": "", "km": 0, "months": 0, "cost": 0}]

    l3_cats = [c for c in categories if int(c.get("level") or 0) == 3]
    cat_opts = {c["name"]: c for c in l3_cats}
    cat_names = list(cat_opts.keys())

    st.markdown("#### Danh sách hạng mục sửa chữa / bảo dưỡng")
    if st.button("➕ Thêm dòng hạng mục"):
        st.session_state.draft_items.append({"cat_id": "", "km": 0, "months": 0, "cost": 0})
        st.rerun()

    collected_items = []
    for i, row in enumerate(st.session_state.draft_items):
        rc1, rc2, rc3, rc4, rc5 = st.columns([4, 2, 1.5, 2, 1])
        with rc1:
            cname = st.selectbox(f"Hạng mục #{i+1}", cat_names, key=f"it_cat_{i}")
            cobj = cat_opts[cname]
        with rc2:
            ikm = st.number_input("ĐM KM", min_value=0, value=int(float(cobj.get("defaultKm") or 0)), key=f"it_km_{i}")
        with rc3:
            im = st.number_input("ĐM Tháng", min_value=0, value=int(float(cobj.get("defaultMonths") or 0)), key=f"it_m_{i}")
        with rc4:
            icost = st.number_input("Chi phí (VNĐ)", min_value=0, value=0, step=50000, key=f"it_cost_{i}")
        with rc5:
            st.write("")
            st.write("")
            if st.button("🗑️", key=f"del_it_{i}") and len(st.session_state.draft_items) > 1:
                st.session_state.draft_items.pop(i)
                st.rerun()

        next_km = odo + ikm if ikm > 0 else odo
        next_date = add_months_iso(str(log_date), im) if im > 0 else ""
        prev = get_latest_log(sel_v["id"], cobj["id"], str(log_date))
        collected_items.append({
            "categoryId": cobj["id"], "categoryName": cobj["name"],
            "intervalKm": ikm, "intervalMonths": im, "cost": icost,
            "nextKm": next_km, "nextDate": next_date, "prevLog": prev,
        })

    total_cost = sum(x["cost"] for x in collected_items)
    plate_clean = safe_plate_text(sel_v["licensePlate"])
    auto_content = (
        f"Bảo dưỡng / sửa chữa xe {plate_clean} tại KM {fmt_num(odo)}"
        + (f" tại {garage}" if garage else "")
        + ": " + ", ".join([f"{x['categoryName']} ({fmt_vnd(x['cost'])})" for x in collected_items])
        + f". Tổng chi phí: {fmt_vnd(total_cost)}."
    )
    st.metric("Tổng chi phí các hạng mục", fmt_vnd(total_cost))
    content = st.text_area("Nội dung (tự sinh, có thể chỉnh sửa)", value=auto_content, height=85)
    notes = st.text_area("Ghi chú kỹ thuật", height=65)

    if st.button("💾 Lưu phiếu & Xem bản in chuẩn Saigontourist", type="primary"):
        v_no = get_next_voucher_no(vouchers, str(log_date))
        v_record = {
            "voucherNo": v_no, "vehicleId": sel_v["id"], "driverName": driver_name,
            "date": str(log_date), "time": log_time, "odometer": odo,
            "garage": garage, "notes": notes, "content": content,
            "totalCost": total_cost,
            "itemsJson": json.dumps(collected_items, ensure_ascii=False),
            "createdBy": USER["email"],
        }
        vouchers.append(v_record)
        for x in collected_items:
            logs.append({
                "id": "l_" + uuid.uuid4().hex[:8],
                "voucherNo": v_no, "vehicleId": sel_v["id"], "categoryId": x["categoryId"],
                "date": str(log_date), "odometer": odo,
                "intervalKm": x["intervalKm"], "intervalMonths": x["intervalMonths"],
                "nextKm": x["nextKm"], "nextDate": x["nextDate"],
                "cost": x["cost"], "garage": garage, "notes": notes,
                "createdBy": USER["email"],
            })
        if odo > int(float(sel_v.get("currentKm") or 0)):
            sel_v["currentKm"] = odo
            save_table("vehicles", vehicles)
        save_table("vouchers", vouchers)
        save_table("logs", logs)
        st.success(f"✅ Đã lưu phiếu yêu cầu số **{v_no}**!")
        components.html(render_voucher_print_html(v_record, sel_v, collected_items), height=760, scrolling=True)

# ---------- 6.5 LỊCH SỬ & IN PHIẾU ----------
elif choice == "📋 Lịch sử & In phiếu":
    st.title("📋 Lịch sử bảo dưỡng & In lại Phiếu Yêu Cầu")
    if vouchers:
        st.subheader("🧾 Danh sách Phiếu Yêu Cầu đã lập")
        sel_vno = st.selectbox("Chọn số phiếu để xem / in lại", [v["voucherNo"] for v in reversed(vouchers)])
        if sel_vno:
            vc = next(v for v in vouchers if v["voucherNo"] == sel_vno)
            veh = get_vehicle(vc["vehicleId"]) or {}
            its = json.loads(vc.get("itemsJson") or "[]")
            with st.expander(f"Xem trước bản in Phiếu {sel_vno}", expanded=True):
                components.html(render_voucher_print_html(vc, veh, its), height=720, scrolling=True)

    st.subheader("📄 Toàn bộ lịch sử chi tiết")
    if logs:
        df_l = pd.DataFrame([{
            "Số phiếu": l.get("voucherNo", "-"),
            "Biển số": safe_plate_text((get_vehicle(l["vehicleId"]) or {}).get("licensePlate", "-")),
            "Ngày": fmt_date_vn(l.get("date")),
            "Hạng mục": get_cat_name(l.get("categoryId")),
            "KM lúc làm": fmt_num(l.get("odometer")),
            "Chi phí": fmt_vnd(l.get("cost")),
            "Gara": l.get("garage", ""),
            "Người tạo": l.get("createdBy", ""),
        } for l in reversed(logs)])
        st.dataframe(df_l, use_container_width=True, hide_index=True)

# ---------- 6.6 CÀI ĐẶT & IMPORT / EXPORT ----------
elif choice == "⚙️ Cài đặt & Import/Export":
    st.title("⚙️ Cài đặt trường mở rộng, Cây phụ tùng & Excel")
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("Trường thông tin xe tùy chỉnh")
        if USER["can_edit"]:
            with st.form("add_cf"):
                cf_label = st.text_input("Tên chỉ số mới (VD: Hạn phù hiệu)")
                cf_type = st.selectbox("Kiểu dữ liệu", ["text", "date", "number"])
                if st.form_submit_button("Thêm trường") and cf_label:
                    custom_fields.append({"id": "cf_" + uuid.uuid4().hex[:6], "label": cf_label, "type": cf_type})
                    save_table("custom_fields", custom_fields)
                    st.success(f"Đã thêm trường '{cf_label}'!")
                    st.rerun()
        st.dataframe(pd.DataFrame(custom_fields), use_container_width=True, hide_index=True)

    with col2:
        st.subheader("Thêm hạng mục phụ tùng mới (3 cấp)")
        if USER["can_edit"]:
            lvl = st.selectbox("Cấp hạng mục muốn thêm", [3, 2, 1], format_func=lambda x: {1: "Hạng mục cha (Cấp 1)", 2: "Hạng mục con (Cấp 2)", 3: "Hạng mục chi tiết (Cấp 3)"}[x])
            parent_id = ""
            if lvl in (2, 3):
                l1s = [c for c in categories if int(c.get("level") or 0) == 1]
                p1 = st.selectbox("Chọn Hạng mục cha (Cấp 1)", l1s, format_func=lambda x: x["name"])
                parent_id = p1["id"]
                if lvl == 3:
                    l2s = [c for c in categories if str(c.get("parentId")) == str(p1["id"])]
                    if l2s:
                        p2 = st.selectbox("Chọn Hạng mục con (Cấp 2)", l2s, format_func=lambda x: x["name"])
                        parent_id = p2["id"]
                    else:
                        st.warning("Nhóm cha này chưa có hạng mục con. Hãy thêm cấp 2 trước.")
                        parent_id = ""
            new_cname = st.text_input("Tên hạng mục mới")
            is_adhoc = st.checkbox("Sửa chữa / bảo dưỡng phát sinh (không theo định mức)") if lvl == 3 else False
            ckm = st.number_input("Định mức KM", min_value=0, value=0, disabled=is_adhoc) if lvl == 3 else 0
            cm = st.number_input("Định mức Tháng", min_value=0, value=0, disabled=is_adhoc) if lvl == 3 else 0
            if st.button("Lưu hạng mục", type="primary") and new_cname and (lvl == 1 or parent_id):
                categories.append({
                    "id": "cat_" + uuid.uuid4().hex[:6], "parentId": parent_id, "level": lvl,
                    "name": new_cname, "defaultKm": 0 if is_adhoc else ckm,
                    "defaultMonths": 0 if is_adhoc else cm, "isAdHoc": "TRUE" if is_adhoc else "FALSE",
                })
                save_table("categories", categories)
                st.success(f"Đã thêm '{new_cname}'!")
                st.rerun()

    st.divider()
    st.subheader("📥 Tải file mẫu Excel (.xlsx) & Import đồng bộ đủ chỉ số xe")
    sample_row = {
        "BienSo": "51A-888.99", "LoaiXe": "4 chỗ", "DongXe": "Mazda 3", "SoKM": 12000,
        "SoKhung": "RL0MZ123456", "SoMay": "SKY-9988", "NgayMua": "2024-01-10",
        "NgayThanhLy": "", "DinhMucNhienLieu": "7.5L/100km", "TrangThai": "Đang hoạt động",
        **{cf["label"]: "" for cf in custom_fields},
    }
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_sample = pd.DataFrame([sample_row])
        df_sample["BienSo"] = df_sample["BienSo"].astype(str)
        df_sample.to_excel(writer, sheet_name="DanhSachXe", index=False)
        ws_xl = writer.sheets["DanhSachXe"]
        for cell in ws_xl["A"]:
            cell.number_format = "@"
    st.download_button(
        label="⬇️ Tải file mẫu Excel (.xlsx)",
        data=buf.getvalue(),
        file_name="AutoCare_Fleet_Mau_Import.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    if USER["can_create"]:
        uploaded_xlsx = st.file_uploader("📤 Import file Excel đã điền (sheet DanhSachXe)", type=["xlsx", "xls"])
        if uploaded_xlsx and st.button("Xác nhận Import dữ liệu", type="primary"):
            try:
                df_imp = pd.read_excel(uploaded_xlsx, sheet_name="DanhSachXe", dtype=str).fillna("")
                added = 0
                added_cats = 0
                existing_cat_keys = {
                    (str(c.get("group", "")).strip().lower(), str(c.get("name", "")).strip().lower())
                    for c in catalogs
                }
                for _, r in df_imp.iterrows():
                    plate = safe_plate_text(r.get("BienSo", "")).upper()
                    if not plate or any(safe_plate_text(v.get("licensePlate", "")).upper() == plate for v in vehicles):
                        continue
                    cf_map = {}
                    for cf in custom_fields:
                        lbl = cf["label"]
                        if lbl in df_imp.columns:
                            val = str(r.get(lbl, "")).strip()
                            cf_map[cf["id"]] = val
                            cat_key = (lbl.strip().lower(), val.lower())
                            if val and val.lower() != "nan" and cat_key not in existing_cat_keys:
                                catalogs.append({
                                    "id": "cat_" + uuid.uuid4().hex[:6],
                                    "group": lbl.strip(),
                                    "code": "",
                                    "name": val,
                                    "note": "Tự đồng bộ từ Import Excel",
                                })
                                existing_cat_keys.add(cat_key)
                                added_cats += 1
                    km_raw = str(r.get("SoKM", "0")).replace(",", "").strip()
                    vehicles.append({
                        "id": "v_" + uuid.uuid4().hex[:8],
                        "licensePlate": plate,
                        "type": str(r.get("LoaiXe", "7 chỗ")).strip(),
                        "brandModel": str(r.get("DongXe", "")).strip(),
                        "vin": str(r.get("SoKhung", "")).strip().upper(),
                        "engineNo": str(r.get("SoMay", "")).strip().upper(),
                        "currentKm": int(float(km_raw)) if km_raw else 0,
                        "purchaseDate": str(r.get("NgayMua", "")).strip()[:10],
                        "disposalDate": str(r.get("NgayThanhLy", "")).strip()[:10],
                        "inspectionDue": str(r.get("HanDangKiem", "")).strip()[:10],
                        "fuelNorm": str(r.get("DinhMucNhienLieu", "")).strip(),
                        "status": str(r.get("TrangThai", "Đang hoạt động")).strip() or "Đang hoạt động",
                        "customFields": json.dumps(cf_map, ensure_ascii=False),
                    })
                    added += 1
                save_table("vehicles", vehicles)
                if added_cats > 0:
                    save_table("catalogs", catalogs)
                st.success(f"✅ Đã import thành công {added} xe mới và tự động bổ sung {added_cats} mục mới vào tab Danh mục!")
                st.rerun()
            except Exception as e:
                st.error(f"Lỗi đọc file Excel: {e}")

# ---------- 6.6B DANH MỤC (TÀI XẾ, GARA & CÁC DANH MỤC TÙY CHỈNH) ----------
elif choice == "📚 Danh mục":
    st.title("📚 Quản lý Danh mục dùng chung")
    st.caption("Quản lý Danh mục tài xế, Gara và các danh mục khác tương ứng với các chỉ số của xe.")

    existing_groups = list(dict.fromkeys(
        ["Tài xế", "Gara"]
        + [str(x.get("group", "")).strip() for x in catalogs if x.get("group")]
        + [cf["label"] for cf in custom_fields]
    ))
    sel_group = st.selectbox("Chọn nhóm danh mục", existing_groups, key="cat_group_select")

    filtered_cats = [x for x in catalogs if str(x.get("group", "")).strip().lower() == sel_group.strip().lower()]
    if filtered_cats:
        st.dataframe(
            pd.DataFrame([{
                "Tên / Giá trị": x.get("name", ""),
                "Ghi chú": x.get("note", ""),
            } for x in filtered_cats]),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info(f"Chưa có dữ liệu nào trong danh mục **{sel_group}**.")

    if USER["can_create"] or USER["can_edit"]:
        col_c1, col_c2 = st.columns(2)
        with col_c1:
            with st.expander(f"➕ Thêm mục mới vào '{sel_group}'", expanded=True):
                with st.form("add_catalog_item_form", clear_on_submit=True):
                    c_name = st.text_input("Tên / Giá trị *")
                    c_note = st.text_input("Ghi chú (SĐT, Hạng bằng, địa chỉ gara...)")
                    if st.form_submit_button("Lưu vào danh mục", type="primary") and c_name.strip():
                        catalogs.append({
                            "id": "cat_" + uuid.uuid4().hex[:6],
                            "group": sel_group,
                            "code": "",
                            "name": c_name.strip(),
                            "note": c_note.strip(),
                        })
                        save_table("catalogs", catalogs)
                        st.success(f"Đã thêm '{c_name.strip()}' vào danh mục {sel_group}!")
                        st.rerun()
        with col_c2:
            with st.expander("🗂️ Tạo nhóm danh mục mới", expanded=False):
                with st.form("add_new_catalog_group_form", clear_on_submit=True):
                    new_grp = st.text_input("Tên nhóm danh mục mới (VD: Đơn vị quản lý, Loại nhiên liệu...)")
                    first_val = st.text_input("Giá trị đầu tiên *")
                    if st.form_submit_button("Tạo nhóm mới") and new_grp.strip() and first_val.strip():
                        catalogs.append({
                            "id": "cat_" + uuid.uuid4().hex[:6],
                            "group": new_grp.strip(),
                            "code": "",
                            "name": first_val.strip(),
                            "note": "",
                        })
                        save_table("catalogs", catalogs)
                        st.success(f"Đã tạo nhóm danh mục '{new_grp.strip()}'!")
                        st.rerun()

        st.divider()
        d1, d2 = st.columns(2)
        with d1:
            if filtered_cats:
                with st.expander(f"🗑️ Xóa mục thuộc '{sel_group}'", expanded=False):
                    del_item_map = {f"{x.get('name', '')} [{x.get('id', '')}]": x for x in filtered_cats}
                    sel_del_item = st.selectbox("Chọn mục cần xóa", list(del_item_map.keys()), key="del_cat_item_sel")
                    if st.button("Xóa mục đã chọn", key="btn_del_cat_item"):
                        target_id = str(del_item_map[sel_del_item].get("id", ""))
                        new_catalogs = [x for x in catalogs if str(x.get("id", "")) != target_id]
                        save_table("catalogs", new_catalogs)
                        st.success(f"Đã xóa mục khỏi danh mục {sel_group}!")
                        st.rerun()
        with d2:
            with st.expander(f"⚠️ Xóa cả nhóm danh mục '{sel_group}'", expanded=False):
                st.caption("Khi xóa nhóm này, toàn bộ mục bên trong VÀ **chỉ số tương ứng bên tab Đội xe** sẽ bị xóa đồng bộ.")
                if st.button(f"Xóa nhóm '{sel_group}'", type="primary", key="btn_del_cat_grp"):
                    grp_low = sel_group.strip().lower()
                    new_catalogs = [x for x in catalogs if str(x.get("group", "")).strip().lower() != grp_low]
                    save_table("catalogs", new_catalogs)
                    new_cfs = [
                        cf for cf in custom_fields
                        if str(cf.get("label", "")).strip().lower() != grp_low
                        and grp_low not in str(cf.get("label", "")).strip().lower()
                    ]
                    if len(new_cfs) != len(custom_fields):
                        save_table("custom_fields", new_cfs)
                    st.success(f"Đã xóa nhóm danh mục '{sel_group}' và đồng bộ các chỉ số liên quan!")
                    st.rerun()
    else:
        st.caption("🔒 Bạn chỉ có quyền xem danh mục.")

# ---------- 6.7 QUẢN LÝ TÀI KHOẢN & PHÂN QUYỀN ----------
elif choice == "👥 Quản lý tài khoản & Phân quyền":
    st.title("👥 Quản lý tài khoản & Phân quyền")
    if not USER["can_admin"]:
        st.error("🔒 Chỉ tài khoản Admin mới có quyền truy cập mục này.")
        st.stop()

    if users_list:
        df_u = pd.DataFrame([{
            "Email": u.get("email", ""),
            "Họ tên": u.get("name", ""),
            "Vai trò": u.get("role", ""),
            "Xem": "✅" if to_bool(u.get("can_view")) else "❌",
            "Tạo": "✅" if to_bool(u.get("can_create")) else "❌",
            "Sửa": "✅" if to_bool(u.get("can_edit")) else "❌",
            "Admin": "✅" if to_bool(u.get("can_admin")) else "❌",
            "Hoạt động": "🟢" if to_bool(u.get("active", "TRUE")) else "🔴",
        } for u in users_list])
        st.dataframe(df_u, use_container_width=True, hide_index=True)

    c_u1, c_u2 = st.columns(2)
    with c_u1:
        with st.expander("➕ Thêm tài khoản mới", expanded=True):
            with st.form("add_user_form"):
                u_email = st.text_input("Email đăng nhập *").strip().lower()
                u_name = st.text_input("Họ và tên *").strip()
                u_pw = st.text_input("Mật khẩu khởi tạo *", type="password")
                u_role = st.selectbox("Vai trò", ["Kỹ thuật", "Lái xe", "Chỉ xem", "Admin"])
                p_view = st.checkbox("Quyền Xem", value=True)
                p_create = st.checkbox("Quyền Tạo mới", value=True)
                p_edit = st.checkbox("Quyền Điều chỉnh", value=(u_role in ("Kỹ thuật", "Admin")))
                p_admin = st.checkbox("Quyền Admin (Quản trị tài khoản)", value=(u_role == "Admin"))
                if st.form_submit_button("Tạo tài khoản", type="primary"):
                    if not u_email or not u_name or not u_pw:
                        st.error("Vui lòng nhập đầy đủ Email, Họ tên và Mật khẩu.")
                    elif any(str(x.get("email", "")).strip().lower() == u_email for x in users_list):
                        st.error("Email này đã tồn tại!")
                    else:
                        users_list.append({
                            "email": u_email,
                            "name": u_name,
                            "password_hash": hash_pw(u_pw),
                            "role": u_role,
                            "can_view": "TRUE" if p_view else "FALSE",
                            "can_create": "TRUE" if p_create else "FALSE",
                            "can_edit": "TRUE" if p_edit else "FALSE",
                            "can_admin": "TRUE" if p_admin else "FALSE",
                            "active": "TRUE",
                        })
                        save_table("users", users_list)
                        st.success(f"Đã tạo tài khoản {u_email}!")
                        st.rerun()

    with c_u2:
        if users_list:
            with st.expander("✏️ Cập nhật quyền / Khóa tài khoản", expanded=False):
                sel_u_email = st.selectbox("Chọn tài khoản", [u.get("email", "") for u in users_list], key="edit_u_sel")
                u_obj = next(u for u in users_list if u.get("email", "") == sel_u_email)
                ed_view = st.checkbox("Xem", value=to_bool(u_obj.get("can_view")), key="ed_view")
                ed_create = st.checkbox("Tạo", value=to_bool(u_obj.get("can_create")), key="ed_create")
                ed_edit = st.checkbox("Sửa", value=to_bool(u_obj.get("can_edit")), key="ed_edit")
                ed_admin = st.checkbox("Admin", value=to_bool(u_obj.get("can_admin")), key="ed_admin")
                ed_active = st.checkbox("Đang hoạt động (bỏ tích để khóa)", value=to_bool(u_obj.get("active", "TRUE")), key="ed_active")
                col_btn1, col_btn2 = st.columns(2)
                with col_btn1:
                    if st.button("💾 Lưu phân quyền", type="primary"):
                        u_obj["can_view"] = "TRUE" if ed_view else "FALSE"
                        u_obj["can_create"] = "TRUE" if ed_create else "FALSE"
                        u_obj["can_edit"] = "TRUE" if ed_edit else "FALSE"
                        u_obj["can_admin"] = "TRUE" if ed_admin else "FALSE"
                        u_obj["active"] = "TRUE" if ed_active else "FALSE"
                        save_table("users", users_list)
                        st.success(f"Đã cập nhật phân quyền cho {sel_u_email}!")
                        st.rerun()
                with col_btn2:
                    if sel_u_email != USER["email"] and st.button("🗑️ Xóa tài khoản"):
                        users_list = [u for u in users_list if u.get("email", "") != sel_u_email]
                        save_table("users", users_list)
                        st.success(f"Đã xóa tài khoản {sel_u_email}!")
                        st.rerun()
