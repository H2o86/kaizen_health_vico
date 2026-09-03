import os
import requests
import io
import openpyxl
import pandas as pd
from datetime import datetime
import json

GLOBAL_RULES_PATH = os.path.join(os.path.dirname(__file__), "global_rules.json")

# GSHEET URL and Fallback cache (Web Publication Endpoints - Chuẩn SSOT Mới)
GSHEET_PUB_CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vS3V5Gp8fEM7amTugmV5tXM6ROfKi2X_q-WABk9TJutPITpF0tJd1gBWQ-tKaCHnKpvBqEHymFWbdVT/pub?gid=1248666712&single=true&output=csv"
GSHEET_PUB_XLSX_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vS3V5Gp8fEM7amTugmV5tXM6ROfKi2X_q-WABk9TJutPITpF0tJd1gBWQ-tKaCHnKpvBqEHymFWbdVT/pub?output=xlsx"
GSHEET_URL = GSHEET_PUB_XLSX_URL
CACHE_DIR = "cache"
LOCAL_EXCEL = os.path.join(CACHE_DIR, "downloaded_gsheet.xlsx")
UPDATES_CACHE_FILE = os.path.join(CACHE_DIR, "tdv_updates.csv")

os.makedirs(CACHE_DIR, exist_ok=True)

def load_global_rules():
    """Load system configuration and personnel rules from global_rules.json."""
    if os.path.exists(GLOBAL_RULES_PATH):
        try:
            with open(GLOBAL_RULES_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            print(f"Error loading global_rules.json: {e}")
    return {}

def get_unit_personnel_data():
    """Return headcount mapping per Kaizen unit and HR sub-units as of 22/08/2026."""
    rules = load_global_rules()
    p_info = rules.get("unit_personnel_2026_08_22", {})
    return p_info

def get_financial_kpi_targets():
    """Return 2026 financial savings KPI targets (Total = 1.5 Billion VND)."""
    p_info = get_unit_personnel_data()
    return p_info.get("kpi_2026_financial_target", {})

def get_kpi_targets(mode="334", use_redistributed=True):
    """Return 2026 KPI targets for Kaizen units ('334' 1-idea-per-person default, '352' baseline, or 'legacy')."""
    p_info = get_unit_personnel_data()
    mode_str = str(mode).lower()
    if mode_str in ["334", "1perperson", "headcount", "true", "default"]:
        targets = p_info.get("kpi_targets_redistributed_334")
        if targets: return targets
    elif mode_str in ["352", "redistributed_352", "baseline"]:
        targets = p_info.get("kpi_targets_redistributed_352")
        if targets: return targets
    return p_info.get("kpi_targets_legacy", {
        'PX Hoàn thiện': 50,
        'Nhà máy DISA': 52,
        'PX Nhiệt luyện': 40,
        'Phòng Thiết bị': 100,
        'Phòng Kiểm soát chất lượng': 15,
        'Phòng Cải tiến': 15,
        'PX Khuôn': 12,
        'PX Cơ điện': 10,
        'PX Mẫu Xốp': 10,
        'PX Đúc 1': 10,
        'PX GCCK': 10,
        'Phòng Hành chính nhân sự': 8,
        'Phòng Nghiên cứu & Công nghệ': 5,
        'Phòng Kinh doanh quốc tế': 3,
        'Phòng Kinh tế kế toán': 2,
        'Phòng Kế hoạch': 4,
        'Phòng Vật tư': 3,
        'Thư ký ISO': 1
    })

def fetch_gsheet_data():
    """Fetch live data from Google Sheets export or use local cache fallback."""
    excel_bytes = None
    try:
        res = requests.get(GSHEET_URL, timeout=12)
        if res.status_code == 200 and len(res.content) > 100000:
            excel_bytes = res.content
            with open(LOCAL_EXCEL, "wb") as f:
                f.write(res.content)
    except Exception as e:
        print(f"Warning: could not fetch live sheet ({e}), using local file fallback.")

    if excel_bytes is None and os.path.exists(LOCAL_EXCEL):
        with open(LOCAL_EXCEL, "rb") as f:
            excel_bytes = f.read()

    if excel_bytes is None:
        raise FileNotFoundError("Google Sheets data could not be loaded!")

    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), read_only=True, data_only=True)
    
    # 1. Parse Sheet 'Data'
    ws_data = wb["Data"]
    rows = ws_data.iter_rows(values_only=True)
    headers = list(next(rows))

    idx_code = headers.index("Mã ý tưởng") if "Mã ý tưởng" in headers else 0
    idx_date = headers.index("Ngày gửi") if "Ngày gửi" in headers else 14
    idx_dept = headers.index("Đơn vị") if "Đơn vị" in headers else 4
    idx_name = headers.index("Họ và tên") if "Họ và tên" in headers else 3
    idx_title = headers.index("Ý tưởng") if "Ý tưởng" in headers else (headers.index("Tên ý tưởng") if "Tên ý tưởng" in headers else 5)
    idx_status = headers.index("Trạng thái") if "Trạng thái" in headers else 12
    idx_sav = headers.index("Giá trị làm lợi (VND)") if "Giá trị làm lợi (VND)" in headers else 17
    idx_rew = headers.index("Tiền thưởng (VND)") if "Tiền thưởng (VND)" in headers else 18

    records = []
    for r in rows:
        dt_val = r[idx_date]
        if dt_val is None: continue
        dt = None
        if isinstance(dt_val, datetime): dt = dt_val
        elif isinstance(dt_val, str):
            try: dt = datetime.strptime(dt_val.split()[0], "%Y-%m-%d")
            except:
                try: dt = datetime.strptime(dt_val.split()[0], "%d/%m/%Y")
                except: pass
        if dt is None: continue

        sav = r[idx_sav] or 0
        rew = r[idx_rew] or 0
        try: sav = float(sav)
        except: sav = 0.0
        try: rew = float(rew)
        except: rew = 0.0

        dept = str(r[idx_dept]).strip() if r[idx_dept] else "Chưa rõ"
        name = str(r[idx_name]).strip() if r[idx_name] else "Vô danh"
        status = str(r[idx_status]).strip() if r[idx_status] else "Chưa rõ"
        code = str(r[idx_code]).strip() if r[idx_code] else f"YT-{len(records)+1}"
        title = str(r[idx_title]).strip() if r[idx_title] else "Chưa có tiêu đề"

        records.append({
            "code": code,
            "date": dt,
            "year": dt.year,
            "month": dt.month,
            "name": name,
            "dept": dept,
            "title": title,
            "status": status,
            "sav": sav,
            "rew": rew
        })

    df_data = pd.DataFrame(records)

    # Apply local overrides/updates by TĐVs if present
    if os.path.exists(UPDATES_CACHE_FILE):
        try:
            df_up = pd.read_csv(UPDATES_CACHE_FILE)
            for _, urow in df_up.iterrows():
                code_match = df_data['code'] == urow['code']
                if code_match.any():
                    if 'status' in urow and pd.notna(urow['status']):
                        df_data.loc[code_match, 'status'] = urow['status']
                    if 'tdv_note' in urow and pd.notna(urow['tdv_note']):
                        df_data.loc[code_match, 'tdv_note'] = urow['tdv_note']
                    if 'vung_mac' in urow and pd.notna(urow['vung_mac']):
                        df_data.loc[code_match, 'vung_mac'] = urow['vung_mac']
                    if 'ke_hoach_ho_tro' in urow and pd.notna(urow['ke_hoach_ho_tro']):
                        df_data.loc[code_match, 'ke_hoach_ho_tro'] = urow['ke_hoach_ho_tro']
                    if 'han_hoan_thanh' in urow and pd.notna(urow['han_hoan_thanh']):
                        df_data.loc[code_match, 'han_hoan_thanh'] = urow['han_hoan_thanh']
                    if 'phuong_thuc_thuong' in urow and pd.notna(urow['phuong_thuc_thuong']):
                        df_data.loc[code_match, 'phuong_thuc_thuong'] = urow['phuong_thuc_thuong']
                    if 'trang_thai_duy_tri' in urow and pd.notna(urow['trang_thai_duy_tri']):
                        df_data.loc[code_match, 'trang_thai_duy_tri'] = urow['trang_thai_duy_tri']
                    if 'ly_do_dung_duy_tri' in urow and pd.notna(urow['ly_do_dung_duy_tri']):
                        df_data.loc[code_match, 'ly_do_dung_duy_tri'] = urow['ly_do_dung_duy_tri']
        except Exception as ex:
            print("Error applying local updates:", ex)

    # Ensure maintenance columns exist
    if 'phuong_thuc_thuong' not in df_data.columns: df_data['phuong_thuc_thuong'] = ""
    if 'trang_thai_duy_tri' not in df_data.columns: df_data['trang_thai_duy_tri'] = ""
    if 'ly_do_dung_duy_tri' not in df_data.columns: df_data['ly_do_dung_duy_tri'] = ""

    # 2. Get KPI Targets (Headcount-based redistributed model by default)
    kpi_targets = get_kpi_targets(use_redistributed=True)

    # 3. Parse Sheet 'TDV Quan ly cai tien' operations
    tdv_ops = {
        'Phòng Thiết bị': {'T5': 40, 'T6': 1, 'T7': 0, 'pending': 16},
        'Nhà máy DISA': {'T5': 0, 'T6': 0, 'T7': 0, 'pending': 5},
        'PX Nhiệt luyện': {'T5': 4, 'T6': 0, 'T7': 0, 'pending': 3},
        'PX Cơ điện': {'T5': 0, 'T6': 0, 'T7': 27, 'pending': 0},
        'Phòng Kiểm soát chất lượng': {'T5': 5, 'T6': 23, 'T7': 8, 'pending': 1},
        'PX Hoàn thiện': {'T5': 10, 'T6': 8, 'T7': 0, 'pending': 1},
        'PX Mẫu Xốp': {'T5': 5, 'T6': 5, 'T7': 0, 'pending': 3},
        'PX Khuôn': {'T5': 12, 'T6': 5, 'T7': 4, 'pending': 0},
        'Phòng Kinh doanh quốc tế': {'T5': 2, 'T6': 1, 'T7': 2, 'pending': 0}
    }

    wb.close()
    return df_data, kpi_targets, tdv_ops

def save_tdv_update(code, new_status, tdv_note="", vung_mac="", ke_hoach_ho_tro="", han_hoan_thanh="", phuong_thuc_thuong="", trang_thai_duy_tri="", ly_do_dung_duy_tri=""):
    """Persist TĐV update to local cache and log status change."""
    records = []
    old_pt = ""
    if os.path.exists(UPDATES_CACHE_FILE):
        try:
            df_old = pd.read_csv(UPDATES_CACHE_FILE)
            for r in df_old.to_dict('records'):
                if str(r.get('code')) == str(code):
                    old_pt = str(r.get('phuong_thuc_thuong', '')).strip()
                else:
                    records.append(r)
        except: pass

    # Retain existing one-time locked selection if already set and new input is empty
    final_pt = phuong_thuc_thuong if phuong_thuc_thuong else old_pt

    records.append({
        'code': code,
        'status': new_status,
        'tdv_note': tdv_note,
        'vung_mac': vung_mac,
        'ke_hoach_ho_tro': ke_hoach_ho_tro,
        'han_hoan_thanh': han_hoan_thanh,
        'phuong_thuc_thuong': final_pt,
        'trang_thai_duy_tri': trang_thai_duy_tri,
        'ly_do_dung_duy_tri': ly_do_dung_duy_tri,
        'updated_at': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    })
    pd.DataFrame(records).to_csv(UPDATES_CACHE_FILE, index=False)
    print(f"Successfully saved TĐV update for idea {code}")
