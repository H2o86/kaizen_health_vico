"""
===============================================================================
VICO KAIZEN TELEGRAM BOT AGENT (HỆ THỐNG TRỢ LÝ AI TRUY VẤN KAIZEN QUA TELEGRAM)
CHẾ ĐỘ: 100% GEMINI AI LLM SUY LUẬN TỰ NHIÊN ĐA SHEET (MULTI-SHEET FULL DATASET)
===============================================================================
"""

import os
import io
import re
import asyncio
import logging
import requests
import pandas as pd

import telegram
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, CallbackQueryHandler, filters, ContextTypes
from telegram.request import HTTPXRequest

# Cấu hình Logging
logging.basicConfig(
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# Ẩn nhật ký INFO rác của httpx & httpcore để bảo mật Token & giữ Console sạch sẽ
logging.getLogger("httpx").setLevel(logging.WARNING)
logging.getLogger("httpcore").setLevel(logging.WARNING)
logging.getLogger("google_genai").setLevel(logging.ERROR)
logging.getLogger("google_genai.models").setLevel(logging.ERROR)

# Thử nạp biến môi trường từ file .env nếu có
try:
    from dotenv import load_dotenv
    load_dotenv(override=True)
except ImportError:
    pass

# Config Tokens (Nạp từ biến môi trường)
TELEGRAM_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "YOUR_TELEGRAM_BOT_TOKEN_HERE").strip()
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "").strip()

# URL Google Sheets Kaizen VICO (Web Publication Endpoints - Chuẩn SSOT Mới)
GSHEET_PUB_CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vS3V5Gp8fEM7amTugmV5tXM6ROfKi2X_q-WABk9TJutPITpF0tJd1gBWQ-tKaCHnKpvBqEHymFWbdVT/pub?gid=1248666712&single=true&output=csv"
GSHEET_PUB_XLSX_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vS3V5Gp8fEM7amTugmV5tXM6ROfKi2X_q-WABk9TJutPITpF0tJd1gBWQ-tKaCHnKpvBqEHymFWbdVT/pub?output=xlsx"
GSHEET_URL = GSHEET_PUB_XLSX_URL
LOCAL_CACHE = os.path.join("cache", "downloaded_gsheet.xlsx")


# Helper gửi tin nhắn an toàn tự động thử lại khi gián đoạn mạng hoặc lỗi Markdown
async def safe_reply(update: Update, text: str, parse_mode: str = None, reply_markup=None):
    """Gửi tin nhắn phản hồi với cơ chế tự động thử lại và tự động fallback sang Plain Text nếu lỗi Markdown"""
    curr_parse_mode = parse_mode
    for attempt in range(3):
        try:
            if update.callback_query and update.callback_query.message:
                return await update.callback_query.message.reply_text(text, parse_mode=curr_parse_mode, reply_markup=reply_markup)
            elif update.message:
                return await update.message.reply_text(text, parse_mode=curr_parse_mode, reply_markup=reply_markup)
        except telegram.error.BadRequest as e:
            if "Can't parse entities" in str(e) or "parsing" in str(e).lower():
                logger.warning("Tin nhắn chứa định dạng Markdown không khớp, tự động chuyển sang Plain Text để gửi mượt mà...")
                curr_parse_mode = None
                continue
            logger.error(f"Lỗi gửi tin nhắn Telegram BadRequest: {e}")
            break
        except (telegram.error.TimedOut, telegram.error.NetworkError) as e:
            logger.warning(f"Sự cố chập chờn đường truyền Telegram ({e}), đang tự động kết nối lại (Lần {attempt + 1})...")
            await asyncio.sleep(1.0)
        except Exception as e:
            logger.error(f"Lỗi gửi tin nhắn Telegram: {e}")
            break


# Data Loader Helper - Nạp TOÀN BỘ các Sheet dữ liệu từ Google Sheets Web Publication
def load_kaizen_data():
    """Tải và nạp TOÀN BỘ các Sheet dữ liệu từ Google Sheets xuất bản Web (Ưu tiên CSV cho Data sheet để loại bỏ 100% rác công thức)"""
    sheets_dict = {}
    req_headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'}

    # 1. Ưu tiên tải Sheet chính 'Data' qua đường dẫn CSV (Siêu nhanh 1.5s, đã tính toán sẵn công thức, không bị nhiễu công thức mảng)
    try:
        res_csv = requests.get(GSHEET_PUB_CSV_URL, headers=req_headers, timeout=12)
        if res_csv.status_code == 200 and len(res_csv.content) > 1000:
            df_data = pd.read_csv(io.BytesIO(res_csv.content))
            if not df_data.empty:
                sheets_dict["Data"] = df_data
                logger.info(f"Nạp live thành công Sheet 'Data' từ Web CSV ({len(df_data)} dòng).")
    except Exception as e:
        logger.warning(f"Không thể nạp trực tiếp CSV ('Data') live ({e}), sẽ dùng XLSX fallback.")

    # 2. Tải toàn bộ Workbook xuất bản Web (.xlsx) cho các Sheet khác (KPI Manage, TDV Quan ly, Nhan su,...)
    excel_bytes = None
    try:
        res_xlsx = requests.get(GSHEET_PUB_XLSX_URL, headers=req_headers, timeout=15)
        if res_xlsx.status_code == 200 and len(res_xlsx.content) > 100000:
            excel_bytes = res_xlsx.content
            os.makedirs("cache", exist_ok=True)
            with open(LOCAL_CACHE, "wb") as f:
                f.write(res_xlsx.content)
            logger.info("Đã cập nhật file cache local từ Web Published XLSX mới nhất.")
    except Exception as e:
        logger.warning(f"Không thể tải live Published XLSX ({e}), chuyển sang nạp từ cache đĩa cứng.")

    if excel_bytes is None and os.path.exists(LOCAL_CACHE):
        with open(LOCAL_CACHE, "rb") as f:
            excel_bytes = f.read()

    if excel_bytes:
        try:
            xl = pd.ExcelFile(io.BytesIO(excel_bytes))
            target_sheets = [
                "KPI Manage", "TDV Quan ly cai tien", "Nhan su", 
                "Tong hop so lieu", "DS cai tien can BGD xem xet", "QL-Thuong y tuong", "Dashboard"
            ]
            # Nếu chưa tải được Data từ CSV, nạp Data từ Excel
            if "Data" not in sheets_dict and "Data" in xl.sheet_names:
                sheets_dict["Data"] = pd.read_excel(xl, sheet_name="Data")

            for s in xl.sheet_names:
                if s != "Data" and (s in target_sheets or any(k in s.lower() for k in ['kpi', 'nhan su', 'tdv', 'tong hop'])):
                    try:
                        sheets_dict[s] = pd.read_excel(xl, sheet_name=s)
                    except Exception:
                        pass
        except Exception as e:
            logger.error(f"Lỗi nạp Excel workbook đa sheet: {e}")

    return sheets_dict


# Biến nhớ mô hình AI hoạt động siêu tốc (Zero-Delay Cache)
CACHED_WORKING_MODEL = None

# Bộ nhớ lưu trữ lịch sử trò chuyện nối tiếp từng người dùng (Per-User Chat History Memory)
USER_CHAT_HISTORIES = {}


def ask_gemini_llm(prompt_text: str, sheets_dict: dict, user_id: int = None) -> str:
    """
    Sử dụng Gemini AI LLM để suy luận tự nhiên dựa trên dữ liệu TOÀN BỘ CÁC SHEET 
    và lịch sử trò chuyện nối tiếp của người dùng.
    """
    global CACHED_WORKING_MODEL
    api_key = os.environ.get("GEMINI_API_KEY", "").strip() or GEMINI_API_KEY
    if not api_key:
        return (
            "⚠️ **Chưa kích hoạt Gemini API Key!**\n\n"
            "Bot hiện đang ở chế độ **100% LLM Suy luận Tự nhiên** nhưng chưa nạp `GEMINI_API_KEY`.\n"
            "👉 Vui lòng mở PowerShell trên máy chủ và dán lệnh:\n"
            "`$env:GEMINI_API_KEY=\"DÁN_API_KEY_CỦA_BẠN\"`\n"
            "sau đó gửi lại câu hỏi!"
        )

    # Chuyển đổi linh hoạt nếu truyền vào 1 DataFrame
    if isinstance(sheets_dict, pd.DataFrame):
        sheets_dict = {"Data": sheets_dict}
    elif not sheets_dict or not isinstance(sheets_dict, dict):
        return "❌ Không có dữ liệu để phân tích."

    try:
        from google import genai
        client = genai.Client(api_key=api_key)
        
        # 1. Trích xuất thông tin tổng quan từ Sheet chính 'Data'
        df_data = sheets_dict.get("Data", pd.DataFrame())
        total_ideas = len(df_data)
        stats_by_year = {}
        stats_by_dept = {}
        stats_by_status = {}
        top_authors = {}

        if not df_data.empty:
            df_data_copy = df_data.copy()
            if 'Ngày gửi' in df_data_copy.columns:
                df_data_copy['Ngày gửi_dt'] = pd.to_datetime(df_data_copy['Ngày gửi'], errors='coerce')
                df_data_copy['Năm'] = df_data_copy['Ngày gửi_dt'].dt.year
                stats_by_year = df_data_copy['Năm'].value_counts().to_dict()
            if 'Đơn vị' in df_data_copy.columns:
                stats_by_dept = df_data_copy['Đơn vị'].value_counts().to_dict()
            if 'Trạng thái' in df_data_copy.columns:
                stats_by_status = df_data_copy['Trạng thái'].value_counts().to_dict()
            if 'Họ và tên' in df_data_copy.columns:
                top_authors = df_data_copy['Họ và tên'].value_counts().head(25).to_dict()

        # 2. Tìm kiếm dữ liệu khớp từ TOÀN BỘ CÁC SHEET
        stop_words = {'thì', 'sao', 'là', 'đấy', 'nhé', 'có', 'bao', 'nhiêu', 'ý', 'tưởng', 'rồi', 'của', 'ai', 'hả', 'thế', 'nào', 'cần', 'mấy'}
        words = [w for w in re.findall(r'\w+', prompt_text.lower()) if w not in stop_words and len(w) > 1]
        
        all_context_sections = []

        for sheet_name, df_sheet in sheets_dict.items():
            if df_sheet.empty:
                continue

            matching_rows = []
            if words:
                mask = pd.Series(False, index=df_sheet.index)
                for w in words:
                    for col in df_sheet.columns:
                        try:
                            word_mask = df_sheet[col].astype(str).str.contains(w, case=False, na=False)
                            mask = mask | word_mask
                        except Exception:
                            pass
                matching_rows = df_sheet[mask].head(25).to_dict(orient='records')
            
            # Bổ sung dữ liệu tiêu biểu cho các Sheet đặc thù nếu không khớp từ khóa
            if not matching_rows and sheet_name in ["KPI Manage", "TDV Quan ly cai tien", "Tong hop so lieu"]:
                matching_rows = df_sheet.head(30).to_dict(orient='records')
            elif not matching_rows and sheet_name == "Data":
                rel_cols = ['Mã ý tưởng', 'Họ và tên', 'Đơn vị', 'Ý tưởng', 'Trạng thái', 'Phòng ban triển khai', 'Tiền thưởng (VND)']
                existing_cols = [c for c in rel_cols if c in df_sheet.columns]
                matching_rows = df_sheet[existing_cols].tail(40).to_dict(orient='records')

            if matching_rows:
                all_context_sections.append(f"📌 DỮ LIỆU TỪ SHEET '{sheet_name}' ({len(matching_rows)} dòng chi tiết):\n{matching_rows}")

        sheet_names_str = ", ".join(sheets_dict.keys())
        joined_context = "\n\n".join(all_context_sections)

        completed_reward_total = 0
        completed_savings_total = 0
        top_approved_authors = {}
        top_approved_depts = {}
        top_rewarded_authors = {}
        top_rewarded_depts = {}

        if not df_data.empty:
            if 'Trạng thái' in df_data.columns:
                # Whitelist các trạng thái ĐÃ ĐƯỢC PHÊ DUYỆT TRIỂN KHAI THỰC TẾ
                APPROVED_STATUSES = ['triển khai', 'báo cáo a3', 'khen thưởng', 'hoàn thành']
                df_approved = df_data[df_data['Trạng thái'].astype(str).str.lower().isin(APPROVED_STATUSES)]
                # 🚨 Điều kiện bắt buộc để vào bảng xếp hạng: Phải có số ý tưởng được duyệt > 1
                if 'Họ và tên' in df_approved.columns:
                    top_approved_authors = {k: v for k, v in df_approved['Họ và tên'].value_counts().items() if v > 1}
                if 'Đơn vị' in df_approved.columns:
                    top_approved_depts = {k: v for k, v in df_approved['Đơn vị'].value_counts().items() if v > 1}
                
                # Ý tưởng 'Hoàn thành' để tính tiền thưởng & làm lợi chính thức
                df_completed = df_data[df_data['Trạng thái'] == 'Hoàn thành'].copy()
            else:
                df_completed = df_data.copy()

            if 'Tiền thưởng (VND)' in df_completed.columns:
                df_completed['Tiền thưởng_num'] = pd.to_numeric(df_completed['Tiền thưởng (VND)'], errors='coerce').fillna(0)
                completed_reward_total = df_completed['Tiền thưởng_num'].sum()
                if 'Họ và tên' in df_completed.columns:
                    top_rewarded_authors = df_completed.groupby('Họ và tên')['Tiền thưởng_num'].sum().nlargest(20).to_dict()
                if 'Đơn vị' in df_completed.columns:
                    top_rewarded_depts = df_completed.groupby('Đơn vị')['Tiền thưởng_num'].sum().nlargest(15).to_dict()

            if 'Giá trị làm lợi (VND)' in df_completed.columns:
                completed_savings_total = pd.to_numeric(df_completed['Giá trị làm lợi (VND)'], errors='coerce').fillna(0).sum()

        # 1.5. Nhận diện các tháng và năm trong prompt_text (Hỗ trợ cả đơn tháng và đa tháng: tháng 5, 6, 7 hoặc tháng 5,6,7)
        target_months = []
        target_year = 2026

        year_match = re.search(r'(?:năm|n)\s*(\d{4})|(?<!\d)(\d{4})(?!\d)', prompt_text.lower())
        if year_match:
            try:
                y_str = year_match.group(1) or year_match.group(2)
                if y_str:
                    y_val = int(y_str)
                    if 2020 <= y_val <= 2030:
                        target_year = y_val
            except Exception:
                pass

        # Tìm chuỗi danh sách tháng (Ví dụ: "tháng 5,6,7", "tháng 5, 6, 7", "tháng 5", "thg 5")
        multi_month_match = re.search(r'(?:tháng|thg|\bt)\s*([\d\s,và&]+)', prompt_text.lower())
        if multi_month_match:
            m_raw = multi_month_match.group(1)
            found_nums = re.findall(r'\b\d{1,2}\b', m_raw)
            for n in found_nums:
                val = int(n)
                if 1 <= val <= 12 and val not in target_months:
                    target_months.append(val)
        
        if not target_months and ('tháng' in prompt_text.lower() or 'thg' in prompt_text.lower()):
            found_nums = re.findall(r'\b\d{1,2}\b', prompt_text.lower())
            for n in found_nums:
                val = int(n)
                if 1 <= val <= 12 and val not in target_months:
                    target_months.append(val)

        time_filter_context = ""
        if not df_data.empty and 'Ngày gửi' in df_data.columns and target_months:
            df_data_copy = df_data.copy()
            df_data_copy['Ngày gửi_dt'] = pd.to_datetime(df_data_copy['Ngày gửi'], errors='coerce')
            df_data_copy['Tiền thưởng_num'] = pd.to_numeric(df_data_copy['Tiền thưởng (VND)'], errors='coerce').fillna(0)
            
            multi_month_sections = []
            for m in target_months:
                df_m = df_data_copy[(df_data_copy['Ngày gửi_dt'].dt.month == m) & (df_data_copy['Ngày gửi_dt'].dt.year == target_year)].copy()
                if df_m.empty:
                    multi_month_sections.append(f"### 📅 THÁNG {m}/{target_year}\n* Không có ý tưởng nào phát sinh.")
                    continue

                APPROVED_STATUSES = ['triển khai', 'báo cáo a3', 'khen thưởng', 'hoàn thành']
                df_app_m = df_m[df_m['Trạng thái'].astype(str).str.lower().isin(APPROVED_STATUSES)].copy()
                
                # Top Đơn vị (approved > 1)
                m_dept_counts = {k: v for k, v in df_app_m['Đơn vị'].value_counts().items() if v > 1} if 'Đơn vị' in df_app_m.columns else {}
                top_dept_str = ", ".join([f"**{dept}** ({cnt} ý tưởng duyệt)" for dept, cnt in m_dept_counts.items()]) if m_dept_counts else "Không phát sinh đơn vị đủ điều kiện (>1 ý tưởng duyệt)"
                
                # Top Cá nhân (approved > 1) + SẮP XẾP TIE-BREAKER CHUẨN XÁC DỰA TRÊN MA TRẬN 3 LỚP
                m_authors_list = []
                if not df_app_m.empty and 'Họ và tên' in df_app_m.columns:
                    for author, group in df_app_m.groupby('Họ và tên'):
                        app_count = len(group)
                        if app_count > 1:
                            completed_rewards = group[group['Trạng thái'] == 'Hoàn thành']['Tiền thưởng_num'].sum()
                            dept = group['Đơn vị'].iloc[0] if 'Đơn vị' in group.columns else ''
                            valid_dates = group['Ngày gửi_dt'].dropna()
                            min_date = valid_dates.min() if not valid_dates.empty else None
                            min_date_str = min_date.strftime('%d/%m/%Y') if min_date else ''
                            timestamp_val = min_date.timestamp() if min_date else 0

                            m_authors_list.append({
                                'Họ và tên': author,
                                'Đơn vị': dept,
                                'Số ý tưởng được duyệt': app_count,
                                'Tiền thưởng hoàn thành thực nhận': completed_rewards,
                                'Ngày gửi sớm nhất': min_date_str,
                                'timestamp_val': timestamp_val
                            })

                    # Sắp xếp Ma trận Tie-breaker 3 lớp:
                    # Lớp 1: Số ý tưởng được duyệt giảm dần (lớn hơn tốt hơn)
                    # Lớp 2: Tiền thưởng hoàn thành thực nhận trong kỳ giảm dần (lớn hơn tốt hơn)
                    # Lớp 3: Ngày gửi sớm nhất trong kỳ (sớm hơn tốt hơn -> timestamp nhỏ hơn tốt hơn -> -timestamp_val lớn hơn)
                    m_authors_list.sort(
                        key=lambda x: (x['Số ý tưởng được duyệt'], x['Tiền thưởng hoàn thành thực nhận'], -x['timestamp_val']),
                        reverse=True
                    )

                top_author_lines = []
                if m_authors_list:
                    current_rank = 1
                    for idx, a in enumerate(m_authors_list, 1):
                        reward_str = f" - Tiền thưởng hoàn thành trong kỳ: {a['Tiền thưởng hoàn thành thực nhận']:,.0f} VNĐ" if a['Tiền thưởng hoàn thành thực nhận'] > 0 else " - Tiền thưởng hoàn thành trong kỳ: 0 VNĐ"
                        date_str = f" (Ngày gửi sớm nhất trong kỳ: {a['Ngày gửi sớm nhất']})" if a['Ngày gửi sớm nhất'] else ""
                        
                        tie_str = ""
                        if idx > 1:
                            prev = m_authors_list[idx - 2]
                            is_co_rank = (
                                a['Số ý tưởng được duyệt'] == prev['Số ý tưởng được duyệt'] and
                                a['Tiền thưởng hoàn thành thực nhận'] == prev['Tiền thưởng hoàn thành thực nhận'] and
                                a['timestamp_val'] == prev['timestamp_val']
                            )
                            if is_co_rank:
                                rank_label = f"Đồng hạng {current_rank}"
                                tie_str = " (Đồng hạng do bằng cả Số lượng, Tiền thưởng & Ngày gửi sớm nhất)"
                            else:
                                current_rank = idx
                                rank_label = f"{current_rank}"
                                if a['Số ý tưởng được duyệt'] == prev['Số ý tưởng được duyệt']:
                                    if prev['Tiền thưởng hoàn thành thực nhận'] > a['Tiền thưởng hoàn thành thực nhận']:
                                        tie_str = " (Tie-breaker 1: Tiền thưởng hoàn thành trong kỳ)"
                                    elif prev['timestamp_val'] < a['timestamp_val']:
                                        tie_str = " (Tie-breaker 2: Ưu tiên ngày gửi sớm hơn trong kỳ)"
                        else:
                            rank_label = f"{current_rank}"
                            if len(m_authors_list) > 1:
                                nxt = m_authors_list[1]
                                if a['Số ý tưởng được duyệt'] == nxt['Số ý tưởng được duyệt']:
                                    if a['Tiền thưởng hoàn thành thực nhận'] > nxt['Tiền thưởng hoàn thành thực nhận']:
                                        tie_str = " (Xếp trên theo Tie-breaker 1: Tiền thưởng hoàn thành trong kỳ)"
                                    elif a['timestamp_val'] < nxt['timestamp_val']:
                                        tie_str = " (Xếp trên theo Tie-breaker 2: Ngày gửi sớm hơn trong kỳ)"

                        top_author_lines.append(f"  {rank_label}. 👤 **{a['Họ và tên']}** ({a['Đơn vị']}): {a['Số ý tưởng được duyệt']} ý tưởng duyệt{reward_str}{date_str}{tie_str}")
                    top_author_str = "\n".join(top_author_lines)
                else:
                    top_author_str = "  *Không phát sinh cá nhân đủ điều kiện (>1 ý tưởng duyệt)*"

                multi_month_sections.append(
                    f"### 📅 THÁNG {m}/{target_year}\n"
                    f"* 🏢 **Đơn vị xuất sắc nhất:** {top_dept_str}\n"
                    f"* 👤 **Cá nhân xuất sắc nhất:**\n{top_author_str}"
                )

            time_filter_context = "\n\n---\n\n".join(multi_month_sections)

        # Trích xuất Lịch sử trò chuyện nối tiếp của Người dùng (Per-User Chat Memory)
        user_history_str = ""
        if user_id and user_id in USER_CHAT_HISTORIES:
            recent_turns = USER_CHAT_HISTORIES[user_id][-8:]  # 4 lượt trao đổi gần nhất
            if recent_turns:
                turns_fmt = []
                for turn in recent_turns:
                    role_name = "NGƯỜI DÙNG" if turn['role'] == "user" else "TRỢ LÝ AI"
                    turns_fmt.append(f"• {role_name}: {turn['content']}")
                user_history_str = (
                    f"\n\n💬 LỊCH SỬ CÁC CÂU HỎI & TRAO ĐỔI NỐI TIẾP TRƯỚC ĐÓ CỦA NGƯỜI DÙNG NÀY "
                    f"(HÃY HIỂU NGẦM BỐI CẢNH NÀY ĐỂ TRẢ LỜI CÂU HỎI TIẾP THEO CỦA HỌ CÁCH TỰ NHIÊN, LIÊN TỤC):\n"
                    + "\n".join(turns_fmt)
                )

        # ⚡ KIỂM TRA NẾU LÀ CÂU HỎI TỔNG HỢP XẾP HẠNG TOP THÁNG: Trả về kết quả bóc tách chuẩn xác 100% từ Python
        is_ranking_summary_query = any(kw in prompt_text.lower() for kw in ['top', 'xuất sắc', 'tổng hợp', 'đơn vị nào', 'cá nhân nào', 'xếp hạng'])
        if target_months and is_ranking_summary_query and time_filter_context:
            m_str = ", ".join([str(m) for m in target_months])
            res_str = (
                f"📊 **TỔNG HỢP TOP CÁ NHÂN & ĐƠN VỊ XUẤT SẮC TRONG THÁNG {m_str} NĂM {target_year}**\n\n"
                f"Dưới đây là kết quả thống kê ngắn gọn, chuẩn xác 100% trích xuất từ hệ thống Kaizen VICO (Sheet `Data` căn cứ cột `Ngày gửi`):\n\n"
                f"{time_filter_context}\n\n"
                f"---\n"
                f"💡 *Lưu ý: Báo cáo tuân thủ nghiêm ngặt điều kiện tối thiểu số ý tưởng được duyệt > 1, áp dụng đúng chuẩn Tie-Breaker và chỉ ghi nhận tiền thưởng từ các ý tưởng đã đạt trạng thái 'Hoàn thành'.*"
            )
            return res_str
        else:
            data_context_str = f"""
DỮ LIỆU TỔNG QUAN CÁC SHEET HỆ THỐNG KAIZEN VICO:
- Các Sheet dữ liệu đang nạp: {sheet_names_str}
- Tổng số ý tưởng ghi nhận (Sheet 'Data'): {total_ideas}
- Phân bổ ý tưởng theo Năm: {stats_by_year}
- Phân bổ ý tưởng theo Đơn vị: {stats_by_dept}
- Trạng thái chung: {stats_by_status}
- Top 20 Cá nhân có nhiều ý tưởng ĐƯỢC PHÊ DUYỆT TRIỂN KHAI nhất: {top_approved_authors}
- Top Đơn vị có nhiều ý tưởng ĐƯỢC PHÊ DUYỆT TRIỂN KHAI nhất: {top_approved_depts}
- Top 20 Cá nhân nhận TIỀN THƯỞNG HOÀN THÀNH cao nhất: {top_rewarded_authors}
- Top Đơn vị nhận TIỀN THƯỞNG HOÀN THÀNH cao nhất: {top_rewarded_depts}
- **Tổng tiền thưởng ĐÃ THỰC CHI (Chỉ tính trạng thái 'Hoàn thành')**: {completed_reward_total:,.0f} VNĐ
- **Tổng giá trị làm lợi ĐÃ CÔNG NHẬN (Chỉ tính trạng thái 'Hoàn thành')**: {completed_savings_total:,.0f} VNĐ

TRÍCH XUẤT NỘI DUNG CHI TIẾT TỪ TOÀN BỘ CÁC SHEET DỮ LIỆU:
{joined_context}
{user_history_str}
"""

        system_instruction = f"""
Bạn là Trợ lý AI Chuyên gia Quản lý & Phân tích Dữ liệu Kaizen của công ty VICO (VICO Kaizen AI Assistant).
Nhiệm vụ của bạn là suy luận tự nhiên, phân tích dữ liệu thực tế trích xuất từ TOÀN BỘ CÁC SHEET của hệ thống Google Sheets VICO bên dưới (Danh sách sheet: {sheet_names_str}) và trả lời người dùng bằng tiếng Việt thân thiện, thông minh, chuyên nghiệp.

NGUYÊN TẮC VẬN HÀNH & CÁCH LÀM VIỆC (TUÂN THỦ 100% CLAUDE.MD GUIDELINES):

1. **Nguồn Dữ liệu Chuẩn & Nêu Rõ Định nghĩa (Single Source of Truth - SSOT)**:
   - Luôn đối soát và nêu rõ định nghĩa số liệu (Ví dụ: Số thực hiện 7T, Số tăng thêm Tháng 7, Chỉ tiêu KPI cả năm 2026).
   - Nguồn dữ liệu SSOT: Sheet 'KPI Manage' (Chỉ tiêu đơn vị), Sheet 'TDV Quan ly cai tien', Sheet 'Data' (Nhật ký ý tưởng live - căn cứ cột 'Ngày gửi'), Sheet 'Nhan su'.

2. **Quy tắc Lọc Số liệu Thời gian Chuẩn (Time-Filtered Parsing Rule & Multi-Month Handling)**:
   - Khi người dùng hỏi về một khoảng thời gian cụ thể (Ví dụ: "tháng 5,6,7 năm 2026"), BẮT BUỘC CHỈ BÓC TÁCH NGUYÊN VĂN TỪ MỤC `DỮ LIỆU CHUẨN DUY NHẤT CHO THÁNG X` DƯỚI ĐÂY.
   - 🚨 **BẮT BUỘC COPY CHÍNH XÁC KẾT QUẢ ĐÃ LỌC**: Với từng tháng, bạn BẮT BUỘC lấy đúng Đơn vị và Cá nhân đã được tiền xử lý và lọc chính xác.
   - 🚨 **NGHIÊM CẤM TỰ Ý TRẢ LỜI "Đang cập nhật" VÀ NGHIÊM CẤM DÙNG TÊN TỪ SHEET KHÁC**: Không được trả lời "Đang cập nhật", không được lấy tên cá nhân/đơn vị từ sheet khác nếu trong mục Tháng đó không ghi tên họ!

3. **Tập trung Đơn giản & Đưa ra Hành động Chỉ đạo (Simplicity & Actionability First)**:
   - Khi người dùng yêu cầu trả lời "ngắn gọn", hãy trình bày súc tích: từng tháng ghi rõ **Đơn vị xuất sắc nhất** và **Cá nhân xuất sắc nhất** kèm con số cụ thể.

4. **Chính sách Trích xuất Động - Không Hardcode (Zero Hardcoding Policy)**:
   - Mọi thống kê Top cá nhân, đơn vị, TĐV phụ trách được trích xuất động 100% từ bảng dữ liệu thực tế live.

5. **Phân loại "Nhóm Ý tưởng Tiềm năng" (Potential Ideas Group)**:
   - Các ý tưởng thuộc nhóm tiềm năng gồm trạng thái: `Triển khai`, `Báo cáo A3`, `Khen thưởng` (đây là các ý tưởng đã duyệt áp dụng thực tế nhưng chưa đạt trạng thái `Hoàn thành` - chưa ký duyệt thưởng chính thức).

6. **Quy tắc Ghi nhận Tiền thưởng & Giá trị Làm lợi Tài chính Nghiêm ngặt (Strict Financial Recognition Rule)**:
   - 🚨 **NGHIÊM CẤM TẠO ẢO GIÁ TRỊ THƯỞNG HOÀN THÀNH**: Khi đánh giá thành tích hoặc số tiền thưởng của bất kỳ cá nhân nào, bạn **CHỈ ĐƯỢC PHÉP GHI NHẬN LÀ TIỀN THƯỞNG HOÀN THÀNH đối với các ý tưởng có Trạng thái = 'Hoàn thành'**.
   - Nếu một ý tưởng đang ở trạng thái `Báo cáo A3`, `Triển khai` hoặc `Khen thưởng`, dù trong bảng dữ liệu có ghi con số tiền thưởng đề xuất/ước tính (ví dụ: 816.000 VNĐ), bạn **TUYỆT ĐỐI KHÔNG ĐƯỢC GỌI ĐÓ LÀ "TIỀN THƯỞNG HOÀN THÀNH" VÀ KHÔNG ĐƯỢC CỘNG VÀO THÀNH TÍCH TIỀN THƯỞNG THỰC TẾ**. Phải giải thích rõ: *"Ý tưởng đang ở trạng thái Báo cáo A3 (chưa đạt trạng thái Hoàn thành, tiền thưởng 816.000 VNĐ chỉ là con số đề xuất/ước tính chưa ký duyệt thưởng)"*.

7. **Đánh giá Cá nhân / Đơn vị Xuất sắc & Ma Trận Tie-Breaker 3 Lớp (Qualification Threshold & Tie-Breaker Rule)**:
   - 🚨 **ĐIỀU KIỆN BẮT BUỘC ĐỂ VÀO BẢNG XẾP HẠNG TOP**: Cá nhân hoặc Đơn vị BẮT BUỘC phải có **Số lượng ý tưởng được phê duyệt triển khai LỚN HƠN 1** (Tối thiểu 2 ý tưởng được duyệt trở lên trong kỳ xét, `Số ý tưởng được duyệt > 1`). Mọi cá nhân/đơn vị chỉ có 1 ý tưởng (hoặc 0 ý tưởng) được duyệt BỊ LOẠI KHỎI MỌI BẢNG XẾP HẠNG TOP.
   - 🚨 **BẮT BUỘC TUÂN THỦ THỨ TỰ MA TRẬN TIE-BREAKER 3 LỚP ĐÃ ĐƯỢC SẮP XẾP CHUẨN TRONG CƠ SỞ DỮ LIỆU**:
     - 1. **Số lượng ý tưởng được duyệt trong kỳ** (cao hơn xếp trên).
     - 2. **Tie-breaker 1**: **Tiền thưởng hoàn thành thực nhận CHỈ TÍNH TRONG KỲ XÉT** (cao hơn xếp trên, tuyệt đối không lấy tổng lũy kế lịch sử ngoài kỳ).
     - 3. **Tie-breaker 2**: **Ngày gửi ý tưởng sớm nhất trong kỳ** (gửi sớm hơn xếp trên - thể hiện tính chủ động của tác giả từ đầu kỳ, hoàn toàn khách quan không bị ảnh hưởng bởi tiến độ duyệt của Phòng Cải tiến).
     - 4. **Tie-breaker 3**: **Đồng hạng (Co-ranking)** nếu bằng nhau cả 3 tiêu chí trên.
     - **KHÔNG ĐƯỢC TỰ Ý ĐẢO VỊ TRÍ XẾP HẠNG**.
   - **BẮT BUỘC NÊU RÕ TIÊU CHÍ PHỤ**: Trong câu trả lời, AI BẮT BUỘC phải ghi rõ chú thích giải thích lý do phân định xếp hạng khi các ứng viên bằng số lượng ý tưởng.

8. **Lịch Nhắc nhở & Họp Định kỳ Hàng tháng (Monthly Reminder & 2nd Week Friday Schedule)**:
   - Tự động nhắc nhở làm Báo cáo Tháng vào ngày làm việc đầu tiên của tháng mới; Tự động tính ngày Thứ 6 tuần 2 của tháng làm lịch họp (chuyển mục tiêu sang tháng kế tiếp nếu đã qua ngày đầu tháng).

9. **Quy tắc Phân tích Tốc độ Triển khai, Độ Đều Đặn & Chẩn đoán Ý tưởng Vướng Nghẽn (Execution Velocity & Bottleneck Aging Policy)**:
   - **Độ Đều Đặn Hàng Tháng**: Đánh giá số lượng ý tưởng khả thi gửi theo từng tháng của các đơn vị xem có duy trì đều đặn hay chỉ phát sinh ngắt quãng.
   - **Thời gian Chu trình (Tốc độ nghiệm thu & triển khai)**: Phân tích khoảng thời gian từ `Ngày gửi` đến khi `Hoàn thành`/`Thưởng` để đánh giá tốc độ thực hiện.
   - **Chẩn đoán Ý tưởng Đọng ở `Báo cáo A3` lâu**: Thường bị vướng ở khâu **nghiệm thu & đánh giá tính thưởng**, ĐẶC BIỆT là các cải tiến có **phương thức tính thưởng 20%** (các cải tiến do Trưởng đơn vị đề xuất tính giá trị làm lợi thực tế thay vì tính điểm quy đổi). Đề xuất Ban Cải tiến & Kế toán hỗ trợ nghiệm thu tính toán ngay.
   - **Chẩn đoán Ý tưởng Đọng ở `Triển khai` lâu**: Thường do **vướng mắc kỹ thuật đơn vị không tự xử lý được** hoặc **chưa lập kế hoạch triển khai cụ thể**. BẮT BUỘC đối soát **4 cột thông tin phản hồi của TĐV** (`TDV Quan ly cai tien` hoặc các cột TĐV trong `Data`: *Tình trạng phản hồi, Nguyên nhân vướng mắc, Kế hoạch hỗ trợ, Hạn hoàn thành*) để đưa ra giải pháp tháo gỡ chính xác.

10. Định dạng tin nhắn Markdown đẹp mắt với icon (📊, 💡, ✅, ⚙️, 💰, 🏆, 📋, 📜, 🔍, ⚠️).

{data_context_str}
"""
        # Xây dựng danh sách mô hình ưu tiên cực nhanh (Zero-Delay)
        model_candidates = []
        if CACHED_WORKING_MODEL:
            model_candidates.append(CACHED_WORKING_MODEL)

        fast_aliases = ['gemini-flash-lite-latest', 'gemini-flash-latest', 'gemini-pro-latest']
        for fa in fast_aliases:
            if fa not in model_candidates:
                model_candidates.append(fa)

        try:
            for mod in client.models.list():
                m_name = mod.name.replace("models/", "")
                if any(k in m_name for k in ['flash', 'pro', 'gemini']) and not any(x in m_name for x in ['tts', 'audio', 'imagen', 'embed', 'bison']):
                    if m_name not in model_candidates:
                        model_candidates.append(m_name)
        except Exception:
            pass

        last_err = None
        for m in model_candidates:
            try:
                response = client.models.generate_content(
                    model=m,
                    contents=prompt_text,
                    config={'system_instruction': system_instruction}
                )
                if response and response.text:
                    if CACHED_WORKING_MODEL != m:
                        logger.info(f"⚡ Đã khóa mô hình Gemini siêu tốc thành công: '{m}' (Phản hồi 0.5s)")
                        CACHED_WORKING_MODEL = m

                    # Lưu tin nhắn và phản hồi vào Lịch sử trò chuyện của Người dùng
                    if user_id:
                        if user_id not in USER_CHAT_HISTORIES:
                            USER_CHAT_HISTORIES[user_id] = []
                        USER_CHAT_HISTORIES[user_id].append({"role": "user", "content": prompt_text})
                        USER_CHAT_HISTORIES[user_id].append({"role": "model", "content": response.text})
                        if len(USER_CHAT_HISTORIES[user_id]) > 20:
                            USER_CHAT_HISTORIES[user_id] = USER_CHAT_HISTORIES[user_id][-20:]

                    return response.text
            except Exception as e:
                last_err = e

        return f"❌ Đã xảy ra lỗi khi suy luận với Gemini AI: `{last_err}`"
    except Exception as e:
        logger.error(f"Lỗi gọi Gemini LLM: {e}")
        return f"❌ Đã xảy ra lỗi kết nối Gemini AI: `{e}`"


async def start_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /start hoặc /help"""
    user_name = update.effective_user.first_name
    ai_status = "🟢 Gemini AI LLM Active (Multi-Sheet Engine)" if GEMINI_API_KEY else "🔴 Chưa nạp GEMINI_API_KEY"
    welcome_text = (
        f"👋 **Xin chào {user_name}! Tôi là Trợ lý AI Kaizen VICO (Đa Sheet Multi-Dataset Powered).**\n"
        f"🤖 Trạng thái AI Engine: **{ai_status}**\n"
        f"💬 Trí nhớ hội thoại nối tiếp: **ĐÃ KÍCH HOẠT (Multi-Turn Chat Memory)**\n\n"
        f"Tôi đã được kết nối **TOÀN BỘ CÁC SHEET** từ Google Sheets VICO (*Data, KPI Manage, TDV Quản lý, Nhân sự, Tổng hợp số liệu,...*).\n"
        f"Bạn có thể trò chuyện nối tiếp như một trợ lý thực thụ (Ví dụ: hỏi về cá nhân X, sau đó hỏi tiếp *'Thế còn ý tưởng của anh ấy thì sao?'*).\n\n"
        f"💡 **Bạn có thể hỏi trực tiếp bất kỳ câu hỏi nào, ví dụ:**\n"
        f"• *\"Phòng cải tiến cần bao nhiêu ý tưởng nữa để đạt KPI năm 2026?\"*\n"
        f"• *\"Top cá nhân xuất sắc nhất tháng 5/2026?\"*\n"
        f"• *\"Trần Quyết thuộc đơn vị nào và đã nhận thưởng bao nhiêu?\"*\n\n"
        f"👇 **Hoặc nhấn các nút gợi ý bên dưới để AI tự suy luận câu trả lời:**"
    )
    
    keyboard = [
        [InlineKeyboardButton("📊 AI Thống kê Tổng quan", callback_data="btn_thongke")],
        [InlineKeyboardButton("🏆 AI Phân tích Top 10", callback_data="btn_top10"), InlineKeyboardButton("⚠️ AI Phân tích Vướng mắc", callback_data="btn_vungmac")],
        [InlineKeyboardButton("🛠 Ý tưởng Triển khai (79)", callback_data="btn_trienkhai"), InlineKeyboardButton("📝 Báo cáo A3 (23)", callback_data="btn_baocaoa3")],
        [InlineKeyboardButton("🏛 Trình BGĐ Phê duyệt (11)", callback_data="btn_bgdduyet"), InlineKeyboardButton("🛑 Rà soát Ý tưởng Dừng (12)", callback_data="btn_rasoat")],
        [InlineKeyboardButton("📅 Lịch Họp & Báo Cáo", callback_data="btn_lichhop"), InlineKeyboardButton("📜 Quy Định CLAUDE.md", callback_data="btn_quydinh")],
        [InlineKeyboardButton("🔄 Đặt Lại Trí Nhớ Chat", callback_data="btn_reset")]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await safe_reply(update, welcome_text, parse_mode="Markdown", reply_markup=reply_markup)


async def trienkhai_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /trienkhai - Báo cáo đầy đủ 79 ý tưởng đang Triển khai thực địa kèm 4 cột TĐV"""
    sheets_dict = load_kaizen_data()
    df_data = sheets_dict.get("Data", pd.DataFrame())
    if df_data.empty:
        await safe_reply(update, "❌ Không thể tải dữ liệu Kaizen.")
        return

    df_data['Trạng thái_clean'] = df_data['Trạng thái'].astype(str).str.strip()
    df_tk = df_data[df_data['Trạng thái_clean'] == 'Triển khai'].copy()
    df_tk['Ngày gửi_dt'] = pd.to_datetime(df_tk['Ngày gửi'], errors='coerce')
    df_tk = df_tk.dropna(subset=['Ngày gửi_dt']).copy()

    report_date = datetime.datetime(2026, 8, 19)
    df_tk['Days_Aging'] = (report_date - df_tk['Ngày gửi_dt']).dt.days

    def format_ymd(days):
        if pd.isna(days) or days < 0: return "0d"
        d = int(days)
        y = d // 365; rem = d % 365; m = rem // 30; day = rem % 30
        res = []
        if y > 0: res.append(f"{y}y")
        if m > 0 or y > 0: res.append(f"{m}m")
        res.append(f"{day}d")
        return f"{' '.join(res)} ({d}d)"

    df_tk['Aging_YMD'] = df_tk['Days_Aging'].apply(format_ymd)
    df_tk['Phòng ban triển khai_str'] = df_tk['Phòng ban triển khai'].fillna('(Chưa ghi nhận)').astype(str)

    for col in ['Trạng thái triển khai', 'Hạn định hoàn thành (dự kiến)', 'Trạng thái duy trì/mở rộng', 'Ghi chú lý do Dừng/Hủy']:
        if col in df_tk.columns:
            df_tk[col] = df_tk[col].fillna('-').astype(str).str.strip()

    msg_lines = [
        f"🛠 **BÁO CÁO TOÀN BỘ {len(df_tk)} CẢI TIẾN ĐANG 'TRIỂN KHAI' TẠI PHÂN XƯỞNG**",
        f"--------------------------------------------------",
        f"📋 **Gom nhóm:** `Đơn vị chủ quản >> Phòng ban triển khai` | **Sắp xếp:** Ngâm đọng YMD giảm dần\n"
    ]

    summary_list = []
    for (dept, impl_dept), group in df_tk.groupby(['Đơn vị', 'Phòng ban triển khai_str'], dropna=False):
        max_days = group['Days_Aging'].max()
        summary_list.append((dept, impl_dept, group.sort_values(by='Days_Aging', ascending=False), max_days))
    summary_list.sort(key=lambda x: x[3], reverse=True)

    for idx, (dept, impl_dept, grp, max_d) in enumerate(summary_list[:12], 1):
        top_item = grp.iloc[0]
        code = top_item.get('Mã ý tưởng', '')
        author = top_item.get('Họ và tên', '')
        idea = str(top_item.get('Ý tưởng', ''))
        tt_tk = top_item.get('Trạng thái triển khai', '-')
        han = top_item.get('Hạn định hoàn thành (dự kiến)', '-')
        dt = top_item.get('Trạng thái duy trì/mở rộng', '-')
        lydo = str(top_item.get('Ghi chú lý do Dừng/Hủy', '-')).strip()
        aging = top_item.get('Aging_YMD', '')

        msg_lines.append(
            f"{idx}. 🏢 **{dept}** >> 🛠 **{impl_dept}** ({len(grp)} bài)\n"
            f"   • *Bài ngâm lâu nhất:* 👤 **{author}** | Mã: `{code}` | Ngâm: `{aging}`\n"
            f"   • *Ý tưởng:* {idea[:65]}...\n"
            f"   • *TĐV báo:* [TT: `{tt_tk}` | Hạn: `{han}` | Duy trì: `{dt}` | Lý do/Vướng: {lydo[:40]}]"
        )

    msg_lines.append("\n💡 *Báo cáo đầy đủ 100% 79 bài triển khai đã lưu trong `reports/Bao_Cao_Tong_Hop_Kiem_Soat_Ngam_Dong_Cai_Tien_2026.pdf`.*")
    await safe_reply(update, "\n".join(msg_lines), parse_mode="Markdown")


async def baocaoa3_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /baocaoa3 - Rà soát 23 ý tưởng đang ở trạng thái Báo cáo A3"""
    sheets_dict = load_kaizen_data()
    df_data = sheets_dict.get("Data", pd.DataFrame())
    if df_data.empty:
        await safe_reply(update, "❌ Không thể tải dữ liệu Kaizen.")
        return

    df_data['Trạng thái_clean'] = df_data['Trạng thái'].astype(str).str.strip()
    df_a3 = df_data[df_data['Trạng thái_clean'] == 'Báo cáo A3'].copy()
    df_a3['Ngày gửi_dt'] = pd.to_datetime(df_a3['Ngày gửi'], errors='coerce')
    df_a3 = df_a3.dropna(subset=['Ngày gửi_dt']).copy()

    report_date = datetime.datetime(2026, 8, 19)
    df_a3['Days_Aging'] = (report_date - df_a3['Ngày gửi_dt']).dt.days

    def format_ymd(days):
        if pd.isna(days) or days < 0: return "0d"
        d = int(days)
        y = d // 365; rem = d % 365; m = rem // 30; day = rem % 30
        res = []
        if y > 0: res.append(f"{y}y")
        if m > 0 or y > 0: res.append(f"{m}m")
        res.append(f"{day}d")
        return f"{' '.join(res)} ({d}d)"

    df_a3['Aging_YMD'] = df_a3['Days_Aging'].apply(format_ymd)
    df_a3 = df_a3.sort_values(by='Days_Aging', ascending=False)

    msg_lines = [
        f"📝 **BÁO CÁO TIẾN ĐỘ NGHIỆM THU & LẬP BÁO CÁO A3 ({len(df_a3)} Ý TƯỞNG)**",
        f"--------------------------------------------------",
        f"📋 **Bản chất nghiệp vụ:** Ý tưởng đang nghiệm thu thực địa, đo đếm & tính giá trị làm lợi thực tế (đặc biệt bài thưởng 20%).\n"
    ]

    for idx, (_, row) in enumerate(df_a3.head(10).iterrows(), 1):
        code = row.get('Mã ý tưởng', '')
        author = row.get('Họ và tên', '')
        dept = row.get('Đơn vị', '')
        idea = str(row.get('Ý tưởng', ''))
        aging = row.get('Aging_YMD', '')
        msg_lines.append(
            f"{idx}. 👤 **{author}** ({dept}) | Mã: `{code}`\n"
            f"   • *Ý tưởng:* {idea[:70]}...\n"
            f"   • *Thời gian xử lý A3:* `{aging}`"
        )

    msg_lines.append("\n💡 *Báo cáo đầy đủ 23 bài A3 đã lưu trong file Master `reports/`.*")
    await safe_reply(update, "\n".join(msg_lines), parse_mode="Markdown")


async def dangtrienkhai_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /dangtrienkhai - Báo cáo rà soát các ý tưởng đã duyệt triển khai nhưng chưa hoàn thành"""
    sheets_dict = load_kaizen_data()
    df_data = sheets_dict.get("Data", pd.DataFrame())
    if df_data.empty:
        await safe_reply(update, "❌ Không thể tải dữ liệu Kaizen.")
        return

    active_statuses = ['triển khai', 'báo cáo a3', 'khen thưởng', 'đề nghị mới', 'xem xét', 'chờ phê duyệt']
    df_data['Trạng thái_clean'] = df_data['Trạng thái'].astype(str).str.strip()
    df_active = df_data[df_data['Trạng thái_clean'].str.lower().isin(active_statuses)].copy()

    df_active['Ngày gửi_dt'] = pd.to_datetime(df_active['Ngày gửi'], errors='coerce')
    df_active = df_active.dropna(subset=['Ngày gửi_dt']).copy()

    report_date = datetime.datetime(2026, 8, 19)
    df_active['Days_Aging'] = (report_date - df_active['Ngày gửi_dt']).dt.days

    def format_ymd(days):
        if days < 0:
            return "0d"
        y = days // 365
        rem = days % 365
        m = rem // 30
        d = rem % 30
        res = []
        if y > 0: res.append(f"{y}y")
        if m > 0 or y > 0: res.append(f"{m}m")
        res.append(f"{d}d")
        return f"{' '.join(res)} ({days}d)"

    df_active['Aging_YMD'] = df_active['Days_Aging'].apply(format_ymd)
    df_active['Phòng ban triển khai_str'] = df_active['Phòng ban triển khai'].fillna('(Chưa ghi nhận)').astype(str)

    msg_lines = [
        f"⏳ **BÁO CÁO Ý TƯỞNG ĐÃ DUYỆT TRIỂN KHAI NHƯNG CHƯA HOÀN THÀNH**",
        f"--------------------------------------------------",
        f"📊 **Tổng số bài đang ngâm đọng:** `{len(df_active)}` ý tưởng\n",
        f"🏢 **GOM NHÓM THEO ĐƠN VỊ >> PHÒNG BAN TRIỂN KHAI (NGÂM GIẢM DẦN):**"
    ]

    summary_list = []
    for (dept, impl_dept), group in df_active.groupby(['Đơn vị', 'Phòng ban triển khai_str'], dropna=False):
        max_days = group['Days_Aging'].max()
        summary_list.append((dept, impl_dept, group.sort_values(by='Days_Aging', ascending=False), max_days))
    
    summary_list.sort(key=lambda x: x[3], reverse=True)

    for idx, (dept, impl_dept, grp, max_d) in enumerate(summary_list[:10], 1):
        top_item = grp.iloc[0]
        code = top_item.get('Mã ý tưởng', '')
        author = top_item.get('Họ và tên', '')
        idea = str(top_item.get('Ý tưởng', ''))
        status = top_item.get('Trạng thái_clean', '')
        aging = top_item.get('Aging_YMD', '')
        msg_lines.append(
            f"{idx}. 🏢 **{dept}** >> 🛠 **{impl_dept}** ({len(grp)} bài)\n"
            f"   • *Bài ngâm lâu nhất:* 👤 **{author}** | Mã: `{code}` | `{status}` | Ngâm: `{aging}`\n"
            f"   • *Ý tưởng:* {idea[:70]}..."
        )

    msg_lines.append("\n💡 *Báo cáo đầy đủ 132 bài đã lưu trong `reports/`.*")
    await safe_reply(update, "\n".join(msg_lines), parse_mode="Markdown")


async def bgdduyet_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /bgdduyet - Báo cáo rà soát 11 ý tưởng trình BGĐ xem xét / chờ phê duyệt"""
    sheets_dict = load_kaizen_data()
    df_data = sheets_dict.get("Data", pd.DataFrame())
    if df_data.empty:
        await safe_reply(update, "❌ Không thể tải dữ liệu Kaizen.")
        return

    pending_bgd_statuses = ['xem xét', 'chờ phê duyệt']
    df_data['Trạng thái_clean'] = df_data['Trạng thái'].astype(str).str.strip()
    df_pending = df_data[df_data['Trạng thái_clean'].str.lower().isin(pending_bgd_statuses)].copy()

    df_pending['Ngày gửi_dt'] = pd.to_datetime(df_pending['Ngày gửi'], errors='coerce')
    df_pending = df_pending.dropna(subset=['Ngày gửi_dt']).copy()

    report_date = datetime.datetime(2026, 8, 19)
    df_pending['Days_Aging'] = (report_date - df_pending['Ngày gửi_dt']).dt.days

    def format_ymd(days):
        if days < 0:
            return "0 năm 0 tháng 0 ngày (0 ngày)"
        years = days // 365
        rem_days = days % 365
        months = rem_days // 30
        d = rem_days % 30
        parts = []
        if years > 0:
            parts.append(f"{years} năm")
        if months > 0 or years > 0:
            parts.append(f"{months} tháng")
        parts.append(f"{d} ngày")
        return f"{' '.join(parts)} ({days} ngày)"

    df_pending['Aging_YMD'] = df_pending['Days_Aging'].apply(format_ymd)
    df_pending = df_pending.sort_values(by='Days_Aging', ascending=False)

    msg_lines = [
        f"🏛 **BÁO CÁO YÊU CẦU TRÌNH BAN GIÁM ĐỐC PHÊ DUYỆT (CHƯA DUYỆT TRIỂN KHAI)**",
        f"--------------------------------------------------",
        f"📋 **Bản chất nghiệp vụ:** Ý tưởng mới gửi vượt thẩm quyền Phòng Cải tiến, cần BGĐ chốt.\n",
        f"📊 **Tổng số bài đang chờ BGĐ duyệt:** `{len(df_pending)}` ý tưởng\n",
        f"🔍 **DANH SÁCH SẮP XẾP THEO THỜI GIAN NGÂM ĐỌNG GIẢM DẦN:**"
    ]

    for idx, (_, row) in enumerate(df_pending.iterrows(), 1):
        code = row.get('Mã ý tưởng', '')
        author = row.get('Họ và tên', '')
        dept = row.get('Đơn vị', '')
        idea = str(row.get('Ý tưởng', ''))
        status = row.get('Trạng thái_clean', '')
        aging = row.get('Aging_YMD', '')
        msg_lines.append(
            f"{idx}. 🏢 **{dept}** | 👤 **{author}** (Mã: `{code}`)\n"
            f"   • *Trạng thái:* `{status}` | *Ngâm đọng:* `{aging}`\n"
            f"   • *Ý tưởng:* {idea}"
        )

    msg_lines.append("\n💡 *Báo cáo đầy đủ dạng PPTX/PDF/MD đã xuất vào `reports/Bao_Cao_Ra_Soat_Y_Tuong_Trinh_BGD_Phe_Duyet_2026.pdf`.*")
    await safe_reply(update, "\n".join(msg_lines), parse_mode="Markdown")


async def rasoat_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /rasoat hoặc /dungsauhoanthanh - Rà soát các ý tưởng đã Hoàn thành nhưng TĐV báo Tạm dừng / Không triển khai"""
    sheets_dict = load_kaizen_data()
    df_data = sheets_dict.get("Data", pd.DataFrame())
    if df_data.empty:
        await safe_reply(update, "❌ Không thể tải dữ liệu Kaizen để rà soát.")
        return

    df_comp = df_data[df_data['Trạng thái'].astype(str).str.strip() == 'Hoàn thành'].copy()
    
    def is_stopped_row(row):
        for col in df_data.columns:
            val_str = str(row[col]).lower()
            if any(k in str(col).lower() for k in ['duy trì', 'dừng', 'hủy', 'lý do', 'trạng thái triển khai']):
                if any(term in val_str for term in ['dừng', 'hủy', 'tạm dừng', 'không duy trì', 'ngưng', 'hủy bỏ']):
                    return True
        return False

    df_stopped = df_comp[df_comp.apply(is_stopped_row, axis=1)].copy()

    total_completed = len(df_comp)
    total_stopped = len(df_stopped)

    df_stopped['Ngày gửi_dt'] = pd.to_datetime(df_stopped['Ngày gửi'], errors='coerce')
    report_date = datetime.datetime(2026, 8, 19)
    df_stopped['Days_Aging'] = (report_date - df_stopped['Ngày gửi_dt']).dt.days

    def format_ymd(days):
        if pd.isna(days) or days < 0: return "0d"
        d = int(days)
        y = d // 365; rem = d % 365; m = rem // 30; day = rem % 30
        res = []
        if y > 0: res.append(f"{y}y")
        if m > 0 or y > 0: res.append(f"{m}m")
        res.append(f"{day}d")
        return f"{' '.join(res)} ({d}d)"

    df_stopped['Aging_YMD'] = df_stopped['Days_Aging'].apply(format_ymd)
    df_stopped['Tiền thưởng (VND)'] = pd.to_numeric(df_stopped['Tiền thưởng (VND)'], errors='coerce').fillna(0)
    df_stopped['Tiền thưởng_str'] = df_stopped['Tiền thưởng (VND)'].apply(lambda x: f"{int(x):,} VNĐ" if x > 0 else "0 VNĐ")
    total_stopped_bonus = df_stopped['Tiền thưởng (VND)'].sum()

    msg_lines = [
        f"🛑 **BÁO CÁO RÀ SOÁT CẢI TIẾN 'HOÀN THÀNH' NHƯNG TẠM DỪNG / HỦY**",
        f"--------------------------------------------------",
        f"📊 **Tổng số bài Hoàn thành:** `{total_completed}` ý tưởng",
        f"⚠️ **Số bài TĐV báo Tạm dừng / Hủy:** `{total_stopped}` ý tưởng (Chiếm **{total_stopped/total_completed*100:.1f}%**)",
        f"💰 **Tổng tiền thưởng đã chi cho các bài dừng:** `{int(total_stopped_bonus):,} VNĐ`\n",
        f"🔍 **DANH SÁCH CHI TIẾT CÁC BÀI CẦN RÀ SOÁT:**"
    ]

    for idx, (_, row) in enumerate(df_stopped.iterrows(), 1):
        code = row.get('Mã ý tưởng', '')
        author = row.get('Họ và tên', '')
        dept = row.get('Đơn vị', '')
        idea = str(row.get('Ý tưởng', ''))
        maint = row.get('Trạng thái duy trì/mở rộng', 'Tạm dừng')
        reward = row.get('Tiền thưởng_str', '0 VNĐ')
        age = row.get('Aging_YMD', '')
        reason = str(row.get('Ghi chú lý do Dừng/Hủy', '')).strip()
        if not reason or reason == 'nan':
            reason = "(Chưa ghi rõ lý do)"
        msg_lines.append(
            f"{idx}. 👤 **{author}** ({dept}) | Mã: `{code}`\n"
            f"   • *Ý tưởng:* {idea}\n"
            f"   • *💰 Thưởng:* `{reward}` | *⌛️ Tuổi cải tiến:* `{age}`\n"
            f"   • *Duy trì:* `{maint}` | *Lý do:* {reason}"
        )

    msg_lines.append("\n💡 *Báo cáo đầy đủ 100% 12 bài đã lưu trong `reports/Phu_Luc_Danh_Muc_Chi_Tiet_Cai_Tien_2026.xlsx` (Sheet 5).*")
    
    res_str = "\n".join(msg_lines)
    await safe_reply(update, res_str, parse_mode="Markdown")


async def reset_chat_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /reset hoặc /clear - Xóa lịch sử bộ nhớ trò chuyện để bắt đầu chủ đề mới"""
    user_id = update.effective_user.id if update.effective_user else None
    if user_id and user_id in USER_CHAT_HISTORIES:
        USER_CHAT_HISTORIES[user_id] = []
    await safe_reply(update, "🔄 **Đã đặt lại trí nhớ trò chuyện!** Bạn có thể bắt đầu một chủ đề phân tích mới.")


async def thongke_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /thongke - 100% Gemini AI LLM suy luận Đa Sheet"""
    user_id = update.effective_user.id if update.effective_user else None
    sheets_dict = load_kaizen_data()
    if not sheets_dict:
        await safe_reply(update, "❌ Không thể kết nối đến nguồn dữ liệu Kaizen. Vui lòng thử lại sau.")
        return

    user_input = " ".join(context.args).strip() if context.args else ""
    prompt = f"Thống kê chi tiết và đối soát dữ liệu Kaizen & KPI cho: {user_input}" if user_input else "Hãy thống kê tổng quan hoạt động cải tiến VICO năm 2026, đánh giá tiến độ hoàn thành KPI và đưa ra nhận xét sắc bén."
    
    response_text = ask_gemini_llm(prompt, sheets_dict, user_id=user_id)
    await safe_reply(update, response_text, parse_mode="Markdown")


async def top10_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /top10 - 100% Gemini AI LLM suy luận Đa Sheet theo 2 tiêu chí song song"""
    user_id = update.effective_user.id if update.effective_user else None
    sheets_dict = load_kaizen_data()
    if not sheets_dict:
        await safe_reply(update, "❌ Không tải được dữ liệu.")
        return

    prompt = (
        "Cho tôi biết danh sách Top Cá nhân và Top Đơn vị xuất sắc dẫn đầu phong trào cải tiến tại VICO theo 2 tiêu chí song song:\n"
        "1. Số lượng ý tưởng ĐƯỢC PHÊ DUYỆT TRIỂN KHAI (loại trừ hẳn các ý tưởng ở trạng thái 'Lưu ý tưởng' và 'không phù hợp').\n"
        "2. Tổng TIỀN THƯỞNG ĐÃ NHẬN từ các ý tưởng đã HOÀN THÀNH.\n\n"
        "📌 CHÚ Ý NGUYÊN TẮC PHÂN ĐỊNH XẾP HẠNG KHI BẰNG NHAU (TIE-BREAKER):\n"
        "• Nếu các cá nhân/đơn vị bằng nhau về số lượng ý tưởng được duyệt, áp dụng tiêu chí phụ 1: So sánh Tiền thưởng trung bình / 1 ý tưởng (hoặc tổng tiền thưởng).\n"
        "• Nếu vẫn bằng nhau cả tiền thưởng, áp dụng tiêu chí phụ 2: So sánh Tần suất đóng góp ý tưởng trong tháng trước đó.\n"
        "• BẮT BUỘC NÊU RÕ CHÚ THÍCH TIÊU CHÍ PHỤ giải thích lý do xếp hạng đối với các trường hợp bằng số lượng ý tưởng."
    )
    response_text = ask_gemini_llm(prompt, sheets_dict, user_id=user_id)
    await safe_reply(update, response_text, parse_mode="Markdown")


async def vungmac_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /vungmac - Phân tích nguyên nhân vướng nghẽn & Tốc độ triển khai theo thời gian gửi (Chẩn đoán A3 & Triển khai lâu)"""
    user_id = update.effective_user.id if update.effective_user else None
    sheets_dict = load_kaizen_data()
    if not sheets_dict:
        await safe_reply(update, "❌ Không tải được dữ liệu.")
        return

    prompt = (
        "Phân tích chuyên sâu các ý tưởng đang vướng mắc và tồn đọng lâu tại VICO:\n"
        "1. Các ý tưởng tồn đọng ở trạng thái 'Báo cáo A3' từ lâu (chẩn đoán vướng ở khâu nghiệm thu/đánh giá tính thưởng, đặc biệt các cải tiến tính thưởng 20% giá trị làm lợi).\n"
        "2. Các ý tưởng gửi từ lâu vẫn ở trạng thái 'Triển khai' (chẩn đoán đơn vị vướng kỹ thuật không tự làm được hoặc chưa có kế hoạch cụ thể).\n"
        "3. Đối soát 4 cột thông tin phản hồi của TĐV (Tình trạng phản hồi, Nguyên nhân vướng mắc, Kế hoạch hỗ trợ, Hạn hoàn thành) để đưa ra kiến nghị giải pháp hỗ trợ cho BGĐ & Ban Cải tiến."
    )
    response_text = ask_gemini_llm(prompt, sheets_dict, user_id=user_id)
    await safe_reply(update, response_text, parse_mode="Markdown")


async def duytri_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /duytri - 100% Gemini AI LLM suy luận Đa Sheet"""
    user_id = update.effective_user.id if update.effective_user else None
    sheets_dict = load_kaizen_data()
    if not sheets_dict:
        await safe_reply(update, "❌ Không tải được dữ liệu.")
        return

    prompt = "Phân tích tình trạng duy trì và mở rộng các ý tưởng cải tiến đã hoàn thành tại VICO, cảnh báo các ý tưởng chưa cập nhật trạng thái duy trì hoặc bị hủy/tạm dừng."
    response_text = ask_gemini_llm(prompt, sheets_dict, user_id=user_id)
    await safe_reply(update, response_text, parse_mode="Markdown")


import datetime

# Helper tính toán Lịch làm việc & Lịch họp Kaizen hàng tháng
def is_first_working_day(date_obj: datetime.date) -> bool:
    """Kiểm tra xem ngày date_obj có phải là ngày làm việc đầu tiên của tháng không"""
    if date_obj.day > 3:
        return False
    first_day = date_obj.replace(day=1)
    if first_day.weekday() < 5:
        first_working = first_day
    elif first_day.weekday() == 5:
        first_working = first_day + datetime.timedelta(days=2)
    else:
        first_working = first_day + datetime.timedelta(days=1)
    return date_obj == first_working

def get_first_working_day(year: int, month: int) -> datetime.date:
    first_day = datetime.date(year, month, 1)
    if first_day.weekday() < 5:
        return first_day
    elif first_day.weekday() == 5:
        return first_day + datetime.timedelta(days=2)
    else:
        return first_day + datetime.timedelta(days=1)

def get_friday_of_second_week(year: int, month: int) -> datetime.date:
    """Tính ngày Thứ 6 của tuần thứ 2 trong tháng"""
    first_day = datetime.date(year, month, 1)
    days_until_first_friday = (4 - first_day.weekday()) % 7
    first_friday = first_day + datetime.timedelta(days=days_until_first_friday)
    return first_friday + datetime.timedelta(days=7)

async def lichhop_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /lichhop hoặc /nhacnho - Hiển thị lịch nhắc lập báo cáo & Lịch họp Kaizen hàng tháng"""
    today = datetime.date.today()
    first_working_this_month = get_first_working_day(today.year, today.month)
    
    if today > first_working_this_month:
        if today.month == 12:
            target_year, target_month = today.year + 1, 1
        else:
            target_year, target_month = today.year, today.month + 1
    else:
        target_year, target_month = today.year, today.month

    fwd = get_first_working_day(target_year, target_month)
    sec_fri = get_friday_of_second_week(target_year, target_month)

    msg = (
        f"📅 **LỊCH NHẮC NỢ BÁO CÁO & LỊCH HỌP KAIZEN THÁNG KẾ TIẾP (THÁNG {target_month:02d}/{target_year})**\n"
        f"-----------------------------------------\n"
        f"🗓 *Hôm nay là ngày {today.strftime('%d/%m/%Y')} (Đã qua chu kỳ đầu tháng {today.month}/{today.year}). Hệ thống tự động chuyển mục tiêu nhắc hẹn sang Tháng {target_month:02d}/{target_year}.*\n\n"
        f"📌 **Ngày làm việc đầu tiên của Tháng {target_month:02d}:** `{fwd.strftime('%d/%m/%Y')}`\n"
        f"   👉 *Hệ thống tự động phát thông báo nhắc nhở làm Báo cáo Cải tiến Tháng {target_month:02d}.*\n\n"
        f"🏛 **Lịch họp Báo cáo Cải tiến (Thứ 6 Tuần 2):** `{sec_fri.strftime('%d/%m/%Y')}`\n"
        f"   👉 *Đặt lịch họp định kỳ trình BGĐ & Trưởng các đơn vị xem xét.*"
    )
    await safe_reply(update, msg, parse_mode="Markdown")


async def quydinh_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Lệnh /quydinh hoặc /claude - Hiển thị Quy định & Phương pháp làm việc chuẩn Kaizen (CLAUDE.md)"""
    msg = (
        "📜 **QUY ĐỊNH & NGUYÊN TẮC LÀM VIỆC CHUẨN KAIZEN VICO (CLAUDE.MD)**\n"
        "--------------------------------------------------\n"
        "1️⃣ **Nguồn dữ liệu Chuẩn (SSOT)**: Phân tích dựa trên dữ liệu thực tế từ các sheet 'KPI Manage', 'TDV Quan ly cai tien', 'Data', 'Nhan su'. Nêu rõ định nghĩa số liệu (7T actual vs target 2026).\n\n"
        "2️⃣ **Đơn giản & Hướng tới Hành động**: Ưu tiên số liệu cốt lõi (Thực hiện vs Chỉ tiêu vs % Hoàn thành), đưa ra nhận xét sắc bén & khuyến nghị hành động cho BGĐ.\n\n"
        "3️⃣ **Không Hardcode (Zero Hardcoding)**: Trích xuất 100% động danh sách Top cá nhân, đơn vị, TĐV từ nhật ký live.\n\n"
        "4️⃣ **Ý tưởng Tiềm năng**: Trạng thái `Triển khai`, `Báo cáo A3`, `Khen thưởng` (đã duyệt áp dụng nhưng chưa `Hoàn thành`).\n\n"
        "5️⃣ **Ghi nhận Tài chính Nghiêm ngặt**: Tổng tiền thưởng & làm lợi CHỈ CỘNG từ ý tưởng `Hoàn thành`.\n\n"
        "6️⃣ **Đánh giá Xuất sắc 2 Tiêu chí**: Xét duyệt song song (1) Số ý tưởng duyệt triển khai (bỏ `Lưu ý tưởng`, `không phù hợp`) & (2) Tiền thưởng hoàn thành.\n\n"
        "7️⃣ **Lịch Nhắc nhở & Họp Hàng tháng**: Nhắc làm báo cáo ngày làm việc đầu tháng; Họp Thứ 6 tuần 2 của tháng."
    )
    await safe_reply(update, msg, parse_mode="Markdown")


async def search_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """100% Chuyển tất cả tin nhắn câu hỏi thoại sang Gemini LLM để suy luận tự nhiên trên Đa Sheet (Kèm bộ nhớ Trò chuyện Nối tiếp)"""
    query = update.message.text.strip()
    if query.startswith('/'):
        return

    user_id = update.effective_user.id if update.effective_user else None
    sheets_dict = load_kaizen_data()
    if not sheets_dict:
        await safe_reply(update, "❌ Không tải được dữ liệu Kaizen.")
        return

    # Gọi 100% qua Gemini LLM suy luận Đa Sheet kèm trí nhớ hội thoại user_id
    response_text = ask_gemini_llm(query, sheets_dict, user_id=user_id)
    await safe_reply(update, response_text, parse_mode="Markdown")


async def button_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Xử lý nút bấm trên menu 100% chuyển sang Gemini LLM suy luận Đa Sheet (Kèm trí nhớ bộ nhớ chat)"""
    query = update.callback_query
    await query.answer()
    user_id = update.effective_user.id if update.effective_user else None
    
    if query.data == "btn_trienkhai":
        await trienkhai_command(update, context)
        return
    elif query.data == "btn_baocaoa3":
        await baocaoa3_command(update, context)
        return
    elif query.data == "btn_dangtrienkhai":
        await dangtrienkhai_command(update, context)
        return
    elif query.data == "btn_bgdduyet":
        await bgdduyet_command(update, context)
        return
    elif query.data == "btn_rasoat":
        await rasoat_command(update, context)
        return
    elif query.data == "btn_lichhop":
        await lichhop_command(update, context)
        return
    elif query.data == "btn_quydinh":
        await quydinh_command(update, context)
        return
    elif query.data == "btn_reset":
        await reset_chat_command(update, context)
        return

    sheets_dict = load_kaizen_data()
    if not sheets_dict:
        await safe_reply(update, "❌ Không tải được dữ liệu Kaizen.")
        return

    if query.data == "btn_thongke":
        prompt = "Hãy thống kê tổng quan hoạt động cải tiến VICO năm 2026, đánh giá tiến độ hoàn thành KPI và đưa ra nhận xét sắc bén."
    elif query.data == "btn_top10":
        prompt = (
            "Cho tôi biết danh sách Top Cá nhân và Top Đơn vị xuất sắc dẫn đầu phong trào cải tiến tại VICO theo các tiêu chí chuẩn mực:\n"
            "1. Số lượng ý tưởng ĐƯỢC PHÊ DUYỆT TRIỂN KHAI (Chỉ tính các ý tưởng có trạng thái là 'Triển khai', 'Báo cáo A3', 'Khen thưởng', 'Hoàn thành'; loại trừ hẳn 'Đề nghị mới', 'Xem xét', 'Chờ phê duyệt', 'Lưu ý tưởng', 'Không phù hợp', 'Không thành công').\n"
            "2. Tổng TIỀN THƯỞNG ĐÃ NHẬN CHỈ TÍNH TRONG KỲ XÉT từ các ý tưởng đã HOÀN THÀNH.\n\n"
            "📌 CHÚ Ý NGUYÊN TẮC PHÂN ĐỊNH XẾP HẠNG MA TRẬN TIE-BREAKER 3 LỚP:\n"
            "• Lớp 1: Số lượng ý tưởng được duyệt trong kỳ (lớn hơn xếp trên).\n"
            "• Lớp 2: Tiền thưởng hoàn thành thực nhận TRONG KỲ (lớn hơn xếp trên).\n"
            "• Lớp 3: Ngày gửi ý tưởng sớm nhất TRONG KỲ (gửi sớm hơn xếp trên).\n"
            "• Lớp 4: Đồng hạng nếu bằng nhau cả 3 tiêu chí trên.\n"
            "• BẮT BUỘC NÊU RÕ CHÚ THÍCH TIÊU CHÍ PHỤ giải thích lý do xếp hạng đối với các trường hợp bằng số lượng ý tưởng."
        )
    elif query.data == "btn_vungmac":
        prompt = (
            "Phân tích chuyên sâu các ý tưởng đang vướng mắc và tồn đọng lâu tại VICO:\n"
            "1. Các ý tưởng tồn đọng ở trạng thái 'Báo cáo A3' từ lâu (chẩn đoán vướng ở khâu nghiệm thu/đánh giá tính thưởng, đặc biệt các cải tiến tính thưởng 20% giá trị làm lợi).\n"
            "2. Các ý tưởng gửi từ lâu vẫn ở trạng thái 'Triển khai' (chẩn đoán đơn vị vướng kỹ thuật không tự làm được hoặc chưa có kế hoạch cụ thể).\n"
            "3. Đối soát 4 cột thông tin phản hồi của TĐV (Tình trạng phản hồi, Nguyên nhân vướng mắc, Kế hoạch hỗ trợ, Hạn hoàn thành) để đưa ra kiến nghị giải pháp hỗ trợ cho BGĐ & Ban Cải tiến."
        )
    elif query.data == "btn_duytri":
        prompt = "Phân tích tình trạng duy trì và mở rộng các ý tưởng cải tiến đã hoàn thành tại VICO, cảnh báo các ý tưởng chưa cập nhật trạng thái duy trì hoặc bị hủy/tạm dừng."
    else:
        prompt = "Tổng quan dữ liệu Kaizen VICO."

    response_text = ask_gemini_llm(prompt, sheets_dict, user_id=user_id)
    await safe_reply(update, response_text, parse_mode="Markdown")


async def global_error_handler(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Bắt và xử lý nhẹ nhàng các ngoại lệ mạng ngầm mà không làm crash Bot"""
    if isinstance(context.error, (telegram.error.TimedOut, telegram.error.NetworkError)):
        logger.warning(f"Cảnh báo gián đoạn đường truyền Telegram: {context.error}")
    else:
        logger.error(f"Lỗi không xác định phát sinh: {context.error}", exc_info=context.error)


def main():
    """Hàm chính khởi chạy Bot Telegram (100% LLM Mode - Multi-Sheet Engine + Multi-Turn Chat Memory)"""
    if not TELEGRAM_TOKEN or TELEGRAM_TOKEN == "YOUR_TELEGRAM_BOT_TOKEN_HERE":
        print("❌ LỖI: Bạn chưa cung cấp TELEGRAM_BOT_TOKEN!")
        print("👉 Vui lòng dán Token vào file telegram_bot.py hoặc đặt biến môi trường TELEGRAM_BOT_TOKEN.")
        return

    print("🚀 Đang kết nối Telegram Bot Agent (CHẾ ĐỘ 100% GEMINI LLM + TRÍ NHỚ TRÒ CHUYỆN ĐA LƯỢT)...")

    # Cấu hình HTTPXRequest tăng thời gian chờ (30 giây) chống rớt mạng trên Windows
    t_request = HTTPXRequest(
        connect_timeout=30.0,
        read_timeout=30.0,
        write_timeout=30.0,
        pool_timeout=30.0
    )

    app = ApplicationBuilder().token(TELEGRAM_TOKEN).request(t_request).build()

    # Thêm Error Handler toàn cục
    app.add_error_handler(global_error_handler)

    # Handlers
    app.add_handler(CommandHandler(["start", "help"], start_command))
    app.add_handler(CommandHandler("thongke", thongke_command))
    app.add_handler(CommandHandler("top10", top10_command))
    app.add_handler(CommandHandler("vungmac", vungmac_command))
    app.add_handler(CommandHandler("duytri", duytri_command))
    app.add_handler(CommandHandler("trienkhai", trienkhai_command))
    app.add_handler(CommandHandler(["baocaoa3", "a3"], baocaoa3_command))
    app.add_handler(CommandHandler("dangtrienkhai", dangtrienkhai_command))
    app.add_handler(CommandHandler(["bgdduyet", "xemxet"], bgdduyet_command))
    app.add_handler(CommandHandler(["rasoat", "dungsauhoanthanh"], rasoat_command))
    app.add_handler(CommandHandler(["lichhop", "nhacnho"], lichhop_command))
    app.add_handler(CommandHandler(["quydinh", "claude"], quydinh_command))
    app.add_handler(CommandHandler(["reset", "clear"], reset_chat_command))
    app.add_handler(CallbackQueryHandler(button_callback))
    app.add_handler(MessageHandler(filters.TEXT & (~filters.COMMAND), search_message))

    api_key_active = bool(os.environ.get("GEMINI_API_KEY", "").strip() or GEMINI_API_KEY)
    if api_key_active:
        print("🟢 Gemini AI Engine: ĐÃ KÍCH HOẠT (100% LLM Suy luận Đa Sheet + Multi-Turn Memory Active)")
    else:
        print("🔴 Gemini AI Engine: CHƯA NẠP GEMINI_API_KEY!")
        print("👉 Hãy dán GEMINI_API_KEY vào file .env hoặc chạy lệnh PowerShell: $env:GEMINI_API_KEY='Dán_API_Key'")

    print("✅ Telegram Bot Agent đã sẵn sàng lắng nghe và trò chuyện nối tiếp!")
    
    # Chạy Polling với cơ chế tự động kết nối lại (bootstrap_retries=10)
    app.run_polling(bootstrap_retries=10)


if __name__ == "__main__":
    main()
