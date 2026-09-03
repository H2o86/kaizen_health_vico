import os
import requests
import io
import openpyxl
import pandas as pd
import numpy as np
from datetime import datetime
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

# Set Matplotlib Style
plt.style.use('seaborn-v0_8-whitegrid' if 'seaborn-v0_8-whitegrid' in plt.style.available else 'default')
plt.rcParams['font.sans-serif'] = ['DejaVu Sans', 'Arial', 'Tahoma']
plt.rcParams['axes.edgecolor'] = '#CBD5E1'
plt.rcParams['axes.linewidth'] = 0.8

print("=== GENERATING 3-MONTH COMPREHENSIVE KAIZEN REPORT (WITH CROSS-REFERENCED TDV AUDIT) ===")

# Directory Setup
CACHE_DIR = "cache"
CHARTS_DIR = "assets/charts"
REPORTS_DIR = "reports"

os.makedirs(CACHE_DIR, exist_ok=True)
os.makedirs(CHARTS_DIR, exist_ok=True)
os.makedirs(REPORTS_DIR, exist_ok=True)

# -------------------------------------------------------------
# 1. FETCH / LOAD DATA FROM GOOGLE SHEETS
# -------------------------------------------------------------
GSHEET_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vS3V5Gp8fEM7amTugmV5tXM6ROfKi2X_q-WABk9TJutPITpF0tJd1gBWQ-tKaCHnKpvBqEHymFWbdVT/pub?output=xlsx"
LOCAL_FALLBACK = os.path.join(CACHE_DIR, "downloaded_gsheet.xlsx")

excel_bytes = None
try:
    print(f"Fetching live data from: {GSHEET_URL}")
    res = requests.get(GSHEET_URL, timeout=15)
    if res.status_code == 200 and len(res.content) > 100000:
        excel_bytes = res.content
        print("Successfully fetched live data from Google Sheets!")
        with open(LOCAL_FALLBACK, "wb") as f:
            f.write(res.content)
except Exception as e:
    print(f"Warning: Could not fetch live Google Sheet ({e}). Using local fallback.")

if excel_bytes is None:
    if os.path.exists(LOCAL_FALLBACK):
        with open(LOCAL_FALLBACK, "rb") as f:
            excel_bytes = f.read()
        print("Loaded data from local fallback file.")
    else:
        raise FileNotFoundError("Data file not found!")

# Load workbook
wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), read_only=True, data_only=True)
ws_data = wb["Data"]
rows = ws_data.iter_rows(values_only=True)
headers = next(rows)

idx_date = headers.index("Ngày gửi")
idx_dept = headers.index("Đơn vị")
idx_name = headers.index("Họ và tên")
idx_status = headers.index("Trạng thái")
idx_sav = headers.index("Giá trị làm lợi (VND)")
idx_rew = headers.index("Tiền thưởng (VND)")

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

    records.append({
        "year": dt.year,
        "month": dt.month,
        "name": name,
        "dept": dept,
        "status": status,
        "sav": sav,
        "rew": rew
    })

wb.close()

df_all = pd.DataFrame(records)
df_2026 = df_all[df_all['year'] == 2026]

def get_top_individuals(month_num, top_n=5):
    df_m = df_2026[df_2026['month'] == month_num]
    top_counts = df_m['name'].value_counts().head(top_n)
    res = []
    for rank, (name, cnt) in enumerate(top_counts.items(), 1):
        depts = df_m[df_m['name'] == name]['dept'].value_counts().index[0]
        res.append((rank, name, depts, cnt))
    return res

top_t5 = get_top_individuals(5, 5)
top_t6 = get_top_individuals(6, 5)
top_t7 = get_top_individuals(7, 5)

# -------------------------------------------------------------
# 2. GENERATE HIGH-RES CHARTS
# -------------------------------------------------------------
months_2026 = ['T1', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7']
ideas_2026 = [41, 19, 20, 24, 27, 18, 16]

fig, ax = plt.subplots(figsize=(7, 3.8), dpi=300)
ax.plot(months_2026, ideas_2026, marker='o', linewidth=2.5, markersize=8, color='#0EA5E9', label='Số lượng ý tưởng')
ax.fill_between(months_2026, ideas_2026, color='#0EA5E9', alpha=0.15)

for i, txt in enumerate(ideas_2026):
    ax.annotate(str(txt), (months_2026[i], ideas_2026[i]+1.5), ha='center', va='bottom', fontsize=10, fontweight='bold', color='#0F172A')

ax.set_title('Xu Hướng Ý Tưởng Từng Tháng Năm 2026 (T1 - T7)', fontsize=12, fontweight='bold', color='#0F172A', pad=12)
ax.set_ylim(0, 50)
ax.grid(True, linestyle='--', alpha=0.5)
ax.spines['top'].set_visible(False)
ax.spines['right'].set_visible(False)
plt.tight_layout()
chart_trend_path = os.path.join(CHARTS_DIR, "chart_trend_2026_3thang.png")
plt.savefig(chart_trend_path, bbox_inches='tight')
plt.close()

df_3m = df_2026[df_2026['month'].isin([5, 6, 7])]
top_depts_3m = df_3m['dept'].value_counts().head(8)
depts_top = top_depts_3m.index.tolist()
dept_counts = top_depts_3m.values.tolist()

fig, ax = plt.subplots(figsize=(7, 3.8), dpi=300)
bars = ax.barh(depts_top[::-1], dept_counts[::-1], color='#0284C7', height=0.65)
for bar in bars:
    w = bar.get_width()
    ax.text(w + 0.3, bar.get_y() + bar.get_height()/2, f'{int(w)}', ha='left', va='center', fontsize=9.5, fontweight='bold', color='#0F172A')

ax.set_title('Top Phòng Ban Có Nhiều Ý Tưởng Nhất Trong Quý (T5 - T7)', fontsize=12, fontweight='bold', color='#0F172A', pad=12)
ax.set_xlim(0, max(dept_counts) + 4)
ax.grid(True, axis='x', linestyle='--', alpha=0.5)
ax.spines['top'].set_visible(False)
ax.spines['right'].set_visible(False)
plt.tight_layout()
chart_depts_path = os.path.join(CHARTS_DIR, "chart_top_depts_3thang.png")
plt.savefig(chart_depts_path, bbox_inches='tight')
plt.close()

# -------------------------------------------------------------
# 3. BUILD POWERPOINT PRESENTATION (16:9 Widescreen - 19 Slides)
# -------------------------------------------------------------
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Color Palette
C_NAVY = RGBColor(15, 23, 42)
C_DARK = RGBColor(30, 41, 59)
C_TEAL = RGBColor(14, 165, 233)
C_WHITE = RGBColor(255, 255, 255)
C_GRAY = RGBColor(100, 116, 139)
C_LIGHT_BG = RGBColor(248, 250, 252)
C_GREEN = RGBColor(16, 185, 129)
C_AMBER = RGBColor(245, 158, 11)
C_RED = RGBColor(239, 68, 68)

blank_layout = prs.slide_layouts[6]

def set_bg(slide, color):
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_header(slide, title_text, category_text='BÁO CÁO KAIZEN TỔNG HỢP 3 THÁNG (T5 - T7/2026)'):
    txBox = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.4))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = category_text.upper()
    p.font.size = Pt(11)
    p.font.bold = True
    p.font.color.rgb = C_TEAL
    
    txBox2 = slide.shapes.add_textbox(Inches(0.8), Inches(0.7), Inches(11.7), Inches(0.8))
    tf2 = txBox2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = title_text
    p2.font.size = Pt(22)
    p2.font.bold = True
    p2.font.color.rgb = C_NAVY

def add_dashboard_glossary(slide):
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(6.35), Inches(11.73), Inches(0.85))
    box.fill.solid()
    box.fill.fore_color.rgb = C_WHITE
    box.line.color.rgb = C_TEAL
    box.line.width = Pt(1.0)
    
    tb = slide.shapes.add_textbox(Inches(0.9), Inches(6.38), Inches(11.5), Inches(0.8))
    tf = tb.text_frame
    tf.word_wrap = True
    
    p = tf.paragraphs[0]
    p.text = '📌 CHÚ THÍCH Ý NGHĨA CÁC CHỈ TIÊU DASHBOARD:'
    p.font.size = Pt(10.5)
    p.font.bold = True
    p.font.color.rgb = C_NAVY
    
    p1 = tf.add_paragraph()
    p1.text = '• Tỷ lệ duyệt tiềm năng (*): % ý tưởng chất lượng tốt được duyệt/triển khai/A3 trong tháng (thay cho chỉ số duy trì 0% do duy trì cần 1-3 tháng nghiệm thu).\n• Thưởng 50k: Thưởng động viên ban đầu khi gửi ý tưởng hợp lệ | Thưởng Kaizen: Thưởng chính thức chốt theo số tiền làm lợi thực tế (17.000đ/điểm).'
    p1.font.size = Pt(9.5)
    p1.font.color.rgb = C_DARK

print("Building 19 Slides with Cross-Referenced TDV Audit...")

# SLIDE 1: Title
s1 = prs.slides.add_slide(blank_layout)
set_bg(s1, C_NAVY)
tb1 = s1.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.3), Inches(3.8))
tf1 = tb1.text_frame
tf1.word_wrap = True
p = tf1.paragraphs[0]
p.text = 'BÁO CÁO KẾT QUẢ HOẠT ĐỘNG CẢI TIẾN KAIZEN'
p.font.size = Pt(26)
p.font.bold = True
p.font.color.rgb = C_WHITE
p2 = tf1.add_paragraph()
p2.text = 'TỔNG HỢP 3 THÁNG (THÁNG 5 - THÁNG 7/2026)'
p2.font.size = Pt(36)
p2.font.bold = True
p2.font.color.rgb = C_TEAL
p3 = tf1.add_paragraph()
p3.text = 'Cập nhật Chính sách Thưởng mới, Tiến độ KPI 19 Đơn vị, Tình trạng File Duy trì & Kế hoạch Hành động'
p3.font.size = Pt(14)
p3.font.color.rgb = RGBColor(203, 213, 225)

tb_sub = s1.shapes.add_textbox(Inches(1.0), Inches(5.8), Inches(11.3), Inches(1.0))
tf_sub = tb_sub.text_frame
p4 = tf_sub.paragraphs[0]
p4.text = 'Báo cáo bởi: Phòng Cải tiến | Dữ liệu thời gian thực: Google Sheets'
p4.font.size = Pt(13)
p4.font.color.rgb = C_TEAL

# SLIDE 2: Agenda
s2 = prs.slides.add_slide(blank_layout)
set_bg(s2, C_LIGHT_BG)
add_header(s2, 'Nội Dung Trình Bày Báo Cáo Tổng Quan 3 Tháng')
topics = [
    ('01', 'Tổng Quan & Điều Chỉnh Chính Sách Thưởng', 'Cập nhật cơ chế thưởng mới 17k/điểm & kết quả T5, T6, T7'),
    ('02', 'Xu Hướng & Tiến Độ KPI 19 Đơn Vị', 'Đánh giá chỉ tiêu đăng ký vs. thực tế 7T đầy đủ 19 đơn vị'),
    ('03', 'Tình Trạng File Duy Trì & Giám Sát TĐV', 'Thống kê hồ sơ duy trì/nhân rộng & lượt thao tác của TĐV'),
    ('04', 'Vinh Danh Tiêu Biểu Tách Riêng 3 Tháng', 'Tuyên dương tập thể & cá nhân xuất sắc riêng T5, T6, T7'),
    ('05', 'Đánh Giá Đạt/Chưa Đạt & Bài Học Kinh Nghiệm', 'Tổng kết điểm sáng, điểm tối & bài học quản lý'),
    ('06', 'Kế Hoạch Hành Động Trọng Tâm', 'Các giải pháp chi tiết tháo gỡ khó khăn cho các đơn vị')
]
for idx, (num, title, desc) in enumerate(topics):
    col = idx % 2
    row = idx // 2
    x = Inches(0.8 + col * 5.9)
    y = Inches(1.6 + row * 1.7)
    card = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(5.6), Inches(1.4))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = RGBColor(226, 232, 240)
    tb = s2.shapes.add_textbox(x + Inches(0.2), y + Inches(0.15), Inches(5.2), Inches(1.1))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = f'{num}. {title}'
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = C_NAVY
    p_desc = tf.add_paragraph()
    p_desc.text = desc
    p_desc.font.size = Pt(12)
    p_desc.font.color.rgb = C_GRAY

# SLIDE 3: Policy
s3 = prs.slides.add_slide(blank_layout)
set_bg(s3, C_LIGHT_BG)
add_header(s3, 'Điều Chỉnh Chính Sách Thưởng Cải Tiến (Áp Dụng Từ Tháng 5/2026)')
policy_cards = [
    ('💰 Cơ chế thưởng mới', 'Tăng 13.33% giá trị điểm thưởng từ 15.000 VNĐ ➔ 17.000 VNĐ/điểm. Mức trần thưởng tối đa: 1.700.000 VNĐ/ý tưởng.', C_TEAL),
    ('⚖ Trọng số điểm đánh giá', 'Tăng ưu tiên Chất lượng & Năng suất (25đ), Tiết kiệm (15đ); giảm trọng số An toàn (10đ).', C_GREEN),
    ('🤝 Hỗ trợ liên đơn vị', 'Áp dụng cơ chế chia thưởng 30/70 khi có sự phối hợp hỗ trợ kỹ thuật giữa các đơn vị.', C_AMBER),
    ('💡 Khuyến khích nhân rộng & AI', 'Thưởng 50% cho việc áp dụng giải pháp cũ sang lĩnh vực mới. Tích hợp Trợ lý AI hỗ trợ viết bài.', C_RED)
]
for idx, (title, desc, color) in enumerate(policy_cards):
    col = idx % 2
    row = idx // 2
    x = Inches(0.8 + col * 5.9)
    y = Inches(1.6 + row * 2.6)
    card = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(5.6), Inches(2.3))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = RGBColor(226, 232, 240)
    tb = s3.shapes.add_textbox(x + Inches(0.25), y + Inches(0.2), Inches(5.1), Inches(1.9))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = color
    p_desc = tf.add_paragraph()
    p_desc.text = f'\n{desc}'
    p_desc.font.size = Pt(13)
    p_desc.font.color.rgb = C_DARK

# SLIDE 4: Month 5 Grid + Metric Glossary
s4 = prs.slides.add_slide(blank_layout)
set_bg(s4, C_LIGHT_BG)
add_header(s4, 'Tổng Quan Kết Quả Hoạt Động CHỜ THƯỞNG & KHEN THƯỞNG — THÁNG 5/2026')
grid_t5 = [
    ('27', 'Tổng số ý tưởng T5', C_TEAL),
    ('42.045.000 đ', 'Tổng giá trị làm lợi ước tính', C_RED),
    ('0', 'Ý tưởng chờ phê duyệt', C_GRAY),
    ('6', 'Ý tưởng được duyệt triển khai', C_GREEN),
    ('0', 'Ý tưởng chờ triển khai', C_GRAY),
    ('7', 'Ý tưởng đang triển khai', C_TEAL),
    ('0', 'Ý tưởng đang lập báo cáo A3', C_AMBER),
    ('88.9%', 'Tỷ lệ duyệt tiềm năng*', C_GREEN),
    ('3', 'Ý tưởng chờ thưởng 50k', C_AMBER),
    ('22', 'Ý tưởng đã thưởng 50k', C_GREEN),
    ('0', 'Ý tưởng chờ thưởng kaizen', C_AMBER),
    ('13', 'Ý tưởng đã thưởng kaizen', C_GREEN)
]
for idx, (num_str, label_str, color) in enumerate(grid_t5):
    col = idx % 4
    row = idx // 4
    x = Inches(0.8 + col * 2.95)
    y = Inches(1.5 + row * 1.55)
    card = s4.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(2.8), Inches(1.4))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = RGBColor(226, 232, 240)
    tb = s4.shapes.add_textbox(x + Inches(0.1), y + Inches(0.12), Inches(2.6), Inches(1.15))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = num_str
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = color
    p.alignment = PP_ALIGN.CENTER
    p_lbl = tf.add_paragraph()
    p_lbl.text = label_str
    p_lbl.font.size = Pt(11)
    p_lbl.font.color.rgb = C_DARK
    p_lbl.alignment = PP_ALIGN.CENTER

add_dashboard_glossary(s4)

# SLIDE 5: Month 6 Grid + Metric Glossary
s5 = prs.slides.add_slide(blank_layout)
set_bg(s5, C_LIGHT_BG)
add_header(s5, 'Tổng Quan Kết Quả Hoạt Động CHỜ THƯỞNG & KHEN THƯỞNG — THÁNG 6/2026')
grid_t6 = [
    ('18', 'Tổng số ý tưởng T6', C_TEAL),
    ('21.930.000 đ', 'Tổng giá trị làm lợi ước tính', C_RED),
    ('1', 'Ý tưởng chờ phê duyệt', C_AMBER),
    ('1', 'Ý tưởng được duyệt triển khai', C_GREEN),
    ('0', 'Ý tưởng chờ triển khai', C_GRAY),
    ('0', 'Ý tưởng đang triển khai', C_TEAL),
    ('0', 'Ý tưởng đang lập báo cáo A3', C_AMBER),
    ('61.1%', 'Tỷ lệ duyệt tiềm năng*', C_GREEN),
    ('1', 'Ý tưởng chờ thưởng 50k', C_AMBER),
    ('16', 'Ý tưởng đã thưởng 50k', C_GREEN),
    ('0', 'Ý tưởng chờ thưởng kaizen', C_AMBER),
    ('8', 'Ý tưởng đã thưởng kaizen', C_GREEN)
]
for idx, (num_str, label_str, color) in enumerate(grid_t6):
    col = idx % 4
    row = idx // 4
    x = Inches(0.8 + col * 2.95)
    y = Inches(1.5 + row * 1.55)
    card = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(2.8), Inches(1.4))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = RGBColor(226, 232, 240)
    tb = s5.shapes.add_textbox(x + Inches(0.1), y + Inches(0.12), Inches(2.6), Inches(1.15))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = num_str
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = color
    p.alignment = PP_ALIGN.CENTER
    p_lbl = tf.add_paragraph()
    p_lbl.text = label_str
    p_lbl.font.size = Pt(11)
    p_lbl.font.color.rgb = C_DARK
    p_lbl.alignment = PP_ALIGN.CENTER

add_dashboard_glossary(s5)

# SLIDE 6: Month 7 Grid + Metric Glossary
s6 = prs.slides.add_slide(blank_layout)
set_bg(s6, C_LIGHT_BG)
add_header(s6, 'Tổng Quan Kết Quả Hoạt Động CHỜ THƯỞNG & KHEN THƯỞNG — THÁNG 7/2026')
grid_t7 = [
    ('16', 'Tổng số ý tưởng T7 (đầy đủ)', C_TEAL),
    ('4.080.000 đ', 'Tổng giá trị làm lợi ước tính', C_RED),
    ('6', 'Ý tưởng chờ phê duyệt', C_AMBER),
    ('6', 'Ý tưởng được duyệt triển khai', C_GREEN),
    ('0', 'Ý tưởng chờ triển khai', C_GRAY),
    ('1', 'Ý tưởng đang triển khai', C_TEAL),
    ('1', 'Ý tưởng đang lập báo cáo A3', C_AMBER),
    ('81.3%', 'Tỷ lệ duyệt tiềm năng*', C_GREEN),
    ('9', 'Ý tưởng chờ thưởng 50k', C_AMBER),
    ('6', 'Ý tưởng đã thưởng 50k', C_GREEN),
    ('0', 'Ý tưởng chờ thưởng kaizen', C_AMBER),
    ('0', 'Ý tưởng đã thưởng kaizen', C_GRAY)
]
for idx, (num_str, label_str, color) in enumerate(grid_t7):
    col = idx % 4
    row = idx // 4
    x = Inches(0.8 + col * 2.95)
    y = Inches(1.5 + row * 1.55)
    card = s6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(2.8), Inches(1.4))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = RGBColor(226, 232, 240)
    tb = s6.shapes.add_textbox(x + Inches(0.1), y + Inches(0.12), Inches(2.6), Inches(1.15))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = num_str
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = color
    p.alignment = PP_ALIGN.CENTER
    p_lbl = tf.add_paragraph()
    p_lbl.text = label_str
    p_lbl.font.size = Pt(11)
    p_lbl.font.color.rgb = C_DARK
    p_lbl.alignment = PP_ALIGN.CENTER

add_dashboard_glossary(s6)

# SLIDE 7: Summary Table 3 Months
s7 = prs.slides.add_slide(blank_layout)
set_bg(s7, C_LIGHT_BG)
add_header(s7, 'Bảng Tổng Hợp So Sánh Biến Động Chỉ Số 3 Tháng (T5 - T6 - T7)')
rows = 6
cols = 5
table_shape7 = s7.shapes.add_table(rows, cols, Inches(0.8), Inches(1.6), Inches(11.73), Inches(4.8))
t7 = table_shape7.table
sum_headers = ['Chỉ số hoạt động', 'Tháng 5/2026', 'Tháng 6/2026', 'Tháng 7/2026', 'Đánh giá xu hướng']
for c, h in enumerate(sum_headers):
    cell = t7.cell(0, c)
    cell.text = h
    cell.fill.solid()
    cell.fill.fore_color.rgb = C_NAVY
    for p in cell.text_frame.paragraphs:
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = C_WHITE

sum_data = [
    ['Tổng số ý tưởng phát sinh', '27 ý tưởng', '18 ý tưởng (-33.3%)', '16 ý tưởng (-11.1%)', '📉 Phản ánh xu hướng giảm về lượng'],
    ['Giá trị làm lợi ước tính (VNĐ)', '42.05 triệu VNĐ', '21.93 triệu VNĐ (-47.8%)', '4.08 triệu VNĐ (-81.4%)', '📉 Giá trị làm lợi chốt đợt giảm dần'],
    ['Ngân sách tiền thưởng chi trả', '8.41 triệu VNĐ', '4.39 triệu VNĐ', '0.82 triệu VNĐ', '📉 Chi trả khen thưởng tương ứng'],
    ['Tỷ lệ ý tưởng duyệt tiềm năng', '88.9%', '61.1%', '81.3%', '💡 T7 tăng nhờ 12/16 YT được tiếp nhận'],
    ['Số lượt TĐV thao tác rà soát', '147 lượt', '45 lượt (-69.4%)', '41 lượt (-8.9%)', '🚨 TĐV cần tăng cường rà soát']
]
for r, row_data in enumerate(sum_data):
    for c, val in enumerate(row_data):
        cell = t7.cell(r+1, c)
        cell.text = val
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(11)
            if c == 4:
                p.font.bold = True
                p.font.color.rgb = C_AMBER if '⚠️' in val else (C_RED if '🚨' in val or '📉' in val else C_GREEN)
            else: p.font.color.rgb = C_DARK

# SLIDE 8: Trend Chart & Workforce
s8 = prs.slides.add_slide(blank_layout)
set_bg(s8, C_LIGHT_BG)
add_header(s8, 'Xu Hướng Ý Tưởng 2026 & Biến Động Lao Động Trực Tiếp vs. Gián Tiếp')
s8.shapes.add_picture(chart_trend_path, Inches(0.8), Inches(1.6), width=Inches(5.7))
s8.shapes.add_picture(chart_depts_path, Inches(6.8), Inches(1.6), width=Inches(5.7))

tb_chart_sum = s8.shapes.add_textbox(Inches(0.8), Inches(5.6), Inches(11.7), Inches(1.4))
tf_cs = tb_chart_sum.text_frame
tf_cs.word_wrap = True
p = tf_cs.paragraphs[0]
p.text = '📌 NHẬN XÉT XU HƯỚNG T1-T7/2026:'
p.font.size = Pt(13)
p.font.bold = True
p.font.color.rgb = C_NAVY
p_notes = [
    '• Số lượng ý tưởng giảm liên tục từ đỉnh T1 (41) xuống 27 (T5), 18 (T6) và 16 (T7). Khối Gián tiếp bứt phá mạnh ở T5 (17 YT) nhờ chính sách thưởng mới.',
    '• Khối Trực tiếp sản xuất nguội lạnh (giảm từ 27 YT ở T1 xuống 8 YT ở T6-T7) là tín hiệu cần can thiệp kích hoạt lại thi đua.'
]
for note in p_notes:
    p = tf_cs.add_paragraph()
    p.text = note
    p.font.size = Pt(12)
    p.font.color.rgb = C_DARK

# SLIDE 9: KPI Table Part 1
s9 = prs.slides.add_slide(blank_layout)
set_bg(s9, C_LIGHT_BG)
add_header(s9, 'Tiến Độ Thực Hiện KPI 2026 vs Thực Tế 7T (Phần 1: Khối Phân Xưởng Sản Xuất)')
rows = 10
cols = 5
table_shape9 = s9.shapes.add_table(rows, cols, Inches(0.8), Inches(1.5), Inches(11.73), Inches(5.4))
t9 = table_shape9.table
kpi1_headers = ['Đơn vị phân xưởng', 'KPI Cả Năm 2026', 'Thực tế Lũy kế (7T)', '% Hoàn thành KPI', 'Đánh giá Tiến độ']
for c, h in enumerate(kpi1_headers):
    cell = t9.cell(0, c)
    cell.text = h
    cell.fill.solid()
    cell.fill.fore_color.rgb = C_NAVY
    for p in cell.text_frame.paragraphs:
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = C_WHITE

kpi1_data = [
    ['PX Khuôn', '12 ý tưởng', '12 ý tưởng', '100.0%', '🎉 Hoàn thành 100% chỉ tiêu cả năm'],
    ['PX Cơ điện', '10 ý tưởng', '9 ý tưởng', '90.0%', '📈 Tiến độ rất tốt (Gần đạt KPI năm)'],
    ['PX Nhiệt luyện', '40 ý tưởng', '31 ý tưởng', '77.5%', '📈 Đảm bảo tiến độ lũy kế vững chắc'],
    ['PX Mẫu Xốp', '10 ý tưởng', '6 ý tưởng', '60.0%', '📈 Đạt trên 50% chỉ tiêu cả năm'],
    ['PX Đúc 1', '10 ý tưởng', '3 ý tưởng', '30.0%', '⚠️ Tiến độ chậm so với kế hoạch năm'],
    ['Nhà máy DISA', '52 ý tưởng', '9 ý tưởng', '17.3%', '⚠️ Rất chậm so với chỉ tiêu 52 YT'],
    ['PX GCCK', '10 ý tưởng', '1 ý tưởng', '10.0%', '🚨 Tiến độ rất chậm (Mới đạt 10%)'],
    ['PX Hoàn thiện', '50 ý tưởng', '2 ý tưởng', '4.0%', '🚨 Báo động đỏ (Chỉ đạt 4.0% KPI năm)'],
    ['Tổ liệu / Khối phụ trợ', '0 ý tưởng', '1 ý tưởng', 'N/A', '💡 Phát sinh ý tưởng mới đóng góp']
]
for r, row_data in enumerate(kpi1_data):
    for c, val in enumerate(row_data):
        cell = t9.cell(r+1, c)
        cell.text = val
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(10.5)
            if c == 3: p.font.bold = True; p.font.color.rgb = C_TEAL
            elif c == 4:
                if '🏆' in val or '🎉' in val or '📈' in val: p.font.color.rgb = C_GREEN
                elif '⚠️' in val: p.font.color.rgb = C_AMBER
                else: p.font.color.rgb = C_RED
                p.font.bold = True
            else: p.font.color.rgb = C_DARK

# SLIDE 10: KPI Table Part 2
s10 = prs.slides.add_slide(blank_layout)
set_bg(s10, C_LIGHT_BG)
add_header(s10, 'Tiến Độ Thực Hiện KPI 2026 vs Thực Tế 7T (Phần 2: Khối Phòng Ban & Phụ Trợ)')
rows = 11
cols = 5
table_shape10 = s10.shapes.add_table(rows, cols, Inches(0.8), Inches(1.5), Inches(11.73), Inches(5.4))
t10 = table_shape10.table
kpi2_headers = ['Đơn vị phòng ban', 'KPI Cả Năm 2026', 'Thực tế Lũy kế (7T)', '% Hoàn thành KPI', 'Đánh giá Tiến độ']
for c, h in enumerate(kpi2_headers):
    cell = t10.cell(0, c)
    cell.text = h
    cell.fill.solid()
    cell.fill.fore_color.rgb = C_NAVY
    for p in cell.text_frame.paragraphs:
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = C_WHITE

kpi2_data = [
    ['Phòng Kiểm soát chất lượng (QC)', '15 ý tưởng', '21 ý tưởng', '140.0%', '🏆 Vượt 40% chỉ tiêu cả năm'],
    ['Phòng Kinh doanh quốc tế', '3 ý tưởng', '4 ý tưởng', '133.3%', '🎉 Hoàn thành vượt kế hoạch năm'],
    ['Thư ký ISO', '1 ý tưởng', '1 ý tưởng', '100.0%', '🎉 Hoàn thành chỉ tiêu cả năm'],
    ['Phòng Thiết bị', '100 ý tưởng', '49 ý tưởng', '49.0%', '📈 Đạt gần 50% chỉ tiêu năm (49 YT)'],
    ['Phòng Cải tiến', '15 ý tưởng', '6 ý tưởng', '40.0%', '📈 Đạt 40% chỉ tiêu cả năm'],
    ['Phòng Hành chính nhân sự', '8 ý tưởng', '2 ý tưởng', '25.0%', '⚠️ Tiến độ chậm so với kế hoạch'],
    ['Phòng Nghiên cứu & Công nghệ', '5 ý tưởng', '1 ý tưởng', '20.0%', '⚠️ Tiến độ chậm so với kế hoạch'],
    ['Phòng Kỹ thuật công nghệ', '2 ý tưởng', '0 ý tưởng', '0.0%', '🚨 Chưa phát sinh ý tưởng năm 2026'],
    ['Phòng Kinh tế kế toán', '2 ý tưởng', '0 ý tưởng', '0.0%', '🚨 Chưa phát sinh ý tưởng năm 2026'],
    ['Phòng Kế hoạch & Phòng Vật tư', '7 ý tưởng', '0 ý tưởng', '0.0%', '🚨 Chưa phát sinh ý tưởng năm 2026']
]
for r, row_data in enumerate(kpi2_data):
    for c, val in enumerate(row_data):
        cell = t10.cell(r+1, c)
        cell.text = val
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(10.5)
            if c == 3: p.font.bold = True; p.font.color.rgb = C_TEAL
            elif c == 4:
                if '🏆' in val or '🎉' in val or '📈' in val: p.font.color.rgb = C_GREEN
                elif '⚠️' in val: p.font.color.rgb = C_AMBER
                else: p.font.color.rgb = C_RED
                p.font.bold = True
            else: p.font.color.rgb = C_DARK

# SLIDE 11: Unit Grouping
s11 = prs.slides.add_slide(blank_layout)
set_bg(s11, C_LIGHT_BG)
add_header(s11, 'Phân Nhóm Tỷ Lệ Hoàn Thành KPI % Giữa Các Đơn Vị Công Ty')
groups = [
    ('🏆 Nhóm Đạt & Vượt KPI Năm Sớm', '• Phòng QC: 140.0% (21/15 YT)\n• P. KDQT: 133.3% (4/3 YT)\n• PX Khuôn: 100.0% (12/12 YT)\n• Thư ký ISO: 100.0% (1/1 YT)', C_GREEN),
    ('📈 Nhóm Tiến Độ Tốt & Đạt Chỉ Tiêu Quý', '• PX Cơ điện: 90.0% (9/10 YT)\n• PX Nhiệt luyện: 77.5% (31/40 YT)\n• PX Mẫu Xốp: 60.0% (6/10 YT)\n• Phòng Thiết bị: 49.0% (49/100 YT)', C_TEAL),
    ('🚨 Nhóm Tiến Độ Rất Chậm & Báo Động', '• Nhà máy DISA: 17.3% (9/52 YT)\n• PX GCCK: 10.0% (1/10 YT)\n• PX Hoàn thiện: 4.0% (2/50 YT)\n• 4 Phòng ban (KTCN, KTKT, Kế hoạch, Vật tư): 0%', C_RED)
]
for idx, (title, desc, color) in enumerate(groups):
    x = Inches(0.8 + idx * 3.95)
    y = Inches(1.6)
    card = s11.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(3.8), Inches(5.2))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = RGBColor(226, 232, 240)
    tb = s11.shapes.add_textbox(x + Inches(0.2), y + Inches(0.2), Inches(3.4), Inches(4.8))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = color
    p_desc = tf.add_paragraph()
    p_desc.text = f'\n{desc}'
    p_desc.font.size = Pt(12.5)
    p_desc.font.color.rgb = C_DARK

# SLIDE 12: Maintenance Status
s12 = prs.slides.add_slide(blank_layout)
set_bg(s12, C_LIGHT_BG)
add_header(s12, 'Báo Cáo Tình Trạng Cập Nhật File Duy Trì & Nhân Rộng Cải Tiến')
c1 = s12.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.6), Inches(5.6), Inches(5.2))
c1.fill.solid()
c1.fill.fore_color.rgb = C_WHITE
c1.line.color.rgb = RGBColor(226, 232, 240)
tb = s12.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(5.2), Inches(4.8))
tf = tb.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = 'Thống Kê Hồ Sơ Duy Trì & Nhân Rộng Sau Triển Khai'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_NAVY
items_tk = [
    '• Tổng số ý tưởng ghi nhận hệ thống: 455 ý tưởng',
    '• Đã hoàn thiện nghiệm thu duy trì: 178 cải tiến (Đang phát huy hiệu quả thực tế)',
    '• Nhân rộng thành công toàn công ty: 16 cải tiến (Được nhân rộng liên phân xưởng)',
    '• Tạm dừng theo dõi duy trì: 62 cải tiến',
    '• Hủy bỏ duy trì: 38 cải tiến (Do thay đổi công nghệ hoặc mẫu mã)',
    '• Cải tiến đang rà soát lập hồ sơ duy trì: 161 cải tiến'
]
for item in items_tk:
    p = tf.add_paragraph()
    p.text = f'\n{item}'
    p.font.size = Pt(12.5)
    p.font.color.rgb = C_DARK

c2 = s12.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(1.6), Inches(5.7), Inches(5.2))
c2.fill.solid()
c2.fill.fore_color.rgb = C_WHITE
c2.line.color.rgb = RGBColor(226, 232, 240)
tb2 = s12.shapes.add_textbox(Inches(7.0), Inches(1.8), Inches(5.3), Inches(4.8))
tf2 = tb2.text_frame
tf2.word_wrap = True
p = tf2.paragraphs[0]
p.text = 'Đánh Giá Tuân Thủ Cập Nhật Của Các Đơn Vị'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_NAVY
items_dt = [
    '• Đơn vị tuân thủ cập nhật file duy trì tốt nhất: PX Khuôn (83.3% bài được cập nhật đầy đủ) & PX Mẫu Xốp (83.3%).',
    '• Đơn vị gặp nút thắt tồn đọng hồ sơ: Phòng QC (Nhiều ý tưởng nhất nhưng mới chốt duy trì 11.8% do nghẽn khâu lập A3 và đo đếm thực tế).',
    '• Đơn vị cần đôn đốc: P. Thiết bị & PX Nhiệt luyện cần đẩy nhanh tiến độ xác minh hồ sơ duy trì.'
]
for item in items_dt:
    p = tf2.add_paragraph()
    p.text = f'\n{item}'
    p.font.size = Pt(12.5)
    p.font.color.rgb = C_DARK

# SLIDE 13: TĐV Actions (ACCORDING TO CROSS-REFERENCED AUDIT WITH PENDING REWARDED IDEAS)
s13 = prs.slides.add_slide(blank_layout)
set_bg(s13, C_LIGHT_BG)
add_header(s13, 'Thống Kê Thao Tác Rà Soát Giám Sát Của Trưởng Đơn Vị (T5 - T6 - T7)')

rows = 8
cols = 6
table_shape13 = s13.shapes.add_table(rows, cols, Inches(0.8), Inches(1.5), Inches(11.73), Inches(4.7))
t13 = table_shape13.table

# Set Column Widths
t13.columns[0].width = Inches(2.6)
t13.columns[1].width = Inches(1.1)
t13.columns[2].width = Inches(1.1)
t13.columns[3].width = Inches(1.1)
t13.columns[4].width = Inches(1.2)
t13.columns[5].width = Inches(4.63)

tdv_headers = ['Đơn vị tiêu biểu', 'Thao tác T5', 'Thao tác T6', 'Thao tác T7', 'Bài chờ TĐV', 'Đánh giá & Đối soát Trách nhiệm TĐV']
for c, h in enumerate(tdv_headers):
    cell = t13.cell(0, c)
    cell.text = h
    cell.fill.solid()
    cell.fill.fore_color.rgb = C_NAVY
    for p in cell.text_frame.paragraphs:
        p.font.size = Pt(10.5)
        p.font.bold = True
        p.font.color.rgb = C_WHITE

tdv_data = [
    ['Phòng Thiết bị', '40 lượt', '1 lượt', '0 lượt', '16 bài', '🚨 Lơ là rà soát T6-T7 (Tồn đọng lớn 16 bài đã khen thưởng)'],
    ['Nhà máy DISA', '0 lượt', '0 lượt', '0 lượt', '5 bài', '🚨 Thiếu sát sao quản lý (0 lượt thao tác dù có 5 bài chờ chốt)'],
    ['PX Nhiệt luyện', '4 lượt', '0 lượt', '0 lượt', '3 bài', '🚨 Dừng rà soát T6-T7 (Còn 3 bài khen thưởng chưa đổi trạng thái)'],
    ['PX Cơ điện', '0 lượt', '0 lượt', '27 lượt', '0 bài', '🏆 Bứt phá mạnh nhất T7 (TĐV quyết liệt rà soát hệ thống)'],
    ['Phòng QC', '5 lượt', '23 lượt', '8 lượt', '1 bài', '🏆 Duy trì rà soát thường xuyên cao nhất khối phòng ban'],
    ['PX Hoàn thiện & Mẫu Xốp', '15 lượt', '13 lượt', '0 lượt', '1-3 bài', '⚠️ TĐV chững lại thao tác rà soát trong Tháng 7'],
    ['Các Đơn vị khác (KTKT, KTCN, Vật tư)', '0 lượt', '0 lượt', '0 lượt', '0 bài', '💡 Chưa phát sinh ý tưởng cần rà soát (Không đánh giá lơ là)']
]

for r, row_data in enumerate(tdv_data):
    for c, val in enumerate(row_data):
        cell = t13.cell(r+1, c)
        cell.text = val
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(10)
            if c == 4:
                p.font.bold = True
                p.font.color.rgb = C_RED if val != '0 bài' else C_GREEN
            elif c == 5:
                p.font.bold = True
                p.font.color.rgb = C_GREEN if '🏆' in val else (C_AMBER if '⚠️' in val else (C_RED if '🚨' in val else C_DARK))
            else:
                p.font.color.rgb = C_DARK

# Bottom Principle Note Callout Box for Slide 13
box13 = s13.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(6.35), Inches(11.73), Inches(0.85))
box13.fill.solid()
box13.fill.fore_color.rgb = C_WHITE
box13.line.color.rgb = C_TEAL
box13.line.width = Pt(1.0)

tb13 = s13.shapes.add_textbox(Inches(0.9), Inches(6.38), Inches(11.5), Inches(0.8))
tf13 = tb13.text_frame
tf13.word_wrap = True

p = tf13.paragraphs[0]
p.text = '📌 QUY TẮC ĐÁNH GIÁ Ý THỨC QUẢN LÝ CỦA TRƯỞNG ĐƠN VỊ (TĐV):'
p.font.size = Pt(10.5)
p.font.bold = True
p.font.color.rgb = C_NAVY

p1 = tf13.add_paragraph()
p1.text = '• Kết hợp đối soát giữa lượt thao tác (sheet TDV Quan ly cai tien) với số bài tồn đọng (sheet Cải tiến đã khen thưởng mà TĐV chưa cập nhật).\n• Chỉ kết luận TĐV thiếu sát sao khi đơn vị CÓ bài tồn đọng chờ chốt nhưng TĐV không thao tác (như P. Thiết bị, DISA). Đơn vị chưa có bài mới (0 thao tác, 0 tồn đọng) không bị kết luận là lơ là.'
p1.font.size = Pt(9.5)
p1.font.color.rgb = C_DARK

# SLIDE 14: Commendation T5
s14 = prs.slides.add_slide(blank_layout)
set_bg(s14, C_LIGHT_BG)
add_header(s14, 'Vinh Danh Tập Thể & Cá Nhân Xuất Sắc — THÁNG 5/2026')
c1 = s14.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.6), Inches(5.6), Inches(5.2))
c1.fill.solid()
c1.fill.fore_color.rgb = C_WHITE
c1.line.color.rgb = RGBColor(226, 232, 240)
tb = s14.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(5.2), Inches(4.8))
tf = tb.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = '🏆 Tập Thể Xuất Sắc Tháng 5'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_NAVY
tt_t5 = [
    '• Top 1: Phòng Kiểm soát chất lượng (QC) — 12 ý tưởng gửi lên',
    '• Top 2: Phòng Thiết bị — 4 ý tưởng gửi lên',
    '• Top 3: Nhà máy DISA — 3 ý tưởng gửi lên',
    '• Đồng hạng: PX Khuôn (2 YT) & Phòng NC&CN (2 YT)'
]
for item in tt_t5:
    p = tf.add_paragraph()
    p.text = f'\n{item}'
    p.font.size = Pt(13)
    p.font.color.rgb = C_DARK

c2 = s14.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(1.6), Inches(5.7), Inches(5.2))
c2.fill.solid()
c2.fill.fore_color.rgb = C_WHITE
c2.line.color.rgb = RGBColor(226, 232, 240)
tb2 = s14.shapes.add_textbox(Inches(7.0), Inches(1.8), Inches(5.3), Inches(4.8))
tf2 = tb2.text_frame
tf2.word_wrap = True
p = tf2.paragraphs[0]
p.text = '🌟 Top Cá Nhân Xuất Sắc Tháng 5'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_NAVY
for rank, name, dept, cnt in top_t5:
    p = tf2.add_paragraph()
    p.text = f'\n• Top {rank}: {name} ({dept}) — {cnt} ý tưởng'
    p.font.size = Pt(13)
    p.font.color.rgb = C_TEAL if rank <= 3 else C_DARK
    p.font.bold = True if rank <= 3 else False

# SLIDE 15: Commendation T6
s15 = prs.slides.add_slide(blank_layout)
set_bg(s15, C_LIGHT_BG)
add_header(s15, 'Vinh Danh Tập Thể & Cá Nhân Xuất Sắc — THÁNG 6/2026')
c1 = s15.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.6), Inches(5.6), Inches(5.2))
c1.fill.solid()
c1.fill.fore_color.rgb = C_WHITE
c1.line.color.rgb = RGBColor(226, 232, 240)
tb = s15.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(5.2), Inches(4.8))
tf = tb.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = '🏆 Tập Thể Xuất Sắc Tháng 6'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_NAVY
tt_t6 = [
    '• Top 1: Phòng Thiết bị — 5 ý tưởng gửi lên',
    '• Top 2: PX Nhiệt luyện — 4 ý tưởng gửi lên',
    '• Top 3: PX Cơ điện — 3 ý tưởng gửi lên',
    '• Top 4: Phòng Kiểm soát chất lượng (QC) — 3 ý tưởng gửi lên'
]
for item in tt_t6:
    p = tf.add_paragraph()
    p.text = f'\n{item}'
    p.font.size = Pt(13)
    p.font.color.rgb = C_DARK

c2 = s15.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(1.6), Inches(5.7), Inches(5.2))
c2.fill.solid()
c2.fill.fore_color.rgb = C_WHITE
c2.line.color.rgb = RGBColor(226, 232, 240)
tb2 = s15.shapes.add_textbox(Inches(7.0), Inches(1.8), Inches(5.3), Inches(4.8))
tf2 = tb2.text_frame
tf2.word_wrap = True
p = tf2.paragraphs[0]
p.text = '🌟 Top Cá Nhân Xuất Sắc Tháng 6'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_NAVY
for rank, name, dept, cnt in top_t6:
    p = tf2.add_paragraph()
    p.text = f'\n• Top {rank}: {name} ({dept}) — {cnt} ý tưởng'
    p.font.size = Pt(13)
    p.font.color.rgb = C_TEAL if rank <= 3 else C_DARK
    p.font.bold = True if rank <= 3 else False

# SLIDE 16: Commendation T7
s16 = prs.slides.add_slide(blank_layout)
set_bg(s16, C_LIGHT_BG)
add_header(s16, 'Vinh Danh Tập Thể & Cá Nhân Xuất Sắc — THÁNG 7/2026')
c1 = s16.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.6), Inches(5.6), Inches(5.2))
c1.fill.solid()
c1.fill.fore_color.rgb = C_WHITE
c1.line.color.rgb = RGBColor(226, 232, 240)
tb = s16.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(5.2), Inches(4.8))
tf = tb.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = '🏆 Tập Thể Xuất Sắc Tháng 7'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_NAVY
tt_t7 = [
    '• Tập thể bứt phá rà soát: PX Cơ điện — Bứt phá 27 lượt TĐV thao tác rà soát hệ thống',
    '• Top 1 Số lượng: Phòng Kiểm soát chất lượng (QC) — 4 ý tưởng gửi lên',
    '• Top 2 Số lượng: Phòng Kinh doanh quốc tế — 4 ý tưởng chất lượng cao',
    '• Top 3 Số lượng: Phòng Thiết bị — 3 ý tưởng gửi lên'
]
for item in tt_t7:
    p = tf.add_paragraph()
    p.text = f'\n{item}'
    p.font.size = Pt(13)
    p.font.color.rgb = C_DARK

c2 = s16.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(1.6), Inches(5.7), Inches(5.2))
c2.fill.solid()
c2.fill.fore_color.rgb = C_WHITE
c2.line.color.rgb = RGBColor(226, 232, 240)
tb2 = s16.shapes.add_textbox(Inches(7.0), Inches(1.8), Inches(5.3), Inches(4.8))
tf2 = tb2.text_frame
tf2.word_wrap = True
p = tf2.paragraphs[0]
p.text = '🌟 Top Cá Nhân Xuất Sắc Tháng 7'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_NAVY
for rank, name, dept, cnt in top_t7:
    p = tf2.add_paragraph()
    p.text = f'\n• Top {rank}: {name} ({dept}) — {cnt} ý tưởng'
    p.font.size = Pt(13)
    p.font.color.rgb = C_TEAL if rank <= 3 else C_DARK
    p.font.bold = True if rank <= 3 else False

# SLIDE 17: Achievements vs Shortcomings
s17 = prs.slides.add_slide(blank_layout)
set_bg(s17, C_LIGHT_BG)
add_header(s17, 'Đánh Giá Tổng Kết 3 Tháng: Nhận Xét Điểm Đạt & Điểm Chưa Đạt')
c1 = s17.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.6), Inches(5.6), Inches(5.2))
c1.fill.solid()
c1.fill.fore_color.rgb = C_WHITE
c1.line.color.rgb = C_GREEN
tb = s17.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(5.2), Inches(4.8))
tf = tb.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = '🟢 NHỮNG ĐIỂM ĐẠT (ĐIỂM SÁNG)'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_GREEN
dat_items = [
    '• Chính sách thưởng mới (17k/điểm) phát huy hiệu quả kích thích khối Gián tiếp bứt phá (đạt đỉnh T5 với 17 YT).',
    '• 3 Đơn vị vượt/đạt chỉ tiêu KPI cả năm sớm: Phòng QC (140%), P. KDQT (133.3%) & PX Khuôn (100%).',
    '• TĐV một số phân xưởng thể hiện tính chủ động quản lý cao (PX Cơ điện bứt phá 27 lượt T7, Phòng QC 23 lượt T6).'
]
for item in dat_items:
    p = tf.add_paragraph()
    p.text = f'\n{item}'
    p.font.size = Pt(12.5)
    p.font.color.rgb = C_DARK

c2 = s17.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(1.6), Inches(5.7), Inches(5.2))
c2.fill.solid()
c2.fill.fore_color.rgb = C_WHITE
c2.line.color.rgb = C_RED
tb2 = s17.shapes.add_textbox(Inches(7.0), Inches(1.8), Inches(5.3), Inches(4.8))
tf2 = tb2.text_frame
tf2.word_wrap = True
p = tf2.paragraphs[0]
p.text = '🔴 NHỮNG ĐIỂM CHƯA ĐẠT (ĐIỂM TỐI)'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_RED
chua_dat_items = [
    '• Số lượng ý tưởng giảm liên tục qua 3 tháng (T5: 27 ➔ T6: 18 ➔ T7: 16). Khối Trực tiếp nguội lạnh (chỉ 8 YT/tháng).',
    '• Lệch pha tiến độ lớn: PX Hoàn thiện mới đạt 4.0% KPI năm (2/50 YT), DISA đạt 17.3% (9/52 YT), 4 phòng ban đạt 0%.',
    '• Tồn đọng 30 cải tiến đã khen thưởng (P. Thiết bị 16 bài, DISA 5 bài, v.v.) nhưng TĐV chưa đổi trạng thái khen thưởng.'
]
for item in chua_dat_items:
    p = tf2.add_paragraph()
    p.text = f'\n{item}'
    p.font.size = Pt(12.5)
    p.font.color.rgb = C_DARK

# SLIDE 18: Lessons Learned
s18 = prs.slides.add_slide(blank_layout)
set_bg(s18, C_LIGHT_BG)
add_header(s18, 'Rút Ra Bài Học Kinh Nghiệm Quản Lý Hoạt Động Cải Tiến')
lessons = [
    ('💡 Bài học 1: Trách nhiệm và vai trò của Trưởng Đơn vị', 'Phong trào cải tiến tại đơn vị phụ thuộc 80% vào sự quyết liệt đôn đốc của TĐV. Cần đối soát lượt thao tác TĐV với số bài tồn đọng để đánh giá thi đua công bằng.', C_TEAL),
    ('💡 Bài học 2: Can thiệp trực tiếp vào đơn vị nghẽn tiến độ', 'Không thể chỉ chờ đợi đơn vị tự phát sinh ý tưởng. Tổ Cải tiến cần làm việc trực tiếp với PX Hoàn thiện & DISA để tìm vướng mắc kỹ thuật.', C_GREEN),
    ('💡 Bài học 3: Chuẩn hóa khâu lập báo cáo A3 & Tính giá trị làm lợi', 'Nút thắt nghiệm thu nằm ở khâu tính toán giá trị làm lợi thực tế. Cần đơn giản hóa mẫu A3 và ban hành công thức tính chuẩn cho từng dạng bài.', C_AMBER)
]
for idx, (title, desc, color) in enumerate(lessons):
    x = Inches(0.8)
    y = Inches(1.6 + idx * 1.8)
    card = s18.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(11.73), Inches(1.6))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = RGBColor(226, 232, 240)
    tb = s18.shapes.add_textbox(x + Inches(0.25), y + Inches(0.15), Inches(11.2), Inches(1.3))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = color
    p_desc = tf.add_paragraph()
    p_desc.text = f'\n{desc}'
    p_desc.font.size = Pt(12.5)
    p_desc.font.color.rgb = C_DARK

# SLIDE 19: Action Plan
s19 = prs.slides.add_slide(blank_layout)
set_bg(s19, C_LIGHT_BG)
add_header(s19, 'Kế Hoạch Hành Động Trọng Tâm Tháo Gỡ Nút Thắt (Quý 3 & H2-2026)')
actions = [
    ('🚀 1. Siết chặt rà soát TĐV & Xử lý tồn đọng', 'Yêu cầu TĐV P. Thiết bị (16 bài) & DISA (5 bài) rà soát chốt 30 bài tồn đọng đã khen thưởng trên hệ thống.', C_TEAL),
    ('🚀 2. Kích hoạt lại Lao động Trực tiếp sản xuất', 'Phát động chương trình thi đua ngắn hạn có thưởng nóng tại phân xưởng trong Quý 3 để khơi dậy nhiệt huyết của công nhân trực tiếp.', C_GREEN),
    ('🚀 3. Hỗ trợ nhóm 0% & Tiến độ rất chậm', 'Tổ Cải tiến trực tiếp làm việc tháo gỡ khó khăn cho DISA (17.3%), PX Hoàn thiện (4.0%) và 4 phòng ban chưa có ý tưởng năm 2026.', C_AMBER),
    ('🚀 4. Chuẩn hóa File duy trì & Ứng dụng Trợ lý AI', 'Hướng dẫn TĐV chuẩn hóa hồ sơ duy trì, tính toán giá trị làm lợi thực tế và áp dụng Trợ lý AI vào trang gửi ý tưởng.', C_RED)
]
for idx, (title, desc, color) in enumerate(actions):
    col = idx % 2
    row = idx // 2
    x = Inches(0.8 + col * 5.9)
    y = Inches(1.6 + row * 2.6)
    card = s19.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(5.6), Inches(2.3))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = color
    card.line.width = Pt(1.5)
    tb = s19.shapes.add_textbox(x + Inches(0.25), y + Inches(0.2), Inches(5.1), Inches(1.9))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = color
    p_desc = tf.add_paragraph()
    p_desc.text = f'\n{desc}'
    p_desc.font.size = Pt(12.5)
    p_desc.font.color.rgb = C_DARK

output_pptx = os.path.join(REPORTS_DIR, 'Bao_Cao_Cai_Tien_Tong_Hop_3_Thang_5_6_7_2026.pptx')
prs.save(output_pptx)
print('SUCCESSFULLY GENERATED PPTX WITH CROSS-REFERENCED TDV AUDIT AT:', output_pptx)
