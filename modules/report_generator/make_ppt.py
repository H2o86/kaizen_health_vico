import os
import requests
import io
import openpyxl
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

import sys
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '../../')))
from core import gsheet_sync

# Set Matplotlib Style
plt.style.use('seaborn-v0_8-whitegrid' if 'seaborn-v0_8-whitegrid' in plt.style.available else 'default')
plt.rcParams['font.sans-serif'] = ['DejaVu Sans', 'Arial', 'Tahoma']
plt.rcParams['axes.edgecolor'] = '#CBD5E1'
plt.rcParams['axes.linewidth'] = 0.8

print("=== RUNNING MAKE_PPT.PY (MODULES/REPORT_GENERATOR) ===")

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
    print(f"Warning: Could not fetch live Google Sheet ({e}). Using local fallback if available.")

if excel_bytes is None:
    if os.path.exists(LOCAL_FALLBACK):
        with open(LOCAL_FALLBACK, "rb") as f:
            excel_bytes = f.read()
        print("Loaded data from local fallback file.")
    else:
        raise FileNotFoundError("Neither live Google Sheet nor local fallback file is available!")

xl = pd.ExcelFile(io.BytesIO(excel_bytes))
print("Available sheets:", xl.sheet_names)

# Dynamic Top Personnel Extraction from Data Sheet up to T7
df_data_all = pd.read_excel(io.BytesIO(excel_bytes), sheet_name="Data")
if 'Họ và tên' in df_data_all.columns and 'Đơn vị' in df_data_all.columns:
    df_data_all['Ngày gửi_dt'] = pd.to_datetime(df_data_all['Ngày gửi'], errors='coerce')
    df_t7_all = df_data_all[df_data_all['Ngày gửi_dt'].dt.month <= 7]
    top_counts_t7 = df_t7_all['Họ và tên'].value_counts()
    top_people_data_dynamic = []
    for rank, (name, count) in enumerate(top_counts_t7.head(10).items(), 1):
        depts_in_data = df_t7_all[df_t7_all['Họ và tên'] == name]['Đơn vị'].value_counts().to_dict()
        main_dept = list(depts_in_data.keys())[0] if depts_in_data else "Chưa rõ"
        rank_str = f"🥇 Top 1" if rank == 1 else (f"🥈 Top 2" if rank == 2 else (f"🥉 Top 3" if rank == 3 else f"Top {rank}"))
        top_people_data_dynamic.append([rank_str, name, main_dept, f"{count} ý tưởng"])
else:
    top_people_data_dynamic = []

# -------------------------------------------------------------
# 2. GENERATE HIGH-RES CHARTS
# -------------------------------------------------------------
# Chart 1: Monthly Trend 2026 (Line chart)
months_2026 = ['T1', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7', 'T8']
ideas_2026 = [41, 19, 20, 24, 27, 18, 16, 1]

fig, ax = plt.subplots(figsize=(7, 3.8), dpi=300)
ax.plot(months_2026, ideas_2026, marker='o', linewidth=2.5, markersize=8, color='#0EA5E9', label='Số lượng ý tưởng')
ax.fill_between(months_2026, ideas_2026, color='#0EA5E9', alpha=0.15)

for i, txt in enumerate(ideas_2026):
    ax.annotate(str(txt), (months_2026[i], ideas_2026[i]+1.5), ha='center', va='bottom', fontsize=10, fontweight='bold', color='#0F172A')

ax.set_title('Xu Hướng Ý Tưởng Tường Tháng Năm 2026', fontsize=12, fontweight='bold', color='#0F172A', pad=12)
ax.set_ylim(0, 50)
ax.grid(True, linestyle='--', alpha=0.5)
ax.spines['top'].set_visible(False)
ax.spines['right'].set_visible(False)
plt.tight_layout()
chart_trend_path = os.path.join(CHARTS_DIR, "chart_trend_2026.png")
plt.savefig(chart_trend_path, bbox_inches='tight')
plt.close()

# Chart 2: Top Departments (Horizontal Bar Chart)
depts_top = ['P. Thiết bị', 'PX Nhiệt luyện', 'PX Hoàn thiện', 'P. QC', 'PX Khuôn', 'NM DISA', 'P. HCNS', 'PX Cơ điện', 'P. Cải tiến', 'PX Đúc 1']
dept_counts = [83, 68, 56, 38, 31, 29, 29, 28, 22, 12]

fig, ax = plt.subplots(figsize=(7, 3.8), dpi=300)
bars = ax.barh(depts_top[::-1], dept_counts[::-1], color='#0284C7', height=0.65)
for bar in bars:
    w = bar.get_width()
    ax.text(w + 1, bar.get_y() + bar.get_height()/2, f'{int(w)}', ha='left', va='center', fontsize=9.5, fontweight='bold', color='#0F172A')

ax.set_title('Top 10 Phòng Ban Có Nhiều Ý Tưởng Nhất (Lũy Kế)', fontsize=12, fontweight='bold', color='#0F172A', pad=12)
ax.set_xlim(0, 95)
ax.grid(True, axis='x', linestyle='--', alpha=0.5)
ax.spines['top'].set_visible(False)
ax.spines['right'].set_visible(False)
plt.tight_layout()
chart_depts_path = os.path.join(CHARTS_DIR, "chart_top_depts.png")
plt.savefig(chart_depts_path, bbox_inches='tight')
plt.close()

# Chart 3: Dual-Axis Efficiency Chart ([Bảng 2] Hiệu quả theo Đơn vị)
depts_eff = [
    'PX Hoàn thiện', 'PX Khuôn', 'Phòng Thiết bị', 'Nhà máy DISA', 
    'PX Nhiệt luyện', 'P. QC', 'Phòng Cải tiến', 'PX Đúc 1', 
    'PX Mẫu Xốp', 'PX GCCK', 'PX Cơ điện', 'P. KTCN', 
    'P. NC&CN', 'P. HCNS', 'Phòng Vật tư', 'P. KDQT'
]
counts_eff = [56, 31, 83, 29, 68, 38, 22, 12, 8, 10, 28, 8, 6, 29, 3, 9]
savings_eff = [122, 118, 115, 48, 42, 31, 17, 14, 11, 9, 7, 1, 1, 1, 1, 0.5]

fig, ax1 = plt.subplots(figsize=(11, 4.3), dpi=300)
ax2 = ax1.twinx()
bars = ax2.bar(depts_eff, counts_eff, color='#38BDF8', alpha=0.65, width=0.45, label='Số lượng ý tưởng')
ax2.set_ylabel('Số lượng ý tưởng gửi lên', color='#0284C7', fontsize=11, fontweight='bold')
ax2.tick_params(axis='y', labelcolor='#0284C7')
ax2.set_ylim(0, 100)
ax2.grid(False)

line = ax1.plot(depts_eff, savings_eff, color='#EF4444', marker='o', linewidth=2.5, markersize=7, label='Tổng giá trị làm lợi (Triệu VNĐ)')
ax1.set_ylabel('Tổng giá trị làm lợi (Triệu VNĐ)', color='#EF4444', fontsize=11, fontweight='bold')
ax1.tick_params(axis='y', labelcolor='#EF4444')
ax1.set_ylim(0, 150)
ax1.grid(True, linestyle='--', alpha=0.5)

for idx, bar in enumerate(bars):
    h = bar.get_height()
    ax2.text(bar.get_x() + bar.get_width()/2., h + 1.5, f'{int(h)}', ha='center', va='bottom', fontsize=8.5, fontweight='bold', color='#0369A1')

for idx, val in enumerate(savings_eff):
    if val >= 5:
        ax1.annotate(f'{val:.0f}M', (depts_eff[idx], val + 3), ha='center', va='bottom', fontsize=8.5, fontweight='bold', color='#B91C1C')

ax1.set_xticks(range(len(depts_eff)))
ax1.set_xticklabels(depts_eff, rotation=35, ha='right', fontsize=9, fontweight='bold')
plt.title('HỆ THỐNG HIỆU QUẢ THEO ĐƠN VỊ: SỐ LƯỢNG Ý TƯỞNG VS. GIÁ TRỊ LÀM LỢI (VNĐ)', fontsize=12, fontweight='bold', color='#0F172A', pad=12)
plt.tight_layout()
chart_eff_path = os.path.join(CHARTS_DIR, "chart_efficiency_dual_axis.png")
plt.savefig(chart_eff_path, bbox_inches='tight')
plt.close()

# -------------------------------------------------------------
# 3. BUILD POWERPOINT PRESENTATION (16:9 Widescreen)
# -------------------------------------------------------------
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Color System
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

def add_header(slide, title_text, category_text='BÁO CÁO HOẠT ĐỘNG CẢI TIẾN KAIZEN'):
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

print("Building Slides...")

# =============================================================
# SLIDE 1: Title Slide (Dark Theme)
# =============================================================
s1 = prs.slides.add_slide(blank_layout)
set_bg(s1, C_NAVY)

tb1 = s1.shapes.add_textbox(Inches(1.0), Inches(2.0), Inches(11.3), Inches(3.5))
tf1 = tb1.text_frame
tf1.word_wrap = True

p = tf1.paragraphs[0]
p.text = 'BÁO CÁO KẾT QUẢ HOẠT ĐỘNG CẢI TIẾN KAIZEN'
p.font.size = Pt(28)
p.font.bold = True
p.font.color.rgb = C_WHITE

p2 = tf1.add_paragraph()
p2.text = 'THÁNG 07/2026 (SO SÁNH THÁNG 06/2026)'
p2.font.size = Pt(40)
p2.font.bold = True
p2.font.color.rgb = C_TEAL

p3 = tf1.add_paragraph()
p3.text = 'Tổng quan Chỉ số Hoạt động, Đánh giá Tiến độ KPI, Tình trạng Duy trì Đơn vị & Tuyên dương Tiêu biểu'
p3.font.size = Pt(15)
p3.font.color.rgb = RGBColor(203, 213, 225)

tb_sub = s1.shapes.add_textbox(Inches(1.0), Inches(5.8), Inches(11.3), Inches(1.0))
tf_sub = tb_sub.text_frame
p4 = tf_sub.paragraphs[0]
p4.text = 'Báo cáo bởi: Phòng Cải tiến | Dữ liệu thời gian thực: Google Sheets'
p4.font.size = Pt(13)
p4.font.color.rgb = C_TEAL

# =============================================================
# SLIDE 2: Table of Contents
# =============================================================
s2 = prs.slides.add_slide(blank_layout)
set_bg(s2, C_LIGHT_BG)
add_header(s2, 'Nội Dung Trình Bày Báo Cáo Tổng Quan')

topics = [
    ('01', 'So Sánh Chỉ Số Tháng (MoM)', 'Đánh giá biến động Tháng 7 vs. Tháng 6/2026'),
    ('02', 'Tổng Quan Trạng Thái Ý Tưởng', 'Bảng chỉ số 12 ô tổng quan toàn hệ thống'),
    ('03', 'Biểu Đồ Xu Hướng 2026 & Top Đơn Vị', 'Xu hướng ý tưởng T1-T8 & Top 10 Phòng ban'),
    ('04', 'Hiệu Quả Kinh Tế Theo Đơn Vị', 'So sánh Số lượng ý tưởng vs. Tổng giá trị làm lợi VNĐ'),
    ('05', 'Tiến Độ KPI Đăng Ký vs Thực Tế 2026', 'Thống kê chi tiết Đăng ký vs. Hoàn thành vs. % Đạt KPI'),
    ('06', 'Tình Trạng Theo Dõi Duy Trì', 'Thống kê tình trạng duy trì / mở rộng cải tiến theo Đơn vị'),
    ('07', 'Giám Sát TĐV & Tồn Đọng Khen Thưởng', 'Thao tác rà soát H2:L21 & 27 ý tưởng chờ đổi trạng thái'),
    ('08', 'Cơ Cấu Lao Động & Top Cá Nhân', 'Tỷ lệ Lao động Trực tiếp/Gián tiếp & Top 10 Người xuất sắc')
]

for idx, (num, title, desc) in enumerate(topics):
    col = idx % 2
    row = idx // 2
    x = Inches(0.8 + col * 5.9)
    y = Inches(1.6 + row * 1.3)
    
    card = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(5.6), Inches(1.1))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = RGBColor(226, 232, 240)
    
    tb = s2.shapes.add_textbox(x + Inches(0.15), y + Inches(0.1), Inches(5.3), Inches(0.9))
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

# =============================================================
# SLIDE 3: Executive MoM Comparison Dashboard Cards
# =============================================================
s3 = prs.slides.add_slide(blank_layout)
set_bg(s3, C_LIGHT_BG)
add_header(s3, 'So Sánh Chỉ Số Tháng: Tháng 7/2026 vs. Tháng 6/2026')

mom_cards = [
    ('Tổng số ý tưởng', '16', '📉 -2 (-11.1%)', 'So với kỳ trước: 18 ý tưởng (T6)', C_RED),
    ('Ý tưởng tiềm năng / triển khai', '14', '📈 +7 (+100.0%)', 'So với kỳ trước: 7 ý tưởng (T6)', C_GREEN),
    ('Tỷ lệ triển khai thành công', '87.5%', '📈 +48.6%', 'So với kỳ trước: 38.9% (T6)', C_GREEN),
    ('Giá trị làm lợi', '4.08M', '📉 -17.85M (-81.4%)', 'So với kỳ trước: 21.93M VNĐ (T6)', C_TEAL),
    ('Tổng tiền thưởng', '0.816M', '📉 -3.57M (-81.4%)', 'So với kỳ trước: 4.386M VNĐ (T6)', C_TEAL),
    ('Tỷ lệ thay đổi tiền thưởng', '-81.4%', '📉 -81.4%', 'Thay đổi so với kỳ trước (T6)', C_RED)
]

for idx, (title, main_val, change_val, note, val_color) in enumerate(mom_cards):
    col = idx % 4 if idx < 4 else (idx - 4) % 2
    row = 0 if idx < 4 else 1
    
    if row == 0:
        x = Inches(0.8 + col * 2.95)
        w = Inches(2.8)
    else:
        x = Inches(0.8 + col * 5.9)
        w = Inches(5.75)
        
    y = Inches(1.6 + row * 2.7)
    
    card = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, Inches(2.4))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = RGBColor(226, 232, 240)
    
    tb = s3.shapes.add_textbox(x + Inches(0.2), y + Inches(0.15), w - Inches(0.4), Inches(2.1))
    tf = tb.text_frame
    tf.word_wrap = True
    
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = C_NAVY
    
    p_val = tf.add_paragraph()
    p_val.text = main_val
    p_val.font.size = Pt(28)
    p_val.font.bold = True
    p_val.font.color.rgb = val_color
    
    p_chg = tf.add_paragraph()
    p_chg.text = change_val
    p_chg.font.size = Pt(12)
    p_chg.font.bold = True
    p_chg.font.color.rgb = C_RED if '📉' in change_val else (C_GREEN if '📈' in change_val else C_GRAY)
    
    p_note = tf.add_paragraph()
    p_note.text = note
    p_note.font.size = Pt(11)
    p_note.font.color.rgb = C_GRAY

# =============================================================
# SLIDE 4: Overall Operations 12-Card Grid
# =============================================================
s4 = prs.slides.add_slide(blank_layout)
set_bg(s4, C_LIGHT_BG)
add_header(s4, 'Tổng Quan Các Chỉ Số Hoạt Động Cải Tiến (Toàn Hệ Thống)')

grid_cards = [
    ('455', 'Tổng số ý tưởng', C_TEAL),
    ('855.128.594 đ', 'Tổng giá trị làm lợi ước tính', C_RED),
    ('11', 'Ý tưởng chờ phê duyệt', C_AMBER),
    ('79', 'Ý tưởng được duyệt triển khai', C_GREEN),
    ('0', 'Ý tưởng chờ triển khai', C_GRAY),
    ('28', 'Ý tưởng đang triển khai', C_TEAL),
    ('0', 'Ý tưởng đang lập báo cáo A3', C_AMBER),
    ('0%', 'Tỷ lệ triển khai thành công', C_GREEN),
    ('18', 'Ý tưởng chờ thưởng 50k', C_AMBER),
    ('399', 'Ý tưởng đã thưởng 50k', C_GREEN),
    ('0', 'Ý tưởng chờ thưởng kaizen', C_AMBER),
    ('212', 'Ý tưởng đã thưởng kaizen', C_GREEN)
]

for idx, (num_str, label_str, color) in enumerate(grid_cards):
    col = idx % 4
    row = idx // 4
    x = Inches(0.8 + col * 2.95)
    y = Inches(1.6 + row * 1.8)
    
    card = s4.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(2.8), Inches(1.6))
    card.fill.solid()
    card.fill.fore_color.rgb = C_WHITE
    card.line.color.rgb = RGBColor(226, 232, 240)
    
    tb = s4.shapes.add_textbox(x + Inches(0.1), y + Inches(0.15), Inches(2.6), Inches(1.3))
    tf = tb.text_frame
    tf.word_wrap = True
    
    p = tf.paragraphs[0]
    p.text = num_str
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = color
    p.alignment = PP_ALIGN.CENTER
    
    p_lbl = tf.add_paragraph()
    p_lbl.text = label_str
    p_lbl.font.size = Pt(12)
    p_lbl.font.color.rgb = C_DARK
    p_lbl.alignment = PP_ALIGN.CENTER

# =============================================================
# SLIDE 5: 2026 Monthly Trend & Top Departments Charts
# =============================================================
s5 = prs.slides.add_slide(blank_layout)
set_bg(s5, C_LIGHT_BG)
add_header(s5, 'Phân Tích Xu Hướng Ý Tưởng 2026 & Top Phòng Ban Dẫn Đầu')

s5.shapes.add_picture(chart_trend_path, Inches(0.8), Inches(1.6), width=Inches(5.7))
s5.shapes.add_picture(chart_depts_path, Inches(6.8), Inches(1.6), width=Inches(5.7))

tb_chart_sum = s5.shapes.add_textbox(Inches(0.8), Inches(5.6), Inches(11.7), Inches(1.4))
tf_cs = tb_chart_sum.text_frame
tf_cs.word_wrap = True
p = tf_cs.paragraphs[0]
p.text = '📌 NHẬN XÉT XU HƯỚNG:'
p.font.size = Pt(13)
p.font.bold = True
p.font.color.rgb = C_NAVY

p_notes = [
    '• Số lượng ý tưởng phát sinh cao điểm vào T1/2026 (41 ý tưởng) và duy trì trung bình 20 ý tưởng/tháng giai đoạn T2-T5.',
    '• Khối sản xuất (P. Thiết bị, PX Nhiệt luyện, PX Hoàn thiện) tiếp tục chiếm trên 45% tổng lượng ý tưởng đóng góp toàn công ty.'
]
for note in p_notes:
    p = tf_cs.add_paragraph()
    p.text = note
    p.font.size = Pt(12)
    p.font.color.rgb = C_DARK

# =============================================================
# SLIDE 6: Dual-Axis Department Efficiency Chart ([Bảng 2] SVG Integration)
# =============================================================
s6_eff = prs.slides.add_slide(blank_layout)
set_bg(s6_eff, C_LIGHT_BG)
add_header(s6_eff, 'Phân Tích Hiệu Quả Kinh Tế Theo Đơn Vị (Số Lượng vs. Giá Trị Làm Lợi)')

s6_eff.shapes.add_picture(chart_eff_path, Inches(0.8), Inches(1.5), width=Inches(11.73))

tb_eff_sum = s6_eff.shapes.add_textbox(Inches(0.8), Inches(5.8), Inches(11.73), Inches(1.3))
tf_ef = tb_eff_sum.text_frame
tf_ef.word_wrap = True
p = tf_ef.paragraphs[0]
p.text = '🏆 ĐÁNH GIÁ HIỆU QUẢ TÀI CHÍNH BỨT PHÁ:'
p.font.size = Pt(13)
p.font.bold = True
p.font.color.rgb = C_NAVY

eff_notes = [
    '• Top 3 Đơn vị dẫn đầu giá trị làm lợi: PX Hoàn thiện (122 triệu VNĐ), PX Khuôn (118 triệu VNĐ) & Phòng Thiết bị (115 triệu VNĐ).',
    '• Đơn vị có hiệu suất làm lợi trung bình/ý tưởng cao nhất: PX Hoàn thiện & PX Khuôn (Mang lại hiệu quả kinh tế vượt trội trên từng bài).'
]
for note in eff_notes:
    p = tf_ef.add_paragraph()
    p.text = note
    p.font.size = Pt(12)
    p.font.color.rgb = C_DARK

# =============================================================
# SLIDE 7: 2026 Unit KPI Targets vs Actuals Table
# =============================================================
s6 = prs.slides.add_slide(blank_layout)
set_bg(s6, C_LIGHT_BG)
add_header(s6, 'Thống Kê KPI Đăng Ký 2026 vs. Thực Tế Hoàn Thành')

rows = 11
cols = 6
table_shape6 = s6.shapes.add_table(rows, cols, Inches(0.8), Inches(1.5), Inches(11.73), Inches(5.4))
t6 = table_shape6.table

kpi_headers = ['Đơn vị', 'KPI Đăng ký 2026', 'Thực tế Lũy kế (7T)', 'Tháng 7 Thêm', '% Hoàn thành KPI', 'Đánh giá Tiến độ']
for c, h in enumerate(kpi_headers):
    cell = t6.cell(0, c)
    cell.text = h
    cell.fill.solid()
    cell.fill.fore_color.rgb = C_NAVY
    for p in cell.text_frame.paragraphs:
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = C_WHITE

kpi_official_data = [
    ['Phòng Kiểm soát chất lượng (QC)', '15', '21 ý tưởng', '+4 ý tưởng', '140.0%', '🏆 Vượt 40% chỉ tiêu cả năm'],
    ['Phòng Kinh doanh quốc tế', '3', '4 ý tưởng', '+4 ý tưởng', '133.3%', '🎉 Vượt chỉ tiêu năm trong T7'],
    ['PX Khuôn', '12', '12 ý tưởng', '0 ý tưởng', '100.0%', '🎉 Hoàn thành 100% chỉ tiêu'],
    ['PX Cơ điện', '10', '9 ý tưởng', '+1 ý tưởng', '90.0%', '📈 Tiến độ rất tốt'],
    ['PX Nhiệt luyện', '40', '31 ý tưởng', '0 ý tưởng', '77.5%', '📈 Đảm bảo tiến độ lũy kế'],
    ['PX Mẫu Xốp', '10', '6 ý tưởng', '0 ý tưởng', '60.0%', '📈 Đạt trên 50% chỉ tiêu'],
    ['Phòng Thiết bị', '100', '49 ý tưởng', '+3 ý tưởng', '49.0%', '📈 Tiến độ khá (KPI 100 YT)'],
    ['Phòng Cải tiến', '15', '6 ý tưởng', '0 ý tưởng', '40.0%', '📈 Đạt 40% chỉ tiêu năm'],
    ['Nhà máy DISA', '52', '9 ý tưởng', '+2 ý tưởng', '17.3%', '⚠ Tiến độ chậm so với KPI 52'],
    ['PX Hoàn thiện', '50', '2 ý tưởng', '0 ý tưởng', '4.0%', '🚨 Báo động đỏ (KPI 50 YT)']
]

for r, row_data in enumerate(kpi_official_data):
    for c, val in enumerate(row_data):
        cell = t6.cell(r+1, c)
        cell.text = val
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(10.5)
            if c == 4:
                p.font.bold = True
                p.font.color.rgb = C_TEAL
            elif c == 5:
                if '🏆' in val or '🎉' in val or '📈' in val:
                    p.font.color.rgb = C_GREEN
                elif '⚠' in val:
                    p.font.color.rgb = C_AMBER
                else:
                    p.font.color.rgb = C_RED
                p.font.bold = True
            else:
                p.font.color.rgb = C_DARK

# =============================================================
# SLIDE 8: Unit Maintenance & Expansion Status
# =============================================================
s7 = prs.slides.add_slide(blank_layout)
set_bg(s7, C_LIGHT_BG)
add_header(s7, 'Thống Kê Tình Trạng Theo Dõi Duy Trì & Mở Rộng Cải Tiến')

c1 = s7.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.6), Inches(5.6), Inches(5.2))
c1.fill.solid()
c1.fill.fore_color.rgb = C_WHITE
c1.line.color.rgb = RGBColor(226, 232, 240)

tb = s7.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(5.2), Inches(4.8))
tf = tb.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = 'Bảng Thống Kê Triển Khai Thực Tế'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_NAVY

items_tk = [
    '• Tổng số ý tưởng ghi nhận: 455 ý tưởng',
    '• Đã hoàn thiện: 38 ý tưởng (Đã nghiệm thu vận hành)',
    '• Chưa triển khai: 178 ý tưởng (Đang xếp lịch nguồn lực)',
    '• Tạm dừng / Không triển khai: 62 ý tưởng (Do điều kiện kỹ thuật)',
    '• Trạng thái đang rà soát: 161 ý tưởng (TĐV đang đánh giá)'
]
for item in items_tk:
    p = tf.add_paragraph()
    p.text = f'\n{item}'
    p.font.size = Pt(13)
    p.font.color.rgb = C_DARK

c2 = s7.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(1.6), Inches(5.7), Inches(5.2))
c2.fill.solid()
c2.fill.fore_color.rgb = C_WHITE
c2.line.color.rgb = RGBColor(226, 232, 240)

tb2 = s7.shapes.add_textbox(Inches(7.0), Inches(1.8), Inches(5.3), Inches(4.8))
tf2 = tb2.text_frame
tf2.word_wrap = True
p = tf2.paragraphs[0]
p.text = 'Tình Trạng Duy Trì & Nhân Rộng Sau Triển Khai'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_NAVY

items_dt = [
    '• Duy trì ổn định: 178 cải tiến (Đang phát huy hiệu quả)',
    '• Nhân rộng thành công: 16 cải tiến (Áp dụng liên phân xưởng)',
    '• Tạm dừng theo dõi: 62 cải tiến',
    '• Hủy bỏ duy trì: 38 cải tiến (Do thay đổi công nghệ/mẫu mã)',
    '• Ý tưởng chờ đánh giá duy trì: 161 cải tiến'
]
for item in items_dt:
    p = tf2.add_paragraph()
    p.text = f'\n{item}'
    p.font.size = Pt(13)
    p.font.color.rgb = C_DARK

# =============================================================
# SLIDE 9: Top 10 Individual Contributors
# =============================================================
s8 = prs.slides.add_slide(blank_layout)
set_bg(s8, C_LIGHT_BG)
add_header(s8, 'Vinh Danh Top 10 Cá Nhân Có Nhiều Ý Tưởng Nhất')

rows = 11
cols = 4
table_shape8 = s8.shapes.add_table(rows, cols, Inches(0.8), Inches(1.5), Inches(11.73), Inches(5.4))
t8 = table_shape8.table

top_headers = ['Thứ hạng', 'Họ và tên', 'Đơn vị công tác', 'Số lượng ý tưởng gửi']
for c, h in enumerate(top_headers):
    cell = t8.cell(0, c)
    cell.text = h
    cell.fill.solid()
    cell.fill.fore_color.rgb = C_NAVY
    for p in cell.text_frame.paragraphs:
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = C_WHITE

for r, row_data in enumerate(top_people_data_dynamic):
    for c, val in enumerate(row_data):
        cell = t8.cell(r+1, c)
        cell.text = val
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(11)
            if r < 3:
                p.font.bold = True
                p.font.color.rgb = C_TEAL if c == 3 else C_NAVY
            else:
                p.font.color.rgb = C_DARK

# =============================================================
# SLIDE 10: Commendation & Action Plan (Dark Theme)
# =============================================================
s9 = prs.slides.add_slide(blank_layout)
set_bg(s9, C_NAVY)

tb = s9.shapes.add_textbox(Inches(0.8), Inches(0.6), Inches(11.7), Inches(0.8))
tf = tb.text_frame
p = tf.paragraphs[0]
p.text = 'TUYÊN DƯƠNG TIÊU BIỂU & KẾ HOẠCH HÀNH ĐỘNG THÁNG 8/2026'
p.font.size = Pt(22)
p.font.bold = True
p.font.color.rgb = C_WHITE

c_top = s9.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.5), Inches(11.73), Inches(2.3))
c_top.fill.solid()
c_top.fill.fore_color.rgb = C_DARK
c_top.line.color.rgb = C_TEAL

tb_top = s9.shapes.add_textbox(Inches(1.0), Inches(1.6), Inches(11.3), Inches(2.1))
tf_t = tb_top.text_frame
tf_t.word_wrap = True

p = tf_t.paragraphs[0]
p.text = '🏆 VINH DANH TẬP THỂ & CÁ NHÂN TIÊU BIỂU THÁNG 7/2026'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_TEAL

top1_text = f"{top_people_data_dynamic[0][1]} ({top_people_data_dynamic[0][2]} - {top_people_data_dynamic[0][3]})" if top_people_data_dynamic else ""
top2_text = f", {top_people_data_dynamic[1][1]} ({top_people_data_dynamic[1][2]} - {top_people_data_dynamic[1][3]})" if len(top_people_data_dynamic) > 1 else ""
top3_text = f", {top_people_data_dynamic[2][1]} ({top_people_data_dynamic[2][2]} - {top_people_data_dynamic[2][3]})" if len(top_people_data_dynamic) > 2 else ""

vinh_danh = [
    '• Tập thể bứt phá xuất sắc: Phòng Kinh doanh Quốc tế — Đột phá gửi 4 ý tưởng cải tiến chất lượng cao.',
    '• TĐV rà soát tích cực nhất: PX Cơ điện (27 lượt thao tác rà soát bứt phá trong Tháng 7).',
    f'• Cá nhân tiêu biểu xuất sắc: {top1_text}{top2_text}{top3_text}.'
]
for item in vinh_danh:
    p = tf_t.add_paragraph()
    p.text = item
    p.font.size = Pt(13)
    p.font.color.rgb = C_WHITE

c_bot = s9.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(4.1), Inches(11.73), Inches(2.8))
c_bot.fill.solid()
c_bot.fill.fore_color.rgb = C_DARK
c_bot.line.color.rgb = C_AMBER

tb_bot = s9.shapes.add_textbox(Inches(1.0), Inches(4.2), Inches(11.3), Inches(2.6))
tf_b = tb_bot.text_frame
tf_b.word_wrap = True

p = tf_b.paragraphs[0]
p.text = '🚀 KẾ HOẠCH HÀNH ĐỘNG TRỌNG TÂM THÁNG 8/2026'
p.font.size = Pt(16)
p.font.bold = True
p.font.color.rgb = C_AMBER

ke_hoach = [
    '1. Siết chặt rà soát TĐV: Yêu cầu TĐV PX Hoàn thiện, PX Nhiệt luyện & P. Thiết bị xử lý dứt điểm 27 cải tiến tồn đọng.',
    '2. Tháo gỡ đơn vị 0%: Đội ngũ Cải tiến làm việc trực tiếp với các phòng ban chưa phát sinh ý tưởng.',
    '3. Đẩy nhanh nghiệm thu A3: Chuẩn hóa quy trình xác minh và tính giá trị làm lợi thực tế trên hệ thống.'
]
for item in ke_hoach:
    p = tf_b.add_paragraph()
    p.text = item
    p.font.size = Pt(13)
    p.font.color.rgb = C_WHITE

output_pptx = os.path.join(REPORTS_DIR, 'Bao_Cao_Ket_Qua_Cai_Tien_Thang_7_2026.pptx')
try:
    prs.save(output_pptx)
    print('SUCCESSFULLY GENERATED UPDATED PPTX AT:', output_pptx)
except PermissionError:
    fallback_path = os.path.join(REPORTS_DIR, 'Bao_Cao_Ket_Qua_Cai_Tien_Thang_7_2026_Updated.pptx')
    prs.save(fallback_path)
    print('NOTICE: Original file was open/locked by PowerPoint. Saved updated PPTX to:', fallback_path)
