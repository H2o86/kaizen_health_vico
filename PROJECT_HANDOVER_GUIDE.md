# BÁO CÁO HANDOVER & HƯỚNG DẪN TIẾP TỤC DỰ ÁN CẢI TIẾN KAIZEN
**Thời gian bàn giao**: 14/08/2026  
**Thư mục làm việc**: `j:\My Drive\5. VICO - Bao cao cai tien\DATA\`

Tài liệu này tổng hợp toàn bộ bối cảnh dữ liệu, cấu trúc thư mục dự án đã được sắp xếp chuẩn hóa, logic nghiệp vụ, các quy tắc phòng ngừa sai sót và sản phẩm đã hoàn thành để bạn có thể **tiếp tục làm việc liền mạch với Agent AI trên máy tính ở nhà**.

---

## 📂 1. CẤU TRÚC THƯ MỤC DỰ ÁN ĐÃ SẮP XẾP LOGIC

Toàn bộ các file trong dự án được phân chia thành các thư mục chuyên biệt:

```text
j:\My Drive\5. VICO - Bao cao cai tien\DATA\
│
├── CLAUDE.md                         # Quy tắc làm việc & Chuẩn hóa AI (Data Analytics)
├── ai_learn.md                       # Bài học kinh nghiệm & Quy tắc phòng ngừa lỗi cho AI
├── human_learn.md                    # Bài học kinh nghiệm & Quy trình chuẩn hóa cho Người dùng
├── PROJECT_HANDOVER_GUIDE.md         # Tài liệu Hướng dẫn & Vận hành dự án
├── make_ppt.py                       # Script Python sinh báo cáo PowerPoint tự động gốc
├── make_ppt_thang6.py                # Script Python sinh báo cáo PowerPoint Tháng 6/2026
│
├── .agents/                          # Cấu hình & Kỹ năng AI Agent
│   ├── AGENTS.md
│   └── skills/
│       └── kaizen-monthly-report/
│           └── SKILL.md              # Kỹ năng lập Báo cáo Cải tiến Kaizen Tháng / Quý

│
├── reports/                          # Lưu trữ Báo cáo xuất ra (PPTX & PDF)
│   ├── Bao_Cao_Ket_Qua_Cai_Tien_Thang_7_2026.pptx
│   ├── Bao_Cao_Ket_Qua_Cai_Tien_Thang_7_2026_Updated.pptx
│   ├── Bao_Cao_Ket_Qua_Cai_Tien_Thang_7_2026.pdf
│   ├── Báo Cáo Cải Tiến Tháng 5_2026.pdf
│   ├── Tổng quan Kết quả Cải tiến_ Tháng 6 vs. Tháng 5_2026.pdf
│   └── bao_cao_thong_ke_2026-08-14.pdf
│
├── assets/                           # Tài nguyên đồ họa & biểu đồ xuất tự động
│   ├── svg/
│   │   └── [Bảng 2] Hiệu quả theo Đơn vị.svg
│   └── charts/                       # Biểu đồ Matplotlib 300dpi chèn slide
│       ├── chart_trend_2026.png
│       ├── chart_top_depts.png
│       └── chart_efficiency_dual_axis.png
│
├── docs/                             # Ghi chú logic & tài liệu phân tích nghiệp vụ
│   └── nhap - logic phan tich du llieu bao cao cai tien.txt
│
└── cache/                            # Bộ nhớ tạm & Cache offline Google Sheets
    └── downloaded_gsheet.xlsx
```

---

## 📌 2. TỔNG QUAN DỰ ÁN & FILE DỮ LIỆU GỐC

- **Mục tiêu**: Xây dựng báo cáo kết quả hoạt động cải tiến Kaizen Tháng 07/2026 và đánh giá lũy kế 7 Tháng Đầu Năm 2026 (T1 – T7/2026).
- **Source Code Báo Cáo PPTX/PDF**: [`make_ppt_3thang.py`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/make_ppt_3thang.py), [`make_ppt.py`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/make_ppt.py)
- **Web Dashboard Động & TĐV Portal**: [`app_dashboard.py`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/app_dashboard.py), [`gsheet_sync.py`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/gsheet_sync.py)
- **Rules & Hướng dẫn**: [`CLAUDE.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/CLAUDE.md), [`AGENTS.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/.agents/AGENTS.md)
- **Skill Báo Cáo**: [`.agents/skills/kaizen-monthly-report/SKILL.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/.agents/skills/kaizen-monthly-report/SKILL.md)

## 📐 3. BẢN ĐỒ VỊ TRÍ DỮ LIỆU CHUẨN TRONG FILE EXCEL

Để tránh đọc thiếu hoặc đọc nhầm dữ liệu, Agent trên máy tính nhà cần áp dụng đúng tọa độ vùng dữ liệu sau:

### A. Sheet `KPI Manage` (Mục tiêu & Thực tế KPI Đơn vị)
- **Bảng KPI Đăng ký 2026 Chính Thức**: Nằm ở **Dòng 26 đến 45**. Đây là định mức đăng ký cả năm chính thức của 19 đơn vị:
  - *Phòng Thiết bị*: **100** | *Nhà máy DISA*: **52** | *PX Hoàn thiện*: **50** | *PX Nhiệt luyện*: **40**
  - *Phòng QC*: **15** | *Phòng Cải tiến*: **15** | *PX Khuôn*: **12** | *PX Cơ điện*: **10**
  - *PX Mẫu Xốp*: **10** | *PX GCCK*: **10** | *PX Đúc 1*: **10** | *Phòng HCNS*: **8**
  - *Phòng NC&CN / NC thí nghiệm*: **5** | *Phòng Kinh doanh quốc tế*: **3** | *Phòng KTKT*: **2**
  - *Phòng Kỹ thuật công nghệ*: **2** | *Phòng Kế hoạch*: **1** | *Phòng Vật tư*: **6** | *Thư ký ISO*: **1**

### B. Sheet `TDV Quan ly cai tien` (Trách nhiệm Giám sát TĐV)
- **Bảng Thống Kê Thao Tác Tổng Hợp Của TĐV**: Nằm ở **Cột H đến L (Dòng 1 đến 22)**:
  - *PX Hoàn thiện*: Tháng 5 = **15**, Tháng 6 = **13**, Tháng 7 = **0** lượt (*Từng rất tích cực T5-T6 nhưng chững lại T7*).
  - *PX Cơ điện*: Tháng 5 = **0**, Tháng 6 = **0**, Tháng 7 = **27** lượt (*🏆 Bứt phá mạnh nhất Tháng 7*).

### C. Sheet `TH-Trang thai trien khai duy tr` & `Data`
- Cung cấp trạng thái duy trì / mở rộng sau triển khai và dữ liệu chi tiết ý tưởng.

---

## 🛠 4. CÁC SẢN PHẨM & TOOL ĐÃ TẠO TRONG THƯ MỤC DỰ ÁN

1. **File Presentation PowerPoint (.pptx)**:
   - Path: `j:\My Drive\5. VICO - Bao cao cai tien\DATA\reports\Bao_Cao_Ket_Qua_Cai_Tien_Thang_7_2026.pptx`
   - Đã được cập nhật chuẩn 100% số liệu T7, KPI Đăng ký 2026, Biểu đồ Hiệu quả theo Đơn vị và bảng rà soát TĐV.

2. **Script Python Sinh/Cập Nhật Slide Tự Động**:
   - Path: `j:\My Drive\5. VICO - Bao cao cai tien\DATA\make_ppt.py`
   - Lệnh chạy tái tạo slide: `python make_ppt.py`

3. **Cấu Hình Quy Tắc Tự Động Cho Agent (System Prompt / Customization Rules)**:
   - Path: `j:\My Drive\5. VICO - Bao cao cai tien\DATA\.agents\AGENTS.md`
   - Path: `j:\My Drive\5. VICO - Bao cao cai tien\DATA\CLAUDE.md`

---

## 💻 5. HƯỚNG DẪN KHI MỞ TRÊN MÁY TÍNH Ở NHÀ

1. Mở Antigravity / Gemini Agent và chọn Workspace tại thư mục: `j:\My Drive\5. VICO - Bao cao cai tien\DATA\`.
2. Agent sẽ **tự động đọc quy tắc dự án** từ `.agents/AGENTS.md` và `CLAUDE.md`.
3. Nếu cần cập nhật dữ liệu khi bổ sung ý tưởng mới, chỉ cần chạy lệnh:
   ```bash
   python make_ppt.py
   ```
   Lập tức file PowerPoint [Bao_Cao_Ket_Qua_Cai_Tien_Thang_7_2026.pptx](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/DATA/reports/Bao_Cao_Ket_Qua_Cai_Tien_Thang_7_2026.pptx) trong thư mục `reports/` sẽ được cập nhật số liệu mới nhất.
