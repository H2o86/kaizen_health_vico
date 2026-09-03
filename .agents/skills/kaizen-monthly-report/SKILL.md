---
name: kaizen-monthly-report
description: Quy trình chuẩn 4 bước lập Báo cáo Cải tiến Kaizen (báo cáo tháng hoặc báo cáo tổng hợp nhiều tháng) cho VICO. Đảm bảo tuân thủ nguyên tắc "Zero Hardcoding", đối soát số liệu tự động 100%, thiết kế slide tương phản cao và ghi nhận bài học kinh nghiệm liên tục.
---

# 🚀 SKILL LẬP BÁO CÁO CẢI TIẾN KAIZEN THÁNG / QUÝ (VICO KAIZEN REPORT)

Kỹ năng này quy định quy trình chuẩn mực, tự động hóa 100% và nghiêm ngặt dành cho AI Agent khi nhận yêu cầu lập báo cáo kết quả hoạt động cải tiến Kaizen (cho từng tháng đơn lẻ hoặc tổng hợp 3 tháng/quý) tại VICO.

---

## 📌 1. CÁC NGUYÊN TẮC CỐT LÕI (NON-NEGOTIABLE RULES)

1. **Quy tắc Zero Hardcoding (Không gán cứng dữ liệu)**:
   - **Top 10 cá nhân & Tên đơn vị công tác**: BẮT BUỘC phải được truy vấn động từ sheet `Data` (cột `Họ và tên` và `Đơn vị`) hoặc đối soát với sheet `Nhan su`. Tuyệt đối không gán cứng danh sách tên hay đơn vị trong file Python.
2. **Quy tắc Đầy Đủ 19 Đơn Vị Công Ty**:
   - Bảng tiến độ KPI 2026 vs Thực tế lũy kế BẮT BUỘC phải hiển thị đầy đủ **100% 19 đơn vị** (Khối Phân xưởng sản xuất và Khối Phòng ban phụ trợ). Không được bỏ sót hay gộp chung thành "Đơn vị khác".
3. **Quy tắc Single Source of Truth (SSOT)**:
   - **Data thô**: Sheet `Data`.
   - **KPI đăng ký năm 2026**: Sheet `KPI Manage` (Rows 26–45).
   - **Lượt thao tác TĐV**: Sheet `TDV Quan ly cai tien` (Cols H–L, Rows 1–22).
   - **Lao động Gián tiếp / Trực tiếp**: Lao động gián tiếp là nhân sự **không có tên trong sheet `Nhan su`**.
4. **Quy tắc Đếm Ý Tưởng Đạt Tiêu Chí Công Nhận KPI Mới (New KPI Qualification Rule)**:
   - CHỈ đếm và tính tỷ lệ hoàn thành KPI cho các đơn vị từ các ý tưởng đã đạt 1 trong 3 trạng thái: **`Báo cáo A3`**, **`Khen thưởng`**, hoặc **`Hoàn thành`**.
   - Loại trừ hoàn toàn các ý tưởng ở trạng thái `Xem xét`, `Chờ phê duyệt`, `Triển khai`, `Lưu ý tưởng`, `Không phù hợp`, `Không thành công`.
5. **Quy tắc Thiết Kế Slide Tương Phản Cao (High Contrast Visual Design)**:
   - Tất cả slide nội dung, thống kê KPI và kế hoạch hành động BẮT BUỘC dùng **nền sáng (`#F8FAFC`)**, thẻ container màu trắng (`#FFFFFF`), đường viền phân màu (Teal, Green, Amber, Red) và chữ sẫm màu (`#0F172A` / `#1E293B`) để đạt độ rõ nét tối đa trên máy chiếu.
6. **Quy tắc Kết luận Dựa trên Dữ liệu & Có Biện chứng (Data-Driven & Evidential Proof)**:
   - Tất cả con số, biểu đồ, nhận xét và đánh giá trong báo cáo BẮT BUỘC phải trích xuất 100% từ dữ liệu thô tin cậy (`Data`, `KPI Manage`, `TDV Quan ly cai tien`, `Cải tiến đã khen thưởng mà TĐV chưa cập nhật`, `Nhan su`) hoặc văn bản chính thức.
7. **Quy tắc Bắt Buộc Ghi Nhận Bài Học Kinh Nghiệm (Mandatory Continuous Learning)**:
   - Mọi lỗi phát sinh (sai số liệu, lệch đơn vị, lỗi visual, quy tắc nghiệp vụ) khi được phát hiện và sửa chữa BẮT BUỘC phải tự động cập nhật nguyên nhân & quy tắc khắc phục vào [`ai_learn.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/ai_learn.md) và [`.agents/AGENTS.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/.agents/AGENTS.md).




---

## 📋 2. QUY TRÌNH 4 BƯỚC THỰC HIỆN BÁO CÁO (4-PHASE WORKFLOW)

Khi người dùng yêu cầu làm báo cáo (ví dụ: *"hãy làm báo cáo cải tiến tháng 6/2026"* hoặc *"làm báo cáo tổng hợp 3 tháng 5 6 7"*), Agent BẮT BUỘC thực hiện lần lượt 4 bước sau:

```mermaid
graph TD
    A["Phase 1: Thiết Kế Bố Cục Slide (Stop & Wait)"] --> B["Phase 2: Phân Tích & Checksum Số Liệu (User Audit)"]
    B --> C["Phase 3: Sinh File PPTX & Tự Động Xuất PDF"]
    C --> D["Phase 4: Cập Nhật Walkthrough & Bài Học Kinh Nghiệm"]
```

---

### 🟢 PHASE 1: THIẾT KẾ BỐ CỤC SLIDE (SLIDE OUTLINE DESIGN)
- **Hành động**: Đề xuất danh sách chi tiết các Slide (từ Slide 1 đến Slide N) kèm nội dung trọng tâm của từng slide cho người dùng xem trước.
- **Tạm dừng**: **DỪNG LẠI và chờ người dùng xác nhận/bổ sung yêu cầu** trước khi đi vào phân tích số liệu.
- **Bố cục chuẩn cho Báo cáo Tổng hợp Quý/Multi-month (19 Slide)**:
  - Slide 1: Title Slide (Dark Navy `#0F172A`).
  - Slide 2: Agenda (Mục lục 6 phần).
  - Slide 3: Cập nhật Điều chỉnh Chính sách Thưởng mới từ T5/2026.
  - Slide 4, 5, 6: Dashboard Kết quả Hoạt động 12 ô riêng từng tháng (T5, T6, T7).
  - Slide 7: Bảng Tổng hợp So sánh Biến động 3 Tháng (MoM Summary).
  - Slide 8: Biểu đồ Xu hướng Ý tưởng 2026 (T1–T7) & Lao động Trực tiếp vs. Gián tiếp.
  - Slide 9, 10: Bảng Tiến độ KPI Đăng ký 2026 vs Thực tế 7T (Đầy đủ 19 Đơn vị).
  - Slide 11: Biểu đồ Phân nhóm % Hoàn thành KPI Đơn vị (Vượt KPI, Tiến độ tốt, Báo động).
  - Slide 12: Báo cáo Tình trạng File Duy trì & Nhân rộng Cải tiến.
  - Slide 13: Thống kê Thao tác Rà soát Giám sát của Trưởng Đơn vị (TĐV 3 tháng).
  - Slide 14, 15, 16: Vinh danh Tập thể & Top 5 Cá nhân Tiêu biểu tách riêng T5, T6, T7.
  - Slide 17: Đánh giá Tổng kết: Điểm Đạt & Điểm Chưa Đạt.
  - Slide 18: Bài Học Kinh Nghiệm Quản Lý.
  - Slide 19: Kế Hoạch Hành Động Trọng Tâm Tháo Gỡ Nút Thắt (Nền sáng `#F8FAFC`).

---

### 🔵 PHASE 2: PHÂN TÍCH & CHECKNUM SỐ LIỆU (DATA ANALYSIS & AUDIT)
- **Hành động**: Viết script audit riêng (ví dụ `scratch/audit_3m_data_exact.py`) để tính toán chính xác 100% các chỉ số từ sheet `Data` & `KPI Manage`:
  1. Số lượng ý tưởng phát sinh từng tháng.
  2. Tổng giá trị làm lợi ước tính (`Giá trị làm lợi (VND)`).
  3. Ngân sách tiền thưởng chi trả (`Tiền thưởng (VND)`).
  4. Top 5 cá nhân & Đơn vị có nhiều ý tưởng nhất từng tháng.
  5. Tiến độ % KPI lũy kế của 19 đơn vị.
- **Đối soát 3 chiều**: Đảm bảo các con số tài chính khớp hoàn toàn giữa Dashboard tháng, Bảng tổng hợp so sánh và Dữ liệu thô.
- **Trình bày**: Trình bày bảng số liệu đã phân tích cho người dùng kiểm tra xác nhận.

---

### 🟣 PHASE 3: SINH FILE REPORT PPTX & TỰ ĐỘNG XUẤT PDF (GENERATION)
- **Hành động**:
  1. Viết script Python sinh PowerPoint (ví dụ `make_ppt_3thang.py`) sử dụng thư viện `python-pptx` và Matplotlib (xuất chart 300dpi vào `assets/charts/`).
  2. Chạy script để tạo file `.pptx` trong thư mục `reports/`.
  3. Chạy script chuyển đổi tự động bằng `comtypes.client` để xuất tiếp file `.pdf` tương ứng vào `reports/`.
- **Đầu ra bắt buộc trong `reports/`**:
  - `Bao_Cao_Cai_Tien_Tong_Hop_3_Thang_5_6_7_2026.pptx`
  - `Bao_Cao_Cai_Tien_Tong_Hop_3_Thang_5_6_7_2026.pdf`

---

### 🟡 PHASE 4: LƯU TRỮ VĂN BẢN & BÀI HỌC KINH NGHIỆM (DOCUMENTATION)
- **Hành động**:
  1. Cập nhật artifact [`walkthrough.md`](file:///C:/Users/Admin/.gemini/antigravity-ide/brain/9e16d6f8-6c5b-48ee-8c96-cbc685336b51/walkthrough.md) tổng kết các công việc đã làm, bảng số liệu audit và đường link đính kèm tới các file PPTX/PDF.
  2. Nếu có lỗi phát sinh trong quá trình chạy (ví dụ lỗi font, lệch đơn vị, lỗi chuyển đổi PDF), BẮT BUỘC cập nhật ngay nguyên nhân & cách khắc phục vào [`ai_learn.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/ai_learn.md).

---

## 🛠 3. CÁC LỆNH CHẠY THAM CHUYỂN (COMMAND REFERENCE)

```bash
# 1. Chạy đối soát dữ liệu thô
python scratch/audit_3m_data_exact.py

# 2. Sinh slide báo cáo PowerPoint
python make_ppt_3thang.py

# 3. Xuất file PDF tự động
python scratch/export_3m_pdf.py
```
