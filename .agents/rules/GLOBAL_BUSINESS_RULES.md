# 🧠 CENTRAL GLOBAL BUSINESS RULES & DATA ANALYTICS METHODOLOGY (SSOT)

> **MỤC ĐÍCH TÀI LIỆU**: Đây là vùng quản lý các quy tắc kinh doanh và phương pháp phân tích dữ liệu tổng thể (SSOT - Single Source of Truth) có tác động đến toàn bộ hệ thống và tất cả các dự án con (Dashboard, Báo cáo PPTX/PDF, Telegram Bot, v.v.). All modules MUST import or adhere strictly to these rules.

---

## 💰 1. QUY TẮC GHI NHẬN TÀI CHÍNH (STRICT FINANCIAL RECOGNITION RULE)
- **Công thức tính tổng tài chính**:
  $$\text{Tổng Giá Trị Làm Lợi} = \sum (\text{Làm Lợi (VNĐ) của các ý tưởng có Trạng Thái} == \text{'Hoàn thành'})$$
  $$\text{Tổng Tiền Thưởng} = \sum (\text{Tiền Thưởng (VNĐ) của các ý tưởng có Trạng Thái} == \text{'Hoàn thành'})$$
- **Điều kiện bắt buộc**: CHỈ ĐƯỢC CHẤP NHẬN & CỘNG DỒN từ những ý tưởng có trạng thái là **`Hoàn thành`**.
- **Ý tưởng chưa hoàn thành**: Những ý tưởng ở trạng thái `Triển khai`, `Báo cáo A3`, `Khen thưởng` dù có số tiền đề xuất (ví dụ 816.000 VNĐ) trên hệ thống thì con số này CHỈ LÀ UỚC TÍNH NỘI BỘ, **hiển thị 0 VNĐ trên báo cáo chính thức và KHÔNG CỘNG VÀO THÀNH TÍCH**.

---

## 🎯 2. QUY TẮC ĐẾM CHỈ TIÊU KPI ĐƠN VỊ MỚI (NEW KPI QUALIFICATION COUNTING RULE)
- **Công thức đếm KPI**:
  $$\text{Số ý tưởng đạt KPI đơn vị} = \text{Count}(\text{Ý tưởng thuộc đơn vị có Trạng thái} \in \{\text{'Báo cáo A3'}, \text{'Khen thưởng'}, \text{'Hoàn thành'}\})$$
- **Trạng thái hợp lệ**: CHỈ ĐẾM các ý tưởng đạt 1 trong 3 trạng thái: **`Báo cáo A3`**, **`Khen thưởng`**, hoặc **`Hoàn thành`**.
- **Trạng thái loại trừ**: Ý tưởng ở trạng thái `Xem xét`, `Chờ phê duyệt`, `Triển khai`, `Lưu ý tưởng`, `Không phù hợp`, `Không thành công` **TUYỆT ĐỐI KHÔNG ĐƯỢC ĐẾM VÀO SỐ LƯỢNG ĐẠT KPI**.

---

## 🏆 3. QUY TẮC BẢNG XẾP HẠNG TOP CÁ NHÂN / ĐƠN VỊ (DUAL-METRIC & QUALIFICATION THRESHOLD)
- 🚨 **Điều kiện loại**: Cá nhân/Đơn vị BẮT BUỘC có **Số lượng ý tưởng được duyệt > 1** (tối thiểu 2 ý tưởng). Nếu chỉ có 1 hoặc 0 ý tưởng ➔ **LOẠI KHỎI MỌI BẢNG XẾP HẠNG TOP**.
- **Thứ tự xếp hạng (Tie-Breaker)**:
  1. Ưu tiên 1: Số lượng ý tưởng được duyệt triển khai giảm dần.
  2. Ưu tiên 2: Tổng tiền thưởng hoàn thành thực nhận giảm dần.
  3. Ưu tiên 3: Tiền thưởng trung bình trên mỗi ý tưởng (`Tổng thưởng / Số bài`).

---

## 🔒 4. QUY TẮC KHÓA LỰA CHỌN PHƯƠNG THỨC TÍNH THƯỞNG 1 LẦN DUY NHẤT (ONE-TIME LOCK)
- Trong Form TĐV Workspace, TĐV chỉ được chọn Phương thức tính thưởng (`Tính được 20%` vs `Tính bằng công cụ`) **1 LẦN DUY NHẤT**.
- Ngay sau khi lưu, lựa chọn trở thành Read-Only đối với TĐV. Mọi đề xuất sửa đổi sau đó phải liên hệ Admin Ban Cải Tiến.

---

## 🔍 5. QUY TẮC PHÂN TÍCH NGÂM ĐỌNG & TÌNH TRẠNG DUY TRÌ (BOTTLENECK AGING & SUSTAINABILITY)
- **Ý tưởng ngâm đọng `Báo cáo A3`**: Nghẽn ở khâu nghiệm thu & thẩm định giá trị làm lợi (Ban Cải tiến & Kế toán ưu tiên xác minh).
- **Ý tưởng ngâm đọng `Triển khai`**: Vướng mắc kỹ thuật hoặc thiếu kế hoạch thi công.
- **Ý tưởng `Hoàn thành`**: Phải duy trì kiểm soát Trạng thái duy trì (`Đang duy trì`, `Nhân rộng`, `Tạm dừng`, `Hủy bỏ`). Khi dừng/hủy duy trì BẮT BUỘC ghi rõ Lý do dừng.
