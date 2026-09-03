# HUMAN LEARN — BÀI HỌC KINH NGHIỆM CHO NGƯỜI VẬN HÀNH (VICO KAIZEN AUTOMATION)

Tài liệu này ghi lại các bài học kinh nghiệm, quy trình chuẩn hóa dữ liệu đầu vào và lưu ý vận hành dành cho người dùng / chuyên viên báo cáo dự án VICO Kaizen.

---

## 📝 1. CHUẨN HÓA DỮ LIỆU ĐẦU VÀO TRÊN GOOGLE SHEETS

Để báo cáo tự động hóa đạt độ chính xác 100%, dữ liệu trên file Google Sheets [Hoạt động cải tiến công ty](https://docs.google.com/spreadsheets/d/1rRjAAa-mq4txuOYFD3rbTDB-eMJx4wJcpop0uG0OtN8/edit#gid=1248666712) cần tuân thủ các quy tắc sau:

1. **Chuẩn hóa Tên Đơn Vị (Sheet `Data` & Sheet `Nhan su`)**:
   - Nhập nhất quán tên phòng ban/phân xưởng (ví dụ: dùng thống nhất `Phòng Thiết bị` thay vì gõ ngẫu nhiên `P.TB` hay `Bộ phận Thiết bị`).
   - Khi nhân sự chuyển đơn vị hoặc có nhân sự mới, cần cập nhật ngay vào sheet `Nhan su` để hệ thống phân loại chính xác Lao động Trực tiếp / Gián tiếp.

2. **Ghi nhận Ngày gửi & Trạng thái Ý tưởng**:
   - Định dạng ngày tháng tại cột `Ngày gửi` cần tuân thủ chuẩn `YYYY-MM-DD` hoặc `DD/MM/YYYY`.
   - Trạng thái ý tưởng cần chọn đúng danh mục chuẩn (`Hoàn thành`, `Triển khai`, `Khen thưởng`, `Lưu ý tưởng`, `Không phù hợp`, `Không thành công`).

3. **Cập nhật Thao tác TĐV (Sheet `TDV Quan ly cai tien`)**:
   - Trưởng đơn vị (TĐV) cần duy trì việc cập nhật trạng thái cải tiến hàng tuần. Hệ thống sẽ đếm số lượt thao tác tại cột H–L để đánh giá mức độ quan tâm của TĐV.

---

## 🚀 2. QUY TRÌNH VẬN HÀNH VÀ XUẤT BÁO CÁO HÀNG THÁNG

1. **Bước 1**: Kiểm tra dữ liệu trên Google Sheets đã được chốt số liệu cho tháng báo cáo.
2. **Bước 2**: Mở terminal tại thư mục dự án và chạy lệnh:
   ```bash
   python make_ppt.py
   ```
   *(Nếu làm báo cáo riêng cho Tháng 6, chạy lệnh `python make_ppt_thang6.py`)*.
3. **Bước 3**: Kiểm tra sản phẩm đầu ra tại thư mục `reports/`:
   - File PowerPoint `.pptx` dùng để trình chiếu/chỉnh sửa nâng cao.
   - File PDF `.pdf` dùng để gửi báo cáo nhanh cho Ban Giám đốc.

---

---

## 🛠 4. ĐỊNH HƯỚNG PHÂN TÍCH NÚT THẮT & HỖ TRỢ ĐƠN VỊ (GIAI ĐOẠN TỚI)

1. **Giữ ổn định báo cáo đã chốt với người trình bày**:
   - Đối với báo cáo đã duyệt và giao cho người trình bày cho cuộc họp, giữ nguyên nội dung slide để đảm bảo người trình bày nắm chắc kịch bản, tránh thay đổi đột ngột.
2. **Quy trình hỗ trợ tháo gỡ nút thắt ngâm đọng cho giai đoạn tới**:
   - **Phân tích thời gian ngâm đọng (Aging)**: Rà soát các ý tưởng có thời gian gửi đã lâu nhưng vẫn ở trạng thái trung gian (`Đang triển khai`, `Đang lập A3`, `Đề nghị mới`).
   - **Đối chiếu thực địa**: Ban Cải tiến đối chiếu trạng thái TĐV xác nhận với tiến độ thực tế tại phân xưởng để phát hiện vướng mắc kỹ thuật/hành chính.
   - **Hỗ trợ trực tiếp**: Ban Cải tiến xuống làm việc cùng phân xưởng hỗ trợ tính toán giá trị làm lợi, hướng dẫn viết báo cáo A3 và chốt duy trì để giải phóng các bài bị nghẽn.

---

## 📋 5. QUY ĐỊNH PHÂN LOẠI NGHIỆP VỤ THEO TRẠNG THÁI Ý TƯỞNG

1. **`Xem xét` & `Chờ phê duyệt`**:
   - Dành cho các ý tưởng mới gửi ngoài khả năng quyết định phê duyệt của Phòng Cải tiến.
   - **Thao tác**: Chuyển hồ sơ lên **Ban Giám đốc (BGĐ)** xem xét đánh giá và quyết định có phê duyệt triển khai hay không.
2. **`Khen thưởng`**:
   - Dành cho các ý tưởng đã hoàn tất hồ sơ khen thưởng và tính toán giá trị làm lợi/điểm thưởng.
   - **Thao tác**: Đang trình **Ban Giám đốc (BGĐ)** ký quyết định khen thưởng chính thức (bước cuối trước khi chuyển sang `Hoàn thành`).
