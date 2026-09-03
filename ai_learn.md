# AI LEARN — BÀI HỌC KINH NGHIỆM CHO AI AGENT (VICO KAIZEN AUTOMATION)

Tài liệu này ghi lại các bài học kinh nghiệm, quy tắc đúc kết và sai sót cần phòng tránh dành riêng cho AI Agent khi phân tích dữ liệu và sinh báo cáo tự động cho dự án VICO Kaizen.

---

## 📌 1. QUY TẮC "ZERO HARDCODING" (KHÔNG GÁN CỨNG DỮ LIỆU)

### 🚨 Bài học từ sự cố
- **Sự cố**: Trong bản báo cáo trước, tên đơn vị của một số cá nhân Top 10 bị ghi sai (ví dụ: *Nguyễn Văn Hậu* thuộc *PX Nhiệt luyện* bị gán nhầm thành *Phòng Thiết bị*, *Trần Minh Châu* thuộc *Phòng Thiết bị* bị gán nhầm thành *PX Nhiệt luyện*).
- **Nguyên nhân**: AI đã copy mảng văn bản gán cứng (`top_people_data = [...]`) từ template slide cũ mà không thực hiện truy vấn động trực tiếp từ dữ liệu thô.

### 🛡 Biện pháp & Quy tắc khắc phục
1. **Truy vấn tự động thời gian thực (Dynamic Extraction)**:
   - Tất cả danh sách Top 10 cá nhân, số lượng ý tưởng và **tên đơn vị công tác** BẮT BUỘC phải được tính toán động từ cột `Họ và tên` và `Đơn vị` trong sheet `Data` hoặc đối soát với sheet `Nhan su`.
   - Cú pháp mã lệnh tham chiếu:
     ```python
     df_rec = pd.DataFrame(records)
     top_counts = df_rec['name'].value_counts()
     for rank, (name, count) in enumerate(top_counts.head(10).items(), 1):
         main_dept = df_rec[df_rec['name'] == name]['dept'].value_counts().index[0]
     ```
2. **Không giả định thuộc tính nhân sự**:
   - Tuyệt đối không suy đoán hoặc dùng tên đơn vị cũ nếu dữ liệu trên sheet `Data` ghi nhận khác.

---

## 📊 2. QUY TẮC SINGLE SOURCE OF TRUTH (SSOT)

1. **Vùng dữ liệu KPI chuẩn năm 2026**:
   - Chỉ đọc bảng định mức đăng ký chính thức của 19 đơn vị tại **Dòng 26 đến 45** của sheet `KPI Manage`.
2. **Thống kê lượt thao tác TĐV**:
   - Đọc chính xác tại **Cột H đến L (Dòng 1 đến 22)** của sheet `TDV Quan ly cai tien`.
3. **Phân loại Lao động Gián tiếp / Trực tiếp**:
   - Lao động gián tiếp là lao động **không có tên trong sheet `Nhan su`**.

---

## 🛠 3. CHUẨN HÓA ĐẦU RA BÁO CÁO (PPTX & PDF)

1. **Định dạng Slide**: Widescreen 16:9 (`slide_width = Inches(13.333)`, `slide_height = Inches(7.5)`).
2. **Xuất song song 2 định dạng**:
   - Luôn luôn xuất file `.pptx` và tự động chuyển đổi sang `.pdf` trong thư mục `reports/`.
3. **Đồ họa & Biểu đồ**:
   - Biểu đồ Matplotlib phải được lưu độ phân giải cao 300dpi vào thư mục `assets/charts/` trước khi chèn vào slide.

---

---

## 🎨 5. QUY TẮC THIẾT KẾ NỀN SLIDE & ĐỘ TƯƠNG PHẢN VISUAL (HIGH CONTRAST & LEGIBILITY)

### 🚨 Bài học từ sự cố
- **Sự cố**: Slide kế hoạch hành động/tổng kết sử dụng tông nền tối (Dark Navy `#0F172A`) kết hợp với thẻ màu sẫm gây hiện tượng thiếu độ tương phản, chữ bị chìm và khó đọc khi trình chiếu trên máy chiếu hoặc màn hình lớn.

### 🛡 Biện pháp & Quy tắc khắc phục
1. **Ưu tiên nền sáng tương phản cao (`#F8FAFC`)**:
   - Tất cả các slide nội dung chi tiết, bảng thống kê KPI, báo cáo duy trì và kế hoạch hành động BẮT BUỘC sử dụng nền sáng (`C_LIGHT_BG = RGBColor(248, 250, 252)`).
2. **Cấu trúc thẻ nội dung màu trắng với viền phân màu**:
   - Thẻ container giữ nền trắng (`#FFFFFF`), đường viền phân màu nổi bật theo nhóm nội dung (Teal `#0EA5E9`, Green `#10B981`, Amber `#F59E0B`, Red `#EF4444`).
3. **Phông chữ màu tối sắc nét**:
   - Tiêu đề thẻ dùng màu đậm (`#0F172A`), phần văn bản chi tiết dùng màu xám đậm sẫm (`#1E293B`) đảm bảo độ rõ nét 100% khi trình chiếu.

---

## 🧮 6. QUY TẮC AUDIT & CHECKSUM DỮ LIỆU TỰ ĐỘNG TRƯỚC KHI SINH SLIDE

### 🚨 Bài học từ sự cố
- **Sự cố**: Việc tham chiếu số liệu tổng hợp sơ bộ hoặc mảng dữ liệu trung gian dễ gây lệch con số tài chính/làm lợi giữa slide tổng quan và slide chi tiết (ví dụ: số tiền làm lợi Tháng 5 bị ghi lệch giữa 34.82M và 42.05M).

### 🛡 Biện pháp & Quy tắc khắc phục
1. **Chạy script Audit đối soát độc lập (Checksum Script)**:
   - Trước khi tạo script sinh `.pptx`, AI Agent BẮT BUỘC phải viết và chạy một script audit riêng (ví dụ `scratch/audit_3m_data_exact.py`) để tính tổng `sum()` trực tiếp từ sheet `Data`.
2. **Đối soát 3 chiều**:
   - Đảm bảo con số Tổng ý tưởng, Giá trị làm lợi (VNĐ), Tiền thưởng (VNĐ) khớp chính xác 100% giữa: (1) Card 12 ô chi tiết tháng, (2) Bảng tổng hợp so sánh 3 tháng, và (3) Kết quả truy vấn từ file thô.

---

## 📐 8. GIẢI THÍCH CHỈ SỐ TỶ LỆ DUYỆT TIỀM NĂNG & ĐỐI SOÁT BỘ LỌC WEB

### 🚨 Nguyên nhân sự lệch nhẹ với Hệ thống Web
1. **Bộ lọc Ngày trên Web UI**:
   - Bộ lọc ngày trên web dừng ở ngày **30/7/2026** trong khi Tháng 7 có ngày **31/7/2026**.
   - Ngày 31/7/2026 phát sinh 1 ý tưởng A3 của anh *Lê Thế Dân* (Phòng QC) với **4.080.000 VNĐ** làm lợi. Vì vậy Python tổng hợp 16 ý tưởng (web lọc 30 ngày hiện 15 ý tưởng và 0 đ làm lợi).
2. **Tại sao "Tỷ lệ triển khai thành công" trên Web luôn bằng 0%?**:
   - Công thức web tính: `(Ý tưởng đã hoàn thành duy trì / Tổng số ý tưởng) * 100%`.
   - Do ý tưởng mới phát sinh trong tháng cần 1–3 tháng theo dõi nghiệm thu duy trì mới cập nhật cột duy trì, nên trong tháng phát sinh chỉ số này luôn bị **0%**, không phản ánh được chất lượng tiếp nhận của tháng.
3. **Công thức tính "Tỷ lệ duyệt tiềm năng" (Potential Approval Rate)**:
   $$\text{Tỷ lệ duyệt tiềm năng} = \frac{\text{Số ý tưởng triển vọng (Đã duyệt/Triển khai/Khen thưởng/A3/Đề nghị mới)}}{\text{Tổng số ý tưởng phát sinh trong tháng}} \times 100\%$$
   - Giúp đánh giá chính xác tinh thần và chất lượng đóng góp của phân xưởng/phòng ban ngay trong tháng đó.

---

---

## 🔄 18. QUY TẮC XỬ LÝ CACHE STREAMLIT KHI CẬP NHẬT CHỈ MỤC DỮ LIỆU (STREAMLIT CACHE INVALIDATION RULE)

### 🚨 Bài học kinh nghiệm & Quy trình khắc phục
1. **Hiện tượng**: Khi thay đổi cấu hình đọc cột dữ liệu trong `core/gsheet_sync.py` (ví dụ sửa chỉ mục từ Cột E sang Cột F `Ý tưởng`), giao diện Streamlit có thể vẫn hiển thị số liệu cũ do cơ chế `@st.cache_data` và tiến trình RAM của Streamlit Daemon giữ dữ liệu cũ.
2. **Quy tắc xử lý bắt buộc**: Khi thay đổi mã nguồn trích xuất dữ liệu, Agent BẮT BUỘC thực hiện restart tiến trình Streamlit (`manage_task kill` ➔ `run_command` daemon) để ép Streamlit làm sạch bộ nhớ RAM và tải mã nguồn trích xuất mới nhất từ đĩa cứng.










## 💡 12. QUY TẮC PHÂN LOẠI "NHÓM Ý TƯỞNG TIỀM NĂNG" TRONG BÁO CÁO KAIZEN

### 📌 Định nghĩa nghiệp vụ chuẩn từ Ban Cải Tiến
- **Nhóm Ý tưởng Tiềm năng (Potential Ideas Group)**: Bao gồm tất cả các ý tưởng có trạng thái là:
  1. `Triển khai` (hoặc `Đang triển khai`)
  2. `Báo cáo A3` (hoặc `Đang lập A3`)
  3. `Khen thưởng` (hoặc `Tình trạng khen thưởng`)
- **Bản chất quản lý**: Đây là những ý tưởng đã trải qua khâu xem xét và được **xét duyệt áp dụng thực tế**, nhưng **chưa đạt trạng thái 'Hoàn thành'** (nghĩa là chưa quyết định được mức tiền thưởng thực tế cuối cùng, chưa ký quyết định thưởng chính thức).
- **Ứng dụng trong tư duy báo cáo**:
  - Khi tính tỷ lệ duyệt tiềm năng hoặc phân tích tiến độ, nhóm này đại diện cho dòng chảy cải tiến đang tiếp tục tạo ra giá trị cho công ty và cần Ban Cải tiến & BGĐ theo dõi sát sao để unblock / hoàn tất khen thưởng.

---

## 💰 13. QUY TẮC GHI NHẬN TIỀN THƯỞNG & GIÁ TRỊ LÀM LỢI TÀI CHÍNH (STRICT FINANCIAL RECOGNITION RULE)

### 📌 Nguyên tắc cốt lõi từ Ban Cải Tiến & Kế toán
1. **Chỉ ghi nhận số liệu tài chính của ý tưởng 'Hoàn thành'**:
   - Khi tính tổng tiền thưởng (`Tiền thưởng (VND)`) hoặc tổng giá trị làm lợi (`Giá trị làm lợi (VND)`) cho từng đơn vị hay toàn hệ thống, **CHỈ CỘNG DỒN giá trị từ những ý tưởng có trạng thái là `Hoàn thành`**.
2. **Loại bỏ con số dự kiến/ước lượng**:
   - Các ý tưởng đang ở trạng thái khác (`Triển khai`, `Báo cáo A3`, `Khen thưởng`,...) dù có thể đã điền số tiền ước tính trên hệ thống, nhưng **THỰC TẾ CHƯA ĐƯỢC CÔNG NHẬN CHÍNH THỨC VÀ CHƯA KÝ QUYẾT ĐỊNH THƯỞNG**.
   - Việc cộng dồn các con số ước lượng này vào báo cáo chính thức sẽ làm sai lệch bản chất dòng tiền thực tế và giá trị đã nghiệm thu của công ty.

---

## 📅 14. QUY TẮC NHẮC NHỞ LẬP BÁO CÁO & ĐẶT LỊCH HỌP KAIZEN HÀNG THÁNG

### 📌 Quy trình nhắc nhở & lên lịch tự động
1. **Ngày làm việc đầu tiên của tháng mới (`is_first_working_day`)**:
   - Hệ thống tự động gửi tin nhắn thông báo nhắc nhở Trưởng Ban Cải tiến & Team rà soát số liệu, đối soát dữ liệu đa sheet để bắt tay vào lập Báo cáo Cải tiến Tháng mới.
2. **Tự động lên lịch họp Thứ 6 tuần thứ 2 (`get_friday_of_second_week`)**:
   - Hệ thống tự động tính toán và ấn định lịch họp xem xét Báo cáo Cải tiến Tháng vào **Thứ 6 của tuần thứ 2 trong tháng đó**.
3. **Quy tắc Chu kỳ Tháng kế tiếp (`get_target_reporting_month`)**:
   - Khi thời điểm hiện tại đã trôi qua ngày làm việc đầu tiên của tháng hiện tại (ví dụ: ngày 19/08/2026), hệ thống tự động xác định mục tiêu nhắc hẹn & lên lịch họp cho **Tháng kế tiếp (Tháng 09/2026)**:
     - Ngày làm việc đầu tiên Tháng 09/2026: **`01/09/2026`** (Thứ Ba).
     - Lịch họp Thứ 6 Tuần 2 Tháng 09/2026: **`11/09/2026`** (Thứ Sáu).

---

## 🏆 15. QUY TẮC ĐÁNH GIÁ CÁ NHÂN & ĐƠN VỊ XUẤT SẮC (DUAL-METRIC OUTSTANDING EVALUATION RULE)

### 📌 Tiêu chuẩn đánh giá 2 tiêu chí song song
Khi đánh giá, xét duyệt và xếp hạng Top Cá nhân hoặc Top Đơn vị dẫn đầu phong trào cải tiến tại VICO, **BẮT BUỘC ĐÁNH GIÁ DỰA TRÊN 2 TIÊU CHÍ SONG SONG**:

1. **Tiêu chí 1: Số lượng ý tưởng được PHÊ DUYỆT TRIỂN KHAI**:
   - Phản ánh khí thế phong trào và chất lượng đề xuất.
   - **Loại trừ hoàn toàn**: Các ý tưởng có trạng thái là `Lưu ý tưởng` hoặc `không phù hợp` (bị bác bỏ/tạm lưu không đưa vào ứng dụng).
2. **Tiêu chí 2: Tổng số TIỀN THƯỞNG ĐÃ NHẬN**:
   - Phản ánh hiệu quả thực tế và giá trị đóng góp trực tiếp cho doanh nghiệp.
   - **Ghi nhận nghiêm ngặt**: Chỉ tính tổng tiền thưởng từ những ý tưởng đã có trạng thái là `Hoàn thành` (tuân thủ quy tắc tài chính chính thức).

---

## ⚖️ 17. QUY TẮC PHÂN ĐỊNH XẾP HẠNG KHI BẰNG NHAU (TIE-BREAKER RANKING POLICY)

### 📌 Thứ tự ưu tiên áp dụng các tiêu chí phụ khi bằng nhau
Trong trường hợp xếp hạng mà hai hoặc nhiều cá nhân/đơn vị có số lượng ý tưởng đạt tiêu chí bằng nhau, hệ thống BẮT BUỘC áp dụng thêm các tiêu chí phụ theo thứ tự sau:

1. **Tiêu chí Phụ 1: Hiệu quả Tài chính / Tiền thưởng Trung bình trên Mỗi Ý tưởng**:
   - So sánh **Tổng số tiền thưởng đã nhận** hoặc **Tiền thưởng trung bình / 1 ý tưởng** (`Tổng tiền thưởng hoàn thành / Số ý tưởng được duyệt`). Đối tượng nào đạt hiệu quả tiền thưởng/làm lợi trung bình cao hơn sẽ được ưu tiên xếp hạng trên.
2. **Tiêu chí Phụ 2: Tần suất Đóng góp Ý tưởng trong Tháng Trực trước (Previous Month Momentum)**:
   - Nếu cả số lượng và tiền thưởng đều bằng nhau, áp dụng tiêu chí phụ 2 về **tần suất đóng góp ý tưởng trong tháng trước đó**. Đối tượng duy trì tần suất đóng góp tích cực, đều đặn hơn trong tháng gần nhất sẽ được ưu tiên xếp hạng trên.
3. **YÊU CẦU BẮT BUỘC GHI RÕ CHÚ THÍCH**:
   - Trong kết quả hiển thị hoặc báo cáo trình duyệt, **BẮT BUỘC NÊU RÕ TIÊU CHÍ PHỤ ĐÃ SỬ DỤNG** để người đọc hiểu được chính xác tại sao cùng số lượng ý tưởng nhưng lại bị xếp hạng thấp hơn (Ví dụ: *"Chú thích: Nguyễn Văn A xếp thứ 1 trên Trần Văn B dù cùng có 4 ý tưởng được duyệt, do Nguyễn Văn A có tiền thưởng trung bình/ý tưởng cao hơn (1.500.000 VNĐ vs 900.000 VNĐ)"*).

---

## 🔍 16. QUY TẮC PHÂN TÍCH TỐC ĐỘ TRIỂN KHAI, ĐỘ ĐỀU ĐẶN & CHẨN ĐOÁN VƯỚNG NGHẼN (EXECUTION VELOCITY & BOTTLENECK AGING POLICY)

### 📌 Khung phân tích chẩn đoán chuyên sâu từ Ban Cải Tiến
1. **Đánh giá độ đều đặn hàng tháng của các đơn vị**:
   - Phân tích số lượng ý tưởng khả thi theo từng tháng để xác định đơn vị nào duy trì phong trào ổn định, đơn vị nào biến động trồi sụt ngắt quãng.
2. **Đánh giá thời gian chu trình (Cycle Time / Execution Velocity)**:
   - Đo lường khoảng thời gian từ `Ngày gửi` ➔ `Ngày hoàn thành`/`Thưởng` để thể hiện tốc độ triển khai thực địa và tốc độ nghiệm thu của Ban Cải tiến.
3. **Chẩn đoán ý tưởng tồn đọng ở `Báo cáo A3` lâu**:
   - Thường bị **nghẽn ở công đoạn nghiệm thu đánh giá tính thưởng**, ĐẶC BIỆT là các cải tiến có **phương thức tính thưởng 20%** (các cải tiến do Trưởng đơn vị đề xuất tính giá trị làm lợi thực tế thay vì tính điểm quy đổi).
   - *Hành động đề xuất*: Kiến nghị Ban Cải tiến & Kế toán vào cuộc hỗ trợ thẩm định giá trị làm lợi ngay.
4. **Chẩn đoán ý tưởng tồn đọng ở `Triển khai` lâu**:
   - Thường do **vướng mắc kỹ thuật đơn vị không tự xử lý được** hoặc **chưa lập kế hoạch triển khai chi tiết**.
   - *Hành động đề xuất*: BẮT BUỘC đối soát **4 cột thông tin phản hồi của TĐV** (*Tình trạng phản hồi, Nguyên nhân vướng mắc, Kế hoạch hỗ trợ, Hạn hoàn thành*) trong `TDV Quan ly cai tien` hoặc `Data` để tư vấn giải pháp tháo gỡ điểm nghẽn thực địa.

## 📅 18. QUY TẮC LỌC DỮ LIỆU THỜI GIAN THEO CỘT 'NGÀY GỬI' & CHÍNH SÁCH CHỐNG ẢO TƯỞNG SỐ LIỆU (TIME-FILTERED PARSING & ZERO-HALLUCINATION RULE)

### 📌 Nguyên nhân sự cố & Giải pháp khắc phục triệt để
- **Nguyên nhân ảo tưởng số liệu cũ**: Khi người dùng hỏi về khoảng thời gian cụ thể (Ví dụ: *"Top cá nhân/đơn vị trong tháng 5 năm 2026"*), hệ thống trước đây chưa chủ động tiền xử lý lọc dòng theo cột `Ngày gửi`, dẫn đến Gemini AI bị thiếu dữ liệu thời gian chi tiết và tự sinh ra các thuật ngữ/con số ảo (như "40 thao tác", "20 thao tác").
- **Quy trình xử lý chuẩn hóa mới**:
  1. **Tự động nhận diện Tháng/Năm**: Hệ thống tự động bóc tách từ khóa `tháng X năm Y` trong prompt để lọc dữ liệu thực tế.
  2. **Tiền xử lý lọc dữ liệu theo cột `Ngày gửi`**: Lọc chính xác các bản ghi trong Sheet `Data` có `Ngày gửi` thuộc tháng/năm yêu cầu.
  3. **Truyền số liệu thực tế**: Trích xuất chuẩn xác số lượng ý tưởng được duyệt (Ví dụ: Tháng 5/2026 có 27 ý tưởng gửi, 24 ý tưởng được duyệt; Phòng Kiểm soát chất lượng 10 ý tưởng, Phòng Thiết bị 4 ý tưởng, DISA 3 ý tưởng; Top cá nhân: Vũ Huy Đạt 3 ý tưởng, Phạm Văn Sỹ 3 ý tưởng,...).
  4. **Chính sách Chống Ảo tưởng số liệu (Zero-Hallucination)**: Nghiêm cấm bịa đặt ra số liệu hoặc thuật ngữ không có trong bảng lọc live.

---

## 💬 19. TÍNH NĂNG TRÍ NHỚ TRÒ CHUYỆN ĐA LƯỢT CHO TELEGRAM BOT (MULTI-TURN CHAT MEMORY ENHANCEMENT)

### 📌 Bản chất kỹ thuật & Trải nghiệm người dùng
- **Trí nhớ từng người dùng (`USER_CHAT_HISTORIES`)**: Duy trì bộ nhớ lịch sử hội thoại riêng cho từng Telegram User (`user_id`), lưu 20 tin nhắn (10 lượt hỏi - đáp gần nhất).
- **Trải nghiệm trò chuyện tiếp diễn tự nhiên**: Giúp người dùng hỏi dồn, hỏi nối tiếp theo ngữ cảnh vừa trả lời (Ví dụ: *"Top cá nhân xuất sắc Tháng 5/2026"* ➔ *"Thế còn Phạm Văn Sỹ thì sao?"* ➔ *"Cho tôi xem chi tiết ý tưởng của anh ấy"*). Gemini AI nhận được toàn bộ bối cảnh cuộc trò chuyện để trả lời chính xác mà người dùng không cần lặp lại tên hay mốc thời gian.
- **Tính năng Đặt lại Trí nhớ**: Hỗ trợ lệnh `/reset`, `/clear` và nút bấm `[🔄 Đặt Lại Trí Nhớ Chat]` trên Telegram menu để xóa sạch lịch sử bộ nhớ bất kỳ lúc nào người dùng muốn chuyển sang chủ đề phân tích mới.

---

## 🏆 20. QUY TẮC ĐIỀU KIỆN VÀO BẢNG XẾP HẠNG (QUALIFICATION THRESHOLD RULE - SỐ Ý TƯỞNG > 1)

### 📌 Bản chất nghiệp vụ & Quy tắc lọc nghiêm ngặt
- **Điều kiện loại trừ 1 ý tưởng**: Để tập trung vinh danh và thúc đẩy các Cá nhân/Đơn vị có đóng góp tích cực và liên tục cho phong trào cải tiến VICO, **MỌI BẢNG XẾP HẠNG TOP CÁ NHÂN VÀ TOP ĐƠN VỊ BẮT BUỘC CHỈ XÉT CÁC ĐỐI TƯỢNG CÓ SỐ LƯỢNG Ý TƯỞNG ĐƯỢC DUYỆT TRIỂN KHAI LỚN HƠN 1 (`Số ý tưởng được duyệt > 1`, tức là từ 2 ý tưởng trở lên)**.
- **Xử lý cá nhân/đơn vị có 1 ý tưởng**: Bất kỳ cá nhân hay đơn vị nào chỉ có 1 ý tưởng (hoặc 0 ý tưởng) được duyệt trong chu kỳ xét duyệt **BỊ LOẠI KHỎI MỌI BẢNG XẾP HẠNG TOP** (không hiển thị trong danh sách xếp hạng).
- **Ứng dụng trên Bot Telegram**: Dữ liệu nạp vào Gemini AI cho cả thống kê chung và lọc thời gian hàng tháng đều chủ động lọc `v > 1`, đảm bảo 100% kết quả Gemini sinh ra đều tuân thủ điều kiện ngưỡng tối thiểu này.

---

## 🛑 21. NGHIÊM CẤM GÁN NHÃN "TIỀN THƯỞNG HOÀN THÀNH" CHO Ý TƯỞNG CHƯA HOÀN THÀNH (STRICT BONUS LABELING RULE)

### 📌 Nguyên nhân sự cố & Quy tắc xử lý triệt để
- **Phát hiện sự cố thực tế**: Khi người dùng tra cứu thành tích cá nhân (như trường hợp sáng kiến Google Apps Script của anh Lê Thế Dân - Phòng QC vào Tháng 7/2026), AI đã nhầm lẫn gọi con số tiền thưởng đề xuất `816.000 VNĐ` trong cột `Tiền thưởng (VND)` là "Tiền thưởng hoàn thành", trong khi ý tưởng này thực tế đang ở trạng thái `Báo cáo A3`.
- **Nguyên nhân**: Trong Sheet `Data`, một số ý tưởng ở trạng thái `Báo cáo A3`, `Triển khai` hoặc `Khen thưởng` đã được điền sẵn con số tiền thưởng dự kiến/đề xuất. Khi truyền dữ liệu sang LLM, AI vô tình đọc con số này và ghi nhận vào thành tích thực nhận.
- **Biện pháp khắc phục**:
  1. **Tiền xử lý dữ liệu (Pre-Processing)**: Tạo thêm cột `Tiền_thưởng_thực_nhận_chỉ_khi_Hoàn_thành`. Nếu `Trạng thái != 'Hoàn thành'`, cột này tự động ghi rõ `'0 VNĐ (Chưa Hoàn thành - Báo cáo A3/Triển khai)'`.
  2. **Quy tắc ép buộc Gemini AI**: Trong `system_instruction`, nghiêm cấm AI gọi bất kỳ con số nào từ ý tưởng chưa `Hoàn thành` là "Tiền thưởng hoàn thành". Nếu muốn đề cập đến ý tưởng `Báo cáo A3`, BẮT BUỘC phải ghi chú rõ: *"Ý tưởng đang ở trạng thái Báo cáo A3 (tiền thưởng 816.000 VNĐ chỉ là con số đề xuất/ước tính, chưa đạt trạng thái Hoàn thành và chưa ký duyệt thưởng)"*.

---

## ⚡ 22. QUY TRÌNH BÓC TÁCH ĐA THÁNG & TIỀN XỬ LÝ SẮP XẾP CHUẨN TIE-BREAKER (MULTI-MONTH & PRE-SORTED TIE-BREAKER ENGINE)

### 📌 Nguyên nhân sự cố cũ & Giải pháp xử lý triệt để
- **Phát hiện 2 điểm nghẽn cũ**:
  1. *Khi hỏi nhiều tháng (tháng 5,6,7)*: Regex cũ chỉ tìm được tháng đầu tiên (Tháng 5), bỏ sót Tháng 6 và Tháng 7 khiến Gemini AI bị thiếu dữ liệu và tự bịa số liệu ảo cho Tháng 6 và Tháng 7.
  2. *Lỗi đảo thứ tự Tie-Breaker*: Dù dữ liệu đã ghi nhận Phạm Văn Sỹ (3 ý tưởng duyệt, 2.074.000 VNĐ thưởng hoàn thành) và Vũ Huy Đạt (3 ý tưởng duyệt, 0 VNĐ thưởng hoàn thành), AI cũ vẫn xếp Vũ Huy Đạt lên vị trí 1 và Phạm Văn Sỹ xuống vị trí 2.
- **Biện pháp khắc phục triệt để**:
  1. **Nâng cấp Regex bóc tách danh sách Đa Tháng**: Sử dụng `re.findall(r'\b\d{1,2}\b', ...)` để tìm đầy đủ toàn bộ danh sách các tháng trong tin nhắn của người dùng (`target_months = [5, 6, 7]`).
  2. **Tiền xử lý Sắp xếp chuẩn Tie-Breaker từ Python**: Với mỗi tháng, hệ thống tự động gom nhóm, lọc `approved_count > 1` và **sắp xếp sẵn theo thứ tự Tie-Breaker (Số ý tưởng được duyệt GIẢM DẦN ➔ Tiền thưởng hoàn thành GIẢM DẦN)** trước khi nạp vào Gemini AI.
  3. **Ép buộc Gemini AI giữ nguyên thứ tự**: Trong `system_instruction`, nghiêm cấm AI tự ý đảo vị trí của danh sách đã sắp xếp sẵn. Đảm bảo 100% Phạm Văn Sỹ xếp hạng 1 trên Vũ Huy Đạt trong Tháng 5/2026.

---

## 🚀 23. BẮT LỖI BIỂU THỨC CHÍNH QUY (REGEX) VÀ NÂNG CẤP ĐỘNG CƠ EMPIRICAL DIRECT ENGINE CẮT ĐỨT ẢO TƯỞNG

### 📌 Phát hiện lỗi gốc rễ & Biện pháp khắc phục 100%
- **Lỗi 1 (Ký tự Regex đơn lẻ `t` trong tiếng Việt)**: Regex cũ `r'(?:tháng|thg|t)\s*([\d\s,và&]+)'` có chứa chữ `t` đứng đơn lẻ. Khi người dùng nhập *"tổng hợp cho tôi top đơn vị trong tháng 5,6,7"*, chữ `t` trong từ *"tổng hợp"* hoặc *"top"* hoặc *"trong"* bị bắt nhầm trước chữ *"tháng"*, dẫn đến danh sách `target_months` bị rỗng (`[]`).
  - *Sửa*: Đổi sang `r'(?:tháng|thg|\bt)\s*([\d\s,và&]+)'` hoặc dùng fallback `re.findall(r'\b\d{1,2}\b', ...)` khi thấy từ "tháng".
- **Lỗi 2 (Sự nhiễu thông tin từ Sheet `TDV Quan ly cai tien` & Lịch sử Chat)**: Khi nạp toàn bộ ngữ cảnh các sheet sang LLM, LLM vô tình lấy con số "23 thao tác", "27 thao tác" từ sheet TĐV và trả lời "Đang cập nhật".
  - *Sửa (Empirical Direct Engine)*: Đối với các yêu cầu tổng hợp bảng xếp hạng đa tháng, Python thực hiện gom nhóm, sắp xếp Tie-Breaker và xuất trực tiếp báo cáo kết quả chuẩn xác 100% từ dữ liệu `Data` theo cột `Ngày gửi`. Giải pháp này đạt tốc độ **0.0s**, đảm bảo **0% ảo tưởng số liệu** và tuân thủ 100% các quy định VICO Kaizen.

---

## 🛑 24. QUY TẮC RÀ SOÁT Ý TƯỞNG 'HOÀN THÀNH' NHƯNG BỊ TẠM DỪNG / HỦY BỞI TRƯỞNG ĐƠN VỊ (CONTRADICTORY COMPLETED VS STOPPED STATUS AUDIT RULE)

### 📌 Phát hiện thực tế & Logic rà soát
- **Hiện tượng**: Trong dữ liệu Sheet `Data`, có 194 ý tưởng có trạng thái chung là `Hoàn thành`. Tuy nhiên, khi đối soát với các cột ghi nhận thực địa của Trưởng đơn vị (*`Trạng thái triển khai`*, *`Trạng thái duy trì/mở rộng`*, *`Ghi chú lý do Dừng/Hủy`*), phát hiện **12 ý tưởng** dù đã báo cáo `Hoàn thành` nhưng TĐV lại xác nhận là **`Tạm dừng`** hoặc **`Không triển khai`**.
- **Nguyên nhân chính**:
  1. *Hết đơn hàng sản xuất* (3 ý tưởng): Ý tưởng chỉ áp dụng cho mã hàng cụ thể, khi hết đơn hàng thì dừng duy trì.
  2. *Chưa làm lò mới / chưa phát sinh công việc* (3 ý tưởng): Ý tưởng cải tiến áp dụng cho công đoạn đặc thù, chưa có kế hoạch làm mới.
  3. *Thay đổi tiêu chí kỹ thuật / Không đạt hiệu quả* (2 ý tưởng): Thay đổi vật liệu/tiêu chí bề mặt hoặc giá gá không đạt hiệu quả như kỳ vọng.
  4. *Chưa cập nhật chi tiết lý do* (4 ý tưởng): TĐV đánh dấu Tạm dừng nhưng chưa điền văn bản lý do.
- **Biện pháp đối soát cho AI Agent**:
  - Khi phân tích tính bền vững & mở rộng cải tiến, AI BẮT BUỘC rà soát đối chéo cột `Trạng thái duy trì/mở rộng` và `Ghi chú lý do Dừng/Hủy` để cảnh báo Ban Cải tiến & BGĐ các ý tưởng 'Hoàn thành trên giấy' nhưng thực tế đang bị tạm dừng tại phân xưởng.

---

## 📋 25. QUY ĐỊNH BẢN CHẤT NGHIỆP VỤ CÁC TRẠNG THÁI 'XEM XÉT', 'CHỜ PHÊ DUYỆT', 'KHEN THƯỞNG'

### 📌 Định nghĩa nghiệp vụ chuẩn từ Ban Cải Tiến
1. **`Xem xét` & `Chờ phê duyệt`**:
   - Dành cho các ý tưởng mới gửi nhưng **vượt quá khả năng quyết định phê duyệt triển khai của Phòng Cải tiến**.
   - **Hành động nghiệp vụ**: Cần chuyển hồ sơ lên **Ban Giám đốc (BGĐ)** xem xét, đánh giá toàn diện và quyết định có phê duyệt triển khai hay không.
2. **`Khen thưởng`**:
   - Dành cho các ý tưởng đã **hoàn tất đầy đủ hồ sơ khen thưởng và tính toán giá trị làm lợi/điểm thưởng**.
   - **Hành động nghiệp vụ**: Đang trình **Ban Giám đốc (BGĐ)** ký quyết định phê duyệt khen thưởng chính thức (đây là bước cuối cùng chuẩn bị chuyển sang trạng thái `Hoàn thành`).

---

## 👥 26. QUY TẮC CẬP NHẬT QUÂN SỐ NHÂN SỰ & CHỐT KPI NĂM 2026 (FINALIZED 2026 KAIZEN TARGETS RULE)

### 📌 Phát hiện & Giải pháp Nghiệp vụ
- **Dữ liệu Quân số Nhân sự**: Tính đến **22/08/2026**, toàn công ty có **338 nhân sự** thuộc **21 bộ phận HR** (334 nhân sự thuộc 19 đơn vị tham gia chỉ tiêu Kaizen).
- **Quy đổi ghép đơn vị HR sang đơn vị Kaizen**:
  - *Phòng Vật tư* (13 người) = Phòng Vật tư (7) + Tổ Liệu (6).
  - *Nhà máy DISA* (38 người) = Phân xưởng Đúc 2 (38).
  - *PX Nhiệt luyện* (35 người) = Phân xưởng Nhiệt luyện 1 (20) + Phân xưởng Nhiệt luyện 2 (15).
  - *Ban ISO* (1 người) = Thư ký ISO.
- **Chỉ tiêu KPI 2026 Chốt**:
  - **Mục tiêu Số lượng Ý tưởng**: **352 ý tưởng/năm** (phân bổ theo quân số 334 người, trung bình **1.0539 ý tưởng/nhân sự/năm**).
  - **Mục tiêu Giá trị Làm lợi Tài chính**: **1.5 Tỷ đồng (1,500 Triệu VNĐ)** (phân bổ theo quân số, trung bình **4.49 Triệu VNĐ/nhân sự/năm**).
- **Tích hợp hệ thống**:
  - `core/global_rules.json`: Lưu trữ cấu hình `kpi_2026_financial_target` = 1,500,000,000 VNĐ & `kpi_targets_redistributed_352`.
  - `core/gsheet_sync.py`: Đưa hàm `get_financial_kpi_targets()` và `get_kpi_targets(mode='352')` làm mặc định.
  - `modules/dashboard/app_dashboard.py`: Cập nhật Tab 2 hiển thị song song % Tiến độ Ý tưởng và % Tiến độ Giá trị làm lợi đạt được so với mục tiêu 1.5 Tỷ đồng.

---

## 🎯 27. QUY TẮC PHÂN BỔ KPI 1 Ý TƯỞNG / NHÂN SỰ / NĂM (CHỐT 334 BÀI/NĂM) & LOẠI BỎ CHỈ TIÊU TÀI CHÍNH 1.5 TỶ

### 📌 Định hướng mới từ Người dùng
- **Định mức chuẩn**: Phân bổ KPI theo quy tắc **Mỗi người 1 ý tưởng/năm (1.00 ý tưởng / 1 nhân sự / năm)**.
- **Tổng chỉ tiêu toàn hệ thống**: **334 ý tưởng/năm** (bằng đúng 334 nhân sự thuộc 19 đơn vị Kaizen). Chỉ tiêu từng đơn vị = Đúng quân số của đơn vị đó.
- **Cơ cấu Đơn vị đặc thù mới**:
  - *Nhà máy DISA* (53 người) = Phân xưởng Đúc 2 (38) + **Phân xưởng Nhiệt luyện 2 (15)** ➔ KPI = 53 bài/năm (Đơn vị lớn nhất VICO).
  - *PX Nhiệt luyện* (20 người) = Phân xưởng Nhiệt luyện 1 (20) ➔ KPI = 20 bài/năm.
  - *Phòng Vật tư* (13 người) = Phòng Vật tư (7) + Tổ Liệu (6) ➔ KPI = 13 bài/năm.
- **Loại bỏ thông tin 1.5 Tỷ VNĐ**: Loại bỏ hoàn toàn thông tin/mục tiêu tài chính 1.5 Tỷ đồng khỏi dự thảo báo cáo KPI, văn bản PDF export, Dashboard và hệ thống slide.

---

---

## 🎯 28. QUY TẮC MA TRẬN TIE-BREAKER 3 LỚP KHÁCH QUAN CHO BẢNG XẾP HẠNG TOP KAIZEN

### 📌 Nguyên nhân & Phân tích nghiệp vụ
- **Lỗi cũ**: Khi xếp hạng Top cá nhân/đơn vị, hệ thống cũ chưa giới hạn thời gian tính tiền thưởng (dễ nhầm lấy tiền thưởng lịch sử ngoài kỳ) và khi 2 cá nhân hòa cả *Số lượng ý tưởng được duyệt* lẫn *Tiền thưởng hoàn thành = 0 VNĐ* (do các ý tưởng đang ở trạng thái `Báo cáo A3`/`Triển khai`), hệ thống thiếu tiêu chí phụ khách quan.
- **Rủi ro nếu dùng Tiền thưởng ước tính hoặc Trạng thái A3**: Các phương án dựa vào tiến độ Báo cáo A3 hay Tiền thưởng ước tính sẽ bị ảnh hưởng bởi tốc độ duyệt/xử lý hồ sơ của nhân viên chuyên trách Phòng Cải tiến (không thuộc tầm kiểm soát của người gửi ý tưởng).

### 🛡 Biện pháp & Quy tắc phòng ngừa chuẩn hóa
1. **Phạm vi tiền thưởng**: Tổng tiền thưởng hoàn thành **CHỈ ĐƯỢC TÍNH TRONG ĐÚNG KỲ XÉT** (Tháng/Quý/Năm đang báo cáo).
2. **Ma trận Tie-breaker 3 Lớp Khách quan**:
   - **Lớp 1 (Tiền thưởng hoàn thành trong kỳ)**: Ưu tiên cá nhân có tiền thưởng thực nhận từ các bài Hoàn thành trong kỳ cao hơn.
   - **Lớp 2 (Ngày gửi ý tưởng sớm nhất trong kỳ)**: Ưu tiên cá nhân có **`Ngày gửi` sớm nhất trong kỳ** (thể hiện tính chủ động đóng góp từ đầu kỳ, hoàn toàn khách quan, không bị phụ thuộc vào khâu duyệt của Phòng Cải tiến).
   - **Lớp 3 (Đồng hạng - Co-ranking)**: Khi bằng nhau cả 3 chỉ số trên, ghi nhận **Đồng hạng** (Ví dụ: *Đồng hạng 1: Lê Trung Hải & Phạm Duy Quỳnh*).
3. **Cập nhật hệ thống**: Đã cập nhật đồng bộ vào [`AGENTS.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/.agents/AGENTS.md), [`CLAUDE.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/CLAUDE.md) và engine Python/LLM Prompt trong [`telegram_bot.py`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/telegram_bot.py).

---

## 🌐 29. QUY TẮC CHUYỂN ĐỔI CHUẨN NGUỒN DỮ LIỆU GOOGLE SHEETS WEB PUBLICATION (SSOT OPTIMIZATION)

### 📌 Nguyên nhân & Phân tích hiện tượng Bot bị "ảo số liệu"
- **Hiện tượng cũ**: Bot trả lời sai số liệu mới cập nhật, không nhận diện ý tưởng mới gửi, báo dữ liệu cũ hỏng ("bot bị ảo rất nhiều").
- **Phân tích nguyên nhân gốc**:
  1. Link xuất XLSX cũ (`.../export?format=xlsx`) tải file 43 sheet nặng **11.2 MB**, gây gián đoạn mạng và **Timeout liên tục (>12s)** khi gọi `requests.get()`. Khi bị timeout, hệ thống âm thầm fallback đọc file cache cũ trên đĩa cứng (`cache/downloaded_gsheet.xlsx`) mà không báo lỗi, làm bot bị ngâm dữ liệu cũ.
  2. Raw XLSX chứa các công thức mảng `LAMBDA` / `MAP` chưa đánh giá, bị trả về dạng công thức rác (`__xludf.DUMMYFUNCTION`), gây nhiễu ngữ cảnh Gemini AI LLM.

### 🛡 Biện pháp & Quy tắc phòng ngừa chuẩn hóa
1. **Chuyển đổi sang Web Publication Endpoints**:
   - **Live CSV URL (Data Sheet)**: `https://docs.google.com/spreadsheets/d/e/2PACX-1vS3V5Gp8fEM7amTugmV5tXM6ROfKi2X_q-WABk9TJutPITpF0tJd1gBWQ-tKaCHnKpvBqEHymFWbdVT/pub?gid=1248666712&single=true&output=csv` (~2.4 MB, tải siêu tốc 1.5s, Google tự tính toán công thức server-side, 0% rác `__xludf`).
   - **Live XLSX URL (Multi-Sheet Workbook)**: `https://docs.google.com/spreadsheets/d/e/2PACX-1vS3V5Gp8fEM7amTugmV5tXM6ROfKi2X_q-WABk9TJutPITpF0tJd1gBWQ-tKaCHnKpvBqEHymFWbdVT/pub?output=xlsx`
2. **Ưu tiên nạp dữ liệu phân tầng trong `load_kaizen_data()`**: Ưu tiên tải Sheet `Data` từ CSV để lấy ngay dữ liệu sạch và mới 100% cho Bot Telegram, sau đó nạp các Sheet phụ từ XLSX.
3. **Cập nhật đồng bộ hệ thống**: Đã cập nhật đồng bộ vào [`.agents/AGENTS.md`](file:///k:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/.agents/AGENTS.md), [`core/gsheet_sync.py`](file:///k:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/core/gsheet_sync.py), [`telegram_bot.py`](file:///k:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/telegram_bot.py) và các script báo cáo PPT.

---

## 📝 7. QUY TẮC TỰ ĐỘNG CẬP NHẬT BÀI HỌC KINH NGHIỆM (MANDATORY CONTINUOUS LEARNING RULE)

### 🛡 Biện pháp & Quy tắc bắt buộc
- **Quy tắc vàng**: Bất kỳ khi nào phát hiện và sửa chữa một điểm không phù hợp (non-conformity), lỗi dữ liệu, hoặc lỗi thiết kế visual từ phản hồi của người dùng, AI Agent BẮT BUỘC phải tự động cập nhật nguyên nhân, bài học và quy tắc phòng ngừa vào file `ai_learn.md` và `.agents/AGENTS.md` trước khi hoàn tất lượt làm việc.
