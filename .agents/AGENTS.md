# WORKSPACE AGENT INSTRUCTIONS (VICO KAIZEN DATA ANALYTICS)

## 📌 Primary Data Source Rule
- **Primary Online Data Source**: Google Sheets Web Publication [Hoạt động cải tiến công ty](https://docs.google.com/spreadsheets/d/e/2PACX-1vS3V5Gp8fEM7amTugmV5tXM6ROfKi2X_q-WABk9TJutPITpF0tJd1gBWQ-tKaCHnKpvBqEHymFWbdVT/pubhtml?gid=1248666712&single=true).
- **Live Published CSV URL (Fast & Clean Data Sheet)**: `https://docs.google.com/spreadsheets/d/e/2PACX-1vS3V5Gp8fEM7amTugmV5tXM6ROfKi2X_q-WABk9TJutPITpF0tJd1gBWQ-tKaCHnKpvBqEHymFWbdVT/pub?gid=1248666712&single=true&output=csv`.
- **Live Published XLSX URL (Full Multi-Sheet Workbook)**: `https://docs.google.com/spreadsheets/d/e/2PACX-1vS3V5Gp8fEM7amTugmV5tXM6ROfKi2X_q-WABk9TJutPITpF0tJd1gBWQ-tKaCHnKpvBqEHymFWbdVT/pub?output=xlsx`.
- Cached offline fallback: [`cache/downloaded_gsheet.xlsx`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/cache/downloaded_gsheet.xlsx).

## 📂 Modular Directory Structure & Branching Architecture
- **Core Engine & SSOT Rules**: [`core/`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/core) (Contains `gsheet_sync.py` & `global_rules.json`)
- **Dashboard Branch**: [`modules/dashboard/`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/modules/dashboard) (Web App Streamlit `app_dashboard.py`)
- **Report Generator Branch**: [`modules/report_generator/`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/modules/report_generator) (PowerPoint slide generator `make_ppt.py`)
- **SSOT Business Rules**: [`.agents/rules/GLOBAL_BUSINESS_RULES.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/.agents/rules/GLOBAL_BUSINESS_RULES.md) (Centralized data analytics rules system)
- **Agent Non-Interference Policy**: [`.agents/rules/AGENT_NON_INTERFERENCE.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/.agents/rules/AGENT_NON_INTERFERENCE.md) (Strict scope boundary rule for AI Agent)
- **AI Lessons Learned**: [`ai_learn.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/ai_learn.md)
- **Handover Guide**: [`PROJECT_HANDOVER_GUIDE.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/PROJECT_HANDOVER_GUIDE.md)


## 🚀 Strict Dynamic Data Extraction Rule
- **No Hardcoding Policy**: NEVER hardcode top individual lists or personnel unit mappings in Python scripts. Top 10 individuals and their respective units MUST be dynamically extracted directly from the `Data` sheet (`Họ và tên` and `Đơn vị` columns) or cross-referenced with `Nhan su`.

## 📋 Multi-Step Report Creation Workflow Rule
Whenever requested to build comprehensive or multi-month reports, ALWAYS adhere to the following 4-step workflow:
1. **Phase 1 (Slide Layout & Outline Design)**: Propose and present the full slide structure/outline to the user for feedback and additions. STOP and wait for confirmation before analyzing data.
2. **Phase 2 (Data Analysis & Verification)**: Once layout is confirmed, analyze the exact numbers per slide and present the figures for user audit & approval.
3. **Phase 3 (Report Generation)**: Build Python scripts to generate `.pptx` and `.pdf` report files only after figures are verified.
4. **Phase 4 (Documentation & Archiving)**: Document lessons learned and update project walkthroughs.

## 🔒 One-Time Selection Lock Policy for Reward Calculation Method
- **One-Time Reward Method Selection Lock Policy**: In the TĐV Direct Status Update Form, Unit Heads can select the Reward Calculation Method (`Tính được 20%` vs `Tính bằng công cụ`) ONLY ONCE. Upon saving, the selection becomes permanently locked (read-only) for TĐV accounts. Any subsequent changes require contacting the Admin/Kaizen Board to request a system override.



## 🔍 Future Bottleneck Aging & Intervention Analysis Rule (Giai đoạn tới)
- **Report Stability Policy**: Never alter presentation slide contents right before a meeting once locked with the presenter.
- **Monthly Feasibility Consistency**: Evaluate whether units maintain a steady stream of feasible ideas month-by-month or fluctuate erratically.
- **End-to-End Execution Velocity (Cycle Time)**: Track duration from submission date (`Ngày gửi`) to reward payout (`Ngày hoàn thành`/`Thưởng`).
- **Stagnant A3 Bottleneck Diagnosis**: Ideas stuck in `Báo cáo A3` for extended periods are diagnosed as stuck at **acceptance & savings calculation stage**, especially for **20% monetary benefit bonus calculation ideas** (where unit heads propose actual monetary savings calculation instead of point conversion). Kaizen Committee & Finance must prioritize savings verification.
- **Stagnant Implementation Bottleneck Diagnosis**: Ideas stuck in `Triển khai` for extended periods are diagnosed as **unit technical hurdles** or **lack of a detailed implementation plan**. Cross-reference the 4 TĐV feedback status columns (*Tình trạng TĐV phản hồi, Nguyên nhân vướng mắc, Kế hoạch hỗ trợ, Hạn hoàn thành*) in `TDV Quan ly cai tien` or `Data` sheets to provide targeted support.

## 💡 Quy tắc Phân loại "Nhóm Ý tưởng Tiềm năng" (Potential Ideas Logic)
- **Định nghĩa Nhóm Ý tưởng Tiềm năng**: Ý tưởng thuộc nhóm tiềm năng là những ý tưởng có trạng thái thuộc: `Triển khai`, `Báo cáo A3`, hoặc `Khen thưởng`.
- **Bản chất nghiệp vụ**: Đây là những ý tưởng đã được xét duyệt áp dụng nhưng chưa đạt trạng thái `Hoàn thành` (nghĩa là chưa quyết định được mức tiền thưởng thực tế, chưa ký quyết định thưởng).

## 📋 Quy định Chi tiết Bản chất Nghiệp vụ Từng Trạng thái (Detailed Status Business Definitions)
- **`Xem xét` & `Chờ phê duyệt`**: Ý tưởng mới gửi ngoài khả năng quyết định phê duyệt của Phòng Cải tiến, cần chuyển Ban Giám đốc (BGĐ) xem xét quyết định có phê duyệt triển khai hay không.
- **`Khen thưởng`**: Ý tưởng đã hoàn tất đầy đủ hồ sơ khen thưởng & tính thưởng, đang trình Ban Giám đốc (BGĐ) ký duyệt quyết định thưởng (bước cuối chuẩn bị chuyển sang trạng thái `Hoàn thành`).
- **`Báo cáo A3`**: Ý tưởng đang lập báo cáo A3, nghiệm thu & tính toán giá trị làm lợi thực tế.
- **`Triển khai`**: Ý tưởng đã được duyệt và đang thi công/thử nghiệm thực địa tại phân xưởng.


## 💰 Quy tắc Ghi nhận Tiền thưởng & Giá trị Làm lợi Tài chính (Strict Financial Recognition Rule)
- **Chính sách ghi nhận tài chính**: Khi thống kê tổng tiền thưởng (`Tiền thưởng (VND)`) hoặc tổng giá trị làm lợi (`Giá trị làm lợi (VND)`) của các đơn vị hay toàn hệ thống, **CHỈ ĐƯỢC CHẤP NHẬN & CỘNG DỒN từ những ý tưởng có trạng thái là `Hoàn thành`**.
- **Nghiêm cấm gán nhãn Thưởng Hoàn thành cho ý tưởng chưa hoàn thành**: Dù trong bảng dữ liệu có ghi con số tiền thưởng cho ý tưởng đang ở trạng thái `Báo cáo A3`, `Triển khai` hay `Khen thưởng` (Ví dụ: 816.000 VNĐ), hệ thống **TUYỆT ĐỐI KHÔNG ĐƯỢC GỌI ĐÓ LÀ "TIỀN THƯỞNG HOÀN THÀNH" VÀ KHÔNG ĐƯỢC CỘNG VÀO THÀNH TÍCH THỰC TẾ**. Phải giải thích rõ: *"Ý tưởng đang ở trạng thái Báo cáo A3 (chưa đạt trạng thái Hoàn thành, tiền thưởng 816.000 VNĐ chỉ là con số đề xuất/ước tính chưa ký duyệt thưởng)"*.
- **Lý do nghiệp vụ**: Những ý tưởng ở trạng thái khác (`Triển khai`, `Báo cáo A3`, `Khen thưởng`,...) dù có thể đã có con số tính ước lượng trên hệ thống nhưng thực tế chưa được công nhận chính thức, chưa quyết định được mức tiền thưởng thực tế và chưa được duyệt ký thưởng.

## 📅 Quy tắc Nhắc nhở Lập Báo cáo & Đặt Lịch họp Hàng tháng (Monthly Reminder & Meeting Schedule Policy)
- **Nhắc nhở Ngày làm việc đầu tiên của tháng**: Vào ngày làm việc đầu tiên của tháng mới, hệ thống tự động gửi thông báo nhắc nhở Ban Cải tiến chuẩn bị & rà soát số liệu làm Báo cáo Cải tiến Tháng.
- **Quy tắc Đặt Lịch họp Định kỳ**: Tự động tính toán và ấn định lịch họp xem xét Báo cáo Cải tiến với BGĐ & Trưởng đơn vị vào **Thứ 6 của tuần thứ 2 trong tháng đó** (`get_friday_of_second_week(year, month)`).
- **Quy tắc Chu kỳ Tháng kế tiếp (Next Month Target Rule)**: Nếu thời điểm hiện tại đã trôi qua ngày làm việc đầu tiên của tháng hiện tại (ví dụ: hôm nay là 19/08/2026, đã qua 03/08/2026), hệ thống tự động chuyển mục tiêu nhắc hẹn & đặt lịch họp sang **Tháng kế tiếp (Tháng 09/2026)** để bắt đầu chu kỳ mới chuẩn xác.

## 🏆 Quy tắc Đánh giá Cá nhân / Đơn vị Xuất sắc & Ma Trận Tie-Breaker Đa Tầng (Multi-Tier Tie-Breaker Rule)
- 🚨 **Điều kiện Bắt buộc (Qualification Threshold)**: Cá nhân hoặc Đơn vị BẮT BUỘC phải có **Số lượng ý tưởng được duyệt triển khai LỚN HƠN 1** (`approved_count > 1`, tức là tối thiểu 2 ý tưởng được duyệt trở lên trong kỳ xét). Các cá nhân/đơn vị chỉ có 1 ý tưởng (hoặc 0 ý tưởng) được duyệt BỊ LOẠI KHỎI MỌI BẢNG XẾP HẠNG TOP.
- **Tiêu chí 1 (Số lượng Phê duyệt Triển khai trong kỳ)**: Đánh giá số lượng ý tưởng được chấp nhận/phê duyệt triển khai **chỉ trong kỳ xét**, loại trừ các ý tưởng `Lưu ý tưởng` hoặc `không phù hợp`.
- **Ma Trận Phân Định Tie-Breaker (Khi Bằng Số Lượng Ý Tưởng Duyệt trong kỳ)**:
  1. **Tie-Breaker Lớp 1 (Tiền thưởng Hoàn thành trong kỳ)**: Đánh giá tổng tiền thưởng thực nhận **chỉ từ các ý tưởng Hoàn thành TRONG KỲ XÉT** (Nghiêm cấm lấy tổng tiền thưởng lũy kế lịch sử ngoài kỳ).
  2. **Tie-Breaker Lớp 2 (Ngày gửi ý tưởng sớm nhất trong kỳ)**: Khi bằng cả Số lượng & Tiền thưởng hoàn thành trong kỳ (hoặc đều = 0 VNĐ), ưu tiên cá nhân có **`Ngày gửi` ý tưởng sớm nhất trong kỳ**. (*Đánh giá tính chủ động của người gửi ngay từ đầu kỳ, hoàn toàn khách quan, không bị ảnh hưởng bởi tiến độ duyệt của nhân viên chuyên trách Phòng Cải tiến*).
  3. **Tie-Breaker Lớp 3 (Đồng hạng - Co-ranking)**: Khi bằng nhau cả 3 chỉ số trên, ghi nhận **Đồng hạng** (Ví dụ: *Đồng hạng 1: Lê Trung Hải & Phạm Duy Quỳnh*).
- **Yêu cầu Nêu rõ Tiêu chí Phụ**: BẮT BUỘC ghi rõ chú thích/giải thích trong báo cáo về tiêu chí phụ đã sử dụng để người đọc hiểu rõ căn cứ phân định xếp hạng.

## 📅 Strict Time-Filtered Parsing Rule (`Ngày gửi` Column SSOT & Zero-Hallucination)
- **Quy tắc Lọc Thời gian**: Khi người dùng hỏi hoặc lập báo cáo cho khoảng thời gian cụ thể (Ví dụ: Tháng 5 năm 2026 hoặc Tháng 5, 6, 7 năm 2026), BẮT BUỘC phải trích xuất và lọc chính xác các dòng ý tưởng theo cột **`Ngày gửi`** của Sheet `Data` cho từng tháng.
- **Regex Bóc Tách Đa Tháng Chuẩn**: Sử dụng `r'(?:tháng|thg|\bt)\s*([\d\s,và&]+)'` để tránh ký tự `t` đơn lẻ trong các từ như `top`, `tổng hợp`, `trong` làm hỏng quá trình bắt danh sách tháng.
- **Empirical Direct Engine (Chống Ảo Tưởng Tuyệt Đối)**: Đối với các câu hỏi tổng hợp xếp hạng đa tháng, hệ thống xuất trực tiếp kết quả bóc tách đối soát 100% từ Python, đảm bảo 0% ảo tưởng số liệu, không bịa "số thao tác" và không trả lời "Đang cập nhật".
- **Tự động Sắp xếp Chuẩn Tie-Breaker**: Ưu tiên Số lượng ý tưởng được duyệt giảm dần ➔ Tổng tiền thưởng hoàn thành thực nhận TRONG KỲ giảm dần ➔ Ngày gửi sớm nhất trong kỳ tăng dần ➔ Đồng hạng.

## 💬 Multi-Turn Conversation Memory Policy (`USER_CHAT_HISTORIES` per user)
- **Trí nhớ Hội thoại Nối tiếp**: Bot Telegram duy trì bộ nhớ lịch sử trò chuyện nối tiếp từng người dùng (`USER_CHAT_HISTORIES`) lên tới 20 tin nhắn gần nhất (10 lượt trao đổi).
- **Hỗ trợ Hỏi Nối tiếp Tự nhiên**: Người dùng có thể trò chuyện tiếp diễn như trợ lý thực tế (Ví dụ: sau khi hỏi Top cá nhân Tháng 5, có thể hỏi tiếp *"Thế còn Phạm Văn Sỹ thì sao?"* hoặc *"Liệt kê các ý tưởng của anh ấy"*).
- **Lệnh Xóa Bộ nhớ**: Người dùng có thể gõ `/reset`, `/clear` hoặc bấm nút `[🔄 Đặt Lại Trí Nhớ Chat]` để đặt lại chủ đề mới bất kỳ lúc nào.

## 🛑 Contradictory Completed vs Stopped Status Audit Rule (Rà soát Ý tưởng Hoàn thành bị Tạm dừng)
- **Rà soát đối chéo**: Khi đối soát tính bền vững cải tiến, BẮT BUỘC rà soát chéo giữa cột `Trạng thái` == `Hoàn thành` với các cột của TĐV (`Trạng thái triển khai`, `Trạng thái duy trì/mở rộng`, `Ghi chú lý do Dừng/Hủy`) để phát hiện các bài đã công nhận 'Hoàn thành' nhưng thực tế đã `Tạm dừng` hoặc `Không triển khai`.

## 📝 Mandatory Continuous Learning & Self-Correction Rule
- **Auto-Update Lessons Learned**: Whenever an error, data discrepancy, or design non-conformity is identified and fixed, the AI Agent MUST immediately log the root cause, lesson learned, and preventive rule into [`ai_learn.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/ai_learn.md) and [`AGENTS.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/.agents/AGENTS.md) before finishing the task turn.

## 🚀 Execution Command
- To generate/update PowerPoint presentations, run:
  ```bash
  python make_ppt.py
  ```



