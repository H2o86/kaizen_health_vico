# 🛑 STRICT AGENT NON-INTERFERENCE & SCOPE BOUNDARY POLICY

> **QUY ĐỊNH BẮT BUỘC CHO AI AGENT**: Khi thực hiện nhiệm vụ phát triển/sửa lỗi cho một phân nhánh hoặc module cụ thể, AI Agent **TUYỆT ĐỐI KHÔNG ĐƯỢC TỰ Ý CHỈNH SỬA HAY CAN THIỆP CÁC FILE KHÔNG LIÊN QUAN** ở các phân nhánh khác.

---

## 🚫 1. NGUYÊN TẮC PHẠM VI NGHIÊM NGẶT (STRICT SCOPE BOUNDARY RULE)
- **Xác định phân nhánh nhiệm vụ**:
  - Nếu yêu cầu liên quan đến **Dashboard UI/UX** ➔ Chỉ được chỉnh sửa các file thuộc phân nhánh `modules/dashboard/` hoặc wrapper liên quan.
  - Nếu yêu cầu liên quan đến **Báo cáo PowerPoint / PDF** ➔ Chỉ được chỉnh sửa các file thuộc phân nhánh `modules/report_generator/`.
  - Nếu yêu cầu liên quan đến **Core Data Sync Engine** ➔ Chỉ được chỉnh sửa `core/gsheet_sync.py` hoặc `core/global_rules.json`.
- **Cấm can thiệp chéo (Cross-Module Non-Interference)**:
  - KHÔNG ĐƯỢC tự ý mutate/thay đổi code trong `modules/report_generator/` khi đang xử lý công việc của `modules/dashboard/` (và ngược lại), trừ khi người dùng yêu cầu cập nhật đồng bộ cả 2 hệ thống.

---

## 🔒 2. BẢO VỆ NGUYÊN TẮC KINH DOANH CHUNG (SSOT PROTECTION RULE)
- Tất cả các module (`dashboard`, `report_generator`, `telegram_bot`) đều phải tuân thủ triệt để tài liệu quy tắc trung tâm tại [`.agents/rules/GLOBAL_BUSINESS_RULES.md`](file:///j:/My%20Drive/5.%20VICO%20-%20Bao%20cao%20cai%20tien/Antigravity%20report%20automate/.agents/rules/GLOBAL_BUSINESS_RULES.md) và `core/global_rules.json`.
- **Không tự ý thay đổi công thức toàn cục**: Agent không được tự ý sửa công thức tính KPI hay quy tắc ghi nhận tài chính trong từng file riêng lẻ. Nếu cần thay đổi quy tắc chung, Agent phải cập nhật tài liệu trung tâm trước và báo cáo với người dùng.

---

---

## ⚡ 4. QUYỀN ĐÁNH GIÁ TÁC ĐỘNG VÀ QUY TRÌNH ĐỀ XUẤT ĐIỀU CHỈNH TOÀN DIỆN (PROACTIVE IMPACT ASSESSMENT & PROPOSAL PROTOCOL)

- **Quyền hạn đánh giá tác động lan truyền**: Agent có đầy đủ quyền hạn và trách nhiệm chủ động phân tích mọi yêu cầu thay đổi từ người dùng để xác định xem thay đổi đó có tác động đến những phạm vi tính toán hoặc module nào khác trong hệ thống (Dashboard, Báo cáo PPTX/PDF, Core Sync Engine, Hệ thống quy tắc SSOT).
- **Quy trình 3 bước Đề xuất & Cập nhật toàn diện**:
  1. **Bước 1 (Đánh giá tác động)**: Phân tích toàn bộ các file, module và bảng số liệu bị ảnh hưởng bởi thay đổi.
  2. **Bước 2 (Chủ động đề xuất)**: Trình bày rõ ràng đề xuất điều chỉnh đồng bộ toàn diện trên tất cả các thành phần liên quan cho người dùng xem xét.
  3. **Bước 3 (Thực thi khi được duyệt)**: Ngay khi người dùng phê duyệt đề xuất, Agent mới tiến hành cập nhật mã nguồn và tài liệu trên toàn bộ các module liên quan.

