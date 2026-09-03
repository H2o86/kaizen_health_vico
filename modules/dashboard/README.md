# 📊 Dashboard Sub-Module (`modules/dashboard/`)

> **MỤC ĐÍCH PHÂN NHÁNH**: Quản lý toàn bộ giao diện Web Dashboard sức khỏe cải tiến VICO và Không gian làm việc tương tác của Trưởng đơn vị (TĐV Workspace).

---

## 📂 Danh mục File
- `app_dashboard.py`: File nguồn chính chạy ứng dụng Streamlit Dashboard.

## 🔒 Quy tắc cho Agent (Non-Interference Boundary)
- AI Agent khi thực hiện công việc thuộc về Dashboard chỉ được làm việc trong thư mục `modules/dashboard/`.
- TUYỆT ĐỐI không tự ý chỉnh sửa code tạo PowerPoint/PDF trong `modules/report_generator/` ngoại trừ trường hợp người dùng yêu cầu cập nhật tính năng đồng bộ.
- Mọi công thức KPI, tài chính và quy tắc kinh doanh BẮT BUỘC nhập/tuân thủ triệt để từ [`.agents/rules/GLOBAL_BUSINESS_RULES.md`](../../.agents/rules/GLOBAL_BUSINESS_RULES.md).
