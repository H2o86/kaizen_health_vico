# 📄 Report Generator Sub-Module (`modules/report_generator/`)

> **MỤC ĐÍCH PHÂN NHÁNH**: Tự động hóa quá trình xuất slide PowerPoint (.pptx) và báo cáo PDF kết quả cải tiến Kaizen hàng tháng và lũy kế.

---

## 📂 Danh mục File
- `make_ppt.py`: Động cơ chính sinh slide PowerPoint 10 trang chuẩn màu VICO.

## 🔒 Quy tắc cho Agent (Non-Interference Boundary)
- AI Agent khi thực hiện công việc thuộc về Báo cáo PowerPoint/PDF chỉ được làm việc trong thư mục `modules/report_generator/`.
- TUYỆT ĐỐI không tự ý chỉnh sửa code Web Dashboard trong `modules/dashboard/` ngoại trừ trường hợp người dùng yêu cầu cập nhật tính năng đồng bộ.
- Mọi số liệu báo cáo BẮT BUỘC tuân thủ triệt để tài liệu trung tâm [`.agents/rules/GLOBAL_BUSINESS_RULES.md`](../../.agents/rules/GLOBAL_BUSINESS_RULES.md).
