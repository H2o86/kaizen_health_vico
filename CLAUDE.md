# CLAUDE.md - Data Analytics & Reporting Guidelines

Behavioral guidelines for Data Analytics, BI, Excel Data Extraction, and PPT Reporting tasks in this project.

**Tradeoff:** These guidelines bias toward data accuracy, clarity, and strict adherence to official summary tables over speed.

## 1. Think Before Querying & Analyzing

**Don't assume data definitions. Don't hide ambiguities in metrics.**

Before analyzing or generating reports/slides:
- State metric definitions explicitly (e.g., 7T actuals vs July added vs 2026 registered KPI).
- Always confirm the single source of truth (SSOT) tables specified in project rules (e.g., rows 26-45 in `KPI Manage`, columns H-L in `TDV Quan ly cai tien`).
- Confirm target audience expectations (C-Level executive slides vs departmental details).
- If a simple summary table solves the business question, suggest it before building complex multi-page slides.

## 2. Simplicity & Actionability First

**Minimum metrics that lead to action. Nothing decorative.**

- Display side-by-side only essential KPI metrics (7T Actual, July Added, 2026 Target, % Completion).
- Avoid visual clutter or redundant charts in PowerPoint slides.
- Do not create over-complicated Python extraction logic when reading pre-aggregated summary tables.
- Keep data processing scripts clean, minimal, and reproducible.

## 3. Surgical Data & Report Modifications

**Touch only what you must. Preserve raw data integrity.**

When modifying data extraction scripts or PPT generators:
- Never alter raw log data in source Excel sheets; read strictly from specified summary ranges.
- When updating PowerPoint slide generators (`make_ppt.py`), edit only the specific slide function or table formatting required.
- Match existing style and layout standards of the project.
- Clean up temporary files, temporary dataframes, or scratch export files after execution.

## 4. Goal-Driven & Audited Execution

**Define audit criteria. Cross-check until verified.**

Transform data & reporting tasks into verifiable goals:
- "Extract TĐV numbers" → "Verify extracted numbers against official columns H-L summary table before rendering PPT"
- "Update Unit KPI slides" → "Verify that 7T, July added, 2026 Target, and % Completion match rows 26-45 exactly"

Success Checklist:
```
1. [Excel Data Extraction] → verify: [Audit match with official summary ranges]
2. [Dashboard / Report Build] → verify: [Visual & numerical accuracy cross-checked]
3. [Top Individual & Unit Mapping] → verify: [Extracted dynamically from Data/Nhan su sheets without hardcoded assumptions]
```

## 5. Dynamic Data Extraction & Zero Hardcoding Policy

**Never hardcode entity mappings## 8. Data-Driven & Evidential Proof & New KPI Rules

- **Evidential Proof Required**: Every metric, chart, and evaluation label MUST be grounded 100% in authoritative data sources (`Data`, `KPI Manage`, `TDV Quan ly cai tien`, `Cải tiến đã khen thưởng mà TĐV chưa cập nhật`, `Nhan su`) or official policy documents.
- **New KPI Qualification Rule**: Unit KPI progress ONLY counts ideas with statuses `Báo cáo A3`, `Khen thưởng`, or `Hoàn thành`.
- **Strict Financial Recognition**: Financial savings & rewards MUST ONLY aggregate sums from ideas with status == `Hoàn thành`.
n against the current dataset.

## 6. Phased Multi-Step Report Creation Workflow

**Always present layout/structure first before data analysis and script execution.**

1. **Step 1 - Presentation Outline**: Propose detailed slide-by-slide layout and structure. Solicit user feedback & additional requirements.
2. **Step 2 - Data Verification**: Once layout is confirmed, extract data, calculate metrics, and present detailed numbers per slide for user verification.
3. **Step 3 - File Generation**: Generate PPTX and PDF files only after slide outline and numbers are approved.
## 9. Potential Ideas Definition & Classification Rule

- **Potential Ideas Group (Nhóm Tiềm Năng)**: Defined strictly as ideas with status equal to `Triển khai`, `Báo cáo A3`, or `Khen thưởng`.
- **Business Rationale**: These are ideas that have been officially approved and implemented/reviewed, but have not yet reached `Hoàn thành` status (meaning the final actual reward amount is not yet determined or final reward decision hasn't been signed).

## 17. Detailed Status Business Definitions Rule

- **`Xem xét` & `Chờ phê duyệt`**: Ý tưởng mới gửi vượt thẩm quyền phê duyệt của Phòng Cải tiến, cần chuyển Ban Giám đốc (BGĐ) xem xét quyết định có phê duyệt triển khai hay không.
- **`Khen thưởng`**: Ý tưởng đã hoàn tất đầy đủ hồ sơ khen thưởng & tính thưởng, đang trình Ban Giám đốc (BGĐ) ký duyệt quyết định thưởng (bước cuối cùng chuẩn bị chuyển sang trạng thái `Hoàn thành`).
- **`Báo cáo A3`**: Ý tưởng đang trong giai đoạn lập báo cáo A3, nghiệm thu & tính toán giá trị làm lợi thực tế (đặc biệt các ý tưởng thưởng 20%).
- **`Triển khai`**: Ý tưởng đã được duyệt và đang thi công/thử nghiệm thực địa tại phân xưởng.

## 10. Strict Financial Recognition & Reward Calculation Policy

- **Financial Summation Rule**: When summing monetary benefit values (`Giá trị làm lợi (VND)`) or reward amounts (`Tiền thưởng (VND)`) for any unit or for the entire system, **ONLY INCLUDE ideas with status = 'Hoàn thành'**.
- **Exclusion of Provisional Estimates**: Ideas with other statuses (`Triển khai`, `Báo cáo A3`, `Khen thưởng`, etc.) may contain estimated figures in raw sheets, but MUST BE EXCLUDED from official monetary totals because they have not been formally approved, validated, or signed for payout.

## 11. Automated Monthly Reminder & Meeting Scheduling Policy

- **First Working Day Trigger**: On the first working day of a new month, the system sends an automated reminder notification to prepare and verify the Monthly Kaizen Report dataset.
- **2nd Week Friday Meeting Schedule**: Automatically calculates and schedules the Kaizen presentation meeting on **Friday of the 2nd week of that month** (`get_friday_of_second_week(year, month)`).
- **Next Month Target Rule**: If current date is past the first working day of the current month (e.g. 19/08/2026), automatically target the upcoming month (September 2026: 1st working day = 01/09/2026, 2nd week Friday = 11/09/2026).

## 12. Multi-Tier Tie-Breaker Ranking Policy

- **Mandatory Qualification Threshold**: Candidates (Individuals or Departments) MUST have **more than 1 approved idea** (`approved_count > 1`, i.e., at least 2 approved ideas in period) to qualify for ANY top ranking list. Single-idea or zero-idea contributors are excluded from top ranking tables.
- **Metric 1 (Approved Idea Count)**: Evaluate total approved ideas for implementation **within the target period** (strictly excluding status `'Lưu ý tưởng'` and `'không phù hợp'`).
- **Multi-Tier Tie-Breaker Matrix (When Approved Idea Counts are equal in period)**:
  1. *Tie-Breaker Tier 1 (Completed Reward IN PERIOD)*: Compare Total Completed Reward received **strictly within the target period** (Exclude historical cumulative rewards outside the target period).
  2. *Tie-Breaker Tier 2 (Earliest Submission Date IN PERIOD)*: When both count and period reward are equal (or both 0 VNĐ), compare the **`Ngày gửi` of the earliest idea in period**. (Objective metric reflecting author's proactive engagement early in the month, unaffected by Kaizen department staff review speed).
  3. *Tie-Breaker Tier 3 (Co-ranking / Shared Position)*: If all 3 metrics above match, assign **Co-ranking** (e.g. *Đồng hạng 1: Author A & Author B*).
- **Mandatory Explanatory Footnote**: AI responses must include explicit footnotes explaining the tie-breaker criteria applied for equal-count candidates.

## 13. Execution Velocity, Bottleneck Aging, and TĐV Feedback Cross-Reference Policy

- **Monthly Feasibility Consistency**: Evaluate whether units maintain a steady stream of feasible ideas month-by-month or fluctuate erratically.
- **End-to-End Cycle Time**: Track duration from submission date (`Ngày gửi`) to reward payout (`Ngày hoàn thành`/`Thưởng`) to measure execution velocity.
- **Stagnant A3 Bottleneck Diagnosis**: Ideas stuck in `Báo cáo A3` for extended periods are diagnosed as stuck at **acceptance & savings calculation stage**, especially for **20% monetary benefit bonus calculation ideas** (where unit heads propose actual monetary savings calculation instead of point conversion).
- **Stagnant Implementation Bottleneck Diagnosis**: Ideas stuck in `Triển khai` for extended periods are diagnosed as **unit technical hurdles** or **lack of a detailed implementation plan**. Cross-reference the 4 TĐV feedback status columns (*Tình trạng TĐV phản hồi, Nguyên nhân vướng mắc, Kế hoạch hỗ trợ, Hạn hoàn thành*) in `TDV Quan ly cai tien` or `Data` sheets to recommend targeted interventions.

## 14. Strict Time-Filtered Parsing Rule (`Ngày gửi` Column SSOT & Zero-Hallucination Policy)

- **Time-Filter Parsing**: Whenever a user prompt specifies a date range or specific month/year (e.g., May 2026), the system MUST pre-filter idea records using the `Ngày gửi` column in `Data` sheet.
- **Zero-Hallucination Enforcement**: Never hallucinate fake "action counts" (số thao tác) or fake names. All counts, individual names, and department statistics for a target month MUST originate strictly from the pre-filtered Excel records of that exact month.

## 15. Multi-Turn Conversation Memory Policy (`USER_CHAT_HISTORIES` per user)

- **Context Continuity**: Maintain per-user conversation memory buffers (`USER_CHAT_HISTORIES`) holding up to 20 recent messages (10 conversation turns).
- **Natural Multi-Turn QA**: Allow users to ask follow-up questions referencing previous answers naturally without needing to restate names, departments, or dates.
- **Memory Flush Command**: Provide `/reset`, `/clear` commands and `[🔄 Đặt Lại Trí Nhớ Chat]` button for users to clear chat context anytime.

## 16. Multi-Month Extraction & Pre-Sorted Tie-Breaker Engine

- **Multi-Month Recognition**: Automatically extract all target months when user queries span multiple months (e.g. `tháng 5,6,7` ➔ `[5, 6, 7]`).
- **Python Pre-Sorting**: Pre-sort candidate lists for each month using 3-Tier Tie-Breaker logic `(Approved Count DESC, Period Completed Rewards Sum DESC, Earliest Submission Date ASC)` before feeding context to Gemini AI.
- **Order Preservation**: Strictly forbid LLMs from re-shuffling pre-sorted candidate rankings.




