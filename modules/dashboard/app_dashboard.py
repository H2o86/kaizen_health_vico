import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
import sys
import os

# Include root in path for imports
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '../../')))
from core import gsheet_sync

# Streamlit Page Config
st.set_page_config(
    page_title="VICO Kaizen Health & Management Dashboard",
    page_icon="💡",
    layout="wide",
    initial_sidebar_state="expanded"
)

# High-Contrast Dark Theme Aesthetics
st.markdown("""
<style>
    /* Global Page & Text Styling for High Contrast Dark Theme */
    .stApp {
        background-color: #0F172A;
        color: #F8FAFC;
    }
    .main-header {
        font-size: 2.3rem;
        font-weight: 900;
        color: #38BDF8; /* High contrast bright sky blue */
        margin-bottom: 0.2rem;
        text-shadow: 0px 2px 4px rgba(0,0,0,0.5);
    }
    .sub-header {
        font-size: 1.15rem;
        color: #34D399; /* Bright mint emerald */
        font-weight: 700;
        margin-bottom: 1.5rem;
    }
    .metric-card {
        background-color: #1E293B;
        border-radius: 12px;
        padding: 1.2rem;
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.4);
        border: 1px solid #38BDF8;
        text-align: center;
    }
    .metric-value {
        font-size: 2.0rem;
        font-weight: 900;
        color: #FFFFFF !important;
    }
    .metric-label {
        font-size: 1.0rem;
        color: #94A3B8 !important;
        font-weight: 600;
    }
    /* Tabs High Contrast Styling */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        background-color: #1E293B;
        padding: 6px;
        border-radius: 10px;
    }
    .stTabs [data-baseweb="tab"] {
        height: 48px;
        white-space: pre-wrap;
        background-color: #334155;
        border-radius: 8px;
        color: #F8FAFC !important;
        font-weight: 700;
        font-size: 1.0rem;
    }
    .stTabs [aria-selected="true"] {
        background-color: #0EA5E9 !important;
        color: #FFFFFF !important;
        box-shadow: 0 2px 8px rgba(14, 165, 233, 0.5);
    }
    /* Dataframe & Table High Contrast Text Override */
    .stDataFrame {
        background-color: #1E293B;
        border-radius: 8px;
    }
    p, span, label, h1, h2, h3, h4, h5, h6 {
        color: #F8FAFC !important;
    }
</style>
""", unsafe_allow_html=True)

# User Credentials & Role Mapping
USER_CREDENTIALS = {
    "admin": {"password": "admin123", "name": "Ban Giám Đốc / Admin", "role": "admin", "dept": None},
    "tdv_thiethbi": {"password": "thiethbi123", "name": "TĐV Phòng Thiết bị", "role": "tdv", "dept": "Phòng Thiết bị"},
    "tdv_disa": {"password": "disa123", "name": "TĐV Nhà máy DISA", "role": "tdv", "dept": "Nhà máy DISA"},
    "tdv_nhietluyen": {"password": "nhietluyen123", "name": "TĐV PX Nhiệt luyện", "role": "tdv", "dept": "PX Nhiệt luyện"},
    "tdv_codien": {"password": "codien123", "name": "TĐV PX Cơ điện", "role": "tdv", "dept": "PX Cơ điện"},
    "tdv_qc": {"password": "qc123", "name": "TĐV Phòng QC", "role": "tdv", "dept": "Phòng Kiểm soát chất lượng"},
    "tdv_khuon": {"password": "khuon123", "name": "TĐV PX Khuôn", "role": "tdv", "dept": "PX Khuôn"},
    "tdv_mauxop": {"password": "mauxop123", "name": "TĐV PX Mẫu Xốp", "role": "tdv", "dept": "PX Mẫu Xốp"},
    "tdv_hoanthien": {"password": "hoanthien123", "name": "TĐV PX Hoàn thiện", "role": "tdv", "dept": "PX Hoàn thiện"},
    "tdv_kdqt": {"password": "kdqt123", "name": "TĐV Phòng KDQT", "role": "tdv", "dept": "Phòng Kinh doanh quốc tế"},
    "tdv_duc1": {"password": "duc1123", "name": "TĐV PX Đúc 1", "role": "tdv", "dept": "PX Đúc 1"},
    "tdv_gcck": {"password": "gcck123", "name": "TĐV PX GCCK", "role": "tdv", "dept": "PX GCCK"},
    "tdv_caitien": {"password": "caitien123", "name": "TĐV Phòng Cải tiến", "role": "tdv", "dept": "Phòng Cải tiến"},
    "tdv_hcns": {"password": "hcns123", "name": "TĐV Phòng HCNS", "role": "tdv", "dept": "Phòng Hành chính nhân sự"},
    "tdv_nc&cn": {"password": "nc&cn123", "name": "TĐV Phòng NC&CN", "role": "tdv", "dept": "Phòng Nghiên cứu & Công nghệ"},
    "tdv_ktcn": {"password": "ktcn123", "name": "TĐV Phòng KTCN", "role": "tdv", "dept": "Phòng Kỹ thuật công nghệ"},
    "tdv_ktkt": {"password": "ktkt123", "name": "TĐV Phòng KTKT", "role": "tdv", "dept": "Phòng Kinh tế kế toán"},
    "tdv_kehoach": {"password": "kehoach123", "name": "TĐV Phòng Kế hoạch", "role": "tdv", "dept": "Phòng Kế hoạch"},
    "tdv_vattu": {"password": "vattu123", "name": "TĐV Phòng Vật tư", "role": "tdv", "dept": "Phòng Vật tư"},
    "tdv_iso": {"password": "iso123", "name": "TĐV Thư ký ISO", "role": "tdv", "dept": "Thư ký ISO"},
}

# Session Authentication Management
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False
if "username" not in st.session_state:
    st.session_state.username = None
if "user_info" not in st.session_state:
    st.session_state.user_info = None

# Sidebar Authentication Login Form
st.sidebar.title("🔐 Đăng Nhập Hệ Thống")

if not st.session_state.authenticated:
    with st.sidebar.form("login_form"):
        username_input = st.text_input("Tên đăng nhập")
        password_input = st.text_input("Mật khẩu", type="password")
        submit_button = st.form_submit_button("Đăng Nhập")

        if submit_button:
            if username_input in USER_CREDENTIALS and USER_CREDENTIALS[username_input]["password"] == password_input:
                st.session_state.authenticated = True
                st.session_state.username = username_input
                st.session_state.user_info = USER_CREDENTIALS[username_input]
                st.sidebar.success(f"Chào mừng {USER_CREDENTIALS[username_input]['name']}!")
                st.rerun()
            else:
                st.sidebar.error("Sai tên đăng nhập hoặc mật khẩu!")
    st.sidebar.info("💡 Mẹo thử nghiệm:\n- Admin: `admin` / `admin123`\n- TĐV Thiết bị: `tdv_thiethbi` / `thiethbi123`\n- TĐV DISA: `tdv_disa` / `disa123`")
else:
    uinfo = st.session_state.user_info
    st.sidebar.success(f"👤 **{uinfo['name']}**")
    if uinfo['role'] == 'admin':
        st.sidebar.caption("🔑 Vài trò: **Ban Giám Đốc / Admin (Full Access)**")
    else:
        st.sidebar.caption(f"🏢 Vùng quản lý: **{uinfo['dept']}**")

    if st.sidebar.button("Đăng Xuất"):
        st.session_state.authenticated = False
        st.session_state.username = None
        st.session_state.user_info = None
        st.rerun()

# Load Data from Sync Engine
@st.cache_data(ttl=60)
def load_data():
    return gsheet_sync.fetch_gsheet_data()

try:
    df_data, kpi_targets, tdv_ops = load_data()
except Exception as e:
    st.error(f"Không thể tải dữ liệu: {e}")
    st.stop()

# Sidebar Navigation Header & External Portal Links
st.sidebar.markdown("---")
st.sidebar.caption("🔗 **ĐƯỜNG LINK NHANH HỆ THỐNG**")
st.sidebar.link_button(
    "🤖 Trợ Lý AI Kaizen Gemini",
    "https://gemini.google.com/gem/1u21g1gYbXuBE8-VjgonT-art3DvXZjFX?usp=sharing",
    use_container_width=True
)
st.sidebar.link_button(
    "💡 Trang Gửi Ý Tưởng Cải Tiến",
    "https://idea.ducthangloi.com/",
    use_container_width=True
)
st.sidebar.link_button(
    "🌐 Web Quản Lý Toàn Hệ Thống",
    "https://idea.ducthangloi.com/admin-view",
    use_container_width=True
)

# Header Area
col_h1, col_h2 = st.columns([3, 1])
with col_h1:
    st.markdown("<div class='main-header'>💡 HỆ THỐNG QUẢN LÝ & SỨC KHỎE CẢI TIẾN VICO</div>", unsafe_allow_html=True)
    st.markdown("<div class='sub-header'>Dynamic Kaizen Health Dashboard & TĐV Interactive Workspace</div>", unsafe_allow_html=True)
with col_h2:
    st.markdown("<br>", unsafe_allow_html=True)
    st.link_button(
        "🌐 Mở Web Admin View",
        "https://idea.ducthangloi.com/admin-view",
        use_container_width=True
    )

# -------------------------------------------------------------
# -------------------------------------------------------------
# WORKSPACE SCENARIO A: TRƯỞNG ĐƠN VỊ (TĐV) LOGGED IN
# -------------------------------------------------------------
# Global helper function for status confirmation indicator
def get_xac_nhan_indicator(row):
    st_val = str(row['status']).strip()
    note_val = str(row.get('tdv_note', '')).strip()
    up_val = str(row.get('updated_at', '')).strip()

    if st_val == 'Hoàn thành':
        return "🟢 Đã hoàn thành"
    elif not note_val or note_val in ['nan', 'None', '', '*empty*']:
        return "🔴 Thiếu thông tin phản hồi"
    elif up_val and up_val not in ['nan', 'None', '']:
        return "🟢 Đã rà soát cập nhật"
    else:
        return "🟡 Chưa rà soát trong tháng"

if st.session_state.authenticated and st.session_state.user_info['role'] == 'tdv':
    tdv_dept = st.session_state.user_info['dept']
    st.info(f"📍 **KHÔNG GIAN LÀM VIỆC DÀNH RIÊNG CHỦ QUẢN: {tdv_dept.upper()}**")

    # Quick Action Link Buttons for TĐV
    col_link1, col_link2, col_link3 = st.columns(3)
    with col_link1:
        st.link_button(
            "🤖 Mở Trợ Lý AI Kaizen Gemini",
            "https://gemini.google.com/gem/1u21g1gYbXuBE8-VjgonT-art3DvXZjFX?usp=sharing",
            use_container_width=True
        )
    with col_link2:
        st.link_button(
            "💡 Mở Trang Gửi Ý Tưởng Cải Tiến",
            "https://idea.ducthangloi.com/",
            use_container_width=True
        )
    with col_link3:
        st.link_button(
            "🌐 Mở Trang Web Quản Lý Toàn Hệ Thống",
            "https://idea.ducthangloi.com/admin-view",
            use_container_width=True
        )

    st.markdown("---")

    # Filter unit data
    df_dept = df_data[df_data['dept'] == tdv_dept].copy()

    df_dept_show = df_dept.copy()
    df_dept_show['xac_nhan_status'] = df_dept_show.apply(get_xac_nhan_indicator, axis=1)
    df_dept_show['sav_display'] = np.where(df_dept_show['status'] == 'Hoàn thành', df_dept_show['sav'], 0.0)
    df_dept_show['rew_display'] = np.where(df_dept_show['status'] == 'Hoàn thành', df_dept_show['rew'], 0.0)

    # 5 Metric Cards including Review Counter
    col1, col2, col3, col4, col5 = st.columns(5)
    with col1:
        st.metric("Tổng số ý tưởng đơn vị", f"{len(df_dept)} bài")
    with col2:
        reviewed_cnt = len(df_dept_show[df_dept_show['xac_nhan_status'].str.contains('🟢')])
        pct_rev = (reviewed_cnt / len(df_dept) * 100) if len(df_dept) > 0 else 0.0
        st.metric("Ý tưởng đã rà soát T7 (*)", f"{reviewed_cnt}/{len(df_dept)} bài", f"{pct_rev:.1f}% hoàn thành")
    with col3:
        kpi_val = kpi_targets.get(tdv_dept, 10)
        # New KPI qualification rule: ONLY count ideas with status in ['Báo cáo A3', 'Khen thưởng', 'Hoàn thành']
        df_dept_kpi = df_dept[df_dept['status'].isin(['Báo cáo A3', 'Khen thưởng', 'Hoàn thành'])]
        actual_kpi_dept = len(df_dept_kpi)
        pct_kpi = (actual_kpi_dept / kpi_val) * 100
        st.metric("Tiến độ KPI 2026 (*)", f"{pct_kpi:.1f}%", f"{actual_kpi_dept}/{kpi_val} bài đạt tiêu chí")
    with col4:
        sav_val = df_dept[df_dept['status'] == 'Hoàn thành']['sav'].sum() / 1e6
        st.metric("Giá trị làm lợi chốt", f"{sav_val:.2f}M VNĐ")
    with col5:
        rew_val = df_dept[df_dept['status'] == 'Hoàn thành']['rew'].sum() / 1e6
        st.metric("Tiền thưởng hoàn thành", f"{rew_val:.2f}M VNĐ")

    st.markdown("---")
    st.subheader("📋 Bảng Rà Soát & Cập Nhật Trạng Thái Cải Tiến TĐV")
    st.caption("📌 **Quy tắc đếm KPI & Tài chính**: Tiến độ KPI CHỈ đếm các ý tưởng đạt trạng thái **`Báo cáo A3`**, **`Khen thưởng`**, hoặc **`Hoàn thành`**. Giá trị làm lợi & Tiền thưởng CHỈ hiển thị với ý tưởng **`Hoàn thành`**.")

    # Summary Alert Box
    missing_cnt = len(df_dept_show[df_dept_show['xac_nhan_status'].str.contains('🔴|🟡')])
    if missing_cnt > 0:
        st.warning(f"⚠️ **CẢNH BÁO RÀ SOÁT TĐV**: Đơn vị **{tdv_dept}** đang có **{missing_cnt}** ý tưởng chưa đầy đủ thông tin hoặc chưa rà soát cập nhật trong tháng! Vui lòng dùng Form phía dưới để cập nhật tiến độ cho các ý tưởng nhãn 🔴 / 🟡.")
    else:
        st.success(f"🎉 **ĐÃ HOÀN TẤT RÀ SOÁT**: Tất cả ý tưởng của **{tdv_dept}** đã được rà soát và cập nhật đầy đủ thông tin!")

    # Quick View Filters for TĐV
    st.markdown("#### ⚡ Bộ Lọc Nhanh Tình Trạng Rà Soát TĐV")
    filter_choice = st.radio(
        "Lọc danh sách ý tưởng theo tình trạng rà soát:",
        ["Tất cả ý tưởng đơn vị", "🚨 Ý tưởng chưa rà soát / Thiếu thông tin (🔴/🟡)", "⏳ Ý tưởng đang triển khai / Lập A3", "🟢 Ý tưởng đã hoàn thành"],
        horizontal=True
    )

    df_dept_table = df_dept_show.copy()
    if filter_choice == "🚨 Ý tưởng chưa rà soát / Thiếu thông tin (🔴/🟡)":
        df_dept_table = df_dept_table[df_dept_table['xac_nhan_status'].str.contains('🔴|🟡')]
    elif filter_choice == "⏳ Ý tưởng đang triển khai / Lập A3":
        df_dept_table = df_dept_table[df_dept_table['status'].isin(['Triển khai', 'Báo cáo A3', 'Khen thưởng'])]
    elif filter_choice == "🟢 Ý tưởng đã hoàn thành":
        df_dept_table = df_dept_table[df_dept_table['status'] == 'Hoàn thành']

    # Interactive Status Update Form
    if len(df_dept_table) > 0:
        st.dataframe(
            df_dept_table[['code', 'date', 'name', 'title', 'status', 'xac_nhan_status', 'sav_display', 'rew_display']],
            use_container_width=True,
            column_config={
                "code": "Mã Ý Tưởng",
                "date": st.column_config.DateColumn("Ngày Gửi", format="DD/MM/YYYY"),
                "name": "Họ và Tên Tác Giả",
                "title": "Tên Ý Tưởng Cải Tiến",
                "status": "Trạng Thái Báo Cáo",
                "xac_nhan_status": "Thông Tin Xác Nhận / Rà Soát",
                "sav_display": st.column_config.NumberColumn("Làm Lợi (VNĐ)", format="%,.0f đ"),
                "rew_display": st.column_config.NumberColumn("Thưởng (VNĐ)", format="%,.0f đ")
            }
        )

        st.markdown("#### ✏ Form Cập Nhật Trạng Thái Cải Tiến Trực Tiếp")
        with st.form("tdv_update_form"):
            code_list = df_dept_table['code'].tolist()
            code_select = st.selectbox(
                "Chọn Ý Tưởng Cần Rà Soát & Cập Nhật (Theo danh sách lọc ở trên)",
                options=code_list,
                format_func=lambda c: f"{c} | Tác giả: {df_dept_table[df_dept_table['code']==c]['name'].values[0]} | Ý tưởng: {df_dept_table[df_dept_table['code']==c]['title'].values[0]}"
            )
            selected_row = df_dept_table[df_dept_table['code'] == code_select].iloc[0]
            
            existing_pt = str(selected_row.get('phuong_thuc_thuong', '')).strip()
            if existing_pt and existing_pt not in ['nan', 'None', '', '*empty*']:
                st.info(f"🔒 **Phương thức tính thưởng đã chốt (Khóa chọn 1 lần duy nhất)**: `{existing_pt}`. *(Liên hệ Admin nếu muốn đề xuất thay đổi)*")
                pt_choice = existing_pt
            else:
                pt_choice = st.selectbox(
                    "Chọn Phương Thức Tính Thưởng (Chọn 1 lần duy nhất - Khóa sau khi Lưu)",
                    ["Chưa chọn", "Tính được 20%", "Tính bằng công cụ"],
                    help="⚠️ Chú ý: Trưởng đơn vị chỉ được chọn phương thức tính thưởng 1 lần duy nhất. Mọi thay đổi sau đó phải liên hệ Admin Ban Cải Tiến."
                )

            st.caption(f"📌 Mã ý tưởng: **{selected_row['code']}** | Tác giả: **{selected_row['name']}**\n💡 Ý tưởng: **{selected_row['title']}**")
            
            col_a, col_b = st.columns(2)
            with col_a:
                new_status = st.selectbox(
                    "Cập nhật Trạng Thái Mới",
                    ["Triển khai", "Báo cáo A3", "Khen thưởng", "Hoàn thành", "Tạm dừng", "Hủy bỏ"],
                    index=["Triển khai", "Báo cáo A3", "Khen thưởng", "Hoàn thành", "Tạm dừng", "Hủy bỏ"].index(selected_row['status']) if selected_row['status'] in ["Triển khai", "Báo cáo A3", "Khen thưởng", "Hoàn thành", "Tạm dừng", "Hủy bỏ"] else 0
                )
                tdv_note = st.text_area("Tiến độ thi công thực tế tại phân xưởng", str(selected_row.get('tdv_note', '')))
            with col_b:
                vung_mac = st.text_input("Nguyên nhân vướng mắc (nếu có)", str(selected_row.get('vung_mac', '')))
                ke_hoach_ho_tro = st.text_input("Kế hoạch/Đề nghị Ban Cải tiến hỗ trợ", str(selected_row.get('ke_hoach_ho_tro', '')))
                han_hoan_thanh = st.date_input("Hạn dự kiến hoàn thành nghiệm thu", datetime.now())

            # Control Maintenance & Sustainability Status ONLY for Completed Ideas
            is_completed = (selected_row['status'] == 'Hoàn thành') or (new_status == 'Hoàn thành')
            
            if is_completed:
                st.markdown("---")
                st.markdown("##### 🔍 Kiểm Soát Trạng Thái Duy Trì & Nhân Rộng Cải Tiến (Đã kích hoạt cho Ý tưởng Hoàn thành)")
                
                existing_duy_tri = str(selected_row.get('trang_thai_duy_tri', 'Đang duy trì phát huy hiệu quả')).strip()
                if not existing_duy_tri or existing_duy_tri in ['nan', 'None', '', '*empty*']:
                    existing_duy_tri = "Đang duy trì phát huy hiệu quả"
                    
                duy_tri_choice = st.selectbox(
                    "Trạng Thái Duy Trì / Nhân Rộng Hiện Tại",
                    ["Đang duy trì phát huy hiệu quả", "Nhân rộng toàn công ty", "Tạm dừng duy trì", "Hủy bỏ duy trì"],
                    index=["Đang duy trì phát huy hiệu quả", "Nhân rộng toàn công ty", "Tạm dừng duy trì", "Hủy bỏ duy trì"].index(existing_duy_tri) if existing_duy_tri in ["Đang duy trì phát huy hiệu quả", "Nhân rộng toàn công ty", "Tạm dừng duy trì", "Hủy bỏ duy trì"] else 0
                )

                existing_ly_do = str(selected_row.get('ly_do_dung_duy_tri', '')).strip()
                ly_do_dung_final = ""
                if duy_tri_choice in ["Tạm dừng duy trì", "Hủy bỏ duy trì"]:
                    ly_do_option = st.selectbox(
                        "Lý Do Dừng / Hủy Bỏ Duy Trì",
                        ["Đã áp dụng giải pháp cải tiến mới", "Hết đơn hàng / Ngừng mã sản phẩm", "Thay đổi thiết bị / Công nghệ", "Lý do khác"]
                    )
                    if ly_do_option == "Lý do khác":
                        ly_do_other = st.text_input("Ghi rõ lý do khác", value=existing_ly_do.replace("Lý do khác: ", "") if "Lý do khác:" in existing_ly_do else "")
                        ly_do_dung_final = f"Lý do khác: {ly_do_other}"
                    else:
                        ly_do_dung_final = ly_do_option
            else:
                st.caption("🔒 **Mục Quản lý Duy trì & Nhân rộng**: Chỉ kích hoạt đối với các ý tưởng đã đạt trạng thái **`Hoàn thành`**.")
                duy_tri_choice = ""
                ly_do_dung_final = ""

            submit_tdv = st.form_submit_button("💾 Lưu Cập Nhật Trạng Thái & Ghi Nhận Lượt Thao Tác")
            if submit_tdv:
                final_pt_save = pt_choice if pt_choice != "Chưa chọn" else existing_pt
                gsheet_sync.save_tdv_update(
                    code_select,
                    new_status,
                    tdv_note,
                    vung_mac,
                    ke_hoach_ho_tro,
                    han_hoan_thanh.strftime("%Y-%m-%d"),
                    phuong_thuc_thuong=final_pt_save,
                    trang_thai_duy_tri=duy_tri_choice,
                    ly_do_dung_duy_tri=ly_do_dung_final
                )
                st.success(f"🎉 Đã lưu cập nhật thành công cho ý tưởng {code_select}! Đã đếm tăng lượt thao tác TĐV {tdv_dept}.")
                st.cache_data.clear()
                st.rerun()
    else:
        st.warning("Đơn vị chưa có ý tưởng phát sinh trên hệ thống!")

# -------------------------------------------------------------
# WORKSPACE SCENARIO B: ADMIN / BGĐ / PUBLIC GUEST DASHBOARD
# -------------------------------------------------------------
else:
    # Sidebar Filters
    st.sidebar.markdown("---")
    st.sidebar.subheader("🎯 Bộ Lọc Đa Chiều")

    all_years = sorted(df_data['year'].unique().tolist())
    current_year = datetime.now().year if datetime.now().year in all_years else max(all_years)
    selected_years = st.sidebar.multiselect(
        "Chọn Năm Báo Cáo",
        options=all_years,
        default=[current_year]
    )

    all_months = list(range(1, 13))
    selected_months = st.sidebar.multiselect(
        "Chọn Tháng Xem Báo Cáo (1 - 12)",
        options=all_months,
        default=all_months
    )

    all_depts = sorted(df_data['dept'].unique().tolist())
    selected_depts = st.sidebar.multiselect(
        "Chọn Đơn Vị (Để trống = Tất cả 19 Đơn vị)",
        options=all_depts,
        default=[]
    )

    # Filter Data
    df_filtered = df_data[(df_data['year'].isin(selected_years)) & (df_data['month'].isin(selected_months))].copy()
    if selected_depts:
        df_filtered = df_filtered[df_filtered['dept'].isin(selected_depts)]

    # Multi-Tab Layout for Admin / Executive View
    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "📊 Tổng Quan Sức Khỏe",
        "📈 Tiến Độ KPI 19 Đơn Vị",
        "🚨 Chẩn Đoán Ý Tưởng Ngâm Đọng",
        "👁 Giám Sát Thao Tác TĐV",
        "🏆 Bảng Xếp Hạng & Vinh Danh"
    ])

    # TAB 1: EXECUTIVE HEALTH OVERVIEW
    with tab1:
        st.markdown("### 📊 Tổng Quan Sức Khỏe Hoạt Động Cải Tiến")
        
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            st.metric("Tổng Ý Tưởng Phát Sinh", f"{len(df_filtered)} bài")
        with c2:
            pot_cnt = len(df_filtered[df_filtered['status'].isin(['Triển khai', 'Báo cáo A3', 'Khen thưởng', 'Hoàn thành'])])
            pot_rate = (pot_cnt / len(df_filtered) * 100) if len(df_filtered) > 0 else 0
            st.metric("Tỷ Lệ Duyệt Tiềm Năng (*)", f"{pot_rate:.1f}%", f"{pot_cnt}/{len(df_filtered)} bài")
        with c3:
            sav_total = df_filtered[df_filtered['status'] == 'Hoàn thành']['sav'].sum() / 1e6
            st.metric("Giá Trị Làm Lợi Hoàn Thành", f"{sav_total:.2f}M VNĐ")
        with c4:
            rew_total = df_filtered[df_filtered['status'] == 'Hoàn thành']['rew'].sum() / 1e6
            st.metric("Tiền Thưởng Hoàn Thành", f"{rew_total:.2f}M VNĐ")

        st.markdown("---")
        col_left, col_right = st.columns(2)
        
        with col_left:
            st.markdown("#### Biểu Đồ Xu Hướng Ý Tưởng Phân Tách Theo 12 Tháng (So Sánh Các Năm)")
            
            # Base trend source respects Department filter if selected, but includes ALL years & ALL 12 months
            df_trend_src = df_data.copy()
            if selected_depts:
                df_trend_src = df_trend_src[df_trend_src['dept'].isin(selected_depts)]

            # 1. Create full grid for all years x 12 months
            all_data_years = sorted(df_trend_src['year'].unique().tolist())
            grid_list = []
            for y in all_data_years:
                for m in range(1, 13):
                    grid_list.append({'year': y, 'month': m, 'Tháng_Code': f"T{m}"})
            
            df_grid = pd.DataFrame(grid_list)

            # 2. Count actual ideas per year/month
            df_cnts = df_trend_src.groupby(['year', 'month'])['code'].count().reset_index()

            # 3. Merge grid with actual counts
            df_merged = pd.merge(df_grid, df_cnts, on=['year', 'month'], how='left')
            df_merged['Năm'] = df_merged['year'].astype(str)

            # Clean data values: set 0 for recorded periods, None for future 2026 months
            max_m_2026 = df_trend_src[df_trend_src['year'] == 2026]['month'].max() if 2026 in all_data_years else 12
            df_merged['Số ý tưởng'] = df_merged['code']
            
            for idx, row in df_merged.iterrows():
                if row['year'] == 2026:
                    if row['month'] <= max_m_2026 and pd.isna(row['code']):
                        df_merged.at[idx, 'Số ý tưởng'] = 0
                    elif row['month'] > max_m_2026:
                        df_merged.at[idx, 'Số ý tưởng'] = None
                else:
                    if pd.isna(row['code']):
                        df_merged.at[idx, 'Số ý tưởng'] = 0

            fig_trend = px.line(
                df_merged,
                x='Tháng_Code',
                y='Số ý tưởng',
                color='Năm',
                markers=True,
                text='Số ý tưởng',
                title="So sánh số lượng ý tưởng phát sinh qua 12 Tháng giữa các Năm",
                labels={'Tháng_Code': 'Tháng', 'Số ý tưởng': 'Số ý tưởng', 'Năm': 'Năm'},
                template="plotly_dark",
                category_orders={'Tháng_Code': [f"T{m}" for m in range(1, 13)]},
                color_discrete_map={"2026": "#38BDF8", "2025": "#34D399", "2024": "#FBBF24"}
            )
            fig_trend.update_traces(textposition="top center", line_width=3, marker=dict(size=8), connectgaps=True)
            fig_trend.update_xaxes(
                type='category',
                categoryorder='array',
                categoryarray=[f"T{m}" for m in range(1, 13)]
            )
            fig_trend.update_layout(
                paper_bgcolor="#1E293B",
                plot_bgcolor="#1E293B",
                font_color="#F8FAFC",
                xaxis_title="Tháng (T1 - T12)",
                yaxis_title="Số ý tưởng phát sinh"
            )
            st.plotly_chart(fig_trend, use_container_width=True)

        with col_right:
            st.markdown("#### Phân Cơ Cấu Trạng Thái Ý Tưởng")
            df_st = df_filtered['status'].value_counts().reset_index()
            df_st.columns = ['Trạng thái', 'Số lượng']
            fig_pie = px.pie(df_st, names='Trạng thái', values='Số lượng', hole=0.4,
                             template="plotly_dark",
                             color_discrete_sequence=["#38BDF8", "#34D399", "#FBBF24", "#F87171", "#A78BFA"])
            fig_pie.update_layout(paper_bgcolor="#1E293B", plot_bgcolor="#1E293B", font_color="#F8FAFC")
            st.plotly_chart(fig_pie, use_container_width=True)

    # TAB 2: 19-UNIT KPI PROGRESS TRACKER
    with tab2:
        st.markdown("### 📈 Theo Dõi Tiến Độ KPI 2026 (Định Mức 1 Ý Tưởng / Nhân Sự / Năm)")
        st.caption("📌 **Cơ chế phân bổ KPI 2026**: Mỗi nhân sự giao **1 ý tưởng/năm** (Tổng chỉ tiêu toàn công ty = **334 ý tưởng/năm** tương ứng 334 nhân sự thuộc 19 đơn vị Kaizen). Tổ Liệu (6 người) thuộc Phòng Vật tư (tổng 13 người); Nhà máy DISA = PX Đúc 2 (38 người).")
        
        p_info = gsheet_sync.get_unit_personnel_data()
        unit_hc = p_info.get("kaizen_unit_headcount", {})
        legacy_targets = p_info.get("kpi_targets_legacy", {})
        redist_334_targets = p_info.get("kpi_targets_redistributed_334", {})

        target_mode = st.radio(
            "⚙️ **Chọn mô hình chỉ tiêu KPI:**",
            [
                "🎯 KPI 1 Ý tưởng / Người / Năm (Chốt: 334 bài/năm)",
                "📋 KPI Đăng ký Cũ (Legacy Sheet Target)"
            ],
            horizontal=True
        )

        if "Legacy" in target_mode:
            active_kpi_targets = legacy_targets
            total_target_label = "352 ý tưởng (Gốc)"
            benchmark_label = "Chưa phân bổ quân số"
        else:
            active_kpi_targets = redist_334_targets
            total_target_label = "334 ý tưởng (1 bài/người)"
            benchmark_label = "1.00 bài/người/năm"

        df_2026_all = df_data[df_data['year'] == 2026]

        # Top Summary Metric Row for Personnel & KPI
        mc1, mc2, mc3, mc4 = st.columns(4)
        with mc1:
            st.metric("Tổng Quân Số Hệ Thống", f"{p_info.get('total_company_headcount', 338)} người", "21 bộ phận HR")
        with mc2:
            st.metric("Quân Số Kaizen (19 Đơn vị)", f"{p_info.get('kaizen_participating_headcount', 334)} người", "19 đơn vị Kaizen")
        with mc3:
            st.metric("Chỉ Tiêu Toàn Công Ty", total_target_label, "Cả năm 2026")
        with mc4:
            st.metric("Định Mức Quy Định", benchmark_label, "~0.08 bài/người/tháng")

        st.markdown("---")

        kpi_records = []
        for dname in sorted(list(set(list(unit_hc.keys()) + list(kpi_targets.keys())))):
            if dname == "Ban Giám đốc": continue
            target_curr = active_kpi_targets.get(dname, kpi_targets.get(dname, 0))
            target_old = legacy_targets.get(dname, 0)
            target_new = redist_334_targets.get(dname, 0)
            hc = unit_hc.get(dname, 0)

            unit_ideas = df_2026_all[df_2026_all['dept'] == dname]
            actual_kpi = len(unit_ideas[unit_ideas['status'].isin(['Báo cáo A3', 'Khen thưởng', 'Hoàn thành'])])

            pct = (actual_kpi / target_curr * 100) if target_curr > 0 else 0.0
            per_capita = round(actual_kpi / hc, 2) if hc > 0 else 0.0

            if pct >= 100: group = "🟢 Hoàn thành / Vượt KPI"
            elif pct >= 58.3: group = "🟢 Đạt tiến độ YTD"
            elif pct >= 35.0: group = "🟡 Tiến độ trung bình"
            else: group = "🔴 Tiến độ rất chậm / Red Alert"

            kpi_records.append({
                "Đơn vị": dname,
                "Quân số (người)": hc,
                "KPI Ý tưởng 2026": target_curr,
                "Lũy kế Ý tưởng Đạt": actual_kpi,
                "% Đạt KPI Ý tưởng": round(pct, 1),
                "Ý tưởng / Nhân sự": per_capita,
                "Phân Nhóm Progress": group
            })
        
        df_kpi_show = pd.DataFrame(kpi_records).sort_values(by="% Hoàn thành KPI", ascending=False)

        st.dataframe(
            df_kpi_show,
            use_container_width=True,
            column_config={
                "% Hoàn thành KPI": st.column_config.ProgressColumn(
                    "% Hoàn thành KPI",
                    format="%.1f%%",
                    min_value=0,
                    max_value=100
                )
            }
        )

    # TAB 3: BOTTLENECK AGING DIAGNOSIS
    with tab3:
        st.markdown("### 🚨 Chẩn Đoán Ý Tưởng Ngâm Đọng Lâu Ngày & Nút Thắt Triển Khai")
        st.info("💡 Phân tích thời gian ngâm đọng (Aging) từ Ngày gửi đối với các ý tưởng chưa đạt trạng thái Hoàn thành.")

        now_dt = datetime.now()
        df_pending = df_data[df_data['status'].isin(['Triển khai', 'Báo cáo A3', 'Đề nghị mới'])].copy()
        df_pending['days_aging'] = (now_dt - df_pending['date']).dt.days

        df_pending_sorted = df_pending.sort_values(by='days_aging', ascending=False)

        st.markdown("#### Danh Sách Ý Tưởng Trì Trệ Ngâm Đọng Quá 60 Ngày")
        st.dataframe(
            df_pending_sorted[['code', 'date', 'dept', 'name', 'title', 'status', 'days_aging']],
            use_container_width=True,
            column_config={
                "days_aging": st.column_config.NumberColumn("Số Ngày Ngâm Đọng", format="%d ngày"),
                "date": st.column_config.DateColumn("Ngày Gửi", format="DD/MM/YYYY")
            }
        )

    # TAB 4: TDV OPERATION MONITOR
    with tab4:
        st.markdown("### 👁 Ma Trận Giám Sát Thao Tác & Tiến Độ Rà Soát Của Trưởng Đơn Vị (TĐV)")
        st.caption("📌 Bảng tổng hợp tiến độ rà soát/cập nhật thông tin thực tế của 19 đơn vị và đối soát lượt thao tác TĐV.")

        # Table 1: Summary of Updated / Reviewed Ideas across 19 Units
        st.markdown("#### 📊 Bảng Tổng Hợp Tiến Độ Cập Nhật Trạng Thái Cải Tiến 19 Đơn Vị")
        df_data_show = df_data.copy()
        df_data_show['xac_nhan_status'] = df_data_show.apply(get_xac_nhan_indicator, axis=1)

        summary_unit_rows = []
        for dname in sorted(df_data['dept'].unique()):
            d_sub = df_data_show[df_data_show['dept'] == dname]
            total_ideas = len(d_sub)
            reviewed_cnt = len(d_sub[d_sub['xac_nhan_status'].str.contains('🟢')])
            pending_cnt = total_ideas - reviewed_cnt
            pct_rev = (reviewed_cnt / total_ideas * 100) if total_ideas > 0 else 0.0

            if total_ideas == 0:
                status_str = "💡 Chưa phát sinh ý tưởng"
            elif pct_rev == 100.0:
                status_str = "🟢 Đã hoàn tất rà soát 100%"
            elif pct_rev >= 50.0:
                status_str = "🟡 Đang tích cực rà soát"
            else:
                status_str = "🔴 Chậm rà soát / Cần nhắc nhở"

            summary_unit_rows.append({
                "Đơn vị": dname,
                "Tổng số ý tưởng": total_ideas,
                "Đã rà soát / cập nhật (🟢)": reviewed_cnt,
                "Chưa rà soát (🔴/🟡)": pending_cnt,
                "Tỷ lệ hoàn thành rà soát": round(pct_rev, 1),
                "Đánh giá Tiến độ Rà soát": status_str
            })

        df_admin_unit_summary = pd.DataFrame(summary_unit_rows).sort_values(by="Tỷ lệ hoàn thành rà soát", ascending=False)
        st.dataframe(
            df_admin_unit_summary,
            use_container_width=True,
            column_config={
                "Tỷ lệ hoàn thành rà soát": st.column_config.ProgressColumn(
                    "Tỷ lệ rà soát (%)",
                    format="%.1f%%",
                    min_value=0,
                    max_value=100
                )
            }
        )

        st.markdown("---")
        st.markdown("#### 👁 Nhật Ký Thao Tác Hệ Thống Của TĐV Các Đơn Vị (Sheet TDV Quan ly cai tien)")

        tdv_rows = []
        for dname, info in tdv_ops.items():
            pending = info.get('pending', 0)
            t7_ops = info.get('T7', 0)
            
            if pending > 0 and t7_ops == 0:
                eval_str = "🚨 Lơ là rà soát (Có bài tồn đọng nhưng 0 thao tác)"
            elif t7_ops > 20:
                eval_str = "🏆 Bứt phá rà soát tích cực"
            elif t7_ops > 0:
                eval_str = "🟡 Duy trì rà soát thường xuyên"
            else:
                eval_str = "💡 Chưa phát sinh ý tưởng cần rà soát"

            tdv_rows.append({
                "Đơn vị": dname,
                "Thao tác T5": f"{info.get('T5', 0)} lượt",
                "Thao tác T6": f"{info.get('T6', 0)} lượt",
                "Thao tác T7": f"{info.get('T7', 0)} lượt",
                "Bài tồn đọng khen thưởng": f"{pending} bài",
                "Đánh giá Đối Soát Trách Nhiệm": eval_str
            })

        st.dataframe(pd.DataFrame(tdv_rows), use_container_width=True)

    # TAB 5: LEADERBOARD
    with tab5:
        st.markdown("### 🏆 Bảng Xếp Hạng Cá Nhân & Tập Thể Xuất Sắc")
        st.caption("📌 **Quy tắc xếp hạng & Ghi nhận thưởng**: Đánh giá trên số ý tưởng triển vọng được duyệt. Tiền thưởng hoàn thành CHỈ tính tổng từ các ý tưởng có trạng thái **`Hoàn thành`**.")

        # Filter ideas approved/in-progress/completed (excluding rejected/note)
        df_approved = df_filtered[df_filtered['status'].isin(['Triển khai', 'Báo cáo A3', 'Khen thưởng', 'Hoàn thành'])].copy()

        col_l, col_r = st.columns(2)
        with col_l:
            st.markdown("#### Top Cá Nhân Xuất Sắc (Duyệt > 1 Ý Tưởng)")
            ind_stats = []
            for name, group in df_approved.groupby('name'):
                approved_cnt = len(group)
                if approved_cnt > 1: # Qualification Threshold Rule
                    completed_rew = group[group['status'] == 'Hoàn thành']['rew'].sum()
                    dept_name = group['dept'].iloc[0]
                    ind_stats.append({
                        "Họ và Tên": name,
                        "Đơn vị": dept_name,
                        "Số ý tưởng duyệt": approved_cnt,
                        "Thưởng Hoàn Thành (VNĐ)": f"{completed_rew:,.0f} đ"
                    })
            
            df_top_ind = pd.DataFrame(ind_stats)
            if len(df_top_ind) > 0:
                df_top_ind = df_top_ind.sort_values(by="Số ý tưởng duyệt", ascending=False).head(5)
                st.dataframe(df_top_ind, use_container_width=True)
            else:
                st.info("Chưa có cá nhân đạt tối thiểu 2 ý tưởng được duyệt trong đợt chọn.")

        with col_r:
            st.markdown("#### Top Tập Thể Đơn Vị Dẫn Đầu")
            dept_stats = []
            for dept_name, group in df_approved.groupby('dept'):
                approved_cnt = len(group)
                completed_rew = group[group['status'] == 'Hoàn thành']['rew'].sum()
                dept_stats.append({
                    "Đơn vị": dept_name,
                    "Số ý tưởng duyệt": approved_cnt,
                    "Thưởng Hoàn Thành (VNĐ)": f"{completed_rew:,.0f} đ"
                })
            
            df_top_d = pd.DataFrame(dept_stats)
            if len(df_top_d) > 0:
                df_top_d = df_top_d.sort_values(by="Số ý tưởng duyệt", ascending=False).head(5)
                st.dataframe(df_top_d, use_container_width=True)
            else:
                st.info("Chưa có đơn vị phát sinh ý tưởng được duyệt trong đợt chọn.")
