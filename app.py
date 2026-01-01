import streamlit as st
import pandas as pd
import os
from datetime import datetime
from pathlib import Path

# Cấu hình trang
st.set_page_config(
    page_title="Phân chia hồ sơ theo ngày",
    page_icon="📁",
    layout="wide"
)

st.title("📁 Tool Tự Động Phân Chia Hồ Sơ Theo Ngày")
st.markdown("---")

# Sidebar để upload file danh bạ phân công
st.sidebar.header("📋 Cấu hình")
st.sidebar.markdown("**Bước 1:** Upload file danh bạ phân công")

uploaded_contact_file = st.sidebar.file_uploader(
    "Chọn file danh bạ phân công (.xls hoặc .xlsx)",
    type=['xls', 'xlsx'],
    help="File này chứa thông tin mã số thuế và cán bộ quản lý"
)

@st.cache_data
def load_contact_list(file_path_or_buffer):
    """Đọc file danh bạ phân công và tạo dictionary tra cứu CBQL"""
    try:
        df = pd.read_excel(file_path_or_buffer)
        
        # Tìm cột mã số thuế - ưu tiên cột đầu tiên (thường là cột MST chính)
        tax_code_col = None
        
        # Ưu tiên 1: Cột đầu tiên nếu có chứa "mã số thuế" hoặc "mst"
        first_col = df.columns[0]
        first_col_lower = str(first_col).lower()
        if 'mã số thuế' in first_col_lower or 'ma so thue' in first_col_lower or 'mst' in first_col_lower:
            tax_code_col = first_col
        
        # Ưu tiên 2: Tìm cột chính xác "Mã số thuế" (không có .1, .2)
        if not tax_code_col:
            for col in df.columns:
                col_str = str(col).lower()
                if (col_str == 'mã số thuế' or col_str == 'ma so thue') and not col_str.endswith('.1') and not col_str.endswith('.2'):
                    tax_code_col = col
                    break
        
        # Ưu tiên 3: Lấy cột đầu tiên có chứa "mã số thuế" (không có số phía sau)
        if not tax_code_col:
            for col in df.columns:
                col_str = str(col).lower()
                if 'mã số thuế' in col_str or 'ma so thue' in col_str:
                    # Bỏ qua các cột có .1, .2, .3 phía sau (như "Mã số thuế.1")
                    parts = col_str.split('.')
                    if len(parts) == 1 or not parts[-1].isdigit():
                        tax_code_col = col
                        break
        
        # Nếu vẫn không tìm thấy, lấy cột đầu tiên (thường là MST)
        if not tax_code_col:
            tax_code_col = df.columns[0]
        
        # Tìm cột CBQL - tìm chính xác "CBQL"
        cbql_col = None
        for col in df.columns:
            col_str = str(col).lower()
            if col_str == 'cbql':
                cbql_col = col
                break
        
        # Nếu không tìm thấy "CBQL", tìm "cán bộ quản lý"
        if not cbql_col:
            for col in df.columns:
                col_str = str(col).lower()
                if 'cán bộ quản lý' in col_str or 'can bo quan ly' in col_str:
                    cbql_col = col
                    break
        
        if not cbql_col:
            st.error("Không tìm thấy cột CBQL trong file danh bạ phân công!")
            return None
        
        # Tạo dictionary tra cứu: MST -> CBQL
        # Lưu cả mã số thuế đầy đủ và mã số thuế cơ sở (base)
        contact_dict = {}
        for idx, row in df.iterrows():
            mst_raw = row[tax_code_col]
            cbql_raw = row[cbql_col]
            
            if pd.notna(mst_raw):
                mst = str(mst_raw).strip()
                
                # Xử lý CBQL
                cbql_valid = None
                if pd.notna(cbql_raw):
                    cbql = str(cbql_raw).strip()
                    if cbql and cbql not in ['nan', '', 'None', 'NaN']:
                        cbql_valid = cbql
                
                if mst and mst != 'nan' and mst != '':
                    # Lưu mã số thuế đầy đủ - chỉ lưu nếu có CBQL hợp lệ, hoặc nếu chưa có
                    if cbql_valid:
                        contact_dict[mst] = cbql_valid
                    elif mst not in contact_dict:
                        contact_dict[mst] = None
                    
                    # Lưu mã số thuế cơ sở (bỏ phần chi nhánh)
                    mst_base = mst.split('-')[0]
                    if cbql_valid:
                        contact_dict[mst_base] = cbql_valid
                    elif mst_base not in contact_dict:
                        contact_dict[mst_base] = None
        
        return contact_dict, df, tax_code_col, cbql_col
    
    except Exception as e:
        st.error(f"Lỗi khi đọc file danh bạ phân công: {str(e)}")
        return None

def lookup_cbql(mst, contact_dict):
    """Tra cứu CBQL từ mã số thuế"""
    if mst is None or pd.isna(mst):
        return None
    
    mst_str = str(mst).strip()
    if not mst_str or mst_str == 'nan' or mst_str == '':
        return None
    
    # Thử tra cứu với mã số thuế đầy đủ
    if mst_str in contact_dict:
        cbql = contact_dict[mst_str]
        if cbql and str(cbql) != 'nan' and str(cbql) != '':
            return cbql
    
    # Thử tra cứu với mã số thuế cơ sở (bỏ phần chi nhánh)
    mst_base = mst_str.split('-')[0]
    if mst_base in contact_dict:
        cbql = contact_dict[mst_base]
        if cbql and str(cbql) != 'nan' and str(cbql) != '':
            return cbql
    
    return None

@st.cache_data
def load_profile_file(file_path_or_buffer):
    """Đọc file hồ sơ"""
    try:
        df = pd.read_excel(file_path_or_buffer)
        
        # Tìm cột mã số thuế - tương tự như trong load_contact_list
        tax_code_col = None
        
        # Ưu tiên tìm cột chính xác "Mã số thuế" (không có .1, .2)
        for col in df.columns:
            col_str = str(col).lower()
            if (col_str == 'mã số thuế' or col_str == 'ma so thue') and not col_str.endswith('.1') and not col_str.endswith('.2'):
                tax_code_col = col
                break
        
        # Nếu không tìm thấy, tìm cột có chứa "mã số thuế"
        if not tax_code_col:
            for col in df.columns:
                col_str = str(col).lower()
                if 'mã số thuế' in col_str or 'mst' in col_str:
                    # Bỏ qua các cột có .1, .2, .3 phía sau
                    if not col_str.split('.')[-1].isdigit():
                        tax_code_col = col
                        break
        
        # Tìm cột ngày nhận
        date_col = None
        for col in df.columns:
            col_str = str(col).lower()
            if 'ngày' in col_str and 'nhận' in col_str:
                date_col = col
                break
        
        if not tax_code_col:
            st.error("Không tìm thấy cột mã số thuế trong file hồ sơ!")
            return None
        
        return df, tax_code_col, date_col
    
    except Exception as e:
        st.error(f"Lỗi khi đọc file hồ sơ: {str(e)}")
        return None

def process_profiles(df_profiles, tax_code_col, date_col, contact_dict):
    """Xử lý và merge thông tin CBQL vào file hồ sơ"""
    df_result = df_profiles.copy()
    
    # Thêm cột CBQL
    df_result['CBQL'] = df_result[tax_code_col].apply(lambda x: lookup_cbql(x, contact_dict))
    
    # Xử lý cột ngày nếu có
    if date_col and date_col in df_result.columns:
        try:
            df_result[date_col] = pd.to_datetime(df_result[date_col], errors='coerce')
            df_result['Ngày'] = df_result[date_col].dt.strftime('%d.%m.%Y')
            df_result['Ngày_sort'] = df_result[date_col]
        except:
            df_result['Ngày'] = df_result[date_col].astype(str)
            df_result['Ngày_sort'] = pd.to_datetime(df_result[date_col], errors='coerce')
    else:
        df_result['Ngày'] = 'Không xác định'
        df_result['Ngày_sort'] = pd.NaT
    
    return df_result

# Main logic
if uploaded_contact_file is not None:
    st.sidebar.success("✓ Đã tải file danh bạ phân công")
    
    # Load contact list
    contact_data = load_contact_list(uploaded_contact_file)
    
    if contact_data:
        contact_dict, df_contact, tax_col_contact, cbql_col_contact = contact_data
        
        st.sidebar.markdown(f"**Số lượng bản ghi:** {len(df_contact)}")
        st.sidebar.markdown(f"**Số MST có CBQL:** {len(contact_dict)}")
        
        st.sidebar.markdown("---")
        st.sidebar.markdown("**Bước 2:** Chọn file hồ sơ cần phân chia")
        
        # Cho phép upload nhiều file hoặc chọn từ thư mục
        option = st.sidebar.radio(
            "Chọn phương thức:",
            ["Upload file", "Chọn từ thư mục hiện tại"]
        )
        
        profile_files = []
        
        if option == "Upload file":
            uploaded_profile_files = st.sidebar.file_uploader(
                "Chọn file(s) hồ sơ (.xlsx)",
                type=['xlsx'],
                accept_multiple_files=True
            )
            if uploaded_profile_files:
                profile_files = uploaded_profile_files
        
        else:
            # Tìm các file hồ sơ trong thư mục hiện tại
            current_dir = Path(".")
            profile_files = list(current_dir.glob("hồ sơ ngày*.XLSX")) + list(current_dir.glob("hồ sơ ngày*.xlsx"))
            
            if profile_files:
                selected_files = st.sidebar.multiselect(
                    "Chọn file(s) hồ sơ:",
                    [f.name for f in profile_files],
                    default=[f.name for f in profile_files]
                )
                profile_files = [f for f in profile_files if f.name in selected_files]
        
        if profile_files:
            st.sidebar.success(f"✓ Đã chọn {len(profile_files)} file(s)")
            
            if st.sidebar.button("🚀 Xử lý và Phân chia", type="primary"):
                all_profiles = []
                
                with st.spinner("Đang xử lý các file hồ sơ..."):
                    for file in profile_files:
                        try:
                            if hasattr(file, 'read'):
                                # Uploaded file
                                profile_data = load_profile_file(file)
                            else:
                                # File path
                                profile_data = load_profile_file(str(file))
                            
                            if profile_data:
                                df_profile, tax_col, date_col = profile_data
                                
                                # Xử lý và merge CBQL
                                df_processed = process_profiles(
                                    df_profile, tax_col, date_col, contact_dict
                                )
                                
                                # Thêm thông tin file nguồn
                                df_processed['File nguồn'] = file.name if hasattr(file, 'name') else str(file)
                                
                                all_profiles.append(df_processed)
                        
                        except Exception as e:
                            st.error(f"Lỗi khi xử lý file {file}: {str(e)}")
                
                if all_profiles:
                    # Gộp tất cả các file
                    df_all = pd.concat(all_profiles, ignore_index=True)
                    
                    # Lưu vào session state
                    st.session_state['df_all'] = df_all
                    
                    st.success(f"✓ Đã xử lý {len(df_all)} hồ sơ từ {len(all_profiles)} file(s)")
                    
                    # Hiển thị thống kê
                    st.markdown("### 📊 Thống kê")
                    col1, col2, col3, col4 = st.columns(4)
                    
                    with col1:
                        st.metric("Tổng số hồ sơ", len(df_all))
                    
                    with col2:
                        has_cbql = df_all['CBQL'].notna().sum()
                        st.metric("Có CBQL", f"{has_cbql} ({has_cbql/len(df_all)*100:.1f}%)")
                    
                    with col3:
                        no_cbql = df_all['CBQL'].isna().sum()
                        st.metric("Chưa có CBQL", f"{no_cbql} ({no_cbql/len(df_all)*100:.1f}%)")
                    
                    with col4:
                        unique_dates = df_all['Ngày'].nunique()
                        st.metric("Số ngày khác nhau", unique_dates)
                    
                    st.markdown("---")
                    
                    # Hiển thị dữ liệu theo nhóm ngày
                    st.markdown("### 📅 Phân chia theo ngày")
                    
                    # Sắp xếp theo ngày
                    df_all_sorted = df_all.sort_values('Ngày_sort', na_position='last')
                    unique_dates_list = sorted(df_all['Ngày'].unique())
                    
                    # Tạo tabs cho mỗi ngày
                    tabs = st.tabs([f"📆 {date}" for date in unique_dates_list] + ["📋 Tất cả"])
                    
                    for idx, date in enumerate(unique_dates_list):
                        with tabs[idx]:
                            df_date = df_all_sorted[df_all_sorted['Ngày'] == date].copy()
                            
                            st.markdown(f"**Số lượng hồ sơ:** {len(df_date)}")
                            
                            # Thống kê theo CBQL
                            if df_date['CBQL'].notna().any():
                                st.markdown("**Phân bổ theo CBQL:**")
                                cbql_counts = df_date['CBQL'].value_counts()
                                st.dataframe(cbql_counts.to_frame('Số lượng'), use_container_width=True)
                            
                            # Hiển thị bảng dữ liệu
                            st.dataframe(
                                df_date.drop(columns=['Ngày_sort']),
                                use_container_width=True,
                                height=400
                            )
                            
                            # Nút download
                            csv = df_date.drop(columns=['Ngày_sort']).to_csv(index=False, encoding='utf-8-sig')
                            st.download_button(
                                label=f"⬇️ Tải xuống hồ sơ ngày {date}",
                                data=csv,
                                file_name=f"ho_so_{date.replace('.', '_')}.csv",
                                mime="text/csv"
                            )
                    
                    # Tab tất cả
                    with tabs[-1]:
                        st.dataframe(
                            df_all_sorted.drop(columns=['Ngày_sort']),
                            use_container_width=True,
                            height=600
                        )
                        
                        # Download tất cả
                        csv_all = df_all_sorted.drop(columns=['Ngày_sort']).to_csv(index=False, encoding='utf-8-sig')
                        st.download_button(
                            label="⬇️ Tải xuống tất cả hồ sơ",
                            data=csv_all,
                            file_name=f"tat_ca_ho_so_{datetime.now().strftime('%Y%m%d')}.csv",
                            mime="text/csv"
                        )
                    
                    # Tóm tắt phân công CBQL
                    st.markdown("---")
                    st.markdown("### 👥 Tóm tắt phân công theo CBQL")
                    
                    df_summary = df_all.groupby('CBQL').agg({
                        tax_col: 'count',
                        'Ngày': lambda x: ', '.join(sorted(set(x)))
                    }).rename(columns={tax_col: 'Số lượng hồ sơ', 'Ngày': 'Các ngày'}).reset_index()
                    
                    df_summary = df_summary.sort_values('Số lượng hồ sơ', ascending=False)
                    st.dataframe(df_summary, use_container_width=True)

else:
    st.info("👈 Vui lòng upload file danh bạ phân công ở sidebar để bắt đầu")
    st.markdown("""
    ### Hướng dẫn sử dụng:
    1. **Bước 1:** Upload file danh bạ phân công (.xls hoặc .xlsx) ở sidebar
    2. **Bước 2:** Chọn phương thức nhập file hồ sơ:
       - Upload file: Tải file hồ sơ từ máy tính
       - Chọn từ thư mục: Chọn file hồ sơ có sẵn trong thư mục
    3. **Bước 3:** Nhấn nút "Xử lý và Phân chia"
    4. **Kết quả:** Xem và tải xuống hồ sơ đã được phân chia theo ngày và gán CBQL
    """)

