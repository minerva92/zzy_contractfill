import streamlit as st
import pandas as pd
import openpyxl
from io import BytesIO
import os
import gspread
from google.oauth2.service_account import Credentials
from streamlit.errors import StreamlitSecretNotFoundError

# Set page config
st.set_page_config(page_title="合同生成助手", layout="wide")

# Title
st.title("合同生成助手")

# Load data
def is_remote_enabled():
    try:
        s = st.secrets
        return ('gcp_service_account' in s) and ('gsheets_spreadsheet' in s) and ('gsheets_worksheet' in s)
    except StreamlitSecretNotFoundError:
        return False

def get_worksheet():
    info = st.secrets['gcp_service_account']
    creds = Credentials.from_service_account_info(info, scopes=['https://www.googleapis.com/auth/spreadsheets','https://www.googleapis.com/auth/drive'])
    client = gspread.authorize(creds)
    sh = client.open(st.secrets['gsheets_spreadsheet'])
    return sh.worksheet(st.secrets['gsheets_worksheet'])

@st.cache_data
def load_data():
    if is_remote_enabled():
        try:
            ws = get_worksheet()
            records = ws.get_all_records()
            df = pd.DataFrame(records)
            expected_columns = ['party_name','contact_address','name','tax_number','bank','bank_number','address','tel_number','contact_info']
            for col in expected_columns:
                if col not in df.columns:
                    df[col] = ''
            df = df.fillna('')
            return df
        except Exception as e:
            st.error('远程数据加载失败: ' + str(e))
            return pd.DataFrame()
    if os.path.exists('outsourcing_summary.xlsx'):
        try:
            df = pd.read_excel('outsourcing_summary.xlsx')
            expected_columns = ['party_name','contact_address','name','tax_number','bank','bank_number','address','tel_number','contact_info']
            for col in expected_columns:
                if col not in df.columns:
                    df[col] = ''
            df = df.fillna('')
            return df
        except Exception as e:
            st.error('Error loading outsourcing_summary.xlsx: ' + str(e))
            return pd.DataFrame()
    st.error('outsourcing_summary.xlsx not found!')
    return pd.DataFrame()

df = load_data()

# Initialize session state for fields if not present
fields = {
    'party_name': '甲方名称',
    'contact_address': '联系地址',
    'name': '开票抬头',
    'tax_number': '税号',
    'bank': '开户行',
    'bank_number': '开户行账号',
    'address': '开户地址',
    'tel_number': '电话',
    'contact_info': '联系信息'
}

# Add 'number' separately as it's not in the summary file
# 'number': '数量'

for field in fields.keys():
    if field not in st.session_state:
        st.session_state[field] = ""
if 'number' not in st.session_state:
    st.session_state['number'] = 0
if 'show_import' not in st.session_state:
    st.session_state['show_import'] = False
for k in ['party_name','contact_address','name','tax_number','bank','bank_number','address','tel_number','contact_info']:
    key = f"import_{k}"
    if key not in st.session_state:
        st.session_state[key] = ""

# Callback function when party is selected
def on_party_change():
    selected = st.session_state.selected_party
    if selected and selected != "自定义输入":
        # Find the row
        row = df[df['party_name'] == selected].iloc[0]
        
        # Update session state fields
        def to_str(x):
            try:
                return "" if pd.isna(x) else str(x)
            except Exception:
                return str(x) if x is not None else ""
        st.session_state.party_name = to_str(row['party_name'])
        st.session_state.contact_address = to_str(row['contact_address'])
        st.session_state.name = to_str(row['name'])
        st.session_state.tax_number = to_str(row['tax_number'])
        st.session_state.bank = to_str(row['bank'])
        st.session_state.bank_number = to_str(row['bank_number'])
        st.session_state.address = to_str(row['address'])
        st.session_state.tel_number = to_str(row['tel_number'])
        st.session_state.contact_info = to_str(row['contact_info'])

# Party selection
party_options = ["自定义输入"] + df['party_name'].tolist() if not df.empty else ["自定义输入"]
st.selectbox(
    "选择甲方 (从列表选择自动填充)", 
    options=party_options, 
    key='selected_party',
    index=0,
    on_change=on_party_change
)

st.markdown("---")
st.subheader("合同信息填写")

# Create two columns for better layout
col1, col2 = st.columns(2)

with col1:
    st.text_input(fields['party_name'], key='party_name')
    st.text_input(fields['contact_address'], key='contact_address')
    st.text_input(fields['name'], key='name')
    st.text_input(fields['tax_number'], key='tax_number')
    st.text_input(fields['bank'], key='bank')

with col2:
    st.text_input(fields['bank_number'], key='bank_number')
    st.text_input(fields['address'], key='address')
    st.text_input(fields['tel_number'], key='tel_number')
    st.text_input(fields['contact_info'], key='contact_info')
    st.number_input("数量", key='number', min_value=0, step=1)

st.markdown("---")

# Generation logic
def generate_excel():
    template_path = 'template.xlsx'
    if not os.path.exists(template_path):
        st.error("Template file 'template.xlsx' not found!")
        return None

    try:
        wb = openpyxl.load_workbook(template_path)
        
        # Prepare data dictionary
        data = {
            '{{party_name}}': st.session_state.party_name,
            '{{contact_address}}': st.session_state.contact_address,
            '{{name}}': st.session_state.name,
            '{{tax_number}}': st.session_state.tax_number,
            '{{bank}}': st.session_state.bank,
            '{{bank_number}}': st.session_state.bank_number,
            '{{address}}': st.session_state.address,
            '{{tel_number}}': st.session_state.tel_number,
            '{{contact_info}}': st.session_state.contact_info,
            '{{number}}': int(st.session_state.number) if st.session_state.number is not None else 0
        }
        
        # Iterate through all sheets and cells
        for sheet in wb.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        current_val = cell.value
                        is_replaced_by_number = False
                        
                        for placeholder, value in data.items():
                            if placeholder in current_val:
                                # Check if we should replace with a number directly
                                if current_val.strip() == placeholder and isinstance(value, (int, float)):
                                    cell.value = value
                                    is_replaced_by_number = True
                                    break
                                else:
                                    current_val = current_val.replace(placeholder, str(value))
                        
                        if not is_replaced_by_number:
                            cell.value = current_val
        
        # Save to buffer
        buffer = BytesIO()
        wb.save(buffer)
        buffer.seek(0)
        return buffer

    except Exception as e:
        st.error(f"Error generating Excel: {e}")
        return None

if st.button("生成合同 Excel", type="primary"):
    if not st.session_state.party_name:
        st.warning("请填写甲方名称")
    else:
        excel_file = generate_excel()
        if excel_file:
            st.success("生成成功！请点击下方按钮下载。")
            file_name = f"合同_{st.session_state.party_name}.xlsx"
            st.download_button(
                label="下载 Excel 文件",
                data=excel_file,
                file_name=file_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

st.markdown("---")
st.subheader("导入新甲方")

def extract_fields_from_template(uploaded_file):
    try:
        uploaded_file.seek(0)
        wb = openpyxl.load_workbook(uploaded_file, data_only=True)
        sheet = wb.worksheets[0]
        return {
            'party_name': sheet['B1'].value or "",
            'contact_address': sheet['B2'].value or "",
            'name': sheet['D9'].value or "",
            'tax_number': sheet['D10'].value or "",
            'bank': sheet['D11'].value or "",
            'bank_number': sheet['D12'].value or "",
            'address': sheet['D13'].value or "",
            'tel_number': sheet['D14'].value or "",
            'contact_info': sheet['E21'].value or ""
        }
    except Exception as e:
        st.error(f"读取上传文件失败: {e}")
        return {k: "" for k in ['party_name','contact_address','name','tax_number','bank','bank_number','address','tel_number','contact_info']}

col_imp1, col_imp2 = st.columns(2)
with col_imp1:
    if st.button("导入新甲方"):
        st.session_state.show_import = True

uploaded_file = None
if st.session_state.show_import:
    uploaded_file = st.file_uploader("上传模板格式的 Excel 文件", type=["xlsx"])
    if uploaded_file is not None:
        values = extract_fields_from_template(uploaded_file)
        for k, v in values.items():
            st.session_state[f"import_{k}"] = v
    ci1, ci2 = st.columns(2)
    with ci1:
        st.text_input(fields['party_name'], key='import_party_name')
        st.text_input(fields['contact_address'], key='import_contact_address')
        st.text_input(fields['name'], key='import_name')
        st.text_input(fields['tax_number'], key='import_tax_number')
        st.text_input(fields['bank'], key='import_bank')
    with ci2:
        st.text_input(fields['bank_number'], key='import_bank_number')
        st.text_input(fields['address'], key='import_address')
        st.text_input(fields['tel_number'], key='import_tel_number')
        st.text_input(fields['contact_info'], key='import_contact_info')
    if st.button("保存新甲方"):
        expected_columns = ['party_name','contact_address','name','tax_number','bank','bank_number','address','tel_number','contact_info']
        new_row = {
            'party_name': st.session_state.import_party_name,
            'contact_address': st.session_state.import_contact_address,
            'name': st.session_state.import_name,
            'tax_number': st.session_state.import_tax_number,
            'bank': st.session_state.import_bank,
            'bank_number': st.session_state.import_bank_number,
            'address': st.session_state.import_address,
            'tel_number': st.session_state.import_tel_number,
            'contact_info': st.session_state.import_contact_info
        }
        try:
            if is_remote_enabled():
                ws = get_worksheet()
                row_values = [new_row[c] for c in expected_columns]
                ws.append_row(row_values, value_input_option='RAW')
            else:
                if os.path.exists('outsourcing_summary.xlsx'):
                    existing = pd.read_excel('outsourcing_summary.xlsx')
                else:
                    existing = pd.DataFrame(columns=expected_columns)
                for col in expected_columns:
                    if col not in existing.columns:
                        existing[col] = ''
                existing = existing.fillna('')
                df_new = pd.concat([existing, pd.DataFrame([new_row])], ignore_index=True)
                df_new.to_excel('outsourcing_summary.xlsx', index=False)
            load_data.clear()
            st.session_state.show_import = False
            st.success("新甲方已保存并加入候选集，页面即将刷新")
            st.toast("导入成功，正在刷新")
            st.markdown("<meta http-equiv='refresh' content='1.5'>", unsafe_allow_html=True)
        except Exception as e:
            st.error("保存失败: " + str(e))
