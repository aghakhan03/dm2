import streamlit as st
import pandas as pd
import os
import re
import tempfile
import zipfile
from io import BytesIO

# --- Column dictionaries ---
sheet1_cols = {
    "S. No.": ["s no", "serial", "sr no", "s.#", "s. #", "S.#", "S. #"],
    "Valuing Branch": ["valuing branch", "valuing", "branch name"],
    "Date of Valuation / Date": ["date of valuation", "valuation date", "date"],
    "Customer/Customer Name": ["customer", "customer name", "client", "client name"],
    "Size (Rs. M)/Size Rs.": ["size", "size rs", "amount", "rs m", "value", "size m", "amount rs"]
}

sheet2_cols = {
    "S. No.": ["s no", "serial", "sr no", "s.#", "s. #", "S.#", "S. #"],
    "Name Of Bank & Branch To Which Report Submitted": ["bank", "branch", "submitted"],
    "Geographic Segment": ["geographic", "segment", "geo", "segm"],
    "Asset Class": ["asset class", "asset", "class"],
    "Commodity Code": ["commodity code", "commodity", "code"]
}

sheet3_cols = {
    "S. No.": ["s no", "serial", "sr no", "s.#", "s. #", "S.#", "S. #"],
    "Surveying Team Member(S)": ["surveying team", "survey team", "survey member"],
    "Data Collecting Team Member(S)": ["data collecting", "data team"],
    "Supervising  Signing Team  Member(S)": ["supervising", "signing", "supervisor"]
}

# --- Helper functions ---
def normalize(text):
    text = str(text).lower()
    text = re.sub(r"[^a-z0-9 ]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def find_header_row(df, required_dict):
    for i, row in df.iterrows():
        row_text = [normalize(str(x)) for x in row]
        match_count = 0
        for tokens in required_dict.values():
            if any(token in cell for cell in row_text for token in tokens):
                match_count += 1
        if match_count >= len(required_dict) // 2:
            return i
    return 0


def match_columns(df, required_dict):
    if df.empty:
        return pd.DataFrame(columns=required_dict.keys())
    
    header_row_idx = find_header_row(df, required_dict)
    df.columns = df.iloc[header_row_idx]
    df = df.iloc[header_row_idx+1:].reset_index(drop=True)
    
    df_clean = {normalize(c): c for c in df.columns}
    matched = {}

    for final_col, possible_list in required_dict.items():
        for df_clean_name, df_original_name in df_clean.items():
            for token in possible_list:
                if token in df_clean_name:
                    matched[final_col] = df_original_name
                    break
            if final_col in matched:
                break

    new_df = pd.DataFrame()
    for col in required_dict.keys():
        new_df[col] = df[matched[col]] if col in matched else ""
    return new_df


def extract_excel_files_from_zip(uploaded_zip):
    temp_dir = tempfile.mkdtemp()
    with zipfile.ZipFile(uploaded_zip, "r") as zip_ref:
        zip_ref.extractall(temp_dir)

    excel_paths = []
    for root, _, files in os.walk(temp_dir):
        for file in files:
            if file.endswith((".xlsx", ".xls")):
                excel_paths.append(os.path.join(root, file))
    return excel_paths


# --- STREAMLIT GUI ---
st.title("📁 Multi-Folder Excel Extractor + Token Manager")
st.write("Upload a ZIP folder OR separate Excel files.")

# --- Select Sheet ---
sheet_choice = st.selectbox(
    "Select Sheet to Edit Tokens:",
    ["Sheet 1", "Sheet 2", "Sheet 3"]
)

sheet_map = {
    "Sheet 1": sheet1_cols,
    "Sheet 2": sheet2_cols,
    "Sheet 3": sheet3_cols
}

selected_sheet = sheet_map[sheet_choice]

# --- Select Column ---
selected_column = st.selectbox("Select Column to Edit Tokens:", list(selected_sheet.keys()))

# --- Show Current Tokens ---
st.write("### Current Tokens:")
st.write(selected_sheet[selected_column])

# --- Add new token ---
new_token = st.text_input("Add New Token:")

if st.button("Add Token"):
    if new_token.strip():
        selected_sheet[selected_column].append(normalize(new_token))
        st.success(f"Token added to {selected_column}!")
    else:
        st.warning("Enter a valid token.")


# --- File Uploading ---
uploaded_zip = st.file_uploader("Upload ZIP Folder (optional)", type=["zip"])
uploaded_files = st.file_uploader("Or Upload Excel Files", accept_multiple_files=True, type=['xls','xlsx'])

all_files = []

if uploaded_zip:
    all_files += extract_excel_files_from_zip(uploaded_zip)

if uploaded_files:
    for f in uploaded_files:
        temp = tempfile.NamedTemporaryFile(delete=False)
        temp.write(f.read())
        all_files.append(temp.name)

if all_files:
    df1 = pd.DataFrame(columns=sheet1_cols.keys())
    df2 = pd.DataFrame(columns=sheet2_cols.keys())
    df3 = pd.DataFrame(columns=sheet3_cols.keys())

    for file_path in all_files:
        try:
            excel = pd.ExcelFile(file_path)
        except:
            continue

        for sheet in excel.sheet_names:
            try:
                df = pd.read_excel(file_path, sheet_name=sheet, header=None)
            except:
                continue

            df1 = pd.concat([df1, match_columns(df, sheet1_cols)], ignore_index=True)
            df2 = pd.concat([df2, match_columns(df, sheet2_cols)], ignore_index=True)
            df3 = pd.concat([df3, match_columns(df, sheet3_cols)], ignore_index=True)

    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df1.to_excel(writer, sheet_name='Sheet1', index=False)
        df2.to_excel(writer, sheet_name='Sheet2', index=False)
        df3.to_excel(writer, sheet_name='Sheet3', index=False)
    output.seek(0)

    st.success("✅ Extract Completed!")
    st.download_button(
        "Download final_output.xlsx",
        output,
        "final_output.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
