import streamlit as st
import zipfile
import re
import tempfile
import os
import random
import string
from pathlib import Path
from io import BytesIO
import pandas as pd
import numpy as np

# ==================== PAGE CONFIG ====================
st.set_page_config(
    page_title="Excel Unlocker + Editor + Compare",
    page_icon="🔓",
    layout="wide"
)

# ==================== HELPER FUNCTIONS ====================
def is_valid_email(email: str) -> bool:
    return "@" in email and "." in email.split("@")[-1]


def generate_verification_code(length: int = 6) -> str:
    return "".join(random.choices(string.digits, k=length))


def remove_excel_protection(file_bytes: bytes, filename: str, remove_vba: bool = True) -> bytes:
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)
        input_path = tmpdir / filename
        input_path.write_bytes(file_bytes)

        with zipfile.ZipFile(input_path, "r") as zf:
            zf.extractall(tmpdir)

        # Worksheet protection
        worksheets_dir = tmpdir / "xl" / "worksheets"
        if worksheets_dir.exists():
            for sheet_file in worksheets_dir.glob("*.xml"):
                content = sheet_file.read_text(encoding="utf-8")
                content = re.sub(r"<sheetProtection[^>]*?/>", "", content, flags=re.IGNORECASE)
                content = re.sub(
                    r"<sheetProtection[^>]*>.*?</sheetProtection>",
                    "",
                    content,
                    flags=re.IGNORECASE | re.DOTALL,
                )
                sheet_file.write_text(content, encoding="utf-8")

        # Workbook protection
        workbook_xml = tmpdir / "xl" / "workbook.xml"
        if workbook_xml.exists():
            content = workbook_xml.read_text(encoding="utf-8")
            content = re.sub(r"<workbookProtection[^>]*?/>", "", content, flags=re.IGNORECASE)
            content = re.sub(r"<fileSharing[^>]*?/>", "", content, flags=re.IGNORECASE)
            workbook_xml.write_text(content, encoding="utf-8")

        # VBA protection
        if remove_vba:
            vba_bin = tmpdir / "xl" / "vbaProject.bin"
            if vba_bin.exists():
                data = bytearray(vba_bin.read_bytes())
                data = data.replace(b"DPB", b"DPx")
                vba_bin.write_bytes(data)

        # Re-pack
        output_buffer = BytesIO()
        with zipfile.ZipFile(output_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for root, dirs, files in os.walk(tmpdir):
                for file in files:
                    file_path = Path(root) / file
                    if file_path == input_path:
                        continue
                    arcname = file_path.relative_to(tmpdir)
                    zf.write(file_path, arcname)

        output_buffer.seek(0)
        return output_buffer.getvalue()


def highlight_diff(val, other):
    """Highlight cells that are different"""
    if pd.isna(val) and pd.isna(other):
        return ""
    if str(val) != str(other):
        return "background-color: #ffcccc; color: #990000; font-weight: bold"
    return ""


def compare_dataframes(df1: pd.DataFrame, df2: pd.DataFrame):
    """Compare two dataframes and return styled versions + summary"""
    # Align columns
    all_cols = list(dict.fromkeys(list(df1.columns) + list(df2.columns)))
    df1 = df1.reindex(columns=all_cols)
    df2 = df2.reindex(columns=all_cols)

    # Align rows (pad shorter one)
    max_len = max(len(df1), len(df2))
    df1 = df1.reindex(range(max_len))
    df2 = df2.reindex(range(max_len))

    # Create difference mask
    diff_mask = (df1.fillna("___NA___") != df2.fillna("___NA___"))

    # Count differences
    total_diff = int(diff_mask.sum().sum())
    rows_with_diff = int(diff_mask.any(axis=1).sum())
    cols_with_diff = int(diff_mask.any(axis=0).sum())

    # Create styled dataframes
    def style_df(df, other):
        def apply_style(row):
            styles = []
            for col in df.columns:
                val = row[col]
                other_val = other.loc[row.name, col] if row.name in other.index else None
                styles.append(highlight_diff(val, other_val))
            return styles
        return df.style.apply(apply_style, axis=1)

    styled1 = style_df(df1, df2)
    styled2 = style_df(df2, df1)

    summary = {
        "total_differences": total_diff,
        "rows_with_diff": rows_with_diff,
        "cols_with_diff": cols_with_diff,
        "shape1": df1.shape,
        "shape2": df2.shape,
    }

    return styled1, styled2, summary, diff_mask


def combine_excel_files(files, add_source_column: bool = True, sheet_name: str | int = 0):
    """
    Combine multiple uploaded Excel/CSV files into one DataFrame.
    Better detection of encrypted / empty / corrupted files.
    """
    dfs = []
    failed_files = []

    for f in files:
        name = f.name
        try:
            f.seek(0)
            data = f.getvalue()

            # ---------- CSV ----------
            if name.lower().endswith(".csv"):
                df = pd.read_csv(BytesIO(data))
            
            # ---------- Excel ----------
            else:
                # Quick check: is the file encrypted?
                is_encrypted = False
                try:
                    from openpyxl import load_workbook
                    load_workbook(BytesIO(data), read_only=True)
                except Exception as e:
                    error_msg = str(e).lower()
                    if "password" in error_msg or "encrypted" in error_msg or "file is not a zip file" in error_msg:
                        is_encrypted = True

                if is_encrypted:
                    raise ValueError(
                        "This file is password-protected (encrypted).\n"
                        "→ You must open it with the correct password in Excel first,\n"
                        "  then Save As a new unprotected file, and upload that version."
                    )

                # Try normal reading
                try:
                    df = pd.read_excel(BytesIO(data), engine="openpyxl", sheet_name=sheet_name)
                except Exception as e1:
                    # Fallback 1: let pandas choose engine
                    try:
                        f.seek(0)
                        df = pd.read_excel(f, sheet_name=sheet_name)
                    except Exception as e2:
                        # Fallback 2: list available sheets
                        try:
                            xl = pd.ExcelFile(BytesIO(data), engine="openpyxl")
                            if not xl.sheet_names:
                                raise ValueError(
                                    "File contains 0 worksheets.\n"
                                    "Possible reasons:\n"
                                    "• File is password-protected for opening\n"
                                    "• File is corrupted or empty\n"
                                    "• File is not a real .xlsx (maybe renamed)"
                                )
                            first_sheet = xl.sheet_names[0]
                            df = pd.read_excel(BytesIO(data), engine="openpyxl", sheet_name=first_sheet)
                            st.info(f"ℹ️ `{name}` → used first available sheet: **{first_sheet}**")
                        except Exception as e3:
                            raise ValueError(
                                f"Could not read the file.\n\n"
                                f"openpyxl: {e1}\n"
                                f"pandas: {e2}\n"
                                f"fallback: {e3}"
                            )

            if add_source_column:
                df.insert(0, "Source_File", name)

            dfs.append(df)

        except Exception as e:
            failed_files.append((name, str(e)))
            st.warning(f"⚠️ Could not read `{name}`")

    # Show detailed errors
    if failed_files:
        with st.expander("🔍 Details of failed files", expanded=True):
            for name, err in failed_files:
                st.markdown(f"**{name}**")
                st.code(err, language="text")

            st.info(
                "**Common fix for '0 worksheets' / encrypted files:**\n\n"
                "1. Open the file in Excel with the correct password\n"
                "2. Click **File → Save As**\n"
                "3. Save it as a new `.xlsx` file (**without** password)\n"
                "4. Upload the new unprotected file here"
            )

    if not dfs:
        return None

    combined = pd.concat(dfs, ignore_index=True, sort=False)
    return combined


# ==================== SESSION STATE ====================
defaults = {
    "logged_in": False,
    "user_email": None,
    "code_sent": False,
    "verification_code": None,
    "pending_email": None,
    "unlocked_bytes": None,
    "unlocked_name": None,
    "df": None,
    "combined_df": None,
}
for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value


# ======================
# Sidebar - Login
# ======================
st.sidebar.header("🔐 Login with Email")

if not st.session_state.logged_in:
    if not st.session_state.code_sent:
        with st.sidebar.form("email_form"):
            email = st.text_input("Email address", placeholder="you@example.com")
            send_btn = st.form_submit_button("Send Verification Code", use_container_width=True, type="primary")
            if send_btn:
                email = email.strip().lower()
                if not email:
                    st.sidebar.error("Please enter your email.")
                elif not is_valid_email(email):
                    st.sidebar.error("Please enter a valid email address.")
                else:
                    code = generate_verification_code()
                    st.session_state.verification_code = code
                    st.session_state.pending_email = email
                    st.session_state.code_sent = True
                    st.rerun()
    else:
        st.sidebar.info(f"Code sent to:\n**{st.session_state.pending_email}**")
        st.sidebar.warning(f"🧪 Demo Code: **{st.session_state.verification_code}**")

        with st.sidebar.form("verify_form"):
            user_code = st.text_input("Enter 6-digit verification code", max_chars=6)
            col1, col2 = st.columns(2)
            with col1:
                verify_btn = st.form_submit_button("Verify & Login", use_container_width=True, type="primary")
            with col2:
                back_btn = st.form_submit_button("← Back", use_container_width=True)

            if back_btn:
                st.session_state.code_sent = False
                st.session_state.verification_code = None
                st.session_state.pending_email = None
                st.rerun()

            if verify_btn:
                if user_code.strip() == st.session_state.verification_code:
                    st.session_state.logged_in = True
                    st.session_state.user_email = st.session_state.pending_email
                    st.session_state.code_sent = False
                    st.session_state.verification_code = None
                    st.session_state.pending_email = None
                    st.rerun()
                else:
                    st.sidebar.error("Incorrect verification code.")
else:
    st.sidebar.success(f"Logged in as:\n**{st.session_state.user_email}**")
    if st.sidebar.button("Logout", use_container_width=True):
        for key in defaults:
            st.session_state[key] = defaults[key]
        st.rerun()

st.sidebar.markdown("---")
st.sidebar.subheader("💖 Support the Writer")
st.sidebar.markdown(
    '''
    <a href="https://www.buymeacoffee.com/itmasterngw" target="_blank">
        <img src="https://cdn.buymeacoffee.com/buttons/v2/default-yellow.png" 
             alt="Buy Me A Coffee" style="height: 60px !important; width: 217px !important;">
    </a>
    ''',
    unsafe_allow_html=True
)


# ======================
# Main Content
# ======================
if not st.session_state.logged_in:
    st.title("🔓 Excel Unlocker + Editor + Compare")
    st.info("👈 Please login with your email in the sidebar to continue.")
    st.stop()

st.title("🔓 Excel Unlocker + Editor + Compare")
st.markdown(f"Welcome, **{st.session_state.user_email}**!")

# ==================== TABS ====================
tab1, tab2, tab3, tab4 = st.tabs([
    "🔓 Unlock & Edit",
    "📊 Compare Two Tables",
    "📎 Combine Excels",
    "ℹ️ About"
])

# =========================================================
# TAB 1: Unlock & Edit
# =========================================================
with tab1:
    st.markdown("""
    **What this tool removes:**
    - Worksheet protection (edit lock)
    - Workbook structure protection
    - VBA project password (optional)

    **Note:** It does **not** remove the password required to *open* the file.
    """)

    uploaded_file = st.file_uploader(
        "Upload Excel file (.xlsx or .xlsm)",
        type=["xlsx", "xlsm"],
        accept_multiple_files=False,
        key="unlock_uploader"
    )

    remove_vba = st.checkbox("Also remove VBA project password", value=True)

    if uploaded_file is not None:
        st.info(f"Selected file: `{uploaded_file.name}` ({uploaded_file.size / 1024:.1f} KB)")

        if st.button("🚀 Unlock File", type="primary", use_container_width=True):
            with st.spinner("Unlocking and loading data..."):
                try:
                    unlocked_bytes = remove_excel_protection(
                        file_bytes=uploaded_file.getvalue(),
                        filename=uploaded_file.name,
                        remove_vba=remove_vba,
                    )

                    original_name = Path(uploaded_file.name)
                    unlocked_name = f"{original_name.stem}_unlocked{original_name.suffix}"

                    st.session_state.unlocked_bytes = unlocked_bytes
                    st.session_state.unlocked_name = unlocked_name

                    try:
                        df = pd.read_excel(BytesIO(unlocked_bytes), engine="openpyxl")
                        st.session_state.df = df
                        st.success(f"✅ File unlocked and loaded into table! ({df.shape[0]} rows × {df.shape[1]} columns)")
                    except Exception as e:
                        st.session_state.df = None
                        st.success("✅ File unlocked successfully!")
                        st.warning(f"Could not load data into editable table: {e}")

                    if remove_vba:
                        st.warning(
                            "VBA note: After opening the unlocked file, Excel may show a recovery message. "
                            "Go to VBA Editor (Alt+F11) → Tools → VBAProject Properties → Protection "
                            "and uncheck 'Lock project for viewing'."
                        )

                except Exception as e:
                    st.error(f"Error while processing file: {e}")
                    st.session_state.unlocked_bytes = None
                    st.session_state.unlocked_name = None
                    st.session_state.df = None

    if st.session_state.unlocked_bytes is not None:
        st.download_button(
            label="⬇️ Download Unlocked File",
            data=st.session_state.unlocked_bytes,
            file_name=st.session_state.unlocked_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    st.divider()
    st.subheader("📊 Excel-like Editable Table")

    if st.session_state.df is not None:
        edited_df = st.data_editor(
            st.session_state.df,
            num_rows="dynamic",
            use_container_width=True,
            height=500,
            key="excel_editor"
        )
        st.session_state.df = edited_df

        col1, col2 = st.columns(2)
        with col1:
            csv = edited_df.to_csv(index=False).encode("utf-8")
            st.download_button(
                "⬇️ Download Edited as CSV",
                data=csv,
                file_name="edited_data.csv",
                mime="text/csv",
                use_container_width=True
            )
        with col2:
            output = BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                edited_df.to_excel(writer, index=False)
            st.download_button(
                "⬇️ Download Edited as Excel",
                data=output.getvalue(),
                file_name="edited_unlocked.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
    else:
        st.info("Upload a file and click **🚀 Unlock File** to see the editable table here.")


# =========================================================
# TAB 2: Compare Two Tables
# =========================================================
with tab2:
    st.subheader("📊 Compare Two Excel Tables")
    st.markdown("Upload two Excel files to compare them side-by-side. Different cells will be highlighted in **red**.")

    col_a, col_b = st.columns(2)

    with col_a:
        file1 = st.file_uploader("📁 Table A (Base)", type=["xlsx", "xls", "csv"], key="compare_file1")
    with col_b:
        file2 = st.file_uploader("📁 Table B (Compare)", type=["xlsx", "xls", "csv"], key="compare_file2")

    if file1 and file2:
        try:
            # Read files
            def read_file(f):
                if f.name.lower().endswith(".csv"):
                    return pd.read_csv(f)
                else:
                    return pd.read_excel(f, engine="openpyxl")

            df1 = read_file(file1)
            df2 = read_file(file2)

            st.success(f"✅ Loaded successfully!\n- **Table A**: {df1.shape[0]} rows × {df1.shape[1]} columns\n- **Table B**: {df2.shape[0]} rows × {df2.shape[1]} columns")

            if st.button("🔍 Compare Tables", type="primary", use_container_width=True):
                with st.spinner("Comparing tables..."):
                    styled1, styled2, summary, diff_mask = compare_dataframes(df1, df2)

                    # Summary
                    st.markdown("### 📈 Comparison Summary")
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("Total Differences", summary["total_differences"])
                    m2.metric("Rows with Diff", summary["rows_with_diff"])
                    m3.metric("Columns with Diff", summary["cols_with_diff"])
                    m4.metric("Shape Match", "✅" if summary["shape1"] == summary["shape2"] else "❌")

                    if summary["total_differences"] == 0:
                        st.success("🎉 The two tables are identical!")
                    else:
                        st.warning(f"Found **{summary['total_differences']}** different cells.")

                    # Side by side view
                    st.markdown("### 🔍 Side-by-Side Comparison (Differences highlighted in red)")
                    c1, c2 = st.columns(2)

                    with c1:
                        st.markdown(f"**Table A — {file1.name}**")
                        st.dataframe(styled1, use_container_width=True, height=400)

                    with c2:
                        st.markdown(f"**Table B — {file2.name}**")
                        st.dataframe(styled2, use_container_width=True, height=400)

                    # Only different rows
                    if summary["total_differences"] > 0:
                        st.markdown("### 🧾 Only Rows That Have Differences")
                        diff_rows = diff_mask.any(axis=1)
                        only_diff1 = df1[diff_rows].copy()
                        only_diff2 = df2[diff_rows].copy()

                        # Add a marker
                        only_diff1.insert(0, "Source", "Table A")
                        only_diff2.insert(0, "Source", "Table B")

                        combined = pd.concat([only_diff1, only_diff2]).sort_index()
                        st.dataframe(combined, use_container_width=True, height=300)

                        # Download difference report
                        csv_diff = combined.to_csv(index=True).encode("utf-8")
                        st.download_button(
                            "⬇️ Download Difference Report (CSV)",
                            data=csv_diff,
                            file_name="table_differences.csv",
                            mime="text/csv",
                            use_container_width=True
                        )

        except Exception as e:
            st.error(f"Error reading files: {e}")
    else:
        st.info("Please upload **both** Table A and Table B to start comparison.")


# =========================================================
# TAB 3: Combine Excels
# =========================================================
with tab3:
    st.subheader("📎 Combine Multiple Excel / CSV Files")
    st.markdown("""
    Upload **two or more** Excel (`.xlsx` / `.xls`) or CSV files.  
    They will be stacked vertically (rows combined). Different column sets are automatically aligned.
    """)

    uploaded_files = st.file_uploader(
        "Select multiple files",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        key="combine_uploader"
    )

    col_opt1, col_opt2 = st.columns(2)
    with col_opt1:
        add_source = st.checkbox("Add 'Source_File' column", value=True,
                                 help="Adds a column showing which original file each row came from")
    with col_opt2:
        sheet_choice = st.text_input(
            "Sheet name / index (Excel only)",
            value="0",
            help="Leave as 0 for the first sheet, or type an exact sheet name"
        )

    if uploaded_files and len(uploaded_files) >= 1:
        st.info(f"📂 {len(uploaded_files)} file(s) selected")

        if st.button("🔗 Combine Files", type="primary", use_container_width=True):
            with st.spinner("Combining files..."):
                try:
                    # Parse sheet choice
                    try:
                        sheet = int(sheet_choice)
                    except ValueError:
                        sheet = sheet_choice

                    combined = combine_excel_files(
                        uploaded_files,
                        add_source_column=add_source,
                        sheet_name=sheet
                    )

                    if combined is None or combined.empty:
                        st.error("No data could be combined. All files failed to load.")
                    else:
                        st.session_state.combined_df = combined
                        st.success(
                            f"✅ Combined successfully!  \n"
                            f"**{combined.shape[0]} rows × {combined.shape[1]} columns**"
                        )
                except Exception as e:
                    st.error(f"Error while combining: {e}")
                    st.session_state.combined_df = None

    if st.session_state.combined_df is not None:
        st.markdown("### Preview of Combined Data")
        st.dataframe(st.session_state.combined_df, use_container_width=True, height=400)

        # Download options
        c1, c2 = st.columns(2)
        with c1:
            csv_data = st.session_state.combined_df.to_csv(index=False).encode("utf-8")
            st.download_button(
                "⬇️ Download as CSV",
                data=csv_data,
                file_name="combined_data.csv",
                mime="text/csv",
                use_container_width=True
            )
        with c2:
            excel_buffer = BytesIO()
            with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
                st.session_state.combined_df.to_excel(writer, index=False, sheet_name="Combined")
            st.download_button(
                "⬇️ Download as Excel",
                data=excel_buffer.getvalue(),
                file_name="combined_data.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
    else:
        if not uploaded_files:
            st.info("Upload at least one file to start combining.")


# =========================================================
# TAB 4: About
# =========================================================
with tab4:
    st.markdown("""
    ### About this tool

    This app combines four powerful features:

    1. **🔓 Unlock Excel** – Remove worksheet / workbook / VBA protection
    2. **📊 Editable Table** – View and edit unlocked data like Excel
    3. **🔍 Compare Tables** – Upload two files and highlight all differences
    4. **📎 Combine Excels** – Merge multiple Excel/CSV files into one

    ---

    **How comparison works:**
    - Cells that are different are highlighted in **light red**
    - You can see a summary of total differences
    - Only rows that contain differences can be exported

    **How combining works:**
    - Files are stacked vertically (row-wise)
    - Columns are automatically aligned (outer join)
    - Optional `Source_File` column tracks origin of each row
    - Detects password-protected (encrypted) files and gives clear instructions

    ---

    **Important Note about "0 worksheets" error:**
    This almost always means the file is **password-protected for opening**.  
    You must open it in Excel with the correct password → Save As a new unprotected file → then upload the new file.

    ---

    Made with ❤️ using Streamlit + pandas + openpyxl
    """)
