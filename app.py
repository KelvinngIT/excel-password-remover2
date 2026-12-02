import streamlit as st
import zipfile
import re
import tempfile
import os
import random
import stringimport streamlit as st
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
    if pd.isna(val) and pd.isna(other):
        return ""
    if str(val) != str(other):
        return "background-color: #ffcccc; color: #990000; font-weight: bold"
    return ""


def compare_dataframes(df1: pd.DataFrame, df2: pd.DataFrame):
    all_cols = list(dict.fromkeys(list(df1.columns) + list(df2.columns)))
    df1 = df1.reindex(columns=all_cols)
    df2 = df2.reindex(columns=all_cols)

    max_len = max(len(df1), len(df2))
    df1 = df1.reindex(range(max_len))
    df2 = df2.reindex(range(max_len))

    # Safe comparison
    df1_cmp = df1.astype(object).where(pd.notna(df1), other="___NA___")
    df2_cmp = df2.astype(object).where(pd.notna(df2), other="___NA___")
    diff_mask = df1_cmp.astype(str) != df2_cmp.astype(str)

    total_diff = int(diff_mask.sum().sum())
    rows_with_diff = int(diff_mask.any(axis=1).sum())
    cols_with_diff = int(diff_mask.any(axis=0).sum())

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

    return styled1, styled2, summary, diff_mask, df1, df2


def diagnose_excel_file(file_bytes: bytes, filename: str) -> dict:
    result = {
        "filename": filename,
        "size_kb": round(len(file_bytes) / 1024, 1),
        "is_zip": False,
        "sheet_names": [],
        "manual_sheet_names": [],
        "error": None,
        "engine_used": None,
        "zip_files_sample": [],
        "workbook_xml_sheets_section": None,
    }

    try:
        with zipfile.ZipFile(BytesIO(file_bytes)) as zf:
            result["is_zip"] = True
            namelist = zf.namelist()
            result["zip_files_sample"] = namelist[:30]

            if "xl/workbook.xml" in namelist:
                content = zf.read("xl/workbook.xml").decode("utf-8", errors="ignore")
                sheets_match = re.search(r"<sheets[^>]*>.*?</sheets>", content, re.DOTALL | re.IGNORECASE)
                if sheets_match:
                    result["workbook_xml_sheets_section"] = sheets_match.group(0)
                    names = re.findall(r'name="([^"]+)"', sheets_match.group(0))
                    result["manual_sheet_names"] = names
                else:
                    result["workbook_xml_sheets_section"] = "❌ No <sheets> section found"
            else:
                result["workbook_xml_sheets_section"] = "❌ xl/workbook.xml missing"
    except Exception as e:
        result["error"] = f"ZIP error: {e}"
        return result

    try:
        from openpyxl import load_workbook
        wb = load_workbook(BytesIO(file_bytes), read_only=True, data_only=True)
        result["sheet_names"] = wb.sheetnames
        result["engine_used"] = "openpyxl"
        wb.close()
    except Exception as e:
        result["openpyxl_error"] = str(e)

    return result


def force_read_excel(file_bytes: bytes, preferred_sheet: str | int = 0):
    try:
        return pd.read_excel(BytesIO(file_bytes), engine="openpyxl", sheet_name=preferred_sheet)
    except Exception:
        pass

    try:
        return pd.read_excel(BytesIO(file_bytes), engine="calamine", sheet_name=preferred_sheet)
    except Exception:
        pass

    try:
        from openpyxl import load_workbook
        wb = load_workbook(BytesIO(file_bytes), read_only=False, data_only=True, keep_links=False)
        if wb.worksheets:
            ws = wb.worksheets[0]
            data = list(ws.values)
            if data:
                headers = [str(c) if c is not None else f"Column_{i}" for i, c in enumerate(data[0])]
                return pd.DataFrame(data[1:], columns=headers)
        raise ValueError("No readable worksheets found")
    except Exception as e:
        raise ValueError(f"All reading methods failed.\nLast error: {e}")


def safe_read_uploaded_file(f):
    """Robust reader for Streamlit UploadedFile"""
    data = f.getvalue()
    name = f.name.lower()

    if name.endswith(".csv"):
        return pd.read_csv(BytesIO(data))
    
    try:
        return pd.read_excel(BytesIO(data), engine="openpyxl")
    except Exception:
        try:
            return pd.read_excel(BytesIO(data), engine="calamine")
        except Exception:
            return force_read_excel(data)


def combine_excel_files(files, add_source_column: bool = True, sheet_name: str | int = 0):
    """Combine multiple files and reliably add Source_File column"""
    dfs = []
    failed_files = []

    for f in files:
        name = f.name
        try:
            data = f.getvalue()

            if name.lower().endswith(".csv"):
                df = pd.read_csv(BytesIO(data))
            else:
                df = force_read_excel(data, preferred_sheet=sheet_name)

            # Always make a clean copy
            df = df.copy()

            # Add source file name as the FIRST column
            if add_source_column:
                # Remove the column if it already exists (to avoid duplicates)
                if "Source_File" in df.columns:
                    df = df.drop(columns=["Source_File"])
                df.insert(0, "Source_File", name)

            dfs.append(df)

        except Exception as e:
            failed_files.append((name, str(e)))
            st.warning(f"⚠️ Could not read `{name}`")

    if failed_files:
        with st.expander("🔍 Details of failed files", expanded=True):
            for name, err in failed_files:
                st.markdown(f"### {name}")
                st.code(err, language="text")
                st.info("Try installing: `pip install python-calamine`")

    if not dfs:
        return None

    # Combine everything
    combined = pd.concat(dfs, ignore_index=True, sort=False)

    # Make sure Source_File is the first column even after concat
    if add_source_column and "Source_File" in combined.columns:
        cols = ["Source_File"] + [c for c in combined.columns if c != "Source_File"]
        combined = combined[cols]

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
                        st.success(f"✅ File unlocked and loaded! ({df.shape[0]} rows × {df.shape[1]} columns)")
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
            df1 = safe_read_uploaded_file(file1)
            df2 = safe_read_uploaded_file(file2)

            st.success(
                f"✅ Loaded successfully!\n"
                f"- **Table A**: {df1.shape[0]} rows × {df1.shape[1]} columns\n"
                f"- **Table B**: {df2.shape[0]} rows × {df2.shape[1]} columns"
            )

            if st.button("🔍 Compare Tables", type="primary", use_container_width=True):
                with st.spinner("Comparing tables..."):
                    styled1, styled2, summary, diff_mask, aligned_df1, aligned_df2 = compare_dataframes(df1, df2)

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

                    st.markdown("### 🔍 Side-by-Side Comparison")
                    c1, c2 = st.columns(2)

                    with c1:
                        st.markdown(f"**Table A — {file1.name}**")
                        st.dataframe(styled1, use_container_width=True, height=450)

                    with c2:
                        st.markdown(f"**Table B — {file2.name}**")
                        st.dataframe(styled2, use_container_width=True, height=450)

                    if summary["total_differences"] > 0:
                        st.markdown("### 🧾 Only Rows That Have Differences")
                        diff_rows = diff_mask.any(axis=1)
                        
                        only_diff1 = aligned_df1[diff_rows].copy()
                        only_diff2 = aligned_df2[diff_rows].copy()

                        only_diff1.insert(0, "Source", "Table A")
                        only_diff2.insert(0, "Source", "Table B")

                        combined = pd.concat([only_diff1, only_diff2]).sort_index()
                        st.dataframe(combined.astype(str), use_container_width=True, height=350)

                        csv_diff = combined.to_csv(index=True).encode("utf-8")
                        st.download_button(
                            "⬇️ Download Difference Report (CSV)",
                            data=csv_diff,
                            file_name="table_differences.csv",
                            mime="text/csv",
                            use_container_width=True
                        )

        except Exception as e:
            st.error(f"Error reading/comparing files: {e}")
            st.exception(e)
    else:
        st.info("Please upload **both** Table A and Table B to start comparison.")


# =========================================================
# TAB 3: Combine Excels  ← Improved with reliable Source_File
# =========================================================
with tab3:
    st.subheader("📎 Combine Multiple Excel / CSV Files")
    st.markdown("""
    Upload multiple Excel (`.xlsx` / `.xls`) or CSV files.  
    They will be stacked vertically. Different column sets are automatically aligned.
    """)

    uploaded_files = st.file_uploader(
        "Select multiple files",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        key="combine_uploader"
    )

    col_opt1, col_opt2 = st.columns(2)
    with col_opt1:
        add_source = st.checkbox("Add 'Source_File' column (recommended)", value=True)
    with col_opt2:
        sheet_choice = st.text_input("Sheet name / index", value="0")

    if uploaded_files:
        st.info(f"📂 {len(uploaded_files)} file(s) selected")

        if st.button("🔗 Combine Files", type="primary", use_container_width=True):
            with st.spinner("Combining files..."):
                try:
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
                        st.error("No data could be combined.")
                    else:
                        st.session_state.combined_df = combined
                        st.success(
                            f"✅ Combined successfully!  \n"
                            f"**{combined.shape[0]} rows × {combined.shape[1]} columns**"
                        )
                        
                        if add_source and "Source_File" in combined.columns:
                            st.info(f"📁 Source file names have been added in the first column (`Source_File`).")
                except Exception as e:
                    st.error(f"Error: {e}")
                    st.exception(e)
                    st.session_state.combined_df = None

    if st.session_state.combined_df is not None:
        st.markdown("### Preview of Combined Data")
        
        # Show first few rows highlighting the Source_File column
        preview_df = st.session_state.combined_df.head(100)
        st.dataframe(preview_df, use_container_width=True, height=400)

        st.caption(f"Showing first 100 rows of {len(st.session_state.combined_df)} total rows")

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

    # ---------- Diagnostic Tool ----------
    st.markdown("---")
    st.subheader("🩺 Test a single file")
    test_file = st.file_uploader("Upload one problematic file to diagnose", type=["xlsx", "xls"], key="test_file")

    if test_file:
        with st.spinner("Diagnosing..."):
            diag = diagnose_excel_file(test_file.getvalue(), test_file.name)

            st.write("**Full Diagnosis:**")
            st.json(diag)

            if diag.get("sheet_names"):
                st.success(f"✅ openpyxl sheets: `{diag['sheet_names']}`")
            elif diag.get("manual_sheet_names"):
                st.warning(f"openpyxl found 0 sheets, but manual parse found: `{diag['manual_sheet_names']}`")
            else:
                st.error("❌ No sheets detected")

            if diag.get("workbook_xml_sheets_section"):
                st.markdown("### `<sheets>` section from workbook.xml")
                st.code(diag["workbook_xml_sheets_section"], language="xml")


# =========================================================
# TAB 4: About
# =========================================================
with tab4:
    st.markdown("""
    ### About this tool

    This app has four main features:

    1. **🔓 Unlock Excel** – Remove worksheet / workbook / VBA protection  
    2. **📊 Editable Table** – Edit data like Excel  
    3. **🔍 Compare Tables** – Highlight differences between two files  
    4. **📎 Combine Excels** – Merge multiple files into one (with force-read for broken files)

    ---

    **Recommended extra package:**
    """)
    
    st.code("pip install python-calamine", language="bash")
    
    st.markdown("""
    This engine is much more tolerant with non-standard / broken Excel files.

    ---

    Made with ❤️ using Streamlit + pandas + openpyxl
    """)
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
    """Return CSS style for different cells"""
    if pd.isna(val) and pd.isna(other):
        return ""
    if str(val) != str(other):
        return "background-color: #ffcccc; color: #990000; font-weight: bold"
    return ""


def compare_dataframes(df1: pd.DataFrame, df2: pd.DataFrame):
    """Compare two DataFrames and return styled versions + summary"""
    # Align columns
    all_cols = list(dict.fromkeys(list(df1.columns) + list(df2.columns)))
    df1 = df1.reindex(columns=all_cols)
    df2 = df2.reindex(columns=all_cols)

    # Align rows
    max_len = max(len(df1), len(df2))
    df1 = df1.reindex(range(max_len))
    df2 = df2.reindex(range(max_len))

    # Safe string comparison (avoids mixed-type issues)
    df1_cmp = df1.astype(object).where(pd.notna(df1), other="___NA___")
    df2_cmp = df2.astype(object).where(pd.notna(df2), other="___NA___")
    
    diff_mask = (df1_cmp.astype(str) != df2_cmp.astype(str))

    total_diff = int(diff_mask.sum().sum())
    rows_with_diff = int(diff_mask.any(axis=1).sum())
    cols_with_diff = int(diff_mask.any(axis=0).sum())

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

    return styled1, styled2, summary, diff_mask, df1, df2


def diagnose_excel_file(file_bytes: bytes, filename: str) -> dict:
    """Strong diagnosis + try to extract sheet names manually from workbook.xml"""
    result = {
        "filename": filename,
        "size_kb": round(len(file_bytes) / 1024, 1),
        "is_zip": False,
        "sheet_names": [],
        "manual_sheet_names": [],
        "error": None,
        "engine_used": None,
        "zip_files_sample": [],
        "workbook_xml_sheets_section": None,
    }

    try:
        with zipfile.ZipFile(BytesIO(file_bytes)) as zf:
            result["is_zip"] = True
            namelist = zf.namelist()
            result["zip_files_sample"] = namelist[:30]

            if "xl/workbook.xml" in namelist:
                content = zf.read("xl/workbook.xml").decode("utf-8", errors="ignore")
                
                sheets_match = re.search(r"<sheets[^>]*>.*?</sheets>", content, re.DOTALL | re.IGNORECASE)
                if sheets_match:
                    result["workbook_xml_sheets_section"] = sheets_match.group(0)
                    names = re.findall(r'name="([^"]+)"', sheets_match.group(0))
                    result["manual_sheet_names"] = names
                else:
                    result["workbook_xml_sheets_section"] = "❌ No <sheets> section found"
            else:
                result["workbook_xml_sheets_section"] = "❌ xl/workbook.xml missing"
    except Exception as e:
        result["error"] = f"ZIP error: {e}"
        return result

    # Try openpyxl
    try:
        from openpyxl import load_workbook
        wb = load_workbook(BytesIO(file_bytes), read_only=True, data_only=True)
        result["sheet_names"] = wb.sheetnames
        result["engine_used"] = "openpyxl"
        wb.close()
    except Exception as e:
        result["openpyxl_error"] = str(e)

    return result


def force_read_excel(file_bytes: bytes, preferred_sheet: str | int = 0):
    """
    Force-read an Excel file even when openpyxl reports 0 sheets.
    """
    # 1. Try normal openpyxl
    try:
        return pd.read_excel(BytesIO(file_bytes), engine="openpyxl", sheet_name=preferred_sheet)
    except Exception:
        pass

    # 2. Try calamine (much more tolerant) if installed
    try:
        return pd.read_excel(BytesIO(file_bytes), engine="calamine", sheet_name=preferred_sheet)
    except Exception:
        pass

    # 3. Try openpyxl with different settings
    try:
        from openpyxl import load_workbook
        wb = load_workbook(BytesIO(file_bytes), read_only=False, data_only=True, keep_links=False)
        
        if wb.worksheets:
            ws = wb.worksheets[0]
            data = list(ws.values)
            if data and len(data) > 0:
                # First row as header
                headers = [str(c) if c is not None else f"Column_{i}" for i, c in enumerate(data[0])]
                df = pd.DataFrame(data[1:], columns=headers)
                return df
        raise ValueError("No readable worksheets found even with force load")
    except Exception as e:
        raise ValueError(f"All reading methods failed.\nLast error: {e}")


def combine_excel_files(files, add_source_column: bool = True, sheet_name: str | int = 0):
    dfs = []
    failed_files = []

    for f in files:
        name = f.name
        try:
            f.seek(0)
            data = f.getvalue()

            if name.lower().endswith(".csv"):
                df = pd.read_csv(BytesIO(data))
            else:
                # Use the force reader
                df = force_read_excel(data, preferred_sheet=sheet_name)

            if add_source_column:
                df.insert(0, "Source_File", name)

            dfs.append(df)

        except Exception as e:
            failed_files.append((name, str(e)))
            st.warning(f"⚠️ Could not read `{name}`")

    if failed_files:
        with st.expander("🔍 Details of failed files", expanded=True):
            for name, err in failed_files:
                st.markdown(f"### {name}")
                st.code(err, language="text")

                st.info(
                    "Try installing the more tolerant engine:\n\n"
                    "```bash\npip install python-calamine\n```"
                )

    if not dfs:
        return None

    return pd.concat(dfs, ignore_index=True, sort=False)


def safe_read_uploaded_file(f):
    """Consistent and robust way to read Streamlit UploadedFile"""
    data = f.getvalue()
    name = f.name.lower()

    if name.endswith(".csv"):
        return pd.read_csv(BytesIO(data))
    
    # Excel
    try:
        return pd.read_excel(BytesIO(data), engine="openpyxl")
    except Exception:
        try:
            return pd.read_excel(BytesIO(data), engine="calamine")
        except Exception:
            return pd.read_excel(BytesIO(data))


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
# TAB 2: Compare Two Tables  ← FIXED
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
            df1 = safe_read_uploaded_file(file1)
            df2 = safe_read_uploaded_file(file2)

            st.success(
                f"✅ Loaded successfully!\n"
                f"- **Table A**: {df1.shape[0]} rows × {df1.shape[1]} columns\n"
                f"- **Table B**: {df2.shape[0]} rows × {df2.shape[1]} columns"
            )

            if st.button("🔍 Compare Tables", type="primary", use_container_width=True):
                with st.spinner("Comparing tables..."):
                    styled1, styled2, summary, diff_mask, aligned_df1, aligned_df2 = compare_dataframes(df1, df2)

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

                    st.markdown("### 🔍 Side-by-Side Comparison")
                    c1, c2 = st.columns(2)

                    with c1:
                        st.markdown(f"**Table A — {file1.name}**")
                        # Using Styler (highlighting works)
                        st.dataframe(styled1, use_container_width=True, height=450)

                    with c2:
                        st.markdown(f"**Table B — {file2.name}**")
                        st.dataframe(styled2, use_container_width=True, height=450)

                    if summary["total_differences"] > 0:
                        st.markdown("### 🧾 Only Rows That Have Differences")
                        diff_rows = diff_mask.any(axis=1)
                        
                        only_diff1 = aligned_df1[diff_rows].copy()
                        only_diff2 = aligned_df2[diff_rows].copy()

                        only_diff1.insert(0, "Source", "Table A")
                        only_diff2.insert(0, "Source", "Table B")

                        combined = pd.concat([only_diff1, only_diff2]).sort_index()
                        st.dataframe(combined.astype(str), use_container_width=True, height=350)

                        csv_diff = combined.to_csv(index=True).encode("utf-8")
                        st.download_button(
                            "⬇️ Download Difference Report (CSV)",
                            data=csv_diff,
                            file_name="table_differences.csv",
                            mime="text/csv",
                            use_container_width=True
                        )

        except Exception as e:
            st.error(f"Error reading/comparing files: {e}")
            st.exception(e)   # shows full traceback for debugging
    else:
        st.info("Please upload **both** Table A and Table B to start comparison.")


# =========================================================
# TAB 3: Combine Excels
# =========================================================
with tab3:
    st.subheader("📎 Combine Multiple Excel / CSV Files")
    st.markdown("""
    Upload multiple Excel `.xlsx` / `.xls` or CSV files.  
    They will be stacked vertically. Different column sets are automatically aligned.
    """)

    uploaded_files = st.file_uploader(
        "Select multiple files",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        key="combine_uploader"
    )

    col_opt1, col_opt2 = st.columns(2)
    with col_opt1:
        add_source = st.checkbox("Add 'Source_File' column", value=True)
    with col_opt2:
        sheet_choice = st.text_input("Sheet name / index", value="0")

    if uploaded_files:
        st.info(f"📂 {len(uploaded_files)} file(s) selected")

        if st.button("🔗 Combine Files", type="primary", use_container_width=True):
            with st.spinner("Combining files..."):
                try:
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
                        st.error("No data could be combined.")
                    else:
                        st.session_state.combined_df = combined
                        st.success(f"✅ Combined successfully! **{combined.shape[0]} rows × {combined.shape[1]} columns**")
                except Exception as e:
                    st.error(f"Error: {e}")
                    st.session_state.combined_df = None

    if st.session_state.combined_df is not None:
        st.markdown("### Preview of Combined Data")
        st.dataframe(st.session_state.combined_df, use_container_width=True, height=400)

        c1, c2 = st.columns(2)
        with c1:
            csv_data = st.session_state.combined_df.to_csv(index=False).encode("utf-8")
            st.download_button("⬇️ Download as CSV", data=csv_data, file_name="combined_data.csv", mime="text/csv", use_container_width=True)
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

    # ---------- Diagnostic Tool ----------
    st.markdown("---")
    st.subheader("🩺 Test a single file")
    test_file = st.file_uploader("Upload one problematic file to diagnose", type=["xlsx", "xls"], key="test_file")

    if test_file:
        with st.spinner("Diagnosing..."):
            diag = diagnose_excel_file(test_file.getvalue(), test_file.name)

            st.write("**Full Diagnosis:**")
            st.json(diag)

            if diag.get("sheet_names"):
                st.success(f"✅ openpyxl sheets: `{diag['sheet_names']}`")
            elif diag.get("manual_sheet_names"):
                st.warning(f"openpyxl found 0 sheets, but manual parse found: `{diag['manual_sheet_names']}`")
            else:
                st.error("❌ No sheets detected")

            if diag.get("workbook_xml_sheets_section"):
                st.markdown("### `<sheets>` section from workbook.xml")
                st.code(diag["workbook_xml_sheets_section"], language="xml")


# =========================================================
# TAB 4: About
# =========================================================
with tab4:
    st.markdown("""
    ### About this tool

    This app has four main features:

    1. **🔓 Unlock Excel** – Remove worksheet / workbook / VBA protection  
    2. **📊 Editable Table** – Edit data like Excel  
    3. **🔍 Compare Tables** – Highlight differences between two files  
    4. **📎 Combine Excels** – Merge multiple files into one (with force-read for broken files)

    ---

    **Recommended extra package:**
    """)
    
    st.code("pip install python-calamine", language="bash")
    
    st.markdown("""
    This engine is much more tolerant with non-standard / broken Excel files.

    ---

    Made with ❤️ using Streamlit + pandas + openpyxl
    """)
