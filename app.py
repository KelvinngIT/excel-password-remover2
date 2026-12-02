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
            df = df.copy()
            if add_source_column:
                if "Source_File" in df.columns:
                    df = df.drop(columns=["Source_File"])
                df.insert(0, "Source_File", name)
            dfs.append(df)
        except Exception as e:
            failed_files.append((name, str(e)))
            st.warning(f"⚠️ Could not read `{name}`")
    if not dfs:
        return None
    combined = pd.concat(dfs, ignore_index=True, sort=False)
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
    "attachment_file": None,
    "attachment_name": None,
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

tab1, tab2, tab3, tab4 = st.tabs([
    "🔓 Unlock & Edit",
    "📊 Compare Two Tables",
    "📎 Combine Excels",
    "ℹ️ About"
])


# =========================================================
# TAB 1: Unlock & Edit + Attachment Column
# =========================================================
with tab1:
    st.markdown("""
    **What this tool removes:**
    - Worksheet protection
    - Workbook structure protection
    - VBA project password (optional)
    """)

    uploaded_file = st.file_uploader(
        "Upload Excel file (.xlsx or .xlsm)",
        type=["xlsx", "xlsm"],
        key="unlock_uploader"
    )

    remove_vba = st.checkbox("Also remove VBA project password", value=True)

    if uploaded_file is not None:
        st.info(f"Selected: `{uploaded_file.name}` ({uploaded_file.size/1024:.1f} KB)")

        if st.button("🚀 Unlock File", type="primary", use_container_width=True):
            with st.spinner("Unlocking..."):
                try:
                    unlocked_bytes = remove_excel_protection(
                        uploaded_file.getvalue(),
                        uploaded_file.name,
                        remove_vba
                    )
                    st.session_state.unlocked_bytes = unlocked_bytes
                    st.session_state.unlocked_name = f"{Path(uploaded_file.name).stem}_unlocked.xlsx"

                    df = pd.read_excel(BytesIO(unlocked_bytes), engine="openpyxl")
                    st.session_state.df = df
                    st.success(f"✅ Unlocked! {df.shape[0]} rows × {df.shape[1]} columns")
                except Exception as e:
                    st.error(f"Error: {e}")

    if st.session_state.unlocked_bytes is not None:
        st.download_button(
            "⬇️ Download Unlocked File",
            data=st.session_state.unlocked_bytes,
            file_name=st.session_state.unlocked_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

    st.divider()
    st.subheader("📊 Editable Table + Attachment Column")

    if st.session_state.df is not None:

        # ========== ADD ATTACHMENT COLUMN ==========
        st.markdown("### 📎 Add Attachment Column (JPG / PDF / Word)")

        col_a, col_b = st.columns([2, 1])

        with col_a:
            attachment = st.file_uploader(
                "Upload JPG, PNG, PDF or Word file",
                type=["jpg", "jpeg", "png", "pdf", "docx", "doc"],
                key="attach_uploader"
            )

        with col_b:
            st.write("")
            st.write("")
            if attachment is not None:
                if st.button("➕ Add Attachment Column", type="primary", use_container_width=True):
                    # Add new column if it doesn't exist
                    if "Attachment" not in st.session_state.df.columns:
                        st.session_state.df["Attachment"] = ""

                    # Put the filename into the Attachment column
                    st.session_state.df["Attachment"] = attachment.name

                    # Save the actual file
                    st.session_state.attachment_file = attachment.getvalue()
                    st.session_state.attachment_name = attachment.name

                    st.success(f"✅ Column **Attachment** added with file: `{attachment.name}`")
                    st.rerun()

        # Show current data
        edited_df = st.data_editor(
            st.session_state.df,
            num_rows="dynamic",
            use_container_width=True,
            height=450,
            key="data_editor"
        )
        st.session_state.df = edited_df

        # Download buttons
        c1, c2, c3 = st.columns(3)

        with c1:
            csv = edited_df.to_csv(index=False).encode("utf-8-sig")
            st.download_button("⬇️ Download CSV", data=csv, file_name="edited_data.csv", mime="text/csv", use_container_width=True)

        with c2:
            output = BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                edited_df.to_excel(writer, index=False)
            st.download_button(
                "⬇️ Download Excel",
                data=output.getvalue(),
                file_name="edited_with_attachment.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        with c3:
            if st.session_state.attachment_file is not None:
                st.download_button(
                    "⬇️ Download Attachment File",
                    data=st.session_state.attachment_file,
                    file_name=st.session_state.attachment_name,
                    use_container_width=True
                )

    else:
        st.info("Please unlock an Excel file first to use the editor.")


# =========================================================
# TAB 2: Compare
# =========================================================
with tab2:
    st.subheader("📊 Compare Two Tables")
    col1, col2 = st.columns(2)
    with col1:
        f1 = st.file_uploader("Table A", type=["xlsx", "xls", "csv"], key="c1")
    with col2:
        f2 = st.file_uploader("Table B", type=["xlsx", "xls", "csv"], key="c2")

    if f1 and f2:
        try:
            df1 = safe_read_uploaded_file(f1)
            df2 = safe_read_uploaded_file(f2)
            st.success(f"Table A: {df1.shape} | Table B: {df2.shape}")

            if st.button("🔍 Compare Now", type="primary"):
                styled1, styled2, summary, diff_mask, d1, d2 = compare_dataframes(df1, df2)
                
                m1, m2, m3 = st.columns(3)
                m1.metric("Total Differences", summary["total_differences"])
                m2.metric("Rows with Diff", summary["rows_with_diff"])
                m3.metric("Columns with Diff", summary["cols_with_diff"])

                c1, c2 = st.columns(2)
                with c1:
                    st.write("**Table A**")
                    st.dataframe(styled1, use_container_width=True, height=400)
                with c2:
                    st.write("**Table B**")
                    st.dataframe(styled2, use_container_width=True, height=400)
        except Exception as e:
            st.error(e)


# =========================================================
# TAB 3: Combine
# =========================================================
with tab3:
    st.subheader("📎 Combine Multiple Files")
    files = st.file_uploader("Upload multiple files", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
    add_source = st.checkbox("Add Source_File column", value=True)

    if files and st.button("🔗 Combine", type="primary"):
        combined = combine_excel_files(files, add_source_column=add_source)
        if combined is not None:
            st.session_state.combined_df = combined
            st.success(f"Combined: {combined.shape[0]} rows × {combined.shape[1]} columns")
            st.dataframe(combined.head(50), use_container_width=True)

            csv = combined.to_csv(index=False).encode("utf-8-sig")
            st.download_button("⬇️ Download Combined CSV", data=csv, file_name="combined.csv")


# =========================================================
# TAB 4: About
# =========================================================
with tab4:
    st.markdown("""
    ### Features
    - Unlock Excel protection
    - Edit data like Excel
    - **Add Attachment column** (JPG / PDF / Word)
    - Compare two tables
    - Combine multiple files
    """)
