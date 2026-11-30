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

# ==================== PAGE CONFIG ====================
st.set_page_config(
    page_title="Excel Unlocker + Editor",
    page_icon="🔓",
    layout="wide"
)

# ==================== HELPER FUNCTIONS ====================
def is_valid_email(email: str) -> bool:
    return "@" in email and "." in email.split("@")[-1]


def generate_verification_code(length: int = 6) -> str:
    return "".join(random.choices(string.digits, k=length))


def remove_excel_protection(file_bytes: bytes, filename: str, remove_vba: bool = True) -> bytes:
    """Remove worksheet, workbook and (optionally) VBA protection."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)
        input_path = tmpdir / filename
        input_path.write_bytes(file_bytes)

        with zipfile.ZipFile(input_path, "r") as zf:
            zf.extractall(tmpdir)

        # 1. Worksheet protection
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

        # 2. Workbook protection
        workbook_xml = tmpdir / "xl" / "workbook.xml"
        if workbook_xml.exists():
            content = workbook_xml.read_text(encoding="utf-8")
            content = re.sub(r"<workbookProtection[^>]*?/>", "", content, flags=re.IGNORECASE)
            content = re.sub(r"<fileSharing[^>]*?/>", "", content, flags=re.IGNORECASE)
            workbook_xml.write_text(content, encoding="utf-8")

        # 3. VBA protection (simple method)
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
}
for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value


# ======================
# Sidebar - Login + Support
# ======================
st.sidebar.header("🔐 Login with Email")

if not st.session_state.logged_in:
    if not st.session_state.code_sent:
        with st.sidebar.form("email_form"):
            email = st.text_input("Email address", placeholder="you@example.com")
            send_btn = st.form_submit_button(
                "Send Verification Code", use_container_width=True, type="primary"
            )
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
                verify_btn = st.form_submit_button(
                    "Verify & Login", use_container_width=True, type="primary"
                )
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
                    st.success("Login successful!")
                    st.rerun()
                else:
                    st.sidebar.error("Incorrect verification code. Please try again.")
else:
    st.sidebar.success(f"Logged in as:\n**{st.session_state.user_email}**")
    if st.sidebar.button("Logout", use_container_width=True):
        st.session_state.logged_in = False
        st.session_state.user_email = None
        st.session_state.unlocked_bytes = None
        st.session_state.unlocked_name = None
        st.session_state.df = None
        st.session_state.code_sent = False
        st.session_state.verification_code = None
        st.session_state.pending_email = None
        st.rerun()

# Support the Writer
st.sidebar.markdown("---")
st.sidebar.subheader("💖 Support the Writer")
st.sidebar.markdown("If this tool helped you, consider buying me a coffee!")
st.sidebar.markdown(
    '''
    <a href="https://www.buymeacoffee.com/itmasterngw" target="_blank">
        <img src="https://cdn.buymeacoffee.com/buttons/v2/default-yellow.png"
             alt="Buy Me A Coffee"
             style="height: 60px !important; width: 217px !important;">
    </a>
    ''',
    unsafe_allow_html=True
)


# ======================
# Main App
# ======================
if not st.session_state.logged_in:
    st.title("🔓 Excel Unlocker + Editor")
    st.info("👈 Please login with your email in the sidebar to continue.")
    st.stop()

st.title("🔓 Excel Unlocker + Editor")
st.markdown(f"Welcome, **{st.session_state.user_email}**!")

st.divider()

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
)

remove_vba = st.checkbox("Also remove VBA project password", value=True)

if uploaded_file is not None:
    st.info(f"Selected file: `{uploaded_file.name}` ({uploaded_file.size / 1024:.1f} KB)")

    if st.button("🚀 Unlock File", type="primary", use_container_width=True):
        with st.spinner("Processing... please wait"):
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

                # === Load into editable table ===
                try:
                    df = pd.read_excel(BytesIO(unlocked_bytes), engine="openpyxl")
                    st.session_state.df = df
                    st.success("✅ File unlocked successfully and loaded into table!")
                except Exception as e:
                    st.session_state.df = None
                    st.success("✅ File unlocked successfully!")
                    st.warning(f"Could not load data into table: {e}")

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

# Download button lives outside so it survives page reruns
if st.session_state.unlocked_bytes is not None:
    st.download_button(
        label="⬇️ Download Unlocked File",
        data=st.session_state.unlocked_bytes,
        file_name=st.session_state.unlocked_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

# ==================== EDITABLE TABLE SECTION ====================
st.divider()
st.subheader("📊 Excel-like Editable Table")

if st.session_state.df is not None:
    st.success(f"Loaded: {st.session_state.df.shape[0]} rows × {st.session_state.df.shape[1]} columns")

    edited_df = st.data_editor(
        st.session_state.df,
        num_rows="dynamic",
        use_container_width=True,
        height=500,
        key="excel_editor"
    )

    # Keep edited data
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
