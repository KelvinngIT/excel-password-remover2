import streamlit as st
import zipfile
import re
import tempfile
import os
from pathlib import Path
from io import BytesIO

# ==================== CONFIG ====================
# Demo users (replace with database later)
USERS = {
    "admin@example.com": "admin123",
    "user@company.com": "password123",
}

st.set_page_config(
    page_title="Excel Unlocker",
    page_icon="🔓",
    layout="centered"
)

# ==================== HELPER FUNCTIONS ====================
def remove_excel_protection(file_bytes: bytes, filename: str, remove_vba: bool = True) -> bytes:
    """
    Remove worksheet, workbook and (optionally) VBA protection.
    Returns the unlocked file as bytes.
    """
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)
        input_path = tmpdir / filename
        input_path.write_bytes(file_bytes)

        # Extract
        with zipfile.ZipFile(input_path, "r") as zf:
            zf.extractall(tmpdir)

        # 1. Remove worksheet protection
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

        # 2. Remove workbook protection
        workbook_xml = tmpdir / "xl" / "workbook.xml"
        if workbook_xml.exists():
            content = workbook_xml.read_text(encoding="utf-8")
            content = re.sub(r"<workbookProtection[^>]*?/>", "", content, flags=re.IGNORECASE)
            content = re.sub(r"<fileSharing[^>]*?/>", "", content, flags=re.IGNORECASE)
            workbook_xml.write_text(content, encoding="utf-8")

        # 3. Remove VBA protection (simple method)
        if remove_vba:
            vba_bin = tmpdir / "xl" / "vbaProject.bin"
            if vba_bin.exists():
                data = bytearray(vba_bin.read_bytes())
                data = data.replace(b"DPB", b"DPx")
                vba_bin.write_bytes(data)

        # Re-pack into memory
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
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
if "user_email" not in st.session_state:
    st.session_state.user_email = None
if "unlocked_bytes" not in st.session_state:
    st.session_state.unlocked_bytes = None
if "unlocked_name" not in st.session_state:
    st.session_state.unlocked_name = None


# ==================== LOGIN PAGE ====================
def show_login():
    st.title("🔓 Excel Unlocker")
    st.subheader("Please log in to continue")

    with st.form("login_form"):
        email = st.text_input("Email", placeholder="you@example.com")
        password = st.text_input("Password", type="password")
        submit = st.form_submit_button("Login", use_container_width=True, type="primary")

        if submit:
            email = email.strip().lower()
            if not email or not password:
                st.error("Please enter both email and password.")
            elif email in USERS and USERS[email] == password:
                st.session_state.logged_in = True
                st.session_state.user_email = email
                st.success("Login successful!")
                st.rerun()
            else:
                st.error("Invalid email or password")

    st.caption("Demo accounts:  admin@example.com / admin123   |   user@company.com / password123")


# ==================== MAIN APP ====================
def show_main_app():
    st.title("🔓 Excel Protection Remover")
    
    col1, col2 = st.columns([5, 1])
    with col1:
        st.write(f"Logged in as: **{st.session_state.user_email}**")
    with col2:
        if st.button("Logout", use_container_width=True):
            st.session_state.logged_in = False
            st.session_state.user_email = None
            st.session_state.unlocked_bytes = None
            st.session_state.unlocked_name = None
            st.rerun()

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

                    # Save in session state so download button survives reruns
                    st.session_state.unlocked_bytes = unlocked_bytes
                    st.session_state.unlocked_name = unlocked_name

                    st.success("✅ File unlocked successfully!")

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

    # Download button is OUTSIDE the unlock button so it doesn't disappear
    if st.session_state.unlocked_bytes is not None:
        st.download_button(
            label="⬇️ Download Unlocked File",
            data=st.session_state.unlocked_bytes,
            file_name=st.session_state.unlocked_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


# ==================== ROUTING ====================
if not st.session_state.logged_in:
    show_login()
else:
    show_main_app()
