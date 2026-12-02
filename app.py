# =========================================================
# TAB 1: Unlock & Edit  (Updated with Image/PDF Attachment)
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

        # ========== NEW FEATURE: Add Image / PDF Column ==========
        st.markdown("### 📎 Add Image or PDF Attachment Column")

        attachment_file = st.file_uploader(
            "Upload an Image or PDF to add as a new column",
            type=["png", "jpg", "jpeg", "gif", "pdf"],
            key="attachment_uploader"
        )

        if attachment_file is not None:
            if st.button("➕ Add Attachment Column", type="secondary"):
                # Create a new column called "Attachment"
                filename = attachment_file.name
                st.session_state.df["Attachment"] = filename

                # Store the actual file in session state (optional)
                st.session_state.attachment_file = attachment_file.getvalue()
                st.session_state.attachment_name = filename

                st.success(f"✅ Column **Attachment** added with value: `{filename}`")
                st.rerun()

        # ========================================================

        edited_df = st.data_editor(
            st.session_state.df,
            num_rows="dynamic",
            use_container_width=True,
            height=500,
            key="excel_editor"
        )
        st.session_state.df = edited_df

        col1, col2, col3 = st.columns(3)

        with col1:
            csv = edited_df.to_csv(index=False).encode("utf-8")
            st.download_button(
                "⬇️ Download as CSV",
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
                "⬇️ Download as Excel",
                data=output.getvalue(),
                file_name="edited_unlocked.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        with col3:
            # Download the attached file if exists
            if "attachment_file" in st.session_state and st.session_state.attachment_file is not None:
                st.download_button(
                    "⬇️ Download Attachment",
                    data=st.session_state.attachment_file,
                    file_name=st.session_state.attachment_name,
                    use_container_width=True
                )

    else:
        st.info("Upload a file and click **🚀 Unlock File** to see the editable table here.")
