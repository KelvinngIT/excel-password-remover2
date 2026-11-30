# ==================== UNLOCK + LOAD SECTION ====================
if uploaded_file is not None:
    st.info(f"Selected file: `{uploaded_file.name}` ({uploaded_file.size / 1024:.1f} KB)")

    if st.button("🚀 Unlock File", type="primary", use_container_width=True):
        with st.spinner("Unlocking and loading data..."):
            try:
                # 1. Unlock the file
                unlocked_bytes = remove_excel_protection(
                    file_bytes=uploaded_file.getvalue(),
                    filename=uploaded_file.name,
                    remove_vba=remove_vba,
                )

                original_name = Path(uploaded_file.name)
                unlocked_name = f"{original_name.stem}_unlocked{original_name.suffix}"

                st.session_state.unlocked_bytes = unlocked_bytes
                st.session_state.unlocked_name = unlocked_name

                # 2. Try to load into DataFrame
                try:
                    df = pd.read_excel(BytesIO(unlocked_bytes), engine="openpyxl")
                    st.session_state.df = df
                    st.success(f"✅ File unlocked and loaded successfully! Shape: {df.shape}")
                except Exception as e:
                    st.session_state.df = None
                    st.error(f"❌ Failed to load Excel into table: {e}")
                    st.info("Possible reasons: missing openpyxl, file is password-protected to open, or complex structure.")

            except Exception as e:
                st.error(f"Error while unlocking file: {e}")
                st.session_state.unlocked_bytes = None
                st.session_state.unlocked_name = None
                st.session_state.df = None

# Download unlocked file
if st.session_state.unlocked_bytes is not None:
    st.download_button(
        label="⬇️ Download Unlocked File",
        data=st.session_state.unlocked_bytes,
        file_name=st.session_state.unlocked_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

# ==================== EDITABLE TABLE ====================
st.divider()
st.subheader("📊 Excel-like Editable Table")

if st.session_state.df is not None:
    st.success(f"Table loaded: {st.session_state.df.shape[0]} rows × {st.session_state.df.shape[1]} columns")

    edited_df = st.data_editor(
        st.session_state.df,
        num_rows="dynamic",
        use_container_width=True,
        height=500,
        key="excel_editor"
    )
    st.session_state.df = edited_df

    # Download buttons for edited data
    col1, col2 = st.columns(2)
    with col1:
        csv = edited_df.to_csv(index=False).encode("utf-8")
        st.download_button("⬇️ Download as CSV", csv, "edited_data.csv", "text/csv", use_container_width=True)
    with col2:
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            edited_df.to_excel(writer, index=False)
        st.download_button(
            "⬇️ Download as Excel",
            output.getvalue(),
            "edited_unlocked.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
else:
    st.info("Upload a file and click **🚀 Unlock File** to see the editable table here.")
