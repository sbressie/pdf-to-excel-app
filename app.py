import streamlit as st
import pdfplumber
import pandas as pd
import io

# Set page configuration
st.set_page_config(
    page_title="Data Compilation Toolkit",
    page_icon="🛠️",
    layout="wide"
)

st.title("🛠️ Document & Spreadsheet Toolkit")
st.write("Extract tables from PDFs or compile multiple Excel files into a single workbook without missing data.")

# Create top-level navigation tabs
app_mode_pdf, app_mode_excel = st.tabs(["📄 PDF Table Extractor", "📊 Excel Workbook Compiler"])

# ==========================================
# TAB 1: PDF TABLE EXTRACTOR (FIXED LOOP)
# ==========================================
with app_mode_pdf:
    st.header("Landscape PDF to Excel Converter")
    st.write("Upload a PDF file, extract tables, and preview them before exporting.")
    
    uploaded_pdf = st.file_uploader("Choose a PDF file", type=["pdf"], key="pdf_uploader")
    
    if uploaded_pdf is not None:
        st.success("PDF file uploaded successfully!")
        
        if st.button("Extract & Generate Excel", type="primary", key="pdf_btn"):
            with st.spinner("Parsing PDF layout..."):
                try:
                    all_tables = {}
                    table_counter = 1  # Global counter across all pages
                    
                    with pdfplumber.open(uploaded_pdf) as pdf:
                        for page_num, page in enumerate(pdf.pages, start=1):
                            extracted_tables = page.extract_tables()
                            if not extracted_tables:
                                continue
                                
                            for table in extracted_tables:
                                df = pd.DataFrame(table)
                                if df.empty:
                                    continue
                                    
                                # Clean headers if the table has rows
                                if len(df) > 1:
                                    df.columns = df.iloc[0]
                                    df = df[1:].reset_index(drop=True)
                                
                                # CRITICAL FIX: Ensure sheet name includes the unique global table counter
                                sheet_name = f"Pg{page_num}_Tbl{table_counter}"[:31]
                                all_tables[sheet_name] = df
                                table_counter += 1  # Increment on every single table found

                    if all_tables:
                        st.markdown(f"### 🖥️ Excel Sheet Browser Loader ({len(all_tables)} Tables Detected)")
                        preview_tabs = st.tabs([f"📊 {name}" for name in all_tables.keys()])
                        for tab, (sheet_name, df) in zip(preview_tabs, all_tables.items()):
                            with tab:
                                st.dataframe(df, use_container_width=True, hide_index=True)
                        
                        # Generate Excel in-memory (making sure ALL items in all_tables dict write out)
                        output = io.BytesIO()
                        with pd.ExcelWriter(output, engine='openpyxl') as writer:
                            for sheet_name, df in all_tables.items():
                                df.to_excel(writer, sheet_name=sheet_name, index=False)
                        
                        st.markdown("---")
                        st.download_button(
                            label="📥 Download All Extracted Tables (.xlsx)",
                            data=output.getvalue(),
                            file_name="all_extracted_tables.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    else:
                        st.warning("No structured tables were detected in this PDF.")
                except Exception as e:
                    st.error(f"An error occurred: {e}")

# ==========================================
# TAB 2: EXCEL WORKBOOK COMPILER (FIXED COLLISION)
# ==========================================
with app_mode_excel:
    st.header("Excel Workbook Compiler")
    st.write("Upload multiple Excel files. All individual tabs from those files will be compiled into a single master workbook.")
    
    # Allow multiple file uploads
    uploaded_excels = st.file_uploader(
        "Select Excel files to compile", 
        type=["xlsx"], 
        accept_multiple_files=True, 
        key="excel_uploader"
    )
    
    if uploaded_excels:
        st.info(f"Loaded {len(uploaded_excels)} files for compilation.")
        
        if st.button("Compile Workbooks", type="primary", key="excel_btn"):
            with st.spinner("Compiling sheets into a single master file..."):
                try:
                    compiled_sheets = {}
                    global_sheet_idx = 1 # Global counter to completely eliminate naming overlaps
                    
                    for uploaded_excel in uploaded_excels:
                        # Clean file name up slightly
                        base_name = uploaded_excel.name.replace(".xlsx", "")
                        
                        # Read all sheets inside this specific workbook
                        excel_file = pd.ExcelFile(uploaded_excel)
                        
                        for sheet_name in excel_file.sheet_names:
                            # Parse data out to a DataFrame
                            df = pd.read_excel(uploaded_excel, sheet_name=sheet_name)
                            
                            # CRITICAL FIX: Safe naming format. 
                            # Combines index number + chopped filename + original tab name up to 31 chars
                            prefix = f"{global_sheet_idx}_"
                            allowed_chars = 31 - len(prefix)
                            shortened_name = f"{base_name[:10]}_{sheet_name[:10]}"[:allowed_chars]
                            
                            unique_sheet_name = f"{prefix}{shortened_name}"
                            compiled_sheets[unique_sheet_name] = df
                            global_sheet_idx += 1
                    
                    if compiled_sheets:
                        st.success(f"🎉 Successfully compiled ALL **{len(compiled_sheets)}** sheets!")
                        
                        # Preview compiled data in browser
                        st.markdown("### 🖥️ Master Workbook Preview")
                        comp_tabs = st.tabs([f"📁 {name}" for name in compiled_sheets.keys()])
                        for tab, (sheet_name, df) in zip(comp_tabs, compiled_sheets.items()):
                            with tab:
                                st.dataframe(df, use_container_width=True, hide_index=True)
                                st.caption(f"Rows: {df.shape[0]} | Columns: {df.shape[1]}")
                        
                        # Build the compiled master Excel workbook in-memory
                        master_output = io.BytesIO()
                        with pd.ExcelWriter(master_output, engine='openpyxl') as writer:
                            for sheet_name, df in compiled_sheets.items():
                                df.to_excel(writer, sheet_name=sheet_name, index=False)
                        
                        st.markdown("---")
                        st.download_button(
                            label="📥 Download Master Compiled Workbook (.xlsx)",
                            data=master_output.getvalue(),
                            file_name="master_compiled_workbook.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    else:
                        st.warning("Could not read any valid sheets from the provided files.")
                        
                except Exception as e:
                    st.error(f"An error occurred during compilation: {e}")import streamlit as st
import pdfplumber
import pandas as pd
import io

# Set page configuration
st.set_page_config(
    page_title="Data Compilation Toolkit",
    page_icon="🛠️",
    layout="wide"
)

st.title("🛠️ Document & Spreadsheet Toolkit")
st.write("Extract tables from PDFs or compile multiple Excel files into a single workbook.")

# Create top-level navigation tabs
app_mode_pdf, app_mode_excel = st.tabs(["📄 PDF Table Extractor", "📊 Excel Workbook Compiler"])

# ==========================================
# TAB 1: PDF TABLE EXTRACTOR
# ==========================================
with app_mode_pdf:
    st.header("Landscape PDF to Excel Converter")
    st.write("Upload a PDF file, extract tables, and preview them before exporting.")
    
    uploaded_pdf = st.file_uploader("Choose a PDF file", type=["pdf"], key="pdf_uploader")
    
    if uploaded_pdf is not None:
        st.success("PDF file uploaded successfully!")
        
        if st.button("Extract & Generate Excel", type="primary", key="pdf_btn"):
            with st.spinner("Parsing PDF layout..."):
                try:
                    all_tables = {}
                    table_counter = 1
                    
                    with pdfplumber.open(uploaded_pdf) as pdf:
                        for page_num, page in enumerate(pdf.pages, start=1):
                            extracted_tables = page.extract_tables()
                            if not extracted_tables:
                                continue
                                
                            for table in extracted_tables:
                                df = pd.DataFrame(table)
                                if not df.empty and len(df) > 1:
                                    df.columns = df.iloc[0]
                                    df = df[1:].reset_index(drop=True)
                                
                                sheet_name = f"Page_{page_num}_Table_{table_counter}"[:31]
                                all_tables[sheet_name] = df
                                table_counter += 1

                    if all_tables:
                        st.markdown("### 🖥️ Excel Sheet Browser Loader (Live Preview)")
                        preview_tabs = st.tabs([f"📊 {name}" for name in all_tables.keys()])
                        for tab, (sheet_name, df) in zip(preview_tabs, all_tables.items()):
                            with tab:
                                st.dataframe(df, use_container_width=True, hide_index=True)
                        
                        # Generate Excel in-memory
                        output = io.BytesIO()
                        with pd.ExcelWriter(output, engine='openpyxl') as writer:
                            for sheet_name, df in all_tables.items():
                                df.to_excel(writer, sheet_name=sheet_name, index=False)
                        
                        st.markdown("---")
                        st.download_button(
                            label="📥 Download Generated Excel (.xlsx)",
                            data=output.getvalue(),
                            file_name="extracted_tables.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    else:
                        st.warning("No structured tables were detected in this PDF.")
                except Exception as e:
                    st.error(f"An error occurred: {e}")

# ==========================================
# TAB 2: EXCEL WORKBOOK COMPILER
# ==========================================
with app_mode_excel:
    st.header("Excel Workbook Compiler")
    st.write("Upload multiple Excel files. All individual tabs from those files will be compiled into a single master workbook.")
    
    # Allow multiple file uploads
    uploaded_excels = st.file_uploader(
        "Select Excel files to compile", 
        type=["xlsx"], 
        accept_multiple_files=True, 
        key="excel_uploader"
    )
    
    if uploaded_excels:
        st.info(f"Loaded {len(uploaded_excels)} files for compilation.")
        
        if st.button("Compile Workbooks", type="primary", key="excel_btn"):
            with st.spinner("Compiling sheets into a single master file..."):
                try:
                    compiled_sheets = {}
                    
                    for uploaded_excel in uploaded_excels:
                        # Extract the base file name to prevent tab name collisions
                        base_name = uploaded_excel.name.replace(".xlsx", "")[:15]
                        
                        # Read all sheets inside this specific workbook
                        excel_file = pd.ExcelFile(uploaded_excel)
                        
                        for sheet_name in excel_file.sheet_names:
                            # Parse data out to a DataFrame
                            df = pd.read_excel(uploaded_excel, sheet_name=sheet_name)
                            
                            # Create a unique sheet name for the master workbook
                            unique_sheet_name = f"{base_name}_{sheet_name}"[:31]
                            compiled_sheets[unique_sheet_name] = df
                    
                    if compiled_sheets:
                        st.success(f"🎉 Successfully compiled **{len(compiled_sheets)}** sheets!")
                        
                        # Preview compiled data in browser
                        st.markdown("### 🖥️ Master Workbook Preview")
                        comp_tabs = st.tabs([f"📁 {name}" for name in compiled_sheets.keys()])
                        for tab, (sheet_name, df) in zip(comp_tabs, compiled_sheets.items()):
                            with tab:
                                st.dataframe(df, use_container_width=True, hide_index=True)
                                st.caption(f"Rows: {df.shape[0]} | Columns: {df.shape[1]}")
                        
                        # Build the compiled master Excel workbook in-memory
                        master_output = io.BytesIO()
                        with pd.ExcelWriter(master_output, engine='openpyxl') as writer:
                            for sheet_name, df in compiled_sheets.items():
                                df.to_excel(writer, sheet_name=sheet_name, index=False)
                        
                        st.markdown("---")
                        st.download_button(
                            label="📥 Download Master Compiled Workbook (.xlsx)",
                            data=master_output.getvalue(),
                            file_name="master_compiled_workbook.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    else:
                        st.warning("Could not read any valid sheets from the provided files.")
                        
                except Exception as e:
                    st.error(f"An error occurred during compilation: {e}")
