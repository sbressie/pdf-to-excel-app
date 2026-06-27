import streamlit as st
import pdfplumber
import pandas as pd
import io

# Set page configuration
st.set_page_config(
    page_title="PDF Table Extractor",
    page_icon="📄",
    layout="wide"
)

st.title("📄 Landscape PDF to Excel Converter")
st.write("Upload a PDF file to extract landscape or portrait tables into clean Excel sheets.")

# File Uploader Widget
uploaded_file = st.file_uploader("Choose a PDF file", type=["pdf"])

if uploaded_file is not None:
    st.success("File uploaded successfully!")
    
    # Process file button
    if st.button("Extract Tables", type="primary"):
        with st.spinner("Parsing PDF layout... Please wait."):
            try:
                # Store dataframes for each table found
                all_tables = {}
                table_counter = 1
                
                # Open the uploaded PDF stream directly from memory
                with pdfplumber.open(uploaded_file) as pdf:
                    for page_num, page in enumerate(pdf.pages, start=1):
                        
                        # pdfplumber automatically respects page dimensions/rotation
                        extracted_tables = page.extract_tables()
                        
                        if not extracted_tables:
                            continue
                            
                        for table in extracted_tables:
                            # Convert raw list of lists to a Pandas DataFrame
                            df = pd.DataFrame(table)
                            
                            # Clean up formatting: use first row as header if available
                            if not df.empty and len(df) > 1:
                                df.columns = df.iloc[0]
                                df = df[1:].reset_index(drop=True)
                            
                            # Create a unique worksheet name (Max 31 chars for Excel)
                            sheet_name = f"Page_{page_num}_Table_{table_counter}"[:31]
                            all_tables[sheet_name] = df
                            table_counter += 1

                if all_tables:
                    st.write(f"🎉 Successfully extracted **{len(all_tables)}** table(s)!")
                    
                    # Preview the data in tabs
                    tabs = st.tabs(list(all_tables.keys()))
                    for tab, (sheet_name, df) in zip(tabs, all_tables.items()):
                        with tab:
                            st.dataframe(df, use_container_width=True)
                    
                    # Write DataFrames to an in-memory Excel file
                    output = io.BytesIO()
                    with pd.ExcelWriter(output, engine='openpyxl') as writer:
                        for sheet_name, df in all_tables.items():
                            df.to_excel(writer, sheet_name=sheet_name, index=False)
                    
                    # Secure data pointer back to the start
                    excel_data = output.getvalue()
                    
                    # Provide a Download Button
                    st.download_button(
                        label="📥 Download Excel File",
                        data=excel_data,
                        file_name="extracted_tables.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                else:
                    st.warning("No structured tables were detected in this PDF.")
                    
            except Exception as e:
                st.error(f"An error occurred during extraction: {e}")