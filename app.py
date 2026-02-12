import streamlit as st
import pandas as pd
import numpy as np
import io

# Set page to wide mode for better data viewing
st.set_page_config(page_title="Excel Difference Finder", layout="wide")

st.title("📂 Legacy .xls Difference Reporter")
st.write("Upload two .xls files. The app will remove all identical rows and show you **only** what has changed.")

# --- FILE UPLOADS ---
col1, col2 = st.columns(2)
with col1:
    old_file = st.file_uploader("Upload OLD .xls File", type=["xls"])
with col2:
    new_file = st.file_uploader("Upload NEW .xls File", type=["xls"])

# --- PROCESSING LOGIC ---
if old_file and new_file:
    if st.button("🔍 Generate Difference Report"):
        try:
            with st.spinner("Analyzing huge files... identifying mismatches..."):
                # Load legacy files
                xl_old = pd.ExcelFile(old_file, engine='xlrd')
                xl_new = pd.ExcelFile(new_file, engine='xlrd')
                
                # Output buffer for the .xlsx report
                output = io.BytesIO()
                
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    for sheet_name in xl_new.sheet_names:
                        # Load and clean data (strip whitespace and convert to string)
                        df_new = xl_new.parse(sheet_name).fillna('EMPTY').astype(str).apply(lambda x: x.str.strip())
                        
                        if sheet_name in xl_old.sheet_names:
                            df_old = xl_old.parse(sheet_name).fillna('EMPTY').astype(str).apply(lambda x: x.str.strip())

                            # Perform an outer merge to find unique rows
                            # This automatically pairs matching rows and flags the rest
                            diff_df = pd.merge(df_old, df_new, how='outer', indicator='Diff_Status')
                            
                            # KEEP ONLY: rows that are not in 'both' files
                            mismatches = diff_df[diff_df['Diff_Status'] != 'both'].copy()

                            # Provide human-readable status
                            mismatches['Diff_Status'] = mismatches['Diff_Status'].replace({
                                'left_only': '❌ Removed or Changed (From Old File)',
                                'right_only': '✅ New or Updated (In New File)'
                            })

                            # Write to sheet if differences exist
                            if not mismatches.empty:
                                mismatches.to_excel(writer, sheet_name=sheet_name, index=False)
                                st.info(f"Sheet '{sheet_name}': Found {len(mismatches)} differences.")
                            else:
                                # Write a placeholder if they are 100% identical
                                pd.DataFrame({"Status": ["All rows are identical"]}).to_excel(writer, sheet_name=sheet_name, index=False)
                        else:
                            # Entire sheet is new
                            df_new['Diff_Status'] = 'Entirely New Sheet'
                            df_new.to_excel(writer, sheet_name=sheet_name, index=False)
                            st.warning(f"Sheet '{sheet_name}' is brand new.")

                st.success("✅ Analysis Complete!")
                
                # Download Button
                st.download_button(
                    label="📥 Download Mismatches-Only Report",
                    data=output.getvalue(),
                    file_name="Differences_Only_Report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

        except Exception as e:
            st.error(f"Error during processing: {e}")
else:
    st.info("Please upload both .xls files to begin.")