import streamlit as st
import pandas as pd
import io
from datetime import datetime

st.set_page_config(page_title="Asset QC Merger", layout="wide")
st.title("Asset QC: Attribute Property Merger")

# 1. File Uploaders (Replaces hardcoded paths)
col1, col2 = st.columns(2)
with col1:
    eng_file = st.file_uploader("Upload Engineering File (AssetConfig_Deploy)", type=["xlsx"])
with col2:
    studio_file = st.file_uploader("Upload Studio File (Asset Attributes Properties)", type=["xlsx"])

# 2. Process once both files are uploaded
if eng_file and studio_file:
    try:
        with st.spinner("Processing and merging files..."):
            # Read Excel files
            prop_eng = pd.read_excel(eng_file, sheet_name='Attribute Property Mappings', engine='calamine')
            studio_prop = pd.read_excel(studio_file, engine='calamine')

            # Capture required columns before adding 'D_tag'
            required_columns = [col for col in studio_prop.columns if col != 'D_tag']

            # Create composite keys (convert to str to avoid errors if nulls exist)
            prop_eng['D_tag'] = (
                prop_eng['Asset Name'].astype(str) + 
                prop_eng['Attribute Type Name'].astype(str) + 
                prop_eng['Property Name'].astype(str)
            )
            studio_prop['D_tag'] = (
                studio_prop['Asset Name (Read-only)'].astype(str) + 
                studio_prop['Attribute Name (Read-only)'].astype(str) + 
                studio_prop['Property Name (Read-only)'].astype(str)
            )

            # Merge DataFrames
            merged_df = pd.merge(prop_eng, studio_prop, on='D_tag', how='inner', suffixes=('_eng', '_stu'))
            merged_df.rename(columns={'Action_eng': 'Action', 'Value_eng': 'Value', 'Unit_stu': 'Unit'}, inplace=True)

            # Round 'Value' to 6 decimal places (handles mixed text/numbers safely)
            numeric_vals = pd.to_numeric(merged_df['Value'], errors='coerce')
            merged_df['Value'] = numeric_vals.round(6).combine_first(merged_df['Value'])

            # Filter to final output columns
            final_df = merged_df[required_columns]
            # Remove rows where 'Value' is null
            final_df = final_df.dropna(subset=["Value"])

        st.success(f"Merged successfully! Total matching rows: **{len(final_df)}**")

        # 3. Preview Output
        st.subheader("Output Preview")
        st.dataframe(final_df.head(50), use_container_width=True)

        # 4. Generate Timestamped Excel in Memory for Download
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        out_filename = f"output_{timestamp}.xlsx"

        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            final_df.to_excel(writer, index=False)

        st.download_button(
            label=f"Download {out_filename}",
            data=buffer.getvalue(),
            file_name=out_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

    except Exception as e:
        st.error(f"An error occurred while processing the files: {e}")
