import streamlit as st; import pandas as p
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from io import BytesIO

st.set_page_config(page_title = "Excel Automation Tool", page_icon = "📊", layout = "centered")
uploaded_file = st.file_uploader("Upload your excel file here:", type = ["xlsx"])
filename = st.text_input("Name your export file here:", value = "Multiple_Worksite_Report_Bls3020_2nd_QTR_2026.xlsx")

if st.button("Generate Excel File", type="primary"):
    if uploaded_file is None:        st.error("Please upload an Excel file first.")
    elif not filename.strip():       st.error("Please enter a filename.")
    else:
        try:
            with st.spinner("Processing your Excel file..."):
                data = p.read_excel(uploaded_file)
                data['LOCATION CODE'] = data['LOCATION CODE'].astype('Int64')
                lists = {
                    'ENG_WST_160|220': {160, 220},
                    'PW_230|232|233|234|235': {230, 232, 233, 234, 235},
                    'REC_250': {250},
                    'LIBR_240': {240},
                    'GENRL GOVT 100..150|180|260': {100, 110, 120, 130, 140, 150, 180, 260},
                    'JUSTICE_190': {190},
                    'FINAN_170': {170},
                    'ENVIR & HSNG_280|310': {280, 310},
                    'OTH_195|200|210|251|290|300|380': {195, 200, 210, 251, 290, 300, 380},
                    'RENT CTRL_350': {350},
                    'PRK MAINT_330': {330},
                    'E&T_270': {270},
                }
                WS = {
                    'MULTIPLE WORKSITE REPORT': data.copy(),
                    **{sheetname: data[data['LOCATION CODE'].isin(codes)].copy()
                        for sheetname, codes in lists.items()},
                    'PENSION_EXCLUDED': data[data['LOCATION CODE'].isna()].copy()
                }
                TOTALS = []
                for name, d in WS.items():
                    total = d.sum().to_frame().T
                    total[['LOCATION CODE','EMPLOYEE NUMBER','EMPLOYEE NAME']] = ''
                    TOTALS.append(total)
                    d = p.concat([d, total])
                    d = d.round(2)
                    d[d.columns[-3:]] = (d[d.columns[-3:]].astype('Int64'))
                    WS[name] = d
                TOTALS = p.concat(TOTALS, ignore_index=True)
                st.success("Processing completed!")
                st.subheader("Original and Individual Sheet Totals")
                st.dataframe(TOTALS.iloc[:, -4:])
                st.subheader("Combined Totals of All Newly Created Sheets")
                st.dataframe(TOTALS.iloc[1:, -4:].sum().to_frame().T)
                
                output = BytesIO()
                with p.ExcelWriter(output,engine='openpyxl') as writer:
                    for name, dat in WS.items():
                        dat.to_excel(writer, sheet_name = name[:31], index = False)
                        ws = writer.sheets[name[:31]]
                        for col in ws.columns:
                            letter = get_column_letter(col[0].column)
                            ws.column_dimensions[letter].width = min(max(len(str(c.value or '')) for c in col) + 5, 50)
                            for cell in col:    cell.alignment = Alignment(horizontal='right')
                export_name = filename.strip()
                if not export_name.lower().endswith('.xlsx'):    export_name += '.xlsx'
                st.download_button(
                    label = "Download is ready. CLICK HERE to download.",
                    data = output.getvalue(),
                    file_name = export_name,
                    mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type = "primary"
                )
        except Exception as e:        st.error(f"Something went wrong: {e}")
