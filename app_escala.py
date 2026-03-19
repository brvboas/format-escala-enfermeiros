import streamlit as st
import pandas as pd
import csv
import io
from datetime import datetime

# Set page config
st.set_page_config(page_title="Processador de Escala", page_icon="\U0001f4cb", layout="wide")

def get_first_last(name):
    parts = name.split()
    if not parts:
        return ""
    if len(parts) == 1:
        return parts[0]
    return f"{parts[0]} {parts[-1]}"

def process_escala_stream(file_stream):
    content = file_stream.getvalue().decode('latin-1').splitlines()
    reader = csv.reader(content)
    
    enfermeiros = []
    tecnicos = []
    
    current_list = enfermeiros
    last_num = -1
    
    for row in reader:
        if not row:
            continue
        
        first_col = row[0].strip()
        
        if first_col.isdigit():
            num = int(first_col)
            if len(row) > 1 and row[1].strip() == '2':
                continue
            if num <= last_num:
                current_list = tecnicos
            last_num = num
            
            name_raw = row[3].strip()
            if not name_raw and len(row) > 2:
                name_raw = row[2].strip()
            if not name_raw or name_raw.lower() == "vaga":
                continue
            
            name_display = get_first_last(name_raw)
            days_raw = row[10:10+31]
            if len(days_raw) < 31:
                days_raw.extend([''] * (31 - len(days_raw)))
            
            current_list.append({
                'name': name_display,
                'days': days_raw
            })

    return enfermeiros, tecnicos

def generate_excel_bytes(all_rows, header, separator_indices):
    output = io.BytesIO()
    df = pd.DataFrame(all_rows, columns=header)
    
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Escala')
        
        workbook  = writer.book
        worksheet = writer.sheets['Escala']

        # Formats
        header_format = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#D7E4BC', 'align': 'center'})
        cell_format = workbook.add_format({'border': 1})
        category_col_format = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#F2F2F2'})
        separator_format = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#4F81BD', 'font_color': 'white', 'align': 'center'})

        col_widths = [len(h) for h in header]
        for col_num, value in enumerate(header):
            worksheet.write(0, col_num, value, header_format)

        for r_idx, row_data in enumerate(all_rows):
            for c_idx, cell_value in enumerate(row_data):
                fmt = cell_format
                if r_idx in separator_indices:
                    fmt = separator_format
                elif c_idx == 0:
                    fmt = category_col_format
                
                worksheet.write(r_idx + 1, c_idx, cell_value, fmt)
                
                val_len = len(str(cell_value))
                if val_len > col_widths[c_idx]:
                    col_widths[c_idx] = val_len

        for i, width in enumerate(col_widths):
            worksheet.set_column(i, i, width + 2)
            
    return output.getvalue()

# --- UI Layout ---
st.title("\U0001f4cb Processador de Escala Mensal")
st.markdown("Fa\u00e7a o upload do arquivo CSV da escala para gerar a planilha formatada.")

uploaded_file = st.file_uploader("Escolha o arquivo CSV", type=['csv'])

if uploaded_file is not None:
    try:
        enfermeiros, tecnicos = process_escala_stream(uploaded_file)
        
        days_headers = [f"Dia {i+1}" for i in range(31)]
        all_rows = []
        separator_indices = []
        
        # 1. Enfermeiros Section
        separator_indices.append(len(all_rows))
        all_rows.append(["Enfermeiros"] + [""] * 31)
        
        daily_enf = []
        max_enf_day = 0
        for d in range(31):
            working = [e['name'] for e in enfermeiros if e['days'][d].strip() != 'F']
            daily_enf.append(working)
            max_enf_day = max(max_enf_day, len(working))
        
        max_enf_day = max(1, max_enf_day)
        for i in range(max_enf_day):
            row = [f"Enfermeiro {i+1}"]
            for d in range(31):
                row.append(daily_enf[d][i] if i < len(daily_enf[d]) else "")
            all_rows.append(row)

        # 2. Tecnicos Section
        separator_indices.append(len(all_rows))
        all_rows.append(["T\u00e9cnicos e Auxiliares"] + [""] * 31)

        daily_tec = []
        max_tec_day = 0
        for d in range(31):
            working = [t['name'] for t in tecnicos if t['days'][d].strip() != 'F']
            daily_tec.append(working)
            max_tec_day = max(max_tec_day, len(working))

        for i in range(max_tec_day):
            row = [f"T\u00e9cnico {i+1}"]
            for d in range(31):
                row.append(daily_tec[d][i] if i < len(daily_tec[d]) else "")
            all_rows.append(row)

        header = ["Categoria / Dia"] + days_headers
        
        # --- Online View ---
        st.subheader("Visualiza\u00e7\u00e3o da Escala")
        display_df = pd.DataFrame(all_rows, columns=header)
        st.dataframe(display_df, use_container_width=True)

        # --- Download Button ---
        excel_data = generate_excel_bytes(all_rows, header, separator_indices)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        st.download_button(
            label="\U0001f4e5 Baixar Planilha Formatada (Excel)",
            data=excel_data,
            file_name=f"Escala_Processada_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.success("Escala processada com sucesso!")

    except Exception as e:
        st.error(f"Erro ao processar arquivo: {e}")
else:
    st.info("Aguardando upload de arquivo...")
