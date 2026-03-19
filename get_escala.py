import csv
import pandas as pd
from tkinter import Tk, filedialog
from rich.console import Console
from rich.table import Table
from rich.panel import Panel
import os
from datetime import datetime

console = Console()

def get_first_last(name):
    parts = name.split()
    if not parts:
        return ""
    if len(parts) == 1:
        return parts[0]
    return f"{parts[0]} {parts[-1]}"

def process_escala(file_path):
    enfermeiros = []
    tecnicos = []
    
    current_list = enfermeiros
    last_num = -1
    
    with open(file_path, mode='r', encoding='latin-1') as f:
        reader = csv.reader(f)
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

def select_file():
    root = Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    file_path = filedialog.askopenfilename(
        title="Selecione o arquivo CSV da Escala",
        filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
    )
    root.destroy()
    return file_path

if __name__ == "__main__":
    csv_file = select_file()
    
    if not csv_file:
        console.print("[red]Nenhum arquivo selecionado. Encerrando.[/red]")
        exit()

    enfermeiros, tecnicos = process_escala(csv_file)
    
    # Console report table
    table = Table(title=f"Escala Di\u00e1ria - {os.path.basename(csv_file)}")
    table.add_column("Dia", justify="center", style="cyan")
    table.add_column("Enfermeiros", style="green")
    table.add_column("T\u00e9cnicos e Auxiliares", style="magenta")

    days_headers = [f"Dia {i+1}" for i in range(31)]
    all_rows = []
    
    # Calculate daily workers
    daily_enf = []
    
    separator_row = ["Enfermeiros"] + [""] * 31
    separator_idx_enf = len(all_rows)
    all_rows.append(separator_row)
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

    separator_row = ["T\u00e9cnicos e Auxiliares"] + [""] * 31
    separator_idx = len(all_rows)
    all_rows.append(separator_row)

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

    for d in range(31):
        if daily_enf[d] or daily_tec[d]:
            table.add_row(str(d+1), ", ".join(daily_enf[d]), ", ".join(daily_tec[d]))
    console.print(table)

    # Unique Filename with Timestamp
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = f"Escala_Processada_{timestamp}.xlsx"
    
    header = ["Categoria / Dia"] + days_headers
    df = pd.DataFrame(all_rows, columns=header)

    try:
        writer = pd.ExcelWriter(output_file, engine='xlsxwriter')
        df.to_excel(writer, index=False, sheet_name='Escala')
        
        workbook  = writer.book
        worksheet = writer.sheets['Escala']

        # Formats
        header_format = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#D7E4BC', 'align': 'center'})
        cell_format = workbook.add_format({'border': 1})
        category_col_format = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#F2F2F2'})
        separator_format = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#4F81BD', 'font_color': 'white', 'align': 'center'})

        # Write headers and calculate initial widths
        col_widths = [len(h) for h in header]

        for col_num, value in enumerate(header):
            worksheet.write(0, col_num, value, header_format)

        # Apply borders, data, and calculate max widths for auto-sizing
        for r_idx, row_data in enumerate(all_rows):
            for c_idx, cell_value in enumerate(row_data):
                fmt = cell_format
                if r_idx == separator_idx or r_idx == separator_idx_enf:
                    fmt = separator_format
                elif c_idx == 0:
                    fmt = category_col_format
                
                worksheet.write(r_idx + 1, c_idx, cell_value, fmt)
                
                # Update max width for this column
                val_len = len(str(cell_value))
                if val_len > col_widths[c_idx]:
                    col_widths[c_idx] = val_len

        # Apply Auto-Width (with a small buffer)
        for i, width in enumerate(col_widths):
            worksheet.set_column(i, i, width + 2)

        writer.close()
        console.print(Panel(f"[bold green]Sucesso![/bold green]\nPlanilha gerada: [yellow]{output_file}[/yellow]", expand=False))
    except Exception as e:
        console.print(f"[red]Erro ao gerar planilha: {e}[/red]")
