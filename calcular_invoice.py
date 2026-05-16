import datetime
import json
import pathlib
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Alignment, Font

def format_timedelta(td):
    total_seconds = int(td.total_seconds())
    hours = total_seconds // 3600
    minutes = (total_seconds % 3600) // 60
    seconds = total_seconds % 60
    return f"{hours:02d}:{minutes:02d}:{seconds:02d}"

def parse_fonte2_datetime(dt_val):
    if isinstance(dt_val, datetime.datetime):
        return dt_val
    if isinstance(dt_val, str):
        # Expected format: '05/01/2026 - 08:12:36'
        try:
            return datetime.datetime.strptime(dt_val, "%d/%m/%Y - %H:%M:%S")
        except ValueError:
            return None
    return None

def load_config():
    config_path = "config.json"
    default_config = {"valor_hora_padrao": 88.89}
    if pathlib.Path(config_path).exists():
        try:
            with open(config_path, "r") as f:
                return json.load(f)
        except Exception as e:
            print(f"Aviso: Erro ao ler config.json ({e}). Usando valores fixos.")
    return default_config

def validate_headers(ws, expected_headers, filename):
    actual_headers = [cell.value for cell in ws[1]]
    # Check if all expected headers are present (at least in their respective positions)
    # We'll check the first N columns
    errors = []
    for i, expected in enumerate(expected_headers):
        if i < len(actual_headers):
            if actual_headers[i] != expected:
                errors.append(f"Coluna {i+1} em '{filename}' deve ser '{expected}', mas foi encontrado '{actual_headers[i]}'.")
        else:
            errors.append(f"Coluna {i+1} ('{expected}') não encontrada em '{filename}'.")
    return errors

def run():
    # Load configuration
    config = load_config()
    valor_hora_padrao = config.get("valor_hora_padrao", 88.89)
    mes_atual = (datetime.datetime.today().replace(day=1) - datetime.timedelta(days=1)).strftime("%Y%m")

    # 1. User Inputs
    print("\n--- Processador de Timesheet (Calcular Invoice) ---")
    
    month_input = input(f"Informe o mês para processamento (YYYYMM) [Padrão: {mes_atual}]: ").strip()
    if not month_input:
        month_input = mes_atual
    
    if len(month_input) != 6:
        print("Erro: Mês inválido. Use o formato YYYYMM (ex: 202601).")
        return

    valor_hora_str = input(f"Informe o valor da hora (ex: 50.00) [Padrão: {valor_hora_padrao}]: ").strip()
    if not valor_hora_str:
        valor_hora = valor_hora_padrao
    else:
        try:
            valor_hora = float(valor_hora_str.replace(',', '.'))
        except ValueError:
            print("Erro: Valor da hora inválido.")
            return

    # 2. Directory Structure
    base_dir = f"timesheet/{month_input}"
    fontes_dir = f"{base_dir}/fontes"
    resultado_dir = f"{base_dir}/resultado"

    pathlib.Path(fontes_dir).mkdir(parents=True, exist_ok=True)
    pathlib.Path(resultado_dir).mkdir(parents=True, exist_ok=True)

    fonte1_path = f"{fontes_dir}/fonte_1.xlsx"
    fonte2_path = f"{fontes_dir}/fonte_2.xlsx"
    resultado_path = f"{resultado_dir}/resultado.xlsx"

    if not pathlib.Path(fonte1_path).exists() or not pathlib.Path(fonte2_path).exists():
        print(f"\n--- Configuração Inicial ---")
        print(f"Os diretórios para o mês {month_input} foram verificados e ou criados.")
        print(f"Por favor, coloque os arquivos 'fonte_1.xlsx' e 'fonte_2.xlsx' em:")
        print(f" -> {fontes_dir}/")
        input("\nPressione Enter após colocar os arquivos para continuar...")
        
        # Check again
        if not pathlib.Path(fonte1_path).exists() or not pathlib.Path(fonte2_path).exists():
            print(f"Erro: Arquivos ainda não encontrados em {fontes_dir}. O processamento foi cancelado.")
            return

    # 3. Load Source Files
    print(f"\nLendo arquivos...")
    try:
        wb1 = load_workbook(fonte1_path, data_only=True)
        ws1 = wb1.active

        wb2 = load_workbook(fonte2_path, data_only=True)
        ws2 = wb2.active
    except Exception as e:
        print(f"Erro ao abrir os arquivos Excel: {e}")
        return

    # Validation
    expected_f1 = ['Data', 'Hora de Início', 'Hora de Término', 'Duração', 'Duração Real', 'Projeto', 'Descrição']
    expected_f2 = ['Id_Tarefa', 'Entrada', 'Descrição', 'Data_Inicio', 'Data_Fim', 'Tempo']
    
    errors = []
    errors.extend(validate_headers(ws1, expected_f1, "fonte_1.xlsx"))
    errors.extend(validate_headers(ws2, expected_f2, "fonte_2.xlsx"))
    
    if errors:
        print("\n--- ERROS DE VALIDAÇÃO ---")
        for err in errors:
            print(f"- {err}")
        print("\nO processamento foi interrompido devido a erros no formato dos arquivos.")
        return

    print(f"Processando dados para o mês {month_input}...")
    # 4. Prepare Result Workbook
    wb_res = Workbook()
    ws_res = wb_res.active
    ws_res.title = "Resultado"

    # Header mapping: A, B, C, E, F, G (of fonte_1)
    # A=Data, B=Início, C=Término, E=Duração Real, F=Projeto, G=Descrição (activities)
    res_header = ['Data', 'Hora de Início', 'Hora de Término', 'Duração Real', 'Projeto', 'Descrição']
    ws_res.append(res_header)

    # Format header as bold
    bold_font = Font(bold=True)
    for cell in ws_res[1]:
        cell.font = bold_font

    total_duration = datetime.timedelta()

    # Iterate through fonte_1
    for row1 in ws1.iter_rows(min_row=2, values_only=True):
        if not row1 or row1[0] is None: 
            continue

        f1_data = row1[0] 
        f1_inicio = row1[1]
        f1_termino = row1[2]
        f1_duracao_real = row1[4]
        f1_projeto = row1[5]

        # Handle date conversion
        if isinstance(f1_data, str):
            try:
                f1_date_obj = datetime.datetime.strptime(f1_data, "%d/%m/%Y").date()
            except ValueError:
                f1_date_obj = None
        elif isinstance(f1_data, datetime.datetime):
            f1_date_obj = f1_data.date()
        else:
            f1_date_obj = f1_data

        if not f1_date_obj:
            continue

        # Helper to combine date and time
        def combine_dt(d, t):

            if isinstance(t, datetime.time):
                return datetime.datetime.combine(d, t)
            if isinstance(t, datetime.datetime):
                return t
            if isinstance(t, str):
                for fmt in ("%H:%M", "%H:%M:%S"):
                    try:
                        t_obj = datetime.datetime.strptime(t, fmt).time()
                        return datetime.datetime.combine(d, t_obj)
                    except ValueError:
                        continue
            return None

        dt_start = combine_dt(f1_date_obj, f1_inicio)
        dt_end = combine_dt(f1_date_obj, f1_termino)

        if not dt_start or not dt_end:
            continue

        # Match activities in fonte_2
        atividades = []
        for row2 in ws2.iter_rows(min_row=2, values_only=True):
            if not row2 or row2[2] is None:
                continue
            
            f2_desc = row2[2]
            f2_data_inicio_val = row2[3]
            
            f2_dt_start = parse_fonte2_datetime(f2_data_inicio_val)
            
            if f2_dt_start:
                if dt_start <= f2_dt_start <= dt_end:
                    atividades.append(f"* {f2_desc}")

        desc_final = "\n".join(atividades)
        
        # Write row
        ws_res.append([f1_date_obj, f1_inicio, f1_termino, f1_duracao_real, f1_projeto, desc_final])
        
        curr_row = ws_res.max_row
        # Format Date column (A) as dd/mm/yyyy
        ws_res.cell(row=curr_row, column=1).number_format = 'dd/mm/yyyy'
        
        # Apply text wrap to the description cell
        ws_res.cell(row=curr_row, column=6).alignment = Alignment(wrapText=True, vertical='top')

        # Accumulate duration
        if isinstance(f1_duracao_real, datetime.timedelta):
            total_duration += f1_duracao_real

    # 5. Summary section
    ws_res.append([])
    
    total_hours_decimal = total_duration.total_seconds() / 3600
    valor_total = total_hours_decimal * valor_hora

    # Label cells (Column C) and Value cells (Column D)
    # Row: Horas Trabalhadas
    ws_res.append(["", "", "Horas Trabalhadas", total_duration.total_seconds() / 86400])
    row_idx = ws_res.max_row
    ws_res.cell(row=row_idx, column=3).font = bold_font
    ws_res.cell(row=row_idx, column=4).number_format = '[hh]:mm:ss'

    # Row: Valor Hora
    ws_res.append(["", "", "Valor Hora", valor_hora])
    row_idx = ws_res.max_row
    ws_res.cell(row=row_idx, column=3).font = bold_font
    ws_res.cell(row=row_idx, column=4).number_format = '"R$ " #,##0.00'

    # Row: Valor Total
    ws_res.append(["", "", "Valor Total", valor_total])
    row_idx = ws_res.max_row
    ws_res.cell(row=row_idx, column=3).font = bold_font
    ws_res.cell(row=row_idx, column=4).number_format = '"R$ " #,##0.00'

    # 6. Adjust column widths
    for col in ws_res.columns:
        max_length = 0
        column_letter = col[0].column_letter
        
        for cell in col:
            if cell.value:
                # Handle potential multiline values (like in the Description column)
                val_str = str(cell.value)
                lines = val_str.split('\n')
                current_max = max(len(line) for line in lines)
                if current_max > max_length:
                    max_length = current_max
        
        # Set a sensible width with a small buffer
        # Description column (F/6) can get very wide, so we might want to cap it
        # but the request was to adjust to the largest value.
        adjusted_width = min(max_length + 2, 100) # Cap at 100 for sanity
        ws_res.column_dimensions[column_letter].width = adjusted_width

    # Save
    try:
        wb_res.save(resultado_path)
        print(f"\nSucesso! Arquivo consolidado gerado em: {resultado_path}")
    except Exception as e:
        print(f"Erro ao salvar o arquivo de resultado: {e}")

