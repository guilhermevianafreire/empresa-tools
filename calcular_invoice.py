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
    errors = []
    for i, expected in enumerate(expected_headers):
        if i < len(actual_headers):
            if actual_headers[i] != expected:
                errors.append(f"Coluna {i+1} em '{filename}' deve ser '{expected}', mas foi encontrado '{actual_headers[i]}'.")
        else:
            errors.append(f"Coluna {i+1} ('{expected}') não encontrada em '{filename}'.")
    return errors

def process_invoice(month_input, valor_hora, status_callback=None):
    """
    Core logic for calculating invoice. 
    Returns (success: bool, message: str)
    """
    def log(msg):
        if status_callback:
            status_callback(msg)
        else:
            print(msg)

    # 1. Directory Structure
    base_dir = pathlib.Path(f"timesheet/{month_input}")
    fontes_dir = base_dir / "fontes"
    resultado_dir = base_dir / "resultado"

    fontes_dir.mkdir(parents=True, exist_ok=True)
    resultado_dir.mkdir(parents=True, exist_ok=True)

    fonte1_path = fontes_dir / "fonte_1.xlsx"
    fonte2_path = fontes_dir / "fonte_2.xlsx"
    resultado_path = resultado_dir / "resultado.xlsx"

    if not fonte1_path.exists() or not fonte2_path.exists():
        return False, f"Arquivos não encontrados em {fontes_dir}.\nPor favor, coloque 'fonte_1.xlsx' e 'fonte_2.xlsx' no diretório."

    # 2. Load Source Files
    log("Lendo arquivos...")
    try:
        wb1 = load_workbook(fonte1_path, data_only=True)
        ws1 = wb1.active

        wb2 = load_workbook(fonte2_path, data_only=True)
        ws2 = wb2.active
    except Exception as e:
        return False, f"Erro ao abrir os arquivos Excel: {e}"

    # Validation
    expected_f1 = ['Data', 'Hora de Início', 'Hora de Término', 'Duração', 'Duração Real', 'Projeto', 'Descrição']
    expected_f2 = ['Id_Tarefa', 'Entrada', 'Descrição', 'Data_Inicio', 'Data_Fim', 'Tempo']
    
    errors = []
    errors.extend(validate_headers(ws1, expected_f1, "fonte_1.xlsx"))
    errors.extend(validate_headers(ws2, expected_f2, "fonte_2.xlsx"))
    
    if errors:
        error_msg = "\n".join(errors)
        return False, f"Erros de validação:\n{error_msg}"

    log(f"Processando dados para o mês {month_input}...")
    
    # 3. Prepare Result Workbook
    wb_res = Workbook()
    ws_res = wb_res.active
    ws_res.title = "Resultado"

    res_header = ['Data', 'Hora de Início', 'Hora de Término', 'Duração Real', 'Projeto', 'Descrição']
    ws_res.append(res_header)

    bold_font = Font(bold=True)
    for cell in ws_res[1]:
        cell.font = bold_font

    total_duration = datetime.timedelta()

    for row1 in ws1.iter_rows(min_row=2, values_only=True):
        if not row1 or row1[0] is None: 
            continue

        f1_data = row1[0] 
        f1_inicio = row1[1]
        f1_termino = row1[2]
        f1_duracao_real = row1[4]
        f1_projeto = row1[5]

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
        ws_res.append([f1_date_obj, f1_inicio, f1_termino, f1_duracao_real, f1_projeto, desc_final])
        
        curr_row = ws_res.max_row
        ws_res.cell(row=curr_row, column=1).number_format = 'dd/mm/yyyy'
        ws_res.cell(row=curr_row, column=6).alignment = Alignment(wrapText=True, vertical='top')

        if isinstance(f1_duracao_real, datetime.timedelta):
            total_duration += f1_duracao_real

    # 4. Summary section
    ws_res.append([])
    total_hours_decimal = total_duration.total_seconds() / 3600
    valor_total = total_hours_decimal * valor_hora

    ws_res.append(["", "", "Horas Trabalhadas", total_duration.total_seconds() / 86400])
    row_idx = ws_res.max_row
    ws_res.cell(row=row_idx, column=3).font = bold_font
    ws_res.cell(row=row_idx, column=4).number_format = '[hh]:mm:ss'

    ws_res.append(["", "", "Valor Hora", valor_hora])
    row_idx = ws_res.max_row
    ws_res.cell(row=row_idx, column=3).font = bold_font
    ws_res.cell(row=row_idx, column=4).number_format = '"R$ " #,##0.00'

    ws_res.append(["", "", "Valor Total", valor_total])
    row_idx = ws_res.max_row
    ws_res.cell(row=row_idx, column=3).font = bold_font
    ws_res.cell(row=row_idx, column=4).number_format = '"R$ " #,##0.00'

    # 5. Adjust column widths
    for col in ws_res.columns:
        max_length = 0
        column_letter = col[0].column_letter
        for cell in col:
            if cell.value:
                val_str = str(cell.value)
                lines = val_str.split('\n')
                current_max = max(len(line) for line in lines)
                if current_max > max_length:
                    max_length = current_max
        adjusted_width = min(max_length + 2, 100)
        ws_res.column_dimensions[column_letter].width = adjusted_width

    # Save
    try:
        wb_res.save(resultado_path)
        return True, f"Arquivo consolidado gerado com sucesso em:\n{resultado_path}"
    except Exception as e:
        return False, f"Erro ao salvar o arquivo de resultado: {e}"
