import re
import shutil
import fitz
from pyzbar.pyzbar import decode
from PIL import Image
from pdf2image import convert_from_path
import pytesseract
from datetime import datetime
from zoneinfo import ZoneInfo
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import glob

# === Configuración ===
scan_folder = r"\\172.16.1.11\escaneo_sidige"
base_dest = r"\\172.16.1.11"
log_file = os.path.join(scan_folder, "log.txt")
peru_tz = ZoneInfo("America/Lima")
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

FALLOS_FOLDER_PREFIX = "FALLOS-"
TESSERACT_CONFIG = '--psm 6 -c tessedit_char_whitelist=0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ-'

# === Funciones auxiliares ===
def extract_qr_from_pdf(pdf_path):
    try:
        doc = fitz.open(pdf_path)
        page = doc[0]
        pix = page.get_pixmap()
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        decoded_objs = decode(img)
        if decoded_objs:
            return decoded_objs[0].data.decode("utf-8")
    except Exception:
        pass
    return None

def normalize_op_code(text):
    text_upper = text.upper()
    lines = text_upper.splitlines()
    for line in lines:
        match = re.search(r"(OP|OD|OCN|NIN|OCE|FIL)\W*0?\W*([135])", line)
        if match:
            return f"{match.group(1)}0{match.group(2)}"
    return None

def extract_number(text):
    match = re.search(r"(\d{4}\s*[-–—]?\s*\d{3,5})", text)
    if match:
        op_number = match.group(1).replace(" ", "").replace("–", "-").replace("—", "-")
        if len(op_number) >= 4 and op_number[2:4].isdigit():
            month = int(op_number[2:4])
            if 1 <= month <= 12:
                return op_number
    return None

def create_folder_structure(op_code, op_number):
    if len(op_number) >= 4 and op_number[:4].isdigit():
        year_prefix = op_number[:2]
        month_part = op_number[2:4]
        year = f"20{year_prefix}"
        year_month = f"{year}-{month_part}"
    else:
        year = datetime.now(peru_tz).strftime("%Y")
        year_month = datetime.now(peru_tz).strftime("%Y-%m")
    dest_folder = os.path.join(base_dest, f"sdg-{op_code}", year, year_month, op_number)
    os.makedirs(dest_folder, exist_ok=True)
    return dest_folder

def detect_highlight_color(pdf_path):
    try:
        doc = fitz.open(pdf_path)
        page = doc[0]
        pix = page.get_pixmap()
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        img = img.resize((200, 200))
        color_ranges = {
            "VERDE": ((0, 100, 0), (200, 255, 200)),
            "AMARILLO": ((170, 170, 0), (255, 255, 120)),
            "ROSADO": ((180, 50, 150), (255, 200, 255))
        }
        color_counts = {"VERDE": 0, "AMARILLO": 0, "ROSADO": 0}
        for pixel in img.getdata():
            r, g, b = pixel
            for color, (lower, upper) in color_ranges.items():
                if (lower[0] <= r <= upper[0] and
                    lower[1] <= g <= upper[1] and
                    lower[2] <= b <= upper[2]):
                    color_counts[color] += 1
# Umbral basado en el total de píxeles para ser más robusto.
        total_pixels = img.width * img.height
        threshold = total_pixels * 0.005  # Ejemplo: Si el 0.5% del área tiene el color.

        if color_counts["ROSADO"] > threshold:
            return "ROSADO"
        elif color_counts["VERDE"] > threshold:
            return "VERDE"
        elif color_counts["AMARILLO"] > threshold:
            return "AMARILLO"
    except Exception:
        pass
    return "BLANCO"

def count_files_in_dest_folder(folder_path):
    try:
        return len(glob.glob(os.path.join(folder_path, "*.*")))
    except:
        return 0

def generar_excel_registro(procesados):
    excel_name = f"registro_excel_{datetime.now(peru_tz).strftime('%Y%m%d_%H%M%S')}.xlsx"
    excel_path = os.path.join(scan_folder, excel_name)
    wb = Workbook()
    ws_base = wb.active
    ws_base.title = "Base"
    ws_insert = wb.create_sheet("SQL_Insert")
    base_headers = ["CODEMP", "CODDOC", "NUMDOC", "NUMARC", "FECARC", "DESARC", "RUTA", "FlkObj", "IdOBJ", "xTipAdj"]
    insert_headers = base_headers + ["SQL_FINAL"]
    ws_base.append(base_headers)
    ws_insert.append(insert_headers)
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="0070C0", end_color="0070C0", fill_type="solid")
    for cell in ws_base[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
    for cell in ws_insert[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Rellenos de colores para las celdas de datos
    green_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid")
    pink_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
    
    carpeta_archivos = {}
    for item in procesados:
        carpeta = os.path.dirname(item["ruta"])
        carpeta_archivos.setdefault(carpeta, []).append(item)
    
    current_row = 2
    for carpeta, archivos in carpeta_archivos.items():
        total_files_in_folder_now = count_files_in_dest_folder(carpeta)
        total_pre_existing_files = max(total_files_in_folder_now - len(archivos), 0)
        
        for idx, item in enumerate(archivos, start=1):
            coddoc = item["op_code"]
            numdoc = os.path.basename(carpeta)
            fecha_actual_str = datetime.now(peru_tz).strftime("%Y-%m-%d %H:%M:%S")
            numarc_base_10 = 10 + total_pre_existing_files + idx
            tipo_doc_lower = item["tipo_doc"].lower()
            
            if tipo_doc_lower == "picking":
                desarc, xtipadj = "Hoja de Picking", "PCK"
            elif tipo_doc_lower == "auditoria":
                desarc, xtipadj = "Auditoria de Picking", "PCK"
            elif tipo_doc_lower == "conformidad":
                desarc, xtipadj = "Conformidad", "PCK"
            elif tipo_doc_lower == "sustento":
                desarc, xtipadj = "Sustento de Picking", "PCK"
            else:
                desarc, xtipadj = item['tipo_doc'], ""
                
            ruta = item["ruta"].replace("/", "\\")
            fila_base = ["E1", coddoc, numdoc, numarc_base_10, fecha_actual_str, desarc, ruta, "0", "-1", xtipadj]
            ws_base.append(fila_base)
            
            # === SOLUCIÓN: Lógica de Pintado de Celda NUMDOC (Columna C) ===
            numdoc_cell = ws_base[f"C{current_row}"]
            color_detectado = item.get("color", "BLANCO")
            
            # Solo pintar si el documento es de tipo 'Auditoria'
            if item["tipo_doc"] == "Auditoria":
                if color_detectado == "VERDE":
                    numdoc_cell.fill = green_fill
                elif color_detectado == "ROSADO":
                    numdoc_cell.fill = pink_fill
                # Si es 'AMARILLO' o 'BLANCO' (no se reconoció otro color en Auditoría), se pinta amarillo.
                elif color_detectado == "AMARILLO" or color_detectado == "BLANCO":
                    numdoc_cell.fill = yellow_fill
            
            # === FIN SOLUCIÓN ===
            
            for col_index in range(1, 11):
                col_letter = get_column_letter(col_index)
                if col_index == 10:
                    formula = f'="\'"&Base!{col_letter}{current_row}&"\'"'
                else:
                    formula = f'="\'"&Base!{col_letter}{current_row}&"\', "'
                ws_insert[f'{col_letter}{current_row}'] = formula
            
            concat_parts = [f'{get_column_letter(i)}{current_row}' for i in range(1, 11)]
            final_sql_formula = f'=SI(Base!B{current_row}="","","INSERT INTO CONTEGROUP.dbo.ARCDOC VALUES ("&{"&".join(concat_parts)}&");")'
            ws_insert[f'K{current_row}'] = final_sql_formula
