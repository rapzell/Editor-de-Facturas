import tkinter as tk
import sys
from tkinter import ttk, filedialog, messagebox, scrolledtext
import os
import re
import datetime
import platform
import subprocess
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from docx import Document
import time
import win32com.client as win32
import pywintypes
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml import etree
import locale
from copy import deepcopy
import zipfile

# --- Helper function for PyInstaller --- 
def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

try:
    import pandas as pd
except ImportError:
    # Attempt to show messagebox, but it might fail if app isn't initialized
    try:
        messagebox.showerror("Librería Faltante", "La librería 'pandas' no está instalada. Por favor, instálala con 'pip install pandas openpyxl'.")
    except tk.TclError: # If Tk root window doesn't exist yet
        print("ERROR: La librería 'pandas' no está instalada. Por favor, instálala con 'pip install pandas openpyxl'.")
    pd = None

# --- Logging Function ---
# Determine base path for writable files like logs
if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
    # If the application is run as a bundle, the base path is the directory of the executable
    application_path = os.path.dirname(sys.executable)
else:
    # If the application is run as a normal Python script, the base path is the script's directory
    application_path = os.path.dirname(os.path.abspath(__file__))

LOG_FILE_PATH = os.path.join(application_path, "invoice_app.log")
print(f"[DEBUG] Log file path determined as: {LOG_FILE_PATH}") # Cascade: Added debug print

def log_message(message, level='info'):
    """Logs a message to the GUI and console with color-coding and file logging."""
    # Log to file first
    try:
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        full_message = f"{timestamp} [{level.upper()}] - {message}\n"
        with open(LOG_FILE_PATH, 'a', encoding='utf-8') as f:
            f.write(full_message)
    except Exception as e:
        # If file logging fails, print to console to not lose the message
        print(f"CRITICAL: Failed to write to log file {LOG_FILE_PATH}. Error: {e}")
        print(f"Original Message: [{level.upper()}] {message}")

    # Log to UI widget, if it exists
    if 'log_text' in globals() and log_text and log_text.winfo_exists():
        try:
            log_text.config(state=tk.NORMAL)
            # Define tags for colors only if they haven't been defined yet.
            # We check for one tag, and if it's missing, we create all of them.
            current_tags = log_text.tag_names()
            if "success" not in current_tags:
                log_text.tag_config("success", foreground="#009900") # Darker green
                log_text.tag_config("error", foreground="#CC0000")   # Darker red
                log_text.tag_config("warning", foreground="#FF8C00") # Dark Orange
                log_text.tag_config("debug", foreground="#808080")   # Grey
                log_text.tag_config("info", foreground="#000000")    # Black

            timestamp_ui = datetime.datetime.now().strftime("%H:%M:%S")
            display_message = f"[{timestamp_ui}] {message}\n"
            
            # Insert message with the appropriate tag
            log_text.insert(tk.END, display_message, level)
                
            log_text.config(state=tk.DISABLED)
            log_text.see(tk.END)
        except Exception as e:
            # If UI logging fails, print to console
            print(f"CRITICAL: Failed to write to UI log widget. Error: {e}")


# --- Global Variables & Initial Config ---
PREDEFINED_COMMUNITIES_FILE = resource_path("comunidades.xlsx")
DEFAULT_TEMPLATE_PATH = resource_path("plantilla.docx")
# ICON_PATH = resource_path("invoice_icon.ico") # No custom icon will be used
PREDEFINED_COMMUNITIES = {}
generated_invoices = []
IVA_RATE = Decimal('0.21')

# --- UI Element Globals ---
# These are declared globally so all functions can access them.
app = None
log_text = None
invoice_tree = None
community_combobox = None

# StringVars and other Tkinter variables
template_path = None # For communities
company_template_path = None # For companies
output_folder = None
excel_path_var = None
fecha_var = None
num_cliente_var = None
num_factura_var = None
cif_var = None
comunidad_var = None
precio_base_var = None
concepto_plus_var = None
precio_concepto_plus_var = None
cdad_var = None
post_var = None
diremp_var = None

# UI Widgets that need to be accessed globally (rare)
fecha_entry = None


# --- Invoice Number Management ---
LAST_INVOICE_NUMBER_FILE = "last_invoice_number.txt"
# This will store the last successfully used invoice number.
# Initialize to 449, so the first invoice generated will be 450.
current_invoice_counter = 449

def load_last_invoice_number():
    global current_invoice_counter
    try:
        with open(LAST_INVOICE_NUMBER_FILE, "r") as f:
            last_num_str = f.read().strip()
            if last_num_str: # Ensure file is not empty
                current_invoice_counter = int(last_num_str)
                log_message(f"[InvNum] Último número de factura cargado: {current_invoice_counter}")
            else:
                log_message(f"[InvNum] Archivo '{LAST_INVOICE_NUMBER_FILE}' está vacío. Iniciando contador desde {current_invoice_counter} (primera factura será {current_invoice_counter + 1}).")
    except FileNotFoundError:
        log_message(f"[InvNum] Archivo '{LAST_INVOICE_NUMBER_FILE}' no encontrado. Iniciando contador desde {current_invoice_counter} (primera factura será {current_invoice_counter + 1}).")
    except ValueError:
        log_message(f"[InvNum] Contenido inválido en '{LAST_INVOICE_NUMBER_FILE}'. Iniciando contador desde {current_invoice_counter}.")
    except Exception as e:
        log_message(f"[InvNum] Error inesperado al cargar el último número de factura: {e}. Iniciando contador desde {current_invoice_counter}.")

def save_last_invoice_number(used_invoice_number_as_int):
    global current_invoice_counter
    try:
        # The argument is already an integer, no conversion needed here.
        number_to_save = used_invoice_number_as_int 
        with open(LAST_INVOICE_NUMBER_FILE, "w") as f:
            f.write(str(number_to_save))
        current_invoice_counter = number_to_save
        log_message(f"[InvNum] Último número de factura guardado: {number_to_save}")
    except IOError as e: 
        err_msg = f"Error de E/S al guardar el último número de factura: {e}"
        log_message(f"[InvNum] {err_msg}")
        messagebox.showerror("Error Interno", err_msg)
    except Exception as e: # Catch any other unexpected error
        err_msg = f"Error inesperado al guardar el número de factura '{used_invoice_number_as_int}': {e}"
        log_message(f"[InvNum] {err_msg}")
        messagebox.showerror("Error Interno", err_msg)


# --- End Invoice Number Management ---

# --- Helper Functions ---
def normalize_header_to_placeholder(header_str):
    s = str(header_str).upper().replace(" ", "_").replace("/", "_").replace(".", "")
    s = s.replace("Á", "A").replace("É", "E").replace("Í", "I").replace("Ó", "O").replace("Ú", "U")
    s = s.replace("Nº", "NUMERO").replace("NÚMERO", "NUMERO")

    if "CIF" in s or "NIF" in s: return "{{CIF}}"
    if any(kw in s for kw in ["NUM_CLIENTE", "NUMERO_CLIENTE", "N_CLIENTE"]): return "{{NUMERO_CLIENTE}}"
    if any(kw in s for kw in ["PRECIO_BASE", "PRECIOBASE", "IMPORTE_BASE"]): return "{{PRECIO_BASE}}"
    if "FACTURA" in s and any(kw in s for kw in ["NUMERO", "NUM", "NO"]): return "{{NUMERO_FACTURA}}"
    if "COMUNIDAD" in s: return "{{COMUNIDAD_PROPIETARIOS}}" # Main community name
    # Rules for optional second line item
    if ("PRECIO" in s or "IMPORTE" in s) and "CONCEPTO" in s and any(k in s for k in ["ADICIONAL", "PLUS", "+", "2"]):
        return "{{PRECIO_CONCEPTO}}"
    if "CONCEPTO" in s and any(k in s for k in ["ADICIONAL", "PLUS", "+", "2"]):
        return "{{CONCEPTO+}}"
    if "SUBTOTAL" in s: return "{{SUBTOTAL}}"
    if "CREACION" in s: return "{{CREACION}}" # New column
    if str(header_str).startswith("{{") and str(header_str).endswith("}}"): return str(header_str)
    return f"{{{{{{str(header_str)}}}}}}" # Fallback for other custom fields

def set_current_date(): # Called on startup and when 'Limpiar Campos' is used (indirectly via clear_community_fields)
    global fecha_var, num_factura_var # Declare StringVars as global

    log_prefix_setdate = "[GUI (SetDate/Clear)] "
    current_date_str = datetime.datetime.now().strftime("%d/%m/%Y")
    
    fecha_var.set(current_date_str)
    log_message(f"{log_prefix_setdate}Fecha establecida a: {current_date_str} (via fecha_var)")

    suggested_next_num = current_invoice_counter + 1
    if suggested_next_num < 1: # Ensure suggested number is at least 1
        suggested_next_num = 1
    num_factura_var.set(str(suggested_next_num))
    log_message(f"{log_prefix_setdate}Siguiente Nº Factura sugerido: {suggested_next_num} (basado en el último guardado, mínimo 1)")

    # The main purpose of this function when called at startup or by clear_community_fields
    # is to set the current date and the default invoice number based on that date.
    # Clearing of other specific fields is handled by clear_community_fields itself before calling this.
    log_message(f"{log_prefix_setdate}set_current_date finalizada.")

def sanitize_filename(filename):
    name_str = str(filename)
    # Specific replacements for problematic characters
    name_str = name_str.replace("/", "_")  # Replace slash with underscore
    name_str = name_str.replace(":", "-")  # Replace colon with hyphen
    
    # Remove other common invalid filename characters
    # Characters to remove: \ * ? % " < > |
    name_str = re.sub(r'[\\*?%\"<>|]', "", name_str)
    return name_str

def clear_community_fields(clear_combobox=True):
    global comunidad_var, cif_var, num_cliente_var, num_factura_var, precio_var, concepto_plus_var, precio_concepto_plus_var
    # No necesitamos fecha_var aquí porque set_current_date() la manejará.

    log_prefix_clear = "[GUI (ClearFields)] "
    if clear_combobox and community_combobox:
        community_combobox.set('')
        log_message(f"{log_prefix_clear}Combobox de comunidad limpiado.")
    
    vars_to_clear = [
        comunidad_var, cif_var, num_cliente_var, num_factura_var,
        precio_var, concepto_plus_var, precio_concepto_plus_var
    ]
    for var in vars_to_clear:
        var.set('')
    log_message(f"{log_prefix_clear}Campos de texto limpiados (via StringVars).")
    
    # set_current_date() se encargará de establecer la fecha actual y el número de factura por defecto.
    set_current_date()
    log_message(f"{log_prefix_clear}clear_community_fields finalizada, set_current_date llamada.")

# --- Core Application Logic ---
def select_community_template_file(label_widget):
    """Opens a dialog to select the template file for communities."""
    global template_path
    filepath = filedialog.askopenfilename(
        title="Seleccionar Plantilla (Comunidades)",
        filetypes=(("Word Document", "*.docx"), ("All files", "*.*"))
    )
    if filepath:
        template_path = filepath
        label_widget.config(text=os.path.basename(filepath))
        log_message(f"Plantilla para Comunidades seleccionada: {filepath}")

def select_company_template_file(label_widget):
    """Opens a dialog to select the template file for companies."""
    global company_template_path
    filepath = filedialog.askopenfilename(
        title="Seleccionar Plantilla (Empresas)",
        filetypes=(("Word Document", "*.docx"), ("All files", "*.*"))
    )
    if filepath:
        company_template_path = filepath
        label_widget.config(text=os.path.basename(filepath))
        log_message(f"Plantilla para Empresas seleccionada: {filepath}")

def select_output_folder():
    """Opens a dialog to select the output folder and updates both the global var and the UI."""
    global output_folder
    folderpath = filedialog.askdirectory(title="Seleccionar carpeta de destino para PDFs")
    if folderpath:
        output_folder = folderpath  # This is the crucial fix
        if output_folder_var:
            output_folder_var.set(folderpath)
        log_message(f"Carpeta de destino seleccionada: {folderpath}")

def read_excel_robust(excel_path):
    """Read Excel safely. First try pandas with dtype=str; if it fails due to array-like values,
    fallback to openpyxl manual parsing. Returns a pandas DataFrame."""
    if pd is None:
        raise ImportError("pandas no está disponible")
    log_message(f"[ExcelLoad] Inicio lectura robusta: {os.path.basename(excel_path)}")
    # Attempt 0: openpyxl manual sanitizer first (bypass pandas entirely if possible)
    try:
        from openpyxl import load_workbook as _lb0
        def _cv0(x):
            try:
                if hasattr(x, 'tolist') and callable(getattr(x, 'tolist')):
                    lst = x.tolist()
                    if isinstance(lst, (list, tuple)):
                        return ','.join('' if t is None else str(t) for t in lst)
                    return '' if lst is None else str(lst)
            except Exception:
                pass
            if isinstance(x, (list, tuple)):
                return ','.join('' if t is None else str(t) for t in x)
            if x is None:
                return ''
            try:
                return str(x)
            except Exception:
                return ''
        log_message("[ExcelLoad] Intento 0: openpyxl manual (read_only=True)", 'debug')
        _wb0 = _lb0(excel_path, data_only=True, read_only=True)
        _ws0 = _wb0.worksheets[0]
        rows0 = list(_ws0.iter_rows(values_only=True))
        _wb0.close()
        if rows0:
            headers0 = [(_cv0(h).strip() if h is not None else f"COL_{i+1}") or f"COL_{i+1}" for i, h in enumerate(rows0[0])]
            data0 = []
            for r in rows0[1:]:
                row_dict = {}
                for i, v in enumerate(r):
                    row_dict[headers0[i]] = _cv0(v)
                data0.append(row_dict)
            df0 = pd.DataFrame(data0, columns=headers0)
            log_message(f"[ExcelLoad] OK Intento 0: openpyxl manual", 'success')
            return df0
    except Exception as e_openpyxl_first:
        log_message(f"[ExcelLoad] Falló Intento 0 (openpyxl manual): {e_openpyxl_first}. Probando pandas...", 'info')

    # First attempt (now): pandas with strict string dtype to avoid numpy conversions
    try:
        log_message("[ExcelLoad] Intento 1: pandas+openpyxl (dtype=str)", 'debug')
        df = pd.read_excel(excel_path, engine='openpyxl', dtype=str, keep_default_na=False)
        log_message(f"[ExcelLoad] OK Intento 1: pandas+openpyxl", 'success')
        return df
    except Exception as e_primary:
        log_message(f"Advertencia: fallo leyendo Excel con pandas (openpyxl): {e_primary}. Probando motor 'calamine' si está disponible...", 'warning')
        if 'numpy.ndarray' in str(e_primary):
            try:
                log_message("[ExcelLoad] Error ndarray detectado. Intento directo: read_xlsx_minimal()", 'info')
                df_min = read_xlsx_minimal(excel_path)
                if not df_min.empty:
                    log_message("[ExcelLoad] OK read_xlsx_minimal tras error ndarray", 'success')
                    return df_min
            except Exception as e_min:
                log_message(f"[ExcelLoad] read_xlsx_minimal también falló: {e_min}", 'warning')
        # Second attempt: pandas-calamine (más tolerante a fórmulas dinámicas y objetos raros)
        try:
            log_message("[ExcelLoad] Intento 2: pandas-calamine", 'debug')
            import calamine
            df = pd.read_excel(excel_path, engine='calamine')
            df = df.astype(str).replace({'nan': ''})
            log_message(f"[ExcelLoad] OK Intento 2: pandas-calamine", 'success')
            return df
        except Exception as e_calamine:
            log_message(f"Info: motor 'calamine' no disponible o falló: {e_calamine}. Intentando openpyxl directo...", 'info')
        # Third/fourth attempts: openpyxl, primero read_only, luego modo normal
        def _coerce_value(v):
            """Return safe, serializable value for DataFrame construction.
            - Any array-like (has tolist) is converted to comma-separated string
            - Lists/tuples flattened to comma-separated string
            - None -> ''
            - Everything else -> str(v) to avoid downstream dtype coercions
            """
            try:
                # Avoid importing numpy: rely on duck-typing
                if hasattr(v, 'tolist') and callable(getattr(v, 'tolist')):
                    try:
                        lst = v.tolist()
                        if isinstance(lst, (list, tuple)):
                            return ','.join('' if x is None else str(x) for x in lst)
                        return '' if lst is None else str(lst)
                    except Exception:
                        pass
            except Exception:
                pass
            if isinstance(v, (list, tuple)):
                return ','.join('' if x is None else str(x) for x in v)
            if v is None:
                return ''
            try:
                return str(v)
            except Exception:
                return ''
        from openpyxl import load_workbook
        last_err = None
        for ro in (True, False):
            try:
                wb = load_workbook(excel_path, data_only=True, read_only=ro)
                ws = wb.worksheets[0]
                if ro:
                    rows = list(ws.iter_rows(values_only=True))
                else:
                    rows = [[c.value for c in row] for row in ws.iter_rows()]
                if not rows:
                    return pd.DataFrame()
                headers = []
                for i, h in enumerate(rows[0]):
                    header = str(_coerce_value(h)).strip() if h is not None else f"COL_{i+1}"
                    headers.append(header or f"COL_{i+1}")
                data = []
                for r in rows[1:]:
                    row_dict = {}
                    for i, v in enumerate(r):
                        v2 = _coerce_value(v)
                        row_dict[headers[i]] = v2
                    data.append(row_dict)
                df = pd.DataFrame(data, columns=headers)
                log_message(f"Excel leído con openpyxl (read_only={ro}) y sanitizado: {os.path.basename(excel_path)}")
                return df
            except Exception as e_oxl:
                last_err = e_oxl
                continue
        # If all attempts failed, try xlwings UsedRange first (more robust COM wrapper)
        try:
            import xlwings as xw
            app_xw = xw.App(visible=False, add_book=False)
            try:
                wb_xw = xw.Book(os.path.abspath(excel_path))
                sht = wb_xw.sheets[0]
                values = sht.used_range.value
                # Normalize values to list of lists
                if values is None:
                    return pd.DataFrame()
                if not isinstance(values, list) or (isinstance(values, list) and values and not isinstance(values[0], list)):
                    values = [values]
                rows = values
                if not rows:
                    return pd.DataFrame()
                headers = []
                first_row = rows[0]
                for i, h in enumerate(first_row):
                    header = (str(h).strip() if h is not None else f"COL_{i+1}") or f"COL_{i+1}"
                    headers.append(header)
                data = []
                for r in rows[1:]:
                    row_dict = {}
                    for i, v in enumerate(r):
                        row_dict[headers[i]] = '' if v is None else str(v)
                    data.append(row_dict)
                df = pd.DataFrame(data, columns=headers)
                log_message("Excel leído vía xlwings UsedRange y sanitizado")
                return df
            finally:
                try:
                    wb_xw.close()
                except Exception:
                    pass
                try:
                    app_xw.quit()
                except Exception:
                    pass
        except Exception:
            pass

        # If all attempts failed, try a final openpyxl->CSV fallback and then raise
        if last_err:
            log_message(f"Info: openpyxl falló en todas las variantes: {last_err}. Intentando lectura vía Excel COM...", 'info')
            # Fifth attempt: Use Excel COM automation to extract values
            try:
                # Temporarily disable numpy so pywin32 does NOT try to return numpy.ndarray for SAFEARRAY
                _numpy_backup = sys.modules.get('numpy', None)
                if 'numpy' in sys.modules:
                    del sys.modules['numpy']
                log_message("[Excel COM] Numpy deshabilitado temporalmente para evitar SAFEARRAY->ndarray.", 'debug')
                excel = win32.Dispatch('Excel.Application')
                excel.DisplayAlerts = False
                excel.Visible = False
                wb = excel.Workbooks.Open(os.path.abspath(excel_path), ReadOnly=True)
                try:
                    # Primary COM path: read UsedRange values
                    ws = wb.Worksheets(1)
                    used = ws.UsedRange
                    # Prefer Value2 to avoid certain COM marshaling issues
                    try:
                        values = used.Value2
                    except Exception:
                        values = used.Value
                    # Convert SAFEARRAY to lists if needed
                    try:
                        import numpy as _np
                        if isinstance(values, _np.ndarray):
                            values = values.tolist()
                    except Exception:
                        pass
                    if values is None:
                        data = []
                        headers = []
                    else:
                        if not isinstance(values, (list, tuple)):
                            values = [values]
                        elif values and not isinstance(values[0], (list, tuple)):
                            values = [values]
                        rows = [list(r) if isinstance(r, (list, tuple)) else [r] for r in values]
                        if not rows:
                            data = []
                            headers = []
                        else:
                            headers = []
                            first_row = rows[0]
                            for i, h in enumerate(first_row):
                                header = (str(h).strip() if h is not None else f"COL_{i+1}") or f"COL_{i+1}"
                                headers.append(header)
                            data = []
                            for r in rows[1:]:
                                row_dict = {}
                                for i, v in enumerate(r):
                                    row_dict[headers[i]] = '' if v is None else str(v)
                                data.append(row_dict)
                    df = pd.DataFrame(data, columns=headers)
                    log_message(f"Excel leído vía Excel COM y sanitizado: {os.path.basename(excel_path)}")
                    return df
                except Exception as com_read_err:
                    # Secondary COM path A0: iterate cell-by-cell to avoid SAFEARRAY marshaling
                    try:
                        used = ws.UsedRange
                        first_row = used.Row
                        first_col = used.Column
                        n_rows = used.Rows.Count
                        n_cols = used.Columns.Count
                        headers = []
                        data = []
                        # Build headers from first row
                        for c in range(n_cols):
                            v = ws.Cells(first_row, first_col + c).Value2
                            header = (str(v).strip() if v is not None else f"COL_{c+1}") or f"COL_{c+1}"
                            headers.append(header)
                        # Build data rows
                        for r in range(1, n_rows):
                            row_dict = {}
                            for c in range(n_cols):
                                v = ws.Cells(first_row + r, first_col + c).Value2
                                row_dict[headers[c]] = '' if v is None else str(v)
                            data.append(row_dict)
                        df = pd.DataFrame(data, columns=headers)
                        log_message("Excel leído vía Excel COM (cell-by-cell) y sanitizado")
                        return df
                    except Exception:
                        pass
                    # Secondary COM path A: create a clean workbook with values-only copy of UsedRange
                    import tempfile
                    temp_dir = tempfile.gettempdir()
                    base = os.path.splitext(os.path.basename(excel_path))[0]
                    temp_clean_xlsx = os.path.join(temp_dir, f"{base}_clean.xlsx")
                    try:
                        ws.UsedRange.Copy()
                        new_wb = excel.Workbooks.Add()
                        new_ws = new_wb.Worksheets(1)
                        try:
                            # xlPasteValues = -4163
                            new_ws.Range("A1").PasteSpecial(-4163)
                        except Exception:
                            new_ws.Paste(new_ws.Range("A1"))
                        excel.CutCopyMode = False
                        # Remove tables/objects that can confuse readers
                        try:
                            for lo in list(new_ws.ListObjects):
                                lo.Unlist()
                        except Exception:
                            pass
                        try:
                            for shp in list(new_ws.Shapes):
                                shp.Delete()
                        except Exception:
                            pass
                        # xlOpenXMLWorkbook = 51
                        new_wb.SaveAs(Filename=temp_clean_xlsx, FileFormat=51)
                        new_wb.Close(SaveChanges=False)
                        log_message(f"Excel limpiado y guardado temporalmente como XLSX: {temp_clean_xlsx}")
                        # Read the cleaned file with openpyxl manual sanitizer (avoid pandas engine pitfalls)
                        try:
                            from openpyxl import load_workbook as _lb2
                            _wb2 = _lb2(temp_clean_xlsx, data_only=True, read_only=True)
                            _ws2 = _wb2.worksheets[0]
                            rows2 = list(_ws2.iter_rows(values_only=True))
                            if not rows2:
                                return pd.DataFrame()
                            headers2 = []
                            def _cv(x):
                                try:
                                    if hasattr(x, 'tolist') and callable(getattr(x, 'tolist')):
                                        lst = x.tolist()
                                        if isinstance(lst, (list, tuple)):
                                            return ','.join('' if t is None else str(t) for t in lst)
                                        return '' if lst is None else str(lst)
                                except Exception:
                                    pass
                                if isinstance(x, (list, tuple)):
                                    return ','.join('' if t is None else str(t) for t in x)
                                if x is None:
                                    return ''
                                try:
                                    return str(x)
                                except Exception:
                                    return ''
                            for i, h in enumerate(rows2[0]):
                                header = (_cv(h).strip() if h is not None else f"COL_{i+1}") or f"COL_{i+1}"
                                headers2.append(header)
                            data2 = []
                            for r in rows2[1:]:
                                row_dict = {}
                                for i, v in enumerate(r):
                                    row_dict[headers2[i]] = _cv(v)
                                data2.append(row_dict)
                            _wb2.close()
                            df = pd.DataFrame(data2, columns=headers2)
                            log_message("Excel COM clean leído con openpyxl manual y sanitizado")
                            return df
                        except Exception:
                            # If manual read fails, fall back to pandas read as last try
                            df = pd.read_excel(temp_clean_xlsx, engine='openpyxl', dtype=str, keep_default_na=False)
                            return df
                    except Exception as com_clean_err:
                        # Secondary COM path B: export sheet to temporary CSV and parse it
                        temp_csv = os.path.join(temp_dir, f"{base}_export.csv")
                        try:
                            wb.Worksheets(1).SaveAs(Filename=temp_csv, FileFormat=6)  # 6 = xlCSV
                            log_message(f"Excel exportado a CSV temporal vía COM: {temp_csv}")
                            # Read CSV via csv module to avoid pandas dtype inference issues
                            import csv
                            with open(temp_csv, 'r', encoding='utf-8', errors='replace') as f:
                                reader = csv.reader(f)
                                rows3 = list(reader)
                            if not rows3:
                                return pd.DataFrame()
                            headers3 = [(h.strip() if h is not None else '') or f"COL_{i+1}" for i, h in enumerate(rows3[0])]
                            data3 = []
                            for r in rows3[1:]:
                                row_dict = {}
                                for i, v in enumerate(r):
                                    row_dict[headers3[i]] = '' if v is None else str(v)
                                data3.append(row_dict)
                            df = pd.DataFrame(data3, columns=headers3)
                            df = df.fillna('')
                            log_message("CSV temporal leído con csv módulo y convertido a DataFrame")
                            return df
                        except Exception as com_csv_err:
                            raise Exception(f"COM lectura falló: {com_read_err}; COM clean XLSX falló: {com_clean_err}; COM export CSV falló: {com_csv_err}")
                finally:
                    wb.Close(SaveChanges=False)
                    excel.Quit()
                    # Restore numpy if it existed
                    if _numpy_backup is not None:
                        sys.modules['numpy'] = _numpy_backup
                    else:
                        # Ensure numpy remains absent only if it was absent
                        sys.modules.pop('numpy', None)
            except Exception as e_com:
                log_message(f"Error leyendo Excel vía Excel COM: {e_com}", 'error')
                # FINAL FALLBACK: Dump via openpyxl to a temp CSV without pandas and re-read
                try:
                    from openpyxl import load_workbook as _lb
                    import csv, tempfile
                    _wb = _lb(excel_path, data_only=True, read_only=True)
                    _ws = _wb.worksheets[0]
                    temp_dir = tempfile.gettempdir()
                    base = os.path.splitext(os.path.basename(excel_path))[0]
                    temp_csv2 = os.path.join(temp_dir, f"{base}_fallback_openpyxl.csv")
                    with open(temp_csv2, 'w', newline='', encoding='utf-8') as f:
                        writer = csv.writer(f)
                        for row in _ws.iter_rows(values_only=True):
                            writer.writerow([_coerce_value(c) for c in row])
                    _wb.close()
                    df = read_csv_robust(temp_csv2)
                    df = df.fillna('')
                    log_message("Excel leído con fallback openpyxl->CSV.")
                    return df
                except Exception as e_last:
                    log_message(f"Fallback openpyxl->CSV también falló: {e_last}", 'error')
                    # Ultra-safe final attempt: openpyxl strict stringification without trusting headers
                    try:
                        from openpyxl import load_workbook as _lb3
                        _wb3 = _lb3(excel_path, data_only=True, read_only=True)
                        _ws3 = _wb3.worksheets[0]
                        rowsf = list(_ws3.iter_rows(values_only=True))
                        _wb3.close()
                        if not rowsf:
                            return pd.DataFrame()
                        def _s(v):
                            try:
                                if hasattr(v, 'tolist') and callable(getattr(v, 'tolist')):
                                    v = v.tolist()
                            except Exception:
                                pass
                            if isinstance(v, (list, tuple)):
                                return ','.join('' if t is None else str(t) for t in v)
                            return '' if v is None else str(v)
                        # Build uniform width
                        max_len = max(len(r) if isinstance(r, (list, tuple)) else 1 for r in rowsf)
                        data_rows = []
                        for r in rowsf:
                            r_list = list(r) if isinstance(r, (list, tuple)) else [r]
                            r_list += [None] * (max_len - len(r_list))
                            data_rows.append([_s(c) for c in r_list])
                        headersf = [f"COL_{i+1}" for i in range(max_len)]
                        df = pd.DataFrame(data_rows[1:], columns=headersf)
                        log_message("Excel leído en modo ultra-seguro (todo a texto, cabeceras COL_n)")
                        return df
                    except Exception as e_last2:
                        log_message(f"Intento ultra-seguro también falló: {e_last2}", 'error')
                    # As a last resort, try minimal XML reader and return whatever we can parse
                    try:
                        log_message("[ExcelLoad] Todos los intentos fallaron. Probando read_xlsx_minimal como último recurso...", 'warning')
                        df_last = read_xlsx_minimal(excel_path)
                        log_message("[ExcelLoad] read_xlsx_minimal devolvió DataFrame (último recurso)", 'success')
                        return df_last
                    except Exception as e_last3:
                        log_message(f"[ExcelLoad] Último recurso también falló: {e_last3}", 'error')
                        raise last_err

def read_csv_robust(csv_path):
    """Read CSV with robust delimiter and encoding detection."""
    if pd is None:
        raise ImportError("pandas no está disponible")
    # Try common encodings and automatic separator inference
    encodings = ['utf-8-sig', 'utf-8', 'latin1', 'cp1252']
    last_err = None
    for enc in encodings:
        try:
            df = pd.read_csv(csv_path, sep=None, engine='python', encoding=enc)
            return df
        except Exception as e:
            last_err = e
            continue
    if last_err:
        raise last_err

def read_xlsx_minimal(excel_path):
    """Ultra-minimal XLSX reader that parses the first sheet using XML only.
    Returns pandas DataFrame with all values as strings. Handles sharedStrings.
    """
    with zipfile.ZipFile(excel_path, 'r') as zf:
        # Load sharedStrings if present
        shared = []
        try:
            with zf.open('xl/sharedStrings.xml') as f:
                ss_tree = etree.parse(f)
                shared = [ ''.join(si.itertext()) for si in ss_tree.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si') ]
        except KeyError:
            shared = []
        # Load first sheet (sheet1.xml). If not exists, pick first worksheet file
        sheet_name = None
        for name in zf.namelist():
            if name.startswith('xl/worksheets/sheet') and name.endswith('.xml'):
                sheet_name = name
                break
        if not sheet_name:
            return pd.DataFrame()
        with zf.open(sheet_name) as f:
            sh_tree = etree.parse(f)
            ns = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
            rows_xml = sh_tree.findall('.//s:sheetData/s:row', ns)
            rows = []
            for r in rows_xml:
                cells = []
                for c in r.findall('s:c', ns):
                    t = c.get('t')
                    v_el = c.find('s:v', ns)
                    v = v_el.text if v_el is not None else ''
                    if t == 's':
                        try:
                            idx = int(v)
                            v = shared[idx] if 0 <= idx < len(shared) else ''
                        except Exception:
                            v = ''
                    cells.append('' if v is None else str(v))
                rows.append(cells)
            if not rows:
                return pd.DataFrame()
            max_len = max(len(r) for r in rows)
            rows = [ r + ['']*(max_len-len(r)) for r in rows ]
            headers = [ f'COL_{i+1}' for i in range(max_len) ]
            return pd.DataFrame(rows[1:], columns=headers)

def load_communities_from_excel():
    global PREDEFINED_COMMUNITIES
    if pd is None:
        messagebox.showerror("Error de Librería", "Pandas no está disponible. No se pueden cargar comunidades desde Excel.")
        return

    excel_path = filedialog.askopenfilename(
        title="Seleccionar archivo Excel de comunidades",
        initialdir=os.path.dirname(PREDEFINED_COMMUNITIES_FILE),
        initialfile=os.path.basename(PREDEFINED_COMMUNITIES_FILE),
        filetypes=(("Archivos Excel", "*.xlsx *.xls"), ("Todos los archivos", "*.*"))
    )

    if not excel_path:
        log_message("Carga de comunidades desde Excel cancelada.")
        return

    try:
        # Robust read to avoid ndarray conversion issues
        df = read_excel_robust(excel_path)
        df.fillna('', inplace=True) # Replace NaN with empty strings
        log_message(f"Archivo Excel cargado y sanitizado (NaN -> ''): {excel_path}")
        
        # Store the Excel path for later use by process_all_communities
        excel_path_var.set(excel_path)
        
        PREDEFINED_COMMUNITIES.clear()
        new_community_names = []

        # 1. Create normalized_headers dictionary from actual df.columns
        normalized_headers = {col: normalize_header_to_placeholder(col) for col in df.columns}
        # Log the mapping for debugging if needed
        # for original, new_name in normalized_headers.items():
        #     log_message(f"ExcelLoad Map: '{original}' -> '{new_name}'")

        # 2. Rename DataFrame columns using the created normalized_headers map
        df.rename(columns=normalized_headers, inplace=True)
        log_message(f"ExcelLoad: Cabeceras normalizadas. Columnas ahora: {list(df.columns)}")

        # 3. Process '{{CREACION}}' column to datetime if it exists AFTER normalization
        if '{{CREACION}}' in df.columns:
            df['{{CREACION}}'] = pd.to_datetime(df['{{CREACION}}'], errors='coerce')
            num_valid_creacion = df['{{CREACION}}'].notna().sum()
            log_message(f"ExcelLoad: Columna '{{CREACION}}' procesada. {num_valid_creacion} fechas válidas encontradas.")
        else:
            log_message(f"ExcelLoad: Columna '{{CREACION}}' no encontrada en el Excel (después de normalizar). Se usará lógica de Nº Factura alternativa.")

        # 4. Determine the actual column name used for community names (it's now a placeholder)
        # The community name column in the DataFrame is now '{{COMUNIDAD_PROPIETARIOS}}' if mapping was successful.
        actual_community_name_placeholder = '{{COMUNIDAD_PROPIETARIOS}}'

        if actual_community_name_placeholder not in df.columns:
            if df.columns.empty:
                messagebox.showerror("Error de Excel", "El archivo Excel está vacío o no tiene cabeceras tras la normalización.")
                log_message("ExcelLoad Error: El archivo Excel está vacío o no tiene cabeceras tras la normalización.")
                return
            # Fallback: if '{{COMUNIDAD_PROPIETARIOS}}' isn't found after normalization (e.g., no suitable header was in Excel)
            # we might have an issue, or we could try to use the first column as a last resort, though this is risky.
            # For now, let's assume normalize_header_to_placeholder correctly identifies it or it's an error.
            messagebox.showerror("Error de Excel", f"No se pudo identificar la columna de nombres de comunidad ('{actual_community_name_placeholder}') después de normalizar las cabeceras. Verifique el archivo Excel.")
            log_message(f"ExcelLoad Error: Columna '{actual_community_name_placeholder}' no encontrada tras normalización. Cabeceras presentes: {list(df.columns)}")
            return
        else:
            log_message(f"ExcelLoad: Usando columna '{actual_community_name_placeholder}' para nombres de comunidad.")

        # 5. Populate PREDEFINED_COMMUNITIES using placeholder column names
        for index, row in df.iterrows():
            community_name = str(row[actual_community_name_placeholder] if pd.notna(row[actual_community_name_placeholder]) else "").strip()
            if not community_name:
                log_message(f"ExcelLoad: Fila {index+2} omitida: nombre de comunidad ('{actual_community_name_placeholder}') vacío.")
                continue
            
            # Create a dictionary for the current row, ensuring all expected placeholders are present
            current_row_data = {}
            for placeholder_key in df.columns: # Iterate over normalized column names (which are now the actual df.columns)
                current_row_data[placeholder_key] = row.get(placeholder_key)
            
            # Specifically ensure {{CREACION}} is pd.NaT if it wasn't a valid date or the column didn't exist initially
            # (already largely handled by to_datetime(errors='coerce') and the .get() method above for missing columns after rename)
            # This ensures the key exists if it was never in df.columns to begin with.
            if '{{CREACION}}' not in current_row_data:
                 current_row_data['{{CREACION}}'] = pd.NaT
            # And ensure if it IS there but became NaT from parsing, it remains NaT (which it should be already)
            elif pd.isna(current_row_data['{{CREACION}}']):
                current_row_data['{{CREACION}}'] = pd.NaT

            PREDEFINED_COMMUNITIES[community_name] = current_row_data
            new_community_names.append(community_name)
            
            # Specifically ensure {{CREACION}} is pd.NaT if it wasn't a valid date or column didn't exist
            if '{{CREACION}}' in current_row_data and pd.isna(current_row_data['{{CREACION}}']):
                current_row_data['{{CREACION}}'] = pd.NaT
            elif '{{CREACION}}' not in current_row_data:
                 current_row_data['{{CREACION}}'] = pd.NaT

            PREDEFINED_COMMUNITIES[community_name] = current_row_data
            new_community_names.append(community_name)
        
        if community_combobox:
            community_combobox['values'] = sorted(new_community_names)
            if new_community_names:
                community_combobox.current(0)
                on_community_select(None) # Trigger update for the first item
            else:
                community_combobox.set('')
                clear_community_fields()
        log_message(f"{len(new_community_names)} comunidades cargadas.")
        messagebox.showinfo("Éxito", f"{len(new_community_names)} comunidades cargadas desde Excel.")

    except FileNotFoundError:
        messagebox.showerror("Error", f"Archivo no encontrado: {excel_path}")
    except Exception as e:
        log_message(f"Error al leer Excel '{excel_path}': {e}")
        # Offer CSV fallback
        try_csv = messagebox.askyesno(
            "Fallo leyendo Excel",
            "No se pudo leer el Excel (puede contener fórmulas dinámicas o objetos).")
        if try_csv:
            csv_path = filedialog.askopenfilename(
                title="Seleccionar CSV exportado desde el Excel",
                filetypes=(("CSV", "*.csv"), ("Todos los archivos", "*.*"))
            )
            if not csv_path:
                log_message("Carga CSV cancelada por el usuario.")
                return
            try:
                df = read_csv_robust(csv_path)
                df.fillna('', inplace=True)
                excel_path_var.set(csv_path)
                log_message(f"CSV cargado correctamente: {csv_path}")
                # Continúa con el mismo flujo de mapeo/normalización usando df
                PREDEFINED_COMMUNITIES.clear()
                new_community_names = []
                normalized_headers = {col: normalize_header_to_placeholder(col) for col in df.columns}
                df.rename(columns=normalized_headers, inplace=True)
                if '{{CREACION}}' in df.columns:
                    df['{{CREACION}}'] = pd.to_datetime(df['{{CREACION}}'], errors='coerce')
                actual_community_name_placeholder = '{{COMUNIDAD_PROPIETARIOS}}'
                if actual_community_name_placeholder not in df.columns:
                    messagebox.showerror("Error de CSV", f"No se pudo identificar la columna de comunidad ('{actual_community_name_placeholder}').")
                    return
                for index, row in df.iterrows():
                    community_name = str(row[actual_community_name_placeholder] if pd.notna(row[actual_community_name_placeholder]) else "").strip()
                    if not community_name:
                        continue
                    current_row_data = {placeholder_key: row.get(placeholder_key) for placeholder_key in df.columns}
                    if '{{CREACION}}' not in current_row_data or pd.isna(current_row_data['{{CREACION}}']):
                        current_row_data['{{CREACION}}'] = pd.NaT
                    PREDEFINED_COMMUNITIES[community_name] = current_row_data
                    new_community_names.append(community_name)
                if community_combobox:
                    community_combobox['values'] = sorted(new_community_names)
                    if new_community_names:
                        community_combobox.current(0)
                        on_community_select(None)
                    else:
                        community_combobox.set('')
                        clear_community_fields()
                log_message(f"{len(new_community_names)} comunidades cargadas desde CSV.")
                messagebox.showinfo("Éxito", f"{len(new_community_names)} comunidades cargadas desde CSV.")
            except Exception as e_csv:
                messagebox.showerror("Error al leer CSV", f"No se pudo leer el CSV: {e_csv}")
                log_message(f"Error al leer CSV '{csv_path}': {e_csv}")
        else:
            messagebox.showerror("Error al leer Excel", f"No se pudo leer el archivo Excel: {e}")

def on_community_select(event):
    global fecha_var, num_factura_var, cif_var, num_cliente_var, comunidad_var, precio_base_var, concepto_plus_var, precio_concepto_plus_var
    log_prefix_select = "[GUI (Select)] "

    selected_community_name = community_combobox.get()

    # Clear relevant StringVars, but keep the invoice number
    for var in [cif_var, num_cliente_var, precio_base_var, concepto_plus_var, precio_concepto_plus_var, comunidad_var]:
        var.set('')
    
    # Set current date for 'Fecha Factura'
    current_date_for_gui = datetime.datetime.now().strftime("%d/%m/%Y")
    fecha_var.set(current_date_for_gui)
    log_message(f"{log_prefix_select}Fecha establecida a: {current_date_for_gui}")


    if selected_community_name:
        community_data = PREDEFINED_COMMUNITIES.get(selected_community_name, {})
        
        comunidad_var.set(community_data.get('{{COMUNIDAD_PROPIETARIOS}}', selected_community_name))
        cif_var.set(community_data.get('{{CIF}}', ''))
        num_cliente_var.set(str(community_data.get('{{NUMERO_CLIENTE}}', ''))) # Added to set client number
        # The invoice number is intentionally not changed to allow sequential numbering.

        base_price = community_data.get('{{PRECIO_BASE}}')
        if pd.notna(base_price):
            try: precio_base_var.set(f"{Decimal(str(base_price).replace(',', '.')):.2f}")
            except InvalidOperation: 
                precio_base_var.set("")
                log_message(f"{log_prefix_select}Precio base '{base_price}' para {selected_community_name} no es válido.")
        else: precio_base_var.set('')

        concepto_adicional = community_data.get('{{CONCEPTO+}}')
        if pd.notna(concepto_adicional):
             concepto_plus_var.set(str(concepto_adicional))
        else: concepto_plus_var.set('')

        precio_concepto_adicional = community_data.get('{{PRECIO_CONCEPTO}}')
        if pd.notna(precio_concepto_adicional):
            try: precio_concepto_plus_var.set(f"{Decimal(str(precio_concepto_adicional).replace(',', '.')):.2f}")
            except InvalidOperation: 
                precio_concepto_plus_var.set('')
                log_message(f"{log_prefix_select}Precio concepto adicional '{precio_concepto_adicional}' para {selected_community_name} no es válido.")
        else: precio_concepto_plus_var.set('')
        log_message(f"{log_prefix_select}Campos rellenados para: {selected_community_name}")

    else: # No community selected (e.g., combobox cleared)
        # When clearing the selection, we only reset the date and leave the invoice number as is.
        log_message(f"{log_prefix_select}Selección de comunidad borrada. El número de factura se mantiene.")

def _get_invoice_data_from_form():
    """
    Gathers all data from the UI form fields and enriches it with non-UI data
    from the loaded Excel file (e.g., CDAD, POST).
    """
    form_data = {
        "template_path": template_path_var.get(),
        "output_folder": output_folder_var.get(),
        "fecha_str": fecha_var.get(),
        "num_cliente": num_cliente_var.get(),
        "num_factura": num_factura_var.get(),
        "cif_val": cif_var.get(),
        "comunidad": comunidad_var.get(),
        "precio_base_str": precio_var.get(),
        "concepto_plus_str": concepto_plus_var.get(),
        "precio_concepto_plus_str": precio_concepto_plus_var.get(),
    }
    
    # Enrich with data not present in the form (CDAD, POST)
    community_name = form_data.get("comunidad")
    if community_name and community_name in PREDEFINED_COMMUNITIES:
        community_excel_data = PREDEFINED_COMMUNITIES[community_name]
        form_data['CDAD'] = community_excel_data.get('{{CDAD}}', 'no')
        form_data['POST'] = community_excel_data.get('{{POST}}', '')
        log_message(f"[GetData] Enriched form data for '{community_name}' with CDAD/POST.")
    
    return form_data

def _validate_and_prepare_context(invoice_data):
    required_fields = {
        "fecha_str": "Fecha Factura",
        "num_factura": "Número de Factura",
        "comunidad": "Comunidad de Propietarios",
        "precio_base_str": "Precio Base (€)"
    }
    for field, name in required_fields.items():
        if not invoice_data.get(field):
            err_msg = f"El campo '{name}' es obligatorio y no puede estar vacío."
            messagebox.showerror("Error de Validación", err_msg)
            log_message(f"Error en _validate_and_prepare_context: {err_msg}")
            return None

    try:
        actual_invoice_number_used = int(str(invoice_data['num_factura']).strip())
        if actual_invoice_number_used < 0:
            raise ValueError("El número de factura no puede ser negativo.")
    except (ValueError, TypeError) as e:
        err_msg = f"El 'Número de Factura' ('{invoice_data['num_factura']}') debe ser un número entero válido. Detalles: {e}"
        messagebox.showerror("Error de Validación", err_msg)
        return None

    try:
        date_obj = datetime.datetime.strptime(invoice_data['fecha_str'], '%d/%m/%Y')
        formatted_fecha_str = f"{date_obj.day} de {date_obj.strftime('%B').capitalize()} de {date_obj.year}"
    except (ValueError, TypeError):
        formatted_fecha_str = invoice_data['fecha_str']

    try:
        precio_base_str = str(invoice_data.get("precio_base_str", "0")).strip().replace(',', '.')
        precio_concepto_plus_str = str(invoice_data.get("precio_concepto_plus_str", "0")).strip().replace(',', '.')
        precio_base_decimal = Decimal(precio_base_str if precio_base_str else "0")
        precio_concepto_plus_decimal = Decimal(precio_concepto_plus_str if precio_concepto_plus_str else "0")
    except InvalidOperation as e:
        err_msg = f"Error de formato en precios. Base: '{precio_base_str}', Concepto+: '{precio_concepto_plus_str}'. Detalles: {e}"
        messagebox.showerror("Error de Formato de Precio", err_msg)
        return None

    # Calculate totals. The subtotal is the sum of the base price and the extra concept price.
    subtotal_decimal = precio_base_decimal + precio_concepto_plus_decimal
    iva_decimal = (subtotal_decimal * IVA_RATE).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    precio_final_decimal = subtotal_decimal + iva_decimal

    community_name = invoice_data['comunidad']
    community_details = PREDEFINED_COMMUNITIES.get(community_name)
    if community_details is None:
        # This is a company, not a community from the list
        pass

    is_community_flag = str(invoice_data.get('CDAD', 'no')).lower().strip() == 'si'

    # If it's a community, build the name with CIF. Otherwise, use the name directly.
    if is_community_flag:
        if not community_details:
            messagebox.showerror("Error de Datos", f"La '{community_name}' está marcada como comunidad (CDAD=si) pero no se encuentra en los datos cargados.")
            return None
        # Get CIF from the community details
        cif = str(community_details.get('CIF', '')).strip()
        full_community_name = f"{community_name} - {cif}" if cif else community_name
    else:
        full_community_name = community_name

    post_suffix = str(invoice_data.get('POST', ''))

    # The placeholder {{+1}} should contain "1" only if there is an extra concept.
    concepto_plus_content = invoice_data.get("concepto_plus_str", "").strip()

    context = {
        # Common fields
        '{{FECHA}}': formatted_fecha_str,
        '{{NUMERO_CLIENTE}}': invoice_data.get('num_cliente', ''),
        '{{NUMERO_FACTURA}}': str(actual_invoice_number_used),
        '{{COMUNIDAD_PROPIETARIOS}}': full_community_name,
        '{{PRECIO_BASE}}': f"{precio_base_decimal:.2f}€",
        '{{SUBTOTAL}}': f"{subtotal_decimal:.2f}€",
        '{{IVA}}': f"{iva_decimal:.2f}€",
        '{{PRECIO_FINAL}}': f"{precio_final_decimal:.2f}€",
        '{{CONCEPTO+}}': concepto_plus_content,
        '{{PRECIO_CONCEPTO}}': f"{precio_concepto_plus_decimal:.2f}€" if concepto_plus_content else "",
        '{{+1}}': "1" if concepto_plus_content else "",
        '{{PRECIO_BASE+1}}': f"{subtotal_decimal:.2f}€",
        '{{CONCEPTO}}': str(community_details.get('CONCEPTO', 'Mantenimiento')) if community_details else 'Servicios Profesionales',

        # Conditional fields: clear fields of the other type
                        '{{CIF}}': invoice_data.get('cif_val', ''),
        '{{DIREMP}}': str(invoice_data.get('DIREMP', '')) if not is_community_flag else '',

        '{{DIRECCION}}': str(community_details.get('DIRECCION', '')) if is_community_flag and community_details else '',
        '{{ADMINISTRADOR}}': str(community_details.get('ADMINISTRADOR', '')) if is_community_flag and community_details else '',
        '{{CONTACTO_ADMINISTRADOR}}': str(community_details.get('CONTACTO_ADMINISTRADOR', '')) if is_community_flag and community_details else '',
        '{{EMAIL_ADMINISTRADOR}}': str(community_details.get('EMAIL_ADMINISTRADOR', '')) if is_community_flag and community_details else '',
        '{{CODIGO_POSTAL}}': str(community_details.get('CODIGO_POSTAL', '')) if is_community_flag and community_details else '',
        '{{POST}}': post_suffix,
        '{{POBLACION}}': str(community_details.get('POBLACION', '')) if is_community_flag and community_details else '',
        '{{PROVINCIA}}': str(community_details.get('PROVINCIA', '')) if is_community_flag and community_details else '',
    }

    base_filename_parts = [str(actual_invoice_number_used), community_name]
    return context, is_community_flag, base_filename_parts, actual_invoice_number_used, f"{precio_final_decimal:.2f}"

def sanitize_filename(filename):
    """Remove characters that are invalid for Windows filenames."""
    return re.sub(r'[\\/:*?"<>|]', '', str(filename))

# ... (rest of the code remains the same)
def save_pdf():
    invoice_data = _get_invoice_data_from_form()
    if not invoice_data:
        return # Error messages are shown in the getter function

    validation_result = _validate_and_prepare_context(invoice_data)
    if validation_result is None: return

    context, is_community_flag, base_filename_parts, actual_invoice_number_as_int, precio_final_str = validation_result

    word_app = None
    try:
        log_message("Iniciando instancia de Word para factura individual...")
        word_app = win32com.client.Dispatch("Word.Application")
        word_app.Visible = False
        # Choose the correct template
        chosen_template_path = template_path if is_community_flag else company_template_path
        if not chosen_template_path:
            error_msg = f"No se ha seleccionado la plantilla para {'Comunidades' if is_community_flag else 'Empresas'}."
            log_message(f"Error: {error_msg}", 'error')
            messagebox.showerror("Plantilla Faltante", f"Por favor, seleccione una plantilla para {'Comunidades' if is_community_flag else 'Empresas'} antes de generar la factura.")
            return

        output_file_path, success, error_msg = _generate_invoice_file(
            word_app, chosen_template_path, output_folder, context, base_filename_parts
        )
        if success:
            save_last_invoice_number(actual_invoice_number_as_int)
            num_factura_var.set(str(actual_invoice_number_as_int + 1))
            generated_invoices.append({
                'invoice_num': context['{{NUMERO_FACTURA}}'],
                'community': context['{{COMUNIDAD_PROPIETARIOS}}'].replace('\n', ' '),
                'final_price': f"{precio_final_str} €",
                'path': output_file_path
            })
            refresh_invoice_list()
            messagebox.showinfo("Éxito", f"Factura guardada como:\n{os.path.basename(output_file_path)}")
        else:
            messagebox.showerror("Error en Generación", error_msg)
    except Exception as e:
        log_message(f"Error catastrófico en save_pdf: {e}")
        messagebox.showerror("Error Crítico", f"No se pudo generar la factura: {e}")
    finally:
        if word_app:
            word_app.Quit()
            log_message("Instancia de Word (individual) cerrada.")

def load_all_data_from_excel(excel_path):
    """Load all data from Excel file for batch processing."""
    if pd is None:
        messagebox.showerror("Error de Librería", "Pandas no está disponible. No se pueden cargar datos desde Excel.")
        return None
    
    if not excel_path or not os.path.exists(excel_path):
        messagebox.showerror("Error", "La ruta al archivo Excel no es válida.")
        return None
    
    try:
        # Robust read to avoid ndarray conversion issues
        df = read_excel_robust(excel_path)
        df.fillna('', inplace=True)
        
        # Normalize headers
        normalized_headers = {col: normalize_header_to_placeholder(col) for col in df.columns}
        df.rename(columns=normalized_headers, inplace=True)
        
        log_message(f"Datos cargados para procesamiento por lotes: {len(df)} filas desde {os.path.basename(excel_path)}")
        return df
        
    except Exception as e:
        error_msg = f"Error al cargar datos del Excel para procesamiento por lotes: {e}"
        log_message(error_msg)
        messagebox.showerror("Error de Carga", error_msg)
        return None

def process_all_communities():
    log_message("Iniciando proceso 'Procesar Todas'...")
    # Expert recommendation: Ensure no lingering Word instances are running. Using GetActiveObject is safer.
    try:
        log_message("[Debug] Comprobando si hay instancias de Word activas...")
        word_app_check = win32com.client.GetActiveObject("Word.Application")
        word_app_check.Quit()
        log_message("[Debug] Instancia de Word activa encontrada y cerrada.")
        time.sleep(1) # Give a moment for the process to terminate
    except Exception as e:
        # This is expected if Word is not running
        log_message("[Debug] No se encontraron instancias de Word activas. Todo correcto.")

    # Validate that all necessary paths and data are provided before starting the batch process.
    if not all([template_path, company_template_path, output_folder, fecha_var.get()]):
        messagebox.showerror("Error de Validación", "Por favor, asegúrese de haber seleccionado:\n\n- Plantilla para Comunidades\n- Plantilla para Empresas\n- Carpeta de Destino\n- Fecha de la Factura")
        return
    
    excel_path = excel_path_var.get()
    if not excel_path or not os.path.exists(excel_path):
        messagebox.showerror("Error", "La ruta al archivo Excel no es válida o no se ha seleccionado.")
        return

    all_data = load_all_data_from_excel(excel_path)
    if all_data is None or all_data.empty:
        return # Error message is shown in the loading function

    try:
        current_invoice_num_for_batch = int(num_factura_var.get())
    except ValueError:
        messagebox.showerror("Error de Número de Factura", "El número de factura inicial debe ser un entero válido.")
        return

    success_count, fail_count = 0, 0
    failures = []
    for index, row_data in all_data.iterrows():
        community_name_for_log = row_data.get('{{COMUNIDAD_PROPIETARIOS}}', 'N/A')
        try:
            # For batch processing, the invoice number is managed by the loop, not the form.
            invoice_num_for_this_community = str(current_invoice_num_for_batch)
            
            # Prepare invoice_data dict for validation
            current_invoice_data = {
                "template_path": template_path_var.get(), 
                "output_folder": output_folder_var.get(), 
                "fecha_str": fecha_var.get(),
                "num_factura": invoice_num_for_this_community, # Use the loop's counter
                "comunidad": community_name_for_log,
                "num_cliente": str(row_data.get('{{NUMERO_CLIENTE}}', '')),
                "cif_val": str(row_data.get('{{CIF}}', '')),
                "precio_base_str": str(row_data.get('{{PRECIO_BASE}}', '0.00')),
                "concepto_plus_str": str(row_data.get('{{CONCEPTO+}}', '')),
                "precio_concepto_plus_str": str(row_data.get('{{PRECIO_CONCEPTO}}', '0.00')),
                "CDAD": str(row_data.get('{{CDAD}}', 'no')),
                "POST": str(row_data.get('{{POST}}', '')),
                "DIREMP": str(row_data.get('{{DIREMP}}', ''))
            }

            validation_result = _validate_and_prepare_context(current_invoice_data)
            if validation_result is None:
                log_message(f"Error de validación para {community_name_for_log}. Saltando.")
                fail_count += 1
                continue

            context, is_community_flag, base_filename_parts, actual_invoice_number_as_int, precio_final_str = validation_result
            # Choose the correct template
            chosen_template_path = template_path if is_community_flag else company_template_path
            if not chosen_template_path:
                log_message(f"Error para '{community_name_for_log}': No se ha seleccionado la plantilla para {'Comunidades' if is_community_flag else 'Empresas'}. Saltando.", 'error')
                failures.append((community_name_for_log, f"Plantilla para {'Comunidades' if is_community_flag else 'Empresas'} no seleccionada."))
                fail_count += 1
                continue

            output_pdf_path, success, error_msg_gen = _generate_invoice_file(
                None, chosen_template_path, output_folder, context, base_filename_parts
            )

            if success:
                save_last_invoice_number(actual_invoice_number_as_int)
                success_count += 1
                generated_invoices.append({
                    "invoice_num": str(actual_invoice_number_as_int),
                    "community": context['{{COMUNIDAD_PROPIETARIOS}}'].replace('\n', ' '),
                    "final_price": f"{precio_final_str} €",
                    "path": output_pdf_path
                })
                current_invoice_num_for_batch += 1
            else:
                fail_count += 1
                log_message(f"Fallo al generar factura para {community_name_for_log}. Error: {error_msg_gen}")
        except Exception as e_inner:
            fail_count += 1
            log_message(f"Error inesperado procesando {community_name_for_log}: {e_inner}")

    refresh_invoice_list()
    num_factura_var.set(str(current_invoice_num_for_batch))

    summary_message = f"Proceso por lotes finalizado.\n\nFacturas generadas: {success_count}\nFacturas fallidas: {fail_count}"
    if failures:
        failure_details = "\n\nDetalles de los fallos:\n" + "\n".join([f"- {name}: {reason}" for name, reason in failures])
        summary_message += failure_details
    log_message(summary_message)
    messagebox.showinfo("Proceso Completado", summary_message)

def validate_xml(doc):
    try:
        etree.tostring(doc.element, encoding='unicode')
        log_message("[Debug] XML del documento es válido después del procesamiento.")
        return True
    except Exception as e:
        log_message(f"[ERROR] XML inválido después del procesamiento: {e}")
        return False

def _generate_invoice_file(word_app, template_path, output_folder, context, base_filename_parts):
    community_name_for_log = context.get('{{COMUNIDAD_PROPIETARIOS}}', 'ComunidadDesconocida').replace('\n', ' ')

    # --- Business Logic for Placeholders ---
    final_context = {}
    for key, value in context.items():
        if pd.isna(value) or str(value).strip().lower() == 'nan' or str(value).strip() == '':
            final_context[key] = ""
        else:
            final_context[key] = str(value)

    if final_context.get('{{CONCEPTO+}}', "") == "":
        final_context['{{+1}}'] = ""

    # --- Filename and Paths ---
    sanitized_parts = [sanitize_filename(part) for part in base_filename_parts]
    safe_filename_base = "_".join(filter(None, sanitized_parts))
    timestamp = datetime.datetime.now().strftime("%Y%m%d%H%M%S%f")
    temp_docx_filename = f"temp_{safe_filename_base}_{timestamp}.docx"
    temp_docx_path = os.path.join(output_folder, temp_docx_filename)
    final_pdf_filename = f"{safe_filename_base}.pdf"
    final_pdf_path = os.path.join(output_folder, final_pdf_filename)

    try:
        doc = Document(template_path)
        replace_placeholders_in_document(doc, final_context)
        
        if not validate_xml(doc):
            error_msg = f"Error de validación XML para {community_name_for_log}. No se generará el DOCX."
            log_message(error_msg, 'error')
            return None, False, error_msg

        doc.save(temp_docx_path)
        log_message(f'Archivo DOCX temporal guardado en: {temp_docx_path}', 'info')

        pdf_success, pdf_error_msg = convert_to_pdf(temp_docx_path, final_pdf_path)
        
        if pdf_success:
            log_message(f'Factura PDF generada con éxito: {final_pdf_path}', 'success')
            return final_pdf_path, True, ""
        else:
            log_message(f'Fallo en la conversión a PDF para {community_name_for_log}. Error: {pdf_error_msg}', 'error')
            return None, False, pdf_error_msg

    except Exception as e:
        error_msg = f'Error generando DOCX para {community_name_for_log}: {e}'
        log_message(error_msg, 'error')
        import traceback
        log_message(traceback.format_exc(), 'error')
        return None, False, error_msg
    finally:
        if os.path.exists(temp_docx_path):
            try:
                os.remove(temp_docx_path)
                log_message(f"Archivo temporal eliminado: {temp_docx_path}", 'debug')
            except Exception as e:
                log_message(f"Error al eliminar el archivo temporal {temp_docx_path}: {e}", 'error')


# --- Placeholder Replacement Engine (XML-based) ---

NAMESPACES = {
    'w': "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    'a': "http://schemas.openxmlformats.org/drawingml/2006/main",
    'pic': "http://schemas.openxmlformats.org/drawingml/2006/picture",
    'mc': "http://schemas.openxmlformats.org/markup-compatibility/2006",
    'wp': "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    'v': "urn:schemas-microsoft-com:vml",
    'wps': "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
}

def replace_text_in_xml_paragraph(p_element, context_dict, namespaces):
    """
    Replaces placeholders in a paragraph's XML, preserving style and handling multi-line text.
    It finds placeholders that may span multiple 'runs', replaces them with new runs that
    inherit the style of the original, and correctly inserts line breaks.
    """
    # This outer loop is to re-process the paragraph for multiple placeholders
    for placeholder, replacement_val in context_dict.items():
        # Loop to catch multiple instances of the same placeholder in the same paragraph
        while True:
            runs = p_element.findall('./w:r', namespaces)  # Use './' for direct children
            full_text = "".join(r.findtext('.//w:t', namespaces=namespaces) or "" for r in runs)

            if placeholder not in full_text:
                break # Move to next placeholder

            replacement_str = str(replacement_val if replacement_val is not None else "")
            lines = replacement_str.split('\n')

            start_index = full_text.find(placeholder)
            end_index = start_index + len(placeholder)

            # Identify runs involved in the placeholder
            current_pos = 0
            runs_in_placeholder = []
            first_run_of_placeholder = None

            for i, run in enumerate(runs):
                run_text = run.findtext('.//w:t', namespaces=namespaces) or ""
                run_len = len(run_text)
                if current_pos < end_index and current_pos + run_len > start_index:
                    runs_in_placeholder.append(run)
                    if first_run_of_placeholder is None:
                        first_run_of_placeholder = run
                current_pos += run_len

            if not runs_in_placeholder:
                continue

            # Combine styles from all runs in the placeholder to handle complex formatting
            style_run = first_run_of_placeholder
            combined_properties = etree.Element(qn('w:rPr'))
            for run in runs_in_placeholder:
                rpr = run.find('w:rPr', namespaces)
                if rpr is not None:
                    for prop in rpr:
                        # More sophisticated merging could be done here if needed
                        # For now, this overwrites properties, last-one-wins, which is often what's desired
                        existing_prop = combined_properties.find(prop.tag, namespaces)
                        if existing_prop is not None:
                            combined_properties.remove(existing_prop)
                        combined_properties.append(deepcopy(prop))

            run_properties = combined_properties if len(combined_properties) > 0 else None

            # Insert new runs with replaced text and formatting
            for i, line in enumerate(lines):
                new_run = etree.Element(qn('w:r'))
                if run_properties is not None:
                    new_run.append(deepcopy(run_properties))
                
                text_element = etree.Element(qn('w:t'))
                text_element.text = line
                text_element.set(qn('xml:space'), 'preserve') # Preserve whitespace
                new_run.append(text_element)
                style_run.addprevious(new_run)

                if i < len(lines) - 1:
                    br_run = etree.Element(qn('w:r'))
                    if run_properties is not None:
                        br_run.append(deepcopy(run_properties))
                    br_run.append(etree.Element(qn('w:br')))
                    style_run.addprevious(br_run)

            # Remove the old runs that formed the placeholder
            for run_to_remove in runs_in_placeholder:
                p_element.remove(run_to_remove)

def remove_empty_placeholder_paragraphs(doc, placeholder, context_dict, namespaces):
    """Removes paragraphs containing a specific placeholder if its replacement value is empty."""
    if not str(context_dict.get(placeholder, '')).strip():
        # Find all paragraphs in the main body
        for p in doc.paragraphs:
            if placeholder in p.text:
                p_element = p._p
                if p_element.getparent() is not None:
                    p_element.getparent().remove(p_element)

        # Find all paragraphs in tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        if placeholder in p.text:
                            p_element = p._p
                            if p_element.getparent() is not None:
                                p_element.getparent().remove(p_element)

        # Find all paragraphs in text boxes (headers/footers)
        for rel in doc.part.rels.values():
            if "header" in rel.target_ref or "footer" in rel.target_ref:
                part = rel.target_part
                # Access the element tree directly for modification
                tree = part.element
                for p_element in tree.findall('.//w:p', namespaces=namespaces):
                    p_text = "".join(p_element.itertext())
                    if placeholder in p_text:
                        if p_element.getparent() is not None:
                            p_element.getparent().remove(p_element)


def replace_placeholders_in_document(doc, context_dict):
    """Replaces all placeholders in the document by processing the underlying XML of each component."""
    # First, remove the entire paragraph if DIREMP is empty to avoid blank lines
    remove_empty_placeholder_paragraphs(doc, '{{DIREMP}}', context_dict, NAMESPACES)

    # Process main body paragraphs
    for p in doc.paragraphs:
        replace_text_in_xml_paragraph(p._p, context_dict, NAMESPACES)

    # Process tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_text_in_xml_paragraph(p._p, context_dict, NAMESPACES)

    # Process text boxes in the main body
    for textbox in doc.element.findall('.//w:txbxContent', namespaces=NAMESPACES):
        for p_element in textbox.findall('.//w:p', namespaces=NAMESPACES):
            replace_text_in_xml_paragraph(p_element, context_dict, NAMESPACES)

    # Process text boxes in headers/footers
    for rel in doc.part.rels.values():
        if "header" in rel.target_ref or "footer" in rel.target_ref:
            part = rel.target_part
            tree = part.element # Access the element tree directly for modification
            for textbox in tree.findall('.//w:txbxContent', namespaces=NAMESPACES):
                for p_element in textbox.findall('.//w:p', namespaces=NAMESPACES):
                    replace_text_in_xml_paragraph(p_element, context_dict, NAMESPACES)

def convert_to_pdf(docx_path, desired_pdf_path):
    """Convierte un archivo DOCX a PDF usando una instancia de Word y devuelve (éxito, mensaje_error)."""
    word_app = None
    doc = None
    try:
        word_app = win32.Dispatch('Word.Application')
        word_app.Visible = False

        abs_docx_path = os.path.abspath(docx_path)
        abs_pdf_path = os.path.abspath(desired_pdf_path)
        
        log_message(f"[Debug] Intentando abrir DOCX: {abs_docx_path}")
        doc = word_app.Documents.Open(abs_docx_path, ReadOnly=True)
        log_message(f"[Debug] DOCX abierto. Convirtiendo a PDF: {abs_pdf_path}")
        
        doc.SaveAs(abs_pdf_path, FileFormat=17) # 17 es el formato para PDF
        log_message(f"[Debug] PDF guardado exitosamente en: {abs_pdf_path}")
        return True, ""

    except pywintypes.com_error as e:
        error_details = f"Open.{e.args[2][5]}" if len(e.args) > 2 and len(e.args[2]) > 5 else str(e)
        log_message(f"[ERROR] Fallo al convertir {os.path.basename(docx_path)} a PDF: {error_details}", 'error')
        return False, f"Fallo en la conversión a PDF para {os.path.basename(docx_path)}. Error: {error_details}"
    except Exception as e:
        log_message(f"[ERROR] Error inesperado en convert_to_pdf: {e}", 'error')
        return False, f"Error inesperado durante la conversión de {os.path.basename(docx_path)}."
    finally:
        if doc:
            try:
                doc.Close(0) # 0 para no guardar cambios
            except Exception as e:
                log_message(f"[WARN] No se pudo cerrar el documento Word '{os.path.basename(docx_path)}': {e}", 'error')
        if word_app:
            try:
                word_app.Quit()
            except Exception as e:
                log_message(f"[WARN] No se pudo cerrar la instancia de Word: {e}", 'error')

def open_pdf(event):
    """Open the selected PDF file from the treeview."""
    selected_item_ids = invoice_tree.selection()
    if not selected_item_ids:
        return
    
    selected_item_id = selected_item_ids[0]
    item_values = invoice_tree.item(selected_item_id, 'values')
    invoice_num_selected = item_values[0]

    # Find the corresponding invoice path
    for invoice in generated_invoices:
        if invoice['invoice_num'] == invoice_num_selected:
            try:
                log_message(f"Abriendo PDF: {invoice['path']}")
                os.startfile(invoice['path'])
            except FileNotFoundError:
                messagebox.showerror("Error", f"El archivo no se encuentra en la ruta: {invoice['path']}")
            except Exception as e:
                messagebox.showerror("Error al abrir archivo", str(e))
            return

def refresh_invoice_list():
    """Clear and repopulate the invoice list treeview."""
    # Clear existing items
    for item in invoice_tree.get_children():
        invoice_tree.delete(item)
    # Add new items from the top (most recent first)
    for invoice in reversed(generated_invoices):
        invoice_tree.insert('', '0', values=(
            invoice['invoice_num'], 
            invoice['community'], 
            invoice['final_price'],
            invoice['path'] # Store path in a hidden way or just for the double-click event
        ))

def setup_ui():
    global app, log_text, invoice_tree, community_combobox
    global template_path_var, output_folder_var, excel_path_var, fecha_var, num_cliente_var, num_factura_var, cif_var, comunidad_var
    global precio_base_var, concepto_plus_var, precio_concepto_plus_var, cdad_var, post_var, diremp_var


    app = tk.Tk()
    app.title("Editor de Facturas PDF Avanzado")
    app.geometry("900x800")

    # Initialize all global StringVars after the Tk root window has been created
    template_path_var = tk.StringVar()
    output_folder_var = tk.StringVar()
    excel_path_var = tk.StringVar()
    fecha_var = tk.StringVar()
    num_cliente_var = tk.StringVar()
    num_factura_var = tk.StringVar()
    cif_var = tk.StringVar()
    comunidad_var = tk.StringVar()
    precio_base_var = tk.StringVar()
    concepto_plus_var = tk.StringVar()
    precio_concepto_plus_var = tk.StringVar()
    cdad_var = tk.StringVar()
    post_var = tk.StringVar()
    diremp_var = tk.StringVar()

    style = ttk.Style()
    style.theme_use('clam')

    controls_frame = ttk.Frame(app, padding="10")
    controls_frame.pack(fill=tk.X, pady=5)

    ttk.Button(controls_frame, text="Seleccionar Carpeta Destino", command=select_output_folder).pack(side=tk.LEFT, padx=5)
    ttk.Button(controls_frame, text="Cargar Comunidades (Excel)", command=load_communities_from_excel).pack(side=tk.LEFT, padx=5)
    
    main_paned_window = ttk.PanedWindow(app, orient=tk.VERTICAL)
    main_paned_window.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    input_outer_frame = ttk.Frame(main_paned_window, padding="5")
    input_frame = ttk.LabelFrame(input_outer_frame, text="Datos de la Factura", padding="10")
    input_frame.pack(fill=tk.BOTH, expand=True)
    
    input_frame.columnconfigure(1, weight=1)
    input_frame.columnconfigure(3, weight=1)

    row_idx = 0
    # Community Template
    ttk.Label(input_frame, text="Plantilla (Comunidades):").grid(row=row_idx, column=0, sticky=tk.W, pady=2, padx=5)
    template_label = ttk.Label(input_frame, text="No seleccionada", style="Path.TLabel")
    template_label.grid(row=row_idx, column=1, sticky=tk.EW, pady=2, padx=5)
    ttk.Button(input_frame, text="Seleccionar...", command=lambda: select_community_template_file(template_label)).grid(row=row_idx, column=2, padx=5, pady=2)
    row_idx += 1

    # Company Template
    ttk.Label(input_frame, text="Plantilla (Empresas):").grid(row=row_idx, column=0, sticky=tk.W, pady=2, padx=5)
    company_template_label = ttk.Label(input_frame, text="No seleccionada", style="Path.TLabel")
    company_template_label.grid(row=row_idx, column=1, sticky=tk.EW, pady=2, padx=5)
    ttk.Button(input_frame, text="Seleccionar...", command=lambda: select_company_template_file(company_template_label)).grid(row=row_idx, column=2, padx=5, pady=2)
    row_idx += 1
    ttk.Label(input_frame, text="Carpeta Destino:").grid(row=row_idx, column=0, sticky=tk.W, pady=2, padx=5)
    ttk.Entry(input_frame, textvariable=output_folder_var, state='readonly').grid(row=row_idx, column=1, columnspan=3, sticky=tk.EW, pady=2, padx=5)
    row_idx += 1

    ttk.Separator(input_frame, orient=tk.HORIZONTAL).grid(row=row_idx, column=0, columnspan=4, sticky='ew', pady=10)
    row_idx += 1

    ttk.Label(input_frame, text="Comunidad (Excel):").grid(row=row_idx, column=0, sticky=tk.W, pady=3, padx=5)
    community_combobox = ttk.Combobox(input_frame, values=[], state='readonly', width=35)
    community_combobox.grid(row=row_idx, column=1, sticky=tk.EW, pady=3, padx=5)
    community_combobox.bind("<<ComboboxSelected>>", on_community_select)
    ttk.Button(input_frame, text="Limpiar Selección", command=lambda: clear_community_fields(clear_combobox=True)).grid(row=row_idx, column=2, padx=5, pady=3)
    row_idx += 1
    
    field_labels = [
        "Fecha Factura (dd/mm/yyyy):", "Número de Cliente:", "Número de Factura:",
        "CIF/NIF:", "Comunidad de Propietarios:", "Precio Base (€):",
        "Concepto Adicional:", "Precio Concepto Adicional (€):"
    ]
    # Crear los campos de entrada y asociarlos con sus StringVars
    # Guardar referencias a los widgets Entry y a las StringVars si es necesario
    # Por ahora, las StringVars se declaran globales y se acceden directamente donde se necesiten.
    # Los widgets Entry también se declaran globales por si se necesita manipular el widget directamente (ej. estado, foco).

    # Definir una lista de tuplas: (label_text, tk.StringVar_instance)
    fields_data = [
        ("Fecha Factura (dd/mm/yyyy):", fecha_var),
        ("Número de Cliente:", num_cliente_var),
        ("Número de Factura:", num_factura_var),
        ("CIF/NIF:", cif_var),
        ("Comunidad de Propietarios:", comunidad_var),
        ("Precio Base (€):", precio_base_var),
        ("Concepto Adicional:", concepto_plus_var),
        ("Precio Concepto Adicional (€):", precio_concepto_plus_var)
    ]

    # Crear una lista para mantener las referencias a los widgets Entry si es necesario
    # Esto es opcional si solo interactúas a través de las StringVars
    for i, (label_text, var) in enumerate(fields_data):
        col_offset = 0
        current_row = row_idx + i
        ttk.Label(input_frame, text=label_text).grid(row=current_row, column=col_offset, sticky=tk.W, pady=3, padx=5)
        entry = ttk.Entry(input_frame, textvariable=var)
        entry.grid(row=current_row, column=col_offset + 1, sticky=tk.EW, pady=3, padx=5)
    
    row_idx += len(field_labels)
    
    action_buttons_frame = ttk.Frame(input_frame)
    action_buttons_frame.grid(row=row_idx, column=0, columnspan=4, pady=10, sticky='ew')
    action_buttons_frame.columnconfigure(0, weight=1)
    action_buttons_frame.columnconfigure(1, weight=1)

    ttk.Button(action_buttons_frame, text="Generar Factura Individual", command=save_pdf, style='Accent.TButton').pack(side=tk.LEFT, padx=10, expand=True, fill=tk.X)
    ttk.Button(action_buttons_frame, text="Procesar Todas las Comunidades", command=process_all_communities, style='Accent.TButton').pack(side=tk.LEFT, padx=10, expand=True, fill=tk.X)
    style.configure('Accent.TButton', font=('Helvetica', 10, 'bold'), foreground='white', background='#0078D7')

    main_paned_window.add(input_outer_frame, weight=3)

    invoice_list_outer_frame = ttk.Frame(main_paned_window, padding="5")
    invoice_list_frame = ttk.LabelFrame(invoice_list_outer_frame, text="Facturas Generadas", padding="10")
    invoice_list_frame.pack(fill=tk.BOTH, expand=True)

    columns = ("invoice_num", "community", "final_price", "path")
    invoice_tree = ttk.Treeview(invoice_list_frame, columns=columns, show="headings")
    
    invoice_tree.heading("invoice_num", text="Nº Factura")
    invoice_tree.heading("community", text="Comunidad")
    invoice_tree.heading("final_price", text="Total (€)")
    invoice_tree.heading("path", text="Ruta Archivo")

    invoice_tree.column("invoice_num", width=100, stretch=tk.NO, anchor='w')
    invoice_tree.column("community", width=250, stretch=tk.YES, anchor='w')
    invoice_tree.column("final_price", width=100, stretch=tk.NO, anchor='e')
    invoice_tree.column("path", width=300, stretch=tk.YES, anchor='w')

    tree_scrollbar = ttk.Scrollbar(invoice_list_frame, orient="vertical", command=invoice_tree.yview)
    invoice_tree.configure(yscrollcommand=tree_scrollbar.set)
    tree_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    invoice_tree.pack(fill=tk.BOTH, expand=True)
    
    invoice_tree.bind("<Double-1>", open_pdf)
    main_paned_window.add(invoice_list_outer_frame, weight=2)

    log_outer_frame = ttk.Frame(main_paned_window, padding="5")
    log_frame = ttk.LabelFrame(log_outer_frame, text="Registro de Actividad", padding="10")
    log_frame.pack(fill=tk.BOTH, expand=True)

    log_text = scrolledtext.ScrolledText(log_frame, height=10, wrap=tk.WORD, relief=tk.SUNKEN, borderwidth=1)
    log_text.pack(fill=tk.BOTH, expand=True)
    main_paned_window.add(log_outer_frame, weight=1)

    set_current_date()
    if community_combobox:
        community_combobox['values'] = ['(Cargar Excel para ver comunidades)']
        community_combobox.set('(Cargar Excel para ver comunidades)')
    
    log_message("Aplicación iniciada. Cargue comunidades y seleccione plantilla/destino.")
    return app # Return the app instance so it can be used globally

if __name__ == "__main__":
    if pd is None:
        print("Pandas no está disponible. La aplicación no puede funcionar sin esta librería.")
        root_check = tk.Tk()
        root_check.withdraw()
        messagebox.showerror("Error Crítico", "La librería 'pandas' es esencial y no se pudo cargar. La aplicación se cerrará.")
        root_check.destroy()
    else:
        # --- Explicit Log File Check ---
        try:
            # Ensure the directory exists
            log_dir = os.path.dirname(LOG_FILE_PATH)
            os.makedirs(log_dir, exist_ok=True)
            # Try to open the log file in append mode to create it if it doesn't exist.
            with open(LOG_FILE_PATH, "a", encoding="utf-8") as f:
                pass # Just to check if we can open/create it
        except Exception as e:
            # If we can't even create the log file, we must show a critical error and exit.
            import tkinter as tk
            from tkinter import messagebox
            root = tk.Tk()
            root.withdraw() # Hide the main window
            messagebox.showerror(
                "Error Crítico de Archivos",
                f"No se pudo crear o acceder al archivo de registro necesario para operar.\n\n"
                f"Ruta: {LOG_FILE_PATH}\n"
                f"Error: {e}\n\n"
                f"Por favor, verifica los permisos de escritura en la carpeta del programa."
            )
            exit() # Exit the application if logging is not possible.

        log_message("--- APPLICATION START ---") # Cascade: Added early test log
        log_message(f"[DEBUG] Attempting to log to: {LOG_FILE_PATH}") # Cascade: Added early test log
        try:
            # Set locale to Spanish for month names. 'es_ES' for Linux/macOS, 'Spanish' for Windows.
            locale.setlocale(locale.LC_TIME, 'es_ES.UTF-8')
        except locale.Error:
            try:
                locale.setlocale(locale.LC_TIME, 'Spanish')
            except locale.Error:
                log_message("ADVERTENCIA: No se pudo establecer la configuración regional en español. Los nombres de los meses pueden aparecer en inglés.")
        
        load_last_invoice_number() # Load the last invoice number at startup
        app = setup_ui() # Initialize the UI and get the app instance
        if app:
            app.mainloop() # Start the Tkinter event loop
