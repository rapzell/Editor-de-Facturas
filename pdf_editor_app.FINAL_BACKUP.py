import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import os
import re
import datetime
import platform
import subprocess
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from docx import Document
import time
import win32com.client
import locale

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
LOG_FILE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'app_errors.log')

def log_message(message):
    """Appends a timestamped message to the log file and the UI log widget."""
    # Log to file
    try:
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        full_message = f"{timestamp} - {message}\n"
        with open(LOG_FILE_PATH, 'a', encoding='utf-8') as f:
            f.write(full_message)
    except Exception as e:
        print(f"Error writing to log file: {e}")
        print(f"Original log message: {message}")

    # Log to UI widget, if it exists and is initialized
    if 'log_text' in globals() and log_text and log_text.winfo_exists():
        try:
            timestamp_ui = datetime.datetime.now().strftime("%H:%M:%S")
            log_text.insert(tk.END, f"[{timestamp_ui}] {message}\n")
            log_text.see(tk.END)
        except Exception as e:
            print(f"Error writing to UI log: {e}")


# --- Global Variables & Initial Config ---
PREDEFINED_COMMUNITIES = {}
generated_invoices = []
IVA_RATE = Decimal('0.21')

# --- UI Element Globals (to be initialized in UI setup) ---
log_text = None
community_combobox = None
template_path_var = None
output_folder_var = None
fecha_entry = None
num_cliente_entry = None
num_factura_entry = None
cif_entry = None
comunidad_entry = None
precio_entry = None
concepto_plus_entry = None
precio_concepto_plus_entry = None
invoice_tree = None
app = None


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
def log_message(message):
    if log_text and log_text.winfo_exists():
        log_text.insert(tk.END, message + "\n")
        log_text.see(tk.END)
    else:
        print(message) # Fallback if GUI not ready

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
    return re.sub(r'[\\/*?%:\"<>|]', "", str(filename)).replace(":", "-")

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
def select_template():
    filepath = filedialog.askopenfilename(
        title="Seleccionar plantilla DOCX",
        filetypes=(("Word Document", "*.docx"), ("All files", "*.*"))
    )
    if filepath and template_path_var:
        template_path_var.set(filepath)
        log_message(f"Plantilla seleccionada: {filepath}")

def select_output_folder():
    folderpath = filedialog.askdirectory(title="Seleccionar carpeta de destino para PDFs")
    if folderpath and output_folder_var:
        output_folder_var.set(folderpath)
        log_message(f"Carpeta de destino seleccionada: {folderpath}")

def load_communities_from_excel():
    if pd is None:
        messagebox.showerror("Error de Librería", "Pandas no está disponible. No se pueden cargar comunidades desde Excel.")
        return

    default_excel_path = os.path.normpath("C:/Users/David/Desktop/PROGRAMAR/EDITOR DE FACTURAS PDF/Lista de comunidades.xlsx")
    initial_dir = os.path.dirname(default_excel_path) if os.path.exists(os.path.dirname(default_excel_path)) else os.path.expanduser("~")
    
    excel_path = filedialog.askopenfilename(
        title="Seleccionar archivo Excel de comunidades",
        initialdir=initial_dir,
        initialfile=os.path.basename(default_excel_path),
        filetypes=(("Archivos Excel", "*.xlsx *.xls"), ("Todos los archivos", "*.*"))
    )

    if not excel_path:
        log_message("Carga de comunidades desde Excel cancelada.")
        return

    try:
        df = pd.read_excel(excel_path, dtype=str) # Read all as string initially
        df.fillna('', inplace=True) # CRITICAL: Replace all NaN values with empty strings to prevent 'nan' string errors.
        log_message(f"Archivo Excel cargado y sanitizado (NaN -> ''): {excel_path}")
        
        global PREDEFINED_COMMUNITIES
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
        messagebox.showerror("Error al leer Excel", f"No se pudo leer el archivo Excel: {e}")
        log_message(f"Error al leer Excel '{excel_path}': {e}")


def on_community_select(event):
    global fecha_var, num_factura_var, cif_var, num_cliente_var, comunidad_var, precio_var, concepto_plus_var, precio_concepto_plus_var
    log_prefix_select = "[GUI (Select)] "

    selected_community_name = community_combobox.get()

    # Clear relevant StringVars, but keep the invoice number
    for var in [cif_var, num_cliente_var, precio_var, concepto_plus_var, precio_concepto_plus_var, comunidad_var]:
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
            try: precio_var.set(f"{Decimal(str(base_price).replace(',', '.')):.2f}")
            except InvalidOperation: 
                precio_var.set('')
                log_message(f"{log_prefix_select}Precio base '{base_price}' para {selected_community_name} no es válido.")
        else: precio_var.set('')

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
    num_factura_from_ui = num_factura_var.get()
    log_message(f"[FormGetData] Valor de UI 'Número de Factura': '{num_factura_from_ui}'")

    data = {
        "template_path": template_path_var.get(),
        "output_folder": output_folder_var.get(),
        "fecha_str": fecha_entry.get(),
        "num_cliente": num_cliente_entry.get(),
        "num_factura": num_factura_from_ui,
        "cif_val": cif_entry.get(),
        "comunidad": comunidad_entry.get(),
        "precio_base_str": precio_entry.get(),
        "concepto_plus_text": concepto_plus_entry.get(),
        "precio_concepto_plus_str": precio_concepto_plus_entry.get()
    }
    return data

def _validate_and_prepare_context(invoice_data):
    # Validate required fields from invoice_data
    required_field_keys = [
        "template_path", "output_folder", "fecha_str", "num_cliente",
        "num_factura", "cif_val", "comunidad", "precio_base_str"
    ]
    if not all(invoice_data.get(key) for key in required_field_keys):
        messagebox.showerror("Error de Validación", "Faltan campos obligatorios. Por favor, complete todos los campos requeridos.")
        log_message("Error en _validate_and_prepare_context: Faltan campos obligatorios en invoice_data.")
        return None

    # --- Invoice Number Validation (explicit) ---
    raw_num_factura_from_data = invoice_data.get("num_factura")
    log_message(f"[ValidateCtx] Raw 'num_factura' recibido de invoice_data: '{raw_num_factura_from_data}'")

    if not raw_num_factura_from_data or not str(raw_num_factura_from_data).strip():
        messagebox.showerror("Error de Validación", "El campo 'Número de Factura' no puede estar vacío.")
        log_message("Error en _validate_and_prepare_context: 'Número de Factura' está vacío.")
        return None
    
    validated_invoice_num_str = str(raw_num_factura_from_data).strip()
    invoice_num_as_int = -1 # Default to an invalid number to ensure it's set

    try:
        invoice_num_as_int = int(validated_invoice_num_str)
        if invoice_num_as_int < 0:
             messagebox.showerror("Error de Validación", f"El 'Número de Factura' ('{validated_invoice_num_str}') no puede ser negativo.")
             log_message(f"Error en _validate_and_prepare_context: 'Número de Factura' ('{validated_invoice_num_str}') es negativo.")
             return None
    except ValueError:
        messagebox.showerror("Error de Validación", f"El 'Número de Factura' ('{validated_invoice_num_str}') debe ser un número entero válido (por ejemplo, 1, 2, 100). No debe contener decimales, letras u otros caracteres.")
        log_message(f"Error en _validate_and_prepare_context: 'Número de Factura' ('{validated_invoice_num_str}') no es un entero válido.")
        return None

    log_message(f"[ValidateCtx] 'Número de Factura' validado como entero: {invoice_num_as_int} (desde string '{validated_invoice_num_str}')")

    # --- Date Formatting ---
    original_fecha_str = invoice_data.get('fecha_str', '')
    formatted_fecha_str = original_fecha_str  # Default to original if parsing fails
    try:
        # Parse date from DD/MM/YYYY format
        date_obj = datetime.datetime.strptime(original_fecha_str, '%d/%m/%Y')
        # Format to "DD de Month de YYYY" using the locale's month name
        day = date_obj.day
        month_name = date_obj.strftime('%B')
        year = date_obj.year
        formatted_fecha_str = f"{day} de {month_name.capitalize()} de {year}"
        log_message(f"Fecha formateada a: '{formatted_fecha_str}'")
    except (ValueError, TypeError):
        log_message(f"ADVERTENCIA: No se pudo analizar la fecha '{original_fecha_str}'. Se utilizará el formato original.")

    # Price conversion and sanitization
    raw_precio_base_str = str(invoice_data.get("precio_base_str", "0")).strip().replace(',', '.')
    raw_precio_concepto_plus_str = str(invoice_data.get("precio_concepto_plus_str", "")).strip().replace(',', '.')

    final_precio_base_for_decimal = raw_precio_base_str if raw_precio_base_str else "0"
    final_precio_concepto_plus_for_decimal = raw_precio_concepto_plus_str if raw_precio_concepto_plus_str else "0"

    log_message(f"[DecimalInput] Attempting Decimal conversion. Base_str: '{final_precio_base_for_decimal}', Concepto_str: '{final_precio_concepto_plus_for_decimal}'")
    try:
        precio_base_decimal = Decimal(final_precio_base_for_decimal)
        precio_concepto_plus_decimal = Decimal(final_precio_concepto_plus_for_decimal)
    except InvalidOperation as e:
        err_msg = f"Error de formato en precios. Base: '{final_precio_base_for_decimal}', Concepto+: '{final_precio_concepto_plus_for_decimal}'. Detalles: {e}"
        messagebox.showerror("Error de Formato de Precio", err_msg)
        log_message(f"Error en _validate_and_prepare_context: {err_msg}")
        return None

    # Calculate financial values
    precio_total_base = precio_base_decimal + precio_concepto_plus_decimal
    iva_decimal = (precio_total_base * IVA_RATE).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    precio_final_decimal = precio_total_base + iva_decimal
    log_message(f"[CalcFinance REPR] Base: {precio_base_decimal!r}, Concepto+: {precio_concepto_plus_decimal!r}, Subtotal: {precio_total_base!r}, IVA: {iva_decimal!r}, Final: {precio_final_decimal!r}")

    # Get community details
    community_name_from_invoice_data = invoice_data["comunidad"]
    community_details = PREDEFINED_COMMUNITIES.get(community_name_from_invoice_data)
    if community_details is None:
        err_msg = f"No se encontraron detalles para la comunidad: '{community_name_from_invoice_data}'. Asegúrese de que está cargada desde el Excel."
        messagebox.showerror("Error de Datos de Comunidad", err_msg)
        log_message(f"Error en _validate_and_prepare_context: {err_msg}")
        return None

    # Use the validated integer for operations and its string form for the PDF context
    # invoice_num_as_int is already validated by this point.
    final_numero_factura_str = str(invoice_num_as_int) # This is the string form of the validated integer
    log_message(f"[InvNumGen] Nº Factura para esta generación (validado): {final_numero_factura_str}")

    # Assemble the context dictionary for template replacement
    context = {
        '{{FECHA}}': formatted_fecha_str,
        '{{NUMERO_CLIENTE}}': str(invoice_data.get('num_cliente', '')),
        '{{NUMERO_FACTURA}}': final_numero_factura_str,
        '{{CIF}}': str(invoice_data.get('cif_val', '')),
        '{{COMUNIDAD_PROPIETARIOS}}': str(invoice_data['comunidad']),
        '{{CONCEPTO+}}': str(invoice_data.get('concepto_plus_str', '')),
        '{{PRECIO_BASE}}': f"{precio_base_decimal:.2f}",
        '{{PRECIO_CONCEPTO}}': f"{precio_concepto_plus_decimal:.2f}",
        '{{SUBTOTAL}}': f"{precio_total_base:.2f}",
        '{{IVA}}': f"{iva_decimal:.2f}",
        '{{PRECIO_FINAL}}': f"{precio_final_decimal:.2f}",
        '{{DIRECCION}}': str(community_details.get('{{DIRECCION}}', '')),
        '{{ADMINISTRADOR}}': str(community_details.get('{{ADMINISTRADOR}}', '')),
        '{{CONTACTO_ADMINISTRADOR}}': str(community_details.get('{{CONTACTO_ADMINISTRADOR}}', '')),
        '{{EMAIL_ADMINISTRADOR}}': str(community_details.get('{{EMAIL_ADMINISTRADOR}}', '')),
        '{{CODIGO_POSTAL}}': str(community_details.get('{{CODIGO_POSTAL}}', '')),
        '{{POBLACION}}': str(community_details.get('{{POBLACION}}', '')),
        '{{PROVINCIA}}': str(community_details.get('{{PROVINCIA}}', '')),
        '{{CONCEPTO}}': str(community_details.get('{{CONCEPTO}}', 'Mantenimiento'))
    }

    base_filename_parts = [
        invoice_data['fecha_str'].replace('/', '-'),  # Keep original format for filename
        final_numero_factura_str,
        invoice_data['comunidad']
    ]
    
    log_message(f"[ContextReady] Contexto preparado. Nº Factura: {final_numero_factura_str}. Precio Final: {context['{{PRECIO_FINAL}}']}")
    log_message(f"[FilenameParts] Partes del nombre de archivo: {base_filename_parts}")

    # Ensure correct return order: integer invoice number, then string representation of final price
    return context, base_filename_parts, invoice_num_as_int, f"{precio_final_decimal:.2f}" # This was already the intended order. Re-asserting for clarity and to ensure tool applies it if it was previously missed.

def save_pdf():
    invoice_data = _get_invoice_data_from_form()
    if not invoice_data:
        return

    validation_result = _validate_and_prepare_context(invoice_data)
    if validation_result is None:
        return
    
    # Ensure correct unpacking: actual_invoice_number_as_int should receive invoice_num_as_int (the integer)
    context, base_filename_parts, actual_invoice_number_as_int, precio_final_str = validation_result # This was already the intended unpacking. Re-asserting.

    output_file_path, error_msg = _generate_invoice_file(
        invoice_data['template_path'],
        invoice_data['output_folder'],
        context,
        base_filename_parts
    )

    if output_file_path:
        # actual_invoice_number_as_int IS THE INTEGER INVOICE NUMBER (e.g., 0, 1, 672)
        save_last_invoice_number(actual_invoice_number_as_int) 
        log_message(f"[SavePdf] Called save_last_invoice_number with: {actual_invoice_number_as_int} (type: {type(actual_invoice_number_as_int)})")

        # Auto-increment invoice number in UI for next use, based on the processed int
        next_num_for_ui = actual_invoice_number_as_int + 1
        num_factura_var.set(str(next_num_for_ui))
        log_message(f"[InvNum] UI actualizada al siguiente número de factura: {next_num_for_ui}")

        generated_invoices.append({
            'invoice_num': context['{{NUMERO_FACTURA}}'],
            'community': context['{{COMUNIDAD_PROPIETARIOS}}'],
            'final_price': precio_final_str,
            'path': output_file_path
        })
        refresh_invoice_list()
        log_message(f"Factura guardada con éxito: {output_file_path}")
        messagebox.showinfo("Éxito", f"Factura generada y guardada como:\n{os.path.basename(output_file_path)}")
    else:
        if error_msg:
            messagebox.showerror("Error en la Generación de PDF", error_msg)

def refresh_invoice_list():
    if not invoice_tree: return
    for item in invoice_tree.get_children():
        invoice_tree.delete(item)
    for inv in generated_invoices:
        invoice_tree.insert('', tk.END, values=(inv["invoice_num"], inv["community"], inv["final_price"], inv["path"]))

def open_pdf(event):
    if not invoice_tree: return
    try:
        selected_item = invoice_tree.selection()[0] # Get selected item
        item_data = invoice_tree.item(selected_item)
        pdf_path = item_data['values'][3] # Path is the 4th value
        
        if os.path.exists(pdf_path):
            log_message(f"Abriendo PDF: {pdf_path}")
            if platform.system() == "Windows":
                os.startfile(pdf_path)
            elif platform.system() == "Darwin": # macOS
                subprocess.call(["open", pdf_path])
            else: # Linux and other OSes
                subprocess.call(["xdg-open", pdf_path])
        else:
            messagebox.showerror("Error", f"Archivo PDF no encontrado: {pdf_path}")
            log_message(f"Error: Archivo PDF no encontrado en {pdf_path}")
    except IndexError: # No item selected
        pass 
    except Exception as e:
        messagebox.showerror("Error al abrir PDF", str(e))
        log_message(f"Error al abrir PDF: {e}")


def _generate_invoice_file(template_path, output_folder, context, base_filename_parts):
    community_name_for_log = context.get('{{COMUNIDAD_PROPIETARIOS}}', 'ComunidadDesconocida')
    safe_comunidad_fn = sanitize_filename(community_name_for_log)
    
    timestamp = datetime.datetime.now().strftime("%Y%m%d%H%M%S%f")
    temp_docx_filename = f"temp_{safe_comunidad_fn}_{timestamp}.docx"
    temp_docx_path = os.path.join(output_folder, temp_docx_filename)
    
    final_pdf_filename = "_-_-".join(filter(None, base_filename_parts)) + ".pdf"
    output_pdf_path = os.path.join(output_folder, final_pdf_filename)

    pdf_conversion_successful = False
    error_msg = ""
    try:
        log_message(f"[{community_name_for_log}] Cargando plantilla: {os.path.basename(template_path)}")
        if app: app.update_idletasks()
        
        document = Document(template_path)
        log_message(f"[{community_name_for_log}] Plantilla cargada. Reemplazando placeholders...")
        if app: app.update_idletasks()

        # --- Definitive replacement logic that handles split runs ---

        # 1. Find all unique placeholders in the document using a robust method.
        all_placeholders = set()
        for p in document.paragraphs:
            full_para_text = "".join(run.text for run in p.runs)
            all_placeholders.update(re.findall(r"(\{\{.*?\}\})", full_para_text))
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        full_para_text = "".join(run.text for run in p.runs)
                        all_placeholders.update(re.findall(r"(\{\{.*?\}\})", full_para_text))

        # 2. Create a final context, defaulting all placeholders to empty strings.
        final_context = {p: '' for p in all_placeholders}
        final_context.update(context)

        # 3. Define a robust replacement function.
        def replace_text_in_paragraph(paragraph, context):
            full_text = "".join(run.text for run in paragraph.runs)
            if '{{' not in full_text:
                return

            # Use a replacer function with re.sub for a robust, single-pass replacement.
            def replacer(match):
                return str(context.get(match.group(0), ''))

            modified_text = re.sub(r'(\{\{.*?\}\})', replacer, full_text)

            # Only rewrite the paragraph if the text has actually changed.
            if modified_text != full_text:
                # A safe way to replace paragraph text without losing formatting.
                # Set the text of the first run to the new text.
                # Clear the text of all subsequent runs.
                if paragraph.runs:
                    # Set the full text on the first run
                    paragraph.runs[0].text = modified_text
                    # Clear all other runs
                    for run in paragraph.runs[1:]:
                        run.text = ''
                # If there are no runs, add a new one (edge case)
                elif modified_text:
                    paragraph.add_run(modified_text)

        # 4. Apply the replacement to all paragraphs in the document.
        for p in document.paragraphs:
            replace_text_in_paragraph(p, final_context)

        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        replace_text_in_paragraph(p, final_context)
        
        log_message(f"[{community_name_for_log}] Placeholders reemplazados. Guardando DOCX temporal: {temp_docx_filename}")
        if app: app.update_idletasks()
        document.save(temp_docx_path)
        
        log_message(f"[{community_name_for_log}] DOCX temporal guardado. Convirtiendo a PDF...")
        if app: app.update_idletasks()
        
        pdf_path = convert_to_pdf(temp_docx_path, output_folder)
        log_message(f"[{community_name_for_log}] PDF guardado en: {os.path.basename(pdf_path)}")
        pdf_conversion_successful = True
        return pdf_path, True, None

    except Exception as e:
        error_msg = str(e)
        log_message(f"ERROR al generar factura para {community_name_for_log}: {error_msg}")
        if 'convert' in error_msg.lower() or 'win32com' in error_msg.lower() or 'libreoffice' in error_msg.lower():
            return temp_docx_path, False, f"ERROR DURANTE LA CONVERSIÓN A PDF: {error_msg}"
        return None, False, error_msg
    finally:
        if os.path.exists(temp_docx_path):
            if pdf_conversion_successful or ("DURANTE LA CONVERSIÓN A PDF" not in error_msg.upper()):
                try:
                    os.remove(temp_docx_path)
                except OSError as e_os:
                    log_message(f"ADVERTENCIA: No se pudo eliminar el DOCX temporal '{temp_docx_path}': {e_os}")
            elif "DURANTE LA CONVERSIÓN A PDF" in error_msg.upper():
                 log_message(f"INFO: DOCX temporal '{temp_docx_path}' conservado debido a error de conversión a PDF.")


def convert_to_pdf(docx_path, output_folder):
    pdf_path = os.path.join(output_folder, os.path.splitext(os.path.basename(docx_path))[0] + '.pdf')
    word = None  # Initialize to None
    doc = None   # Initialize to None
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(os.path.abspath(docx_path))
        doc.SaveAs(os.path.abspath(pdf_path), FileFormat=17) # 17 es el formato para PDF
        log_message(f"PDF guardado (antes de cerrar doc) en: {pdf_path}") # Log antes de cerrar
    except Exception as e:
        log_message(f"ERROR al convertir {docx_path} a PDF: {e}")
        # No retornamos None inmediatamente, intentamos cerrar y quitar en finally
        raise # Re-lanza la excepción para que la función llamante sepa del error
    finally:
        try:
            if doc is not None:
                doc.Close(False)
                log_message(f"Documento Word '{os.path.basename(docx_path)}' cerrado.")
        except Exception as e:
            log_message(f"Error al cerrar documento Word '{os.path.basename(docx_path)}': {e}")
        
        try:
            if word is not None:
                word.Quit()
                log_message("Aplicación Word cerrada.")
                time.sleep(0.2) # Pequeño retardo para permitir que Word libere el archivo
        except Exception as e:
            log_message(f"Error al cerrar aplicación Word: {e}")

        # Intenta eliminar el archivo DOCX temporal
        try:
            if os.path.exists(docx_path):
                os.remove(docx_path)
                log_message(f"DOCX temporal '{docx_path}' eliminado.")
        except Exception as e:
            log_message(f"ADVERTENCIA: No se pudo eliminar el DOCX temporal '{docx_path}': {e}")
    return pdf_path # Retorna pdf_path si todo fue bien hasta SaveAs


def process_all_communities():
    log_message("Iniciando proceso 'Procesar Todas'...")
    template_path = template_path_var.get()
    output_folder = output_folder_var.get()
    base_fecha_str = fecha_entry.get()

    # Get starting invoice number from UI
    try:
        current_invoice_num_for_batch = int(num_factura_var.get()) 
        if current_invoice_num_for_batch < 0:
            messagebox.showerror("Error de Número de Factura", "El número de factura inicial para el lote no puede ser negativo.")
            log_message("Error en process_all_communities: Número de factura inicial negativo.")
            return
    except ValueError:
        messagebox.showerror("Error de Número de Factura", "El número de factura inicial para el lote debe ser un entero válido.")
        log_message("Error en process_all_communities: Número de factura inicial no es un entero.")
        return
    log_message(f"[BatchProc] Iniciando lote con Nº Factura: {current_invoice_num_for_batch}")

    if not template_path or not output_folder:
        messagebox.showerror("Error", "Por favor, selecciona una plantilla DOCX y una carpeta de destino.")
        return
    if not base_fecha_str:
        messagebox.showerror("Error", "Por favor, introduce la fecha base para las facturas.")
        return
    if not PREDEFINED_COMMUNITIES:
        messagebox.showinfo("Información", "No hay comunidades cargadas desde Excel para procesar.")
        return

    success_count = 0
    total_count = len(PREDEFINED_COMMUNITIES)
    log_message(f"Procesando {total_count} comunidades.")

    for community_name, community_excel_data in PREDEFINED_COMMUNITIES.items():
        log_message(f"Procesando comunidad: {community_name}")
        if app: app.update_idletasks()

        num_cliente = community_excel_data.get("{{NUMERO_CLIENTE}}", "")
        cif_val = community_excel_data.get("{{CIF}}", "")
        precio_base_str = community_excel_data.get("{{PRECIO_BASE}}", "0.00")
        concepto_plus_str_from_excel = community_excel_data.get("{{CONCEPTO+}}", "")
        precio_concepto_plus_str_from_excel = community_excel_data.get("{{PRECIO_CONCEPTO}}", "0.00")

        # Use the current_invoice_num_for_batch for this specific invoice
        invoice_num_for_this_community = str(current_invoice_num_for_batch)
        log_message(f"[BatchProc] Usando Nº Factura {invoice_num_for_this_community} para {community_name}")

        current_invoice_data = {
            "template_path": template_path,
            "output_folder": output_folder,
            "fecha_str": base_fecha_str,
            "num_cliente": num_cliente,
            "num_factura": invoice_num_for_this_community, # Use the managed batch invoice number
            "cif_val": cif_val,
            "comunidad": community_name,
            "precio_base_str": precio_base_str,
            "concepto_plus_str": concepto_plus_str_from_excel,
            "precio_concepto_plus_str": precio_concepto_plus_str_from_excel
        }
        
        validation_result = _validate_and_prepare_context(current_invoice_data)
        if validation_result is None:
            log_message(f"Error de validación para {community_name} con Nº Factura {invoice_num_for_this_community}. Saltando.")
            continue # Skip this community, but continue the batch

        context, base_filename_parts, actual_invoice_number_as_int, precio_final_str = validation_result

        if not context:
            log_message(f"Error de validación para {community_name}. Saltando.")
            continue

        output_pdf_path, success, error_msg_gen = _generate_invoice_file(
            template_path, output_folder, context, base_filename_parts
        )
        log_message(f"[BatchProcDebug] _generate_invoice_file returned: path='{output_pdf_path}', success='{success}', error='{error_msg_gen}' for {community_name}")

        if success and output_pdf_path:
            try:
                # actual_invoice_number_as_int is the validated integer invoice number from _validate_and_prepare_context
                save_last_invoice_number(actual_invoice_number_as_int) 
                log_message(f"[BatchProc] Called save_last_invoice_number with: {actual_invoice_number_as_int} (type: {type(actual_invoice_number_as_int)}) for {community_name}")
                success_count += 1
                log_message(f"Factura generada para {community_name} (Nº {actual_invoice_number_as_int}): {os.path.basename(output_pdf_path)}")
                new_invoice_entry = {
                    "invoice_num": str(actual_invoice_number_as_int), # Use the validated integer number
                    "community": community_name,
                    "final_price": f"{precio_final_str} €", # Use the formatted string price
                    "path": output_pdf_path
                }
                generated_invoices.append(new_invoice_entry)
                refresh_invoice_list()
                current_invoice_num_for_batch += 1 # Increment for the next invoice in the batch
            except Exception as e_inner:
                log_message(f"[BatchProcCriticalError] Error after PDF generation for {community_name} (Nº {actual_invoice_number_as_int}): {e_inner}")
        else:
            log_message(f"Fallo al generar factura para {community_name} (Nº {invoice_num_for_this_community}). Error: {error_msg_gen}")
        
        if app: app.update_idletasks()

    log_message(f"Proceso 'Procesar Todas' completado. {success_count} de {total_count} facturas generadas.")
    if total_count > 0:
        if success_count == total_count:
            messagebox.showinfo("Proceso Completado", f"Todas las {total_count} facturas han sido generadas exitosamente.")
        elif success_count > 0:
            messagebox.showwarning("Proceso Completado Parcialmente", f"{success_count} de {total_count} facturas generadas. Algunas fallaron, revisa el log.")
        else:
            messagebox.showerror("Proceso Fallido", f"No se pudo generar ninguna de las {total_count} facturas. Revisa el log.")
    
    # Update the UI field to the next invoice number after the batch
    if success_count > 0: # Only update if at least one invoice was processed
        num_factura_var.set(str(current_invoice_num_for_batch))
        log_message(f"[BatchProc] UI actualizada al siguiente número de factura post-lote: {current_invoice_num_for_batch}")

# --- UI Setup ---
def setup_ui():
    global app, log_text, community_combobox, template_path_var, output_folder_var
    global app, log_text, community_combobox, template_path_var, output_folder_var
    global fecha_var, num_cliente_var, num_factura_var, cif_var, comunidad_var
    global precio_var, concepto_plus_var, precio_concepto_plus_var, invoice_tree
    # Mantener referencias a los widgets Entry si se necesitan para otros fines (ej. focus), aunque los datos se manejen por StringVar
    global fecha_entry, num_cliente_entry, num_factura_entry, cif_entry, comunidad_entry
    global precio_entry, concepto_plus_entry, precio_concepto_plus_entry

    app = tk.Tk()
    app.title("Editor de Facturas PDF Avanzado")
    app.geometry("900x800")

    template_path_var = tk.StringVar()
    output_folder_var = tk.StringVar()
    fecha_var = tk.StringVar()
    num_cliente_var = tk.StringVar()
    num_factura_var = tk.StringVar()
    cif_var = tk.StringVar()
    comunidad_var = tk.StringVar()
    precio_var = tk.StringVar()
    concepto_plus_var = tk.StringVar()
    precio_concepto_plus_var = tk.StringVar()

    style = ttk.Style()
    style.theme_use('clam')

    controls_frame = ttk.Frame(app, padding="10")
    controls_frame.pack(fill=tk.X, pady=5)

    ttk.Button(controls_frame, text="Seleccionar Plantilla DOCX", command=select_template).pack(side=tk.LEFT, padx=5)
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
    ttk.Label(input_frame, text="Plantilla DOCX:").grid(row=row_idx, column=0, sticky=tk.W, pady=2, padx=5)
    ttk.Entry(input_frame, textvariable=template_path_var, state='readonly').grid(row=row_idx, column=1, columnspan=3, sticky=tk.EW, pady=2, padx=5)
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
        ("Precio Base (€):", precio_var),
        ("Concepto Adicional:", concepto_plus_var),
        ("Precio Concepto Adicional (€):", precio_concepto_plus_var)
    ]

    # Crear una lista para mantener las referencias a los widgets Entry si es necesario
    # Esto es opcional si solo interactúas a través de las StringVars
    entry_widgets_list = []

    for i, (label_text, var_instance) in enumerate(fields_data):
        col_offset = 0
        current_row = row_idx + i
        ttk.Label(input_frame, text=label_text).grid(row=current_row, column=col_offset, sticky=tk.W, pady=3, padx=5)
        entry = ttk.Entry(input_frame, width=35, textvariable=var_instance)
        entry.grid(row=current_row, column=col_offset + 1, sticky=tk.EW, pady=3, padx=5)
        entry_widgets_list.append(entry)
    
    # Asignar los widgets Entry a sus nombres globales si aún se usan en otras partes del código
    # Si todo se maneja por StringVars, esto podría no ser estrictamente necesario para obtener/establecer valores.
    fecha_entry, num_cliente_entry, num_factura_entry, cif_entry, \
    comunidad_entry, precio_entry, concepto_plus_entry, \
    precio_concepto_plus_entry = entry_widgets_list
    
    row_idx += len(field_labels)
    
    action_buttons_frame = ttk.Frame(input_frame)
    action_buttons_frame.grid(row=row_idx, column=0, columnspan=4, pady=10, sticky='ew')
    action_buttons_frame.columnconfigure(0, weight=1)
    action_buttons_frame.columnconfigure(1, weight=1)

    ttk.Button(action_buttons_frame, text="Generar Factura Individual", command=save_pdf, style='Accent.TButton').pack(side=tk.LEFT, padx=10, expand=True, fill=tk.X)
    ttk.Button(action_buttons_frame, text="Procesar Todas las Comunidades", command=process_all_communities).pack(side=tk.LEFT, padx=10, expand=True, fill=tk.X)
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
    app.mainloop()

if __name__ == "__main__":
    if pd is None:
        print("Pandas no está disponible. La aplicación no puede funcionar sin esta librería.")
        root_check = tk.Tk()
        root_check.withdraw()
        messagebox.showerror("Error Crítico", "La librería 'pandas' es esencial y no se pudo cargar. La aplicación se cerrará.")
        root_check.destroy()
    else:
        try:
            # Set locale to Spanish for month names. 'es_ES' for Linux/macOS, 'Spanish' for Windows.
            locale.setlocale(locale.LC_TIME, 'es_ES.UTF-8')
        except locale.Error:
            try:
                locale.setlocale(locale.LC_TIME, 'Spanish')
            except locale.Error:
                log_message("ADVERTENCIA: No se pudo establecer la configuración regional en español. Los nombres de los meses pueden aparecer en inglés.")
        
        load_last_invoice_number() # Load the last invoice number at startup
        setup_ui()
