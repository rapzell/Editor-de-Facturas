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

try:
    import pandas as pd
except ImportError:
    # Attempt to show messagebox, but it might fail if app isn't initialized
    try:
        messagebox.showerror("Librería Faltante", "La librería 'pandas' no está instalada. Por favor, instálala con 'pip install pandas openpyxl'.")
    except tk.TclError: # If Tk root window doesn't exist yet
        print("ERROR: La librería 'pandas' no está instalada. Por favor, instálala con 'pip install pandas openpyxl'.")
    pd = None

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

    # Calculate default invoice number using the centralized function
    # For default, no specific Excel data is known, so pass empty/NaT for those
    default_invoice_num = _calculate_dynamic_invoice_number(
        excel_invoice_num_str=None, 
        creacion_date_excel=pd.NaT, 
        fallback_month_num_str=current_date_str, # Base default on current month
        current_date_for_calc=current_date_str
    )
    log_message(f"{log_prefix_setdate}Nº Factura por defecto calculado: {default_invoice_num}")

    num_factura_var.set(default_invoice_num)
    log_message(f"{log_prefix_setdate}Nº Factura por defecto establecido a: {default_invoice_num} (via num_factura_var)")

    # The main purpose of this function when called at startup or by clear_community_fields
    # is to set the current date and the default invoice number based on that date.
    # Clearing of other specific fields is handled by clear_community_fields itself before calling this.
    log_message(f"{log_prefix_setdate}set_current_date finalizada.")

def sanitize_filename(filename):
    return re.sub(r'[\\/*?%:\"<>|]', "", str(filename)).replace(":", "-")

def _calculate_dynamic_invoice_number(excel_invoice_num_str, creacion_date_excel, fallback_month_num_str, current_date_for_calc):
    """Calcula dinámicamente el número de factura.
    Prioridad:
    1. Diferencia de meses con {{CREACION}} si es una fecha válida.
    2. Número de factura del Excel ({{NUMERO_FACTURA}}).
    3. Número de mes de fallback_month_num_str (generalmente el mes actual o de la GUI).
    """
    log_prefix = "[CalcInvNum] "
    # Asegurar que current_date_for_calc es un objeto datetime.date o datetime.datetime
    if isinstance(current_date_for_calc, str):
        try:
            current_date_for_calc = datetime.datetime.strptime(current_date_for_calc, "%d/%m/%Y").date()
        except ValueError:
            log_message(f"{log_prefix}Fecha actual '{current_date_for_calc}' no válida, usando fecha del sistema.")
            current_date_for_calc = datetime.date.today()
    elif not isinstance(current_date_for_calc, (datetime.date, datetime.datetime)):
        log_message(f"{log_prefix}Tipo de fecha actual no esperado ({type(current_date_for_calc)}), usando fecha del sistema.")
        current_date_for_calc = datetime.date.today()

    # 1. Intentar con la fecha de {{CREACION}}
    if pd.notna(creacion_date_excel) and isinstance(creacion_date_excel, pd.Timestamp):
        try:
            creacion_dt = creacion_date_excel.to_pydatetime().date() # Convertir a objeto date de Python
            # Calcular diferencia de meses
            month_diff = (current_date_for_calc.year - creacion_dt.year) * 12 + (current_date_for_calc.month - creacion_dt.month)
            calculated_invoice_num = month_diff
            log_message(f"{log_prefix}Usando diferencia de meses con CREACION ({creacion_dt.strftime('%d/%m/%Y')}). Nº Factura: {calculated_invoice_num}")
            return str(calculated_invoice_num) 
        except Exception as e:
            log_message(f"{log_prefix}Error calculando con fecha CREACION ({creacion_date_excel}): {e}. Se usará fallback.")

    # 2. Si no hay fecha de creación válida, usar el número de factura del Excel si existe y no es vacío/cero (o similar)
    if excel_invoice_num_str and str(excel_invoice_num_str).strip() and str(excel_invoice_num_str).strip() != "0":
        log_message(f"{log_prefix}Usando Nº Factura de Excel: {excel_invoice_num_str} (CREACION no válida o ausente).")
        return str(excel_invoice_num_str)

    # 3. Como último recurso, usar el número de mes de fallback_month_num_str
    try:
        # fallback_month_num_str podría ser ya un número o una fecha string 'dd/mm/yyyy'
        if isinstance(fallback_month_num_str, (int, float)):
            month_num = int(fallback_month_num_str)
        elif isinstance(fallback_month_num_str, str) and fallback_month_num_str.isdigit():
            month_num = int(fallback_month_num_str)
        elif isinstance(fallback_month_num_str, str):
             month_num = datetime.datetime.strptime(fallback_month_num_str, "%d/%m/%Y").month
        else: # Si es un tipo inesperado, usar el mes de current_date_for_calc
            month_num = current_date_for_calc.month
        log_message(f"{log_prefix}Usando Nº de mes de fallback: {month_num} (CREACION y Nº Factura Excel no aplicables).")
        return str(month_num)
    except ValueError as e:
        log_message(f"{log_prefix}Error procesando fallback_month_num_str '{fallback_month_num_str}': {e}. Usando mes de current_date_for_calc.")
        return str(current_date_for_calc.month)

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
        log_message(f"Archivo Excel cargado: {excel_path}")
        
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

    # Clear all relevant StringVars first
    for var in [cif_var, num_cliente_var, num_factura_var, precio_var, concepto_plus_var, precio_concepto_plus_var, comunidad_var]:
        var.set('')
    
    # Set current date for 'Fecha Factura'
    current_date_for_gui = datetime.datetime.now().strftime("%d/%m/%Y")
    fecha_var.set(current_date_for_gui)
    log_message(f"{log_prefix_select}Fecha establecida a: {current_date_for_gui}")

    if selected_community_name:
        community_data = PREDEFINED_COMMUNITIES.get(selected_community_name, {})
        
        comunidad_var.set(community_data.get('{{COMUNIDAD_PROPIETARIOS}}', selected_community_name))
        cif_var.set(community_data.get('{{CIF}}', ''))
        num_cliente_var.set(community_data.get('{{NUMERO_CLIENTE}}', ''))
        
        # --- Invoice Number Logic --- 
        creacion_date = community_data.get('{{CREACION}}', pd.NaT)
        excel_invoice_num = community_data.get('{{NUMERO_FACTURA}}', '')
        # current_gui_date_str is already set in fecha_var by this point

        invoice_num_str = _calculate_dynamic_invoice_number(
            excel_invoice_num_str=excel_invoice_num,
            creacion_date_excel=creacion_date,
            fallback_month_num_str=fecha_var.get(), 
            current_date_for_calc=fecha_var.get()
        )
        log_message(f"{log_prefix_select}Nº Factura para '{selected_community_name}' por _calc: {invoice_num_str}")
        num_factura_var.set(invoice_num_str)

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

    else: # No community selected (e.g., combobox cleared or initial state after clearing)
        # Fields are already cleared at the top. Date is set. Calculate default invoice number.
        default_invoice_num = _calculate_dynamic_invoice_number(
            excel_invoice_num_str=None, 
            creacion_date_excel=pd.NaT, 
            fallback_month_num_str=fecha_var.get(),
            current_date_for_calc=fecha_var.get()
        )
        num_factura_var.set(default_invoice_num)
        log_message(f"{log_prefix_select}Selección de comunidad borrada/vacía. Nº Factura por defecto: {default_invoice_num}")

def _get_invoice_data_from_form():
    data = {
        "template_path": template_path_var.get(),
        "output_folder": output_folder_var.get(),
        "fecha_str": fecha_entry.get(),
        "num_cliente": num_cliente_entry.get(),
        "num_factura": num_factura_entry.get(),
        "cif_val": cif_entry.get(),
        "comunidad": comunidad_entry.get(),
        "precio_base_str": precio_entry.get(),
        "concepto_plus_text": concepto_plus_entry.get(),
        "precio_concepto_plus_str": precio_concepto_plus_entry.get()
    }
    return data

def _validate_and_prepare_context(invoice_data):
    required_fields = [
        invoice_data["template_path"], invoice_data["output_folder"], invoice_data["fecha_str"],
        invoice_data["num_cliente"], invoice_data["num_factura"], invoice_data["cif_val"],
        invoice_data["comunidad"], invoice_data["precio_base_str"]
    ]
    if not all(required_fields):
        messagebox.showerror("Error", "Todos los campos marcados con * (o equivalentes) son obligatorios.")
        log_message("Error: Faltan campos obligatorios.")
        return None, None, None # Added None for precio_final_decimal

    # Price conversion and sanitization
    raw_precio_base_str = str(invoice_data.get("precio_base_str", "0")).strip()
    # For precio_concepto_plus_str, default to empty string if missing, as it's optional
    raw_precio_concepto_plus_str = str(invoice_data.get("precio_concepto_plus_str", "")).strip()

    final_precio_base_for_decimal = raw_precio_base_str.replace(',', '.')
    if not final_precio_base_for_decimal or final_precio_base_for_decimal.lower() == "nan":
        final_precio_base_for_decimal = "0"
        log_message(f"[PriceSanitize] Precio base original '{raw_precio_base_str}' normalizado a '0'.")

    final_precio_concepto_plus_for_decimal = raw_precio_concepto_plus_str.replace(',', '.')
    if not final_precio_concepto_plus_for_decimal or final_precio_concepto_plus_for_decimal.lower() == "nan":
        final_precio_concepto_plus_for_decimal = "0"
        log_message(f"[PriceSanitize] Precio concepto plus original '{raw_precio_concepto_plus_str}' normalizado a '0'.")
        
    try:
        precio_base_decimal = Decimal(final_precio_base_for_decimal)
        precio_concepto_plus_decimal = Decimal(final_precio_concepto_plus_for_decimal)
        log_message(f"[PriceConvert] Decimales: base='{precio_base_decimal}', concepto_plus='{precio_concepto_plus_decimal}'")
    except InvalidOperation as e:
        err_msg = f"El precio debe ser un número válido. Valores procesados: base='{final_precio_base_for_decimal}', concepto+='{final_precio_concepto_plus_for_decimal}'. Error: {e}"
        messagebox.showerror("Error de Formato", err_msg)
        log_message(f"Error de conversión de precio: {err_msg}")
        return None, None, None

    precio_total_base = precio_base_decimal + precio_concepto_plus_decimal
    log_message(f"[CalcIVA] precio_total_base: {precio_total_base} (tipo: {type(precio_total_base)})")
    log_message(f"[CalcIVA] IVA_RATE: {IVA_RATE} (tipo: {type(IVA_RATE)})")

    iva_decimal = (precio_total_base * IVA_RATE).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    log_message(f"[CalcIVA] iva_decimal calculado: {iva_decimal} (tipo: {type(iva_decimal)})")

    precio_final_decimal = precio_total_base + iva_decimal
    log_message(f"[CalcIVA] precio_final_decimal calculado: {precio_final_decimal} (tipo: {type(precio_final_decimal)})")

    community_name_from_invoice_data = invoice_data["comunidad"] # Key 'comunidad' should exist due to prior checks
    community_details = PREDEFINED_COMMUNITIES.get(community_name_from_invoice_data)
    
    if community_details is None:
        err_msg = f"No se encontraron detalles para la comunidad: '{community_name_from_invoice_data}'. Asegúrese de que la comunidad esté cargada desde el Excel y seleccionada correctamente en el formulario."
        log_message(f"Error Crítico en _validate_and_prepare_context: {err_msg}")
        messagebox.showerror("Error de Datos de Comunidad", err_msg)
        return None, None, None # Corresponds to context, community_name_for_log, precio_final_decimal

    final_numero_factura = invoice_data['num_factura'] # Default to value from form
    
    # Now it's safe to use community_details
    fecha_creacion_obj = community_details.get('{{CREACION}}')
    # Use community_name_from_invoice_data as a fallback if '{{COMUNIDAD_PROPIETARIOS}}' is not in details
    community_name_for_log = community_details.get('{{COMUNIDAD_PROPIETARIOS}}', community_name_from_invoice_data)

    if pd.notna(fecha_creacion_obj) and isinstance(fecha_creacion_obj, pd.Timestamp):
        hoy = datetime.datetime.now() # Current date for comparison
        month_diff = (hoy.year - fecha_creacion_obj.year) * 12 + hoy.month - fecha_creacion_obj.month
        final_numero_factura = str(month_diff)
        log_message(f"[{community_name_for_log}] Nº Factura calculado por {{CREACION}} ({fecha_creacion_obj.strftime('%d/%m/%Y')}): {final_numero_factura}")
    elif '{{CREACION}}' in community_details and community_details.get('{{CREACION}}') is not None: # Key exists but value is not a valid Timestamp (e.g. NaT or unparsed string)
        log_message(f"[{community_name_for_log}] Fecha {{CREACION}} ('{str(community_details.get('{{CREACION}}'))[:20]}') no es válida o está vacía. Usando Nº Factura del formulario: {final_numero_factura}")
    # If '{{CREACION}}' key doesn't exist or was not a valid date, final_numero_factura (from form) is used.

    # --- Assemble the context dictionary for the template ---
    context = {}

    # Basic invoice data from form/calculations
    context['{{FECHA}}'] = invoice_data["fecha_str"]
    context['{{NUMERO_CLIENTE}}'] = invoice_data["num_cliente"]
    context['{{NUMERO_FACTURA}}'] = str(final_numero_factura) # Ensure it's a string
    context['{{CIF}}'] = invoice_data["cif_val"]
    
    # Community details (already fetched into community_details dictionary)
    if community_details: # Ensure community_details is not None
        for key, value in community_details.items():
            # Ensure the key is in {{PLACEHOLDER}} format for consistency if it's a known Excel header
            # If it's already {{...}}, use as is.
            placeholder_key = key 
            if not (key.startswith("{{") and key.endswith("}}")):
                # This logic might need refinement if community_details keys are raw headers
                # For now, assume keys from PREDEFINED_COMMUNITIES are already placeholder-like or direct
                pass # Keep original key from community_details if not already a placeholder

            context[placeholder_key] = str(value) if pd.notna(value) else ""
    
    # Ensure {{COMUNIDAD_PROPIETARIOS}} is specifically set using community_name_for_log logic
    context['{{COMUNIDAD_PROPIETARIOS}}'] = community_name_for_log

    # Financial data from calculations, formatted as strings (e.g., "123.45")
    context['{{PRECIO_BASE}}'] = f"{precio_base_decimal:.2f}"
    context['{{CONCEPTO+}}'] = str(invoice_data.get("concepto_plus_str", "")) # Text for the concept line item
    context['{{PRECIO_CONCEPTO}}'] = f"{precio_concepto_plus_decimal:.2f}" # Price for the concept line item
    context['{{SUBTOTAL}}'] = f"{precio_total_base:.2f}"
    context['{{IVA}}'] = f"{iva_decimal:.2f}"
    context['{{PRECIO_FINAL}}'] = f"{precio_final_decimal:.2f}" # THE CRUCIAL FIX

    # --- Prepare base_filename_parts --- 
    # Used by _generate_invoice_file to construct the actual filename.
    base_filename_parts = {
        "date": invoice_data["fecha_str"].replace("/", "-"),
        "community": sanitize_filename(community_name_for_log),
        "invoice_num": sanitize_filename(str(final_numero_factura))
    }
    
    log_message(f"[ContextFinal] Context preparado. PRECIO_FINAL: {context.get('{{PRECIO_FINAL}}')}, NUMERO_FACTURA: {context.get('{{NUMERO_FACTURA}}')}")
    return context, base_filename_parts, precio_final_decimal
            
    # --- Determine final Numero Factura for PDF context using centralized function ---
    log_prefix_pdf = "[PDF Context] "
    comunidad_val = invoice_data.get('comunidad', '') # invoice_data comes from process_all_communities or individual generation
    # community_details was fetched earlier in this function
    excel_invoice_num_from_details = community_details.get('{{NUMERO_FACTURA}}', '')
    creacion_date_from_details = community_details.get('{{CREACION}}', pd.NaT)
    
    # fecha_str is the date from the GUI (passed in invoice_data), used as the current_date_for_calc and basis for fallback month
    fecha_str_for_calc = invoice_data.get('fecha_str', datetime.datetime.now().strftime("%d/%m/%Y"))

    final_numero_factura_for_pdf = _calculate_dynamic_invoice_number(
        excel_invoice_num_str=excel_invoice_num_from_details,
        creacion_date_excel=creacion_date_from_details,
        fallback_month_num_str=fecha_str_for_calc, # Function will extract month if needed
        current_date_for_calc=fecha_str_for_calc    # Function will parse to date
    )
    log_message(f"{log_prefix_pdf}Nº Factura final para '{comunidad_val}' determinado por _calc: {final_numero_factura_for_pdf}")
    # --- End Numero Factura for PDF context ---

    # Retrieve all necessary values from invoice_data for the context dictionary
    concepto_principal_str = invoice_data.get("concepto_principal", "Limpieza y mantenimiento")
    cantidad_concepto_principal_str = invoice_data.get("cantidad_concepto_principal", "1") # Default to 1 if not provided
    # concepto_adicional (nombre del concepto) y precio_concepto_plus_str (su valor) vienen de invoice_data
    concepto_adicional_nombre = invoice_data.get("concepto_plus_str", "") # Nombre del concepto adicional
    precio_concepto_plus_str_val = invoice_data.get("precio_concepto_plus_str", "") # Valor del concepto adicional

    context = {
        '{{FECHA}}': invoice_data["fecha_str"],
        '{{NUMERO_CLIENTE}}': invoice_data["num_cliente"],
        '{{NUMERO_FACTURA}}': final_numero_factura_for_pdf, # Use the determined value
        '{{CIF}}': invoice_data["cif_val"],
        '{{COMUNIDAD_PROPIETARIOS}}': invoice_data["comunidad"],
        '{{PRECIO_BASE}}': f"{precio_base_decimal:.2f}",
        '{{CONCEPTO_PRINCIPAL}}': concepto_principal_str,
        '{{CANTIDAD_CONCEPTO_PRINCIPAL}}': cantidad_concepto_principal_str, 
        '{{PRECIO_TOTAL_CONCEPTO_PRINCIPAL}}': f"{precio_base_decimal:.2f}", # Assuming base price is for principal concept
        '{{SUMA_CONCEPTOS}}': f"{precio_total_base:.2f}",
        '{{IVA}}': f"{iva_decimal:.2f}",
        '{{TOTAL_FACTURA}}': f"{precio_final_decimal:.2f}",
        '{{IBAN}}': community_details.get('{{IBAN}}', invoice_data.get('iban_manual', 'ESXX XXXX XXXX XXXX XXXX XXXX')),
        '{{ADMINISTRADOR}}': community_details.get('{{ADMINISTRADOR}}', invoice_data.get('administrador_manual', 'Nombre del Administrador Por Defecto')),
        '{{DIRECCION_ADMINISTRADOR}}': community_details.get('{{DIRECCION_ADMINISTRADOR}}', invoice_data.get('direccion_administrador_manual', 'Dirección del Administrador Por Defecto')),
        '{{CP_ADMINISTRADOR}}': community_details.get('{{CP_ADMINISTRADOR}}', invoice_data.get('cp_administrador_manual', 'CP Adm.')),
        '{{POBLACION_ADMINISTRADOR}}': community_details.get('{{POBLACION_ADMINISTRADOR}}', invoice_data.get('poblacion_administrador_manual', 'Población Adm.')),
        '{{PROVINCIA_ADMINISTRADOR}}': community_details.get('{{PROVINCIA_ADMINISTRADOR}}', invoice_data.get('provincia_administrador_manual', 'Provincia Adm.')),
        '{{CONTACTO_ADMINISTRADOR}}': community_details.get('{{CONTACTO_ADMINISTRADOR}}', invoice_data.get('contacto_administrador_manual', 'Teléfono/Email Adm.')),
        '{{CONCEPTO+}}': concepto_adicional_nombre if concepto_adicional_nombre else "",
        '{{PRECIO_CONCEPTO+}}': f"{precio_concepto_plus_decimal:.2f}" if precio_concepto_plus_str_val else "",
        '{{CONCEPTO_ADICIONAL_TEXTO}}': "CONCEPTO ADICIONAL" if precio_concepto_plus_str_val else "",
    }
    
    # Parte del nombre de archivo
    base_filename_parts = [
        sanitize_filename(invoice_data["fecha_str"].replace('/', '-')),
        sanitize_filename(final_numero_factura_for_pdf),
        sanitize_filename(invoice_data["comunidad"])
    ]
    return context, base_filename_parts, precio_final_decimal


def save_pdf():
    invoice_data = _get_invoice_data_from_form()
    context, base_filename_parts, precio_final_decimal = _validate_and_prepare_context(invoice_data)

    if not context: return

    output_pdf_path, success, error_msg = _generate_invoice_file(
        invoice_data["template_path"], 
        invoice_data["output_folder"], 
        context, 
        base_filename_parts
    )

    if success:
        messagebox.showinfo("Éxito", f"Factura guardada como {os.path.basename(output_pdf_path)}")
        new_invoice_entry = {
            "invoice_num": invoice_data["num_factura"],
            "community": invoice_data["comunidad"],
            "final_price": f"{precio_final_decimal:.2f} €",
            "path": output_pdf_path
        }
        generated_invoices.append(new_invoice_entry)
        refresh_invoice_list()
    else:
        if error_msg and "DURANTE LA CONVERSIÓN A PDF" in error_msg.upper():
             messagebox.showerror("Error de Conversión", f"No se pudo convertir a PDF: {error_msg}. El archivo DOCX temporal puede haberse conservado.")
        else:
            messagebox.showerror("Error al generar factura", f"No se pudo generar la factura: {error_msg}")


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
        base_invoice_num_excel = community_excel_data.get("{{NUMERO_FACTURA}}", "0")
        creacion_date = community_excel_data.get('{{CREACION}}', pd.NaT)
        # base_fecha_str (de la GUI) se usará como current_date_for_calc y como base para fallback_month_num_str
        num_factura = _calculate_dynamic_invoice_number(
            excel_invoice_num_str=base_invoice_num_excel, 
            creacion_date_excel=creacion_date, 
            fallback_month_num_str=base_fecha_str, # La función extraerá el mes si es necesario
            current_date_for_calc=base_fecha_str # La función convertirá a fecha
        )
        concepto_plus_text = community_excel_data.get("{{CONCEPTO+}}", "")
        precio_concepto_plus_str = community_excel_data.get("{{PRECIO_CONCEPTO}}", "0.00")

        current_invoice_data = {
            "template_path": template_path,
            "output_folder": output_folder,
            "fecha_str": base_fecha_str,
            "num_cliente": num_cliente,
            "num_factura": num_factura,
            "cif_val": cif_val,
            "comunidad": community_name,
            "precio_base_str": precio_base_str,
            "concepto_plus_text": concepto_plus_text,
            "precio_concepto_plus_str": precio_concepto_plus_str
        }
        
        context, base_filename_parts, precio_final_decimal = _validate_and_prepare_context(current_invoice_data)

        if not context:
            log_message(f"Error de validación para {community_name}. Saltando.")
            continue

        output_pdf_path, success, error_msg_gen = _generate_invoice_file(
            template_path, output_folder, context, base_filename_parts
        )

        if success:
            success_count += 1
            log_message(f"Factura generada para {community_name}: {os.path.basename(output_pdf_path)}")
            new_invoice_entry = {
                "invoice_num": num_factura,
                "community": community_name,
                "final_price": f"{precio_final_decimal:.2f} €",
                "path": output_pdf_path
            }
            generated_invoices.append(new_invoice_entry)
            refresh_invoice_list()
        else:
            log_message(f"Fallo al generar factura para {community_name}. Error: {error_msg_gen}")
        
        if app: app.update_idletasks()

    log_message(f"Proceso 'Procesar Todas' completado. {success_count} de {total_count} facturas generadas.")
    if total_count > 0:
        if success_count == total_count:
            messagebox.showinfo("Proceso Completado", f"Todas las {total_count} facturas han sido generadas exitosamente.")
        elif success_count > 0:
            messagebox.showwarning("Proceso Completado Parcialmente", f"{success_count} de {total_count} facturas generadas. Algunas fallaron, revisa el log.")
        else:
            messagebox.showerror("Proceso Fallido", f"No se pudo generar ninguna de las {total_count} facturas. Revisa el log.")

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
        setup_ui()
