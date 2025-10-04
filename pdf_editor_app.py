import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx2pdf import convert
import decimal # For precise currency calculations
import os
import re
import io # For BytesIO buffer
import datetime

# Global variable for the template path
TEMPLATE_DOCX_PATH = ""

# --- Global list to store info about generated invoices ---
generated_invoices = []

# Predefined community data
PREDEFINED_COMMUNITIES = {
    "Comunidad Ejemplo 1": {"cif": "A12345678", "num_cliente": "C001"},
    "Residencial Los Girasoles": {"cif": "B87654321", "num_cliente": "C002"},
    "Edificio El Roble": {"cif": "G11223344", "num_cliente": "C003"}
    # Añade más comunidades aquí
}

def autofill_community_data(event=None):
    selected_community_name = community_combobox.get()
    if selected_community_name in PREDEFINED_COMMUNITIES:
        data = PREDEFINED_COMMUNITIES[selected_community_name]
        
        comunidad_entry.delete(0, tk.END)
        comunidad_entry.insert(0, selected_community_name)
        
        cif_entry.delete(0, tk.END)
        cif_entry.insert(0, data.get("cif", ""))
        
        num_cliente_entry.delete(0, tk.END)
        num_cliente_entry.insert(0, data.get("num_cliente", ""))
        
        # Set date to current date
        fecha_entry.delete(0, tk.END)
        fecha_entry.insert(0, datetime.datetime.now().strftime("%d/%m/%Y"))
        
        # Clear invoice-specific fields
        num_factura_entry.delete(0, tk.END)
        precio_entry.delete(0, tk.END)
    elif not selected_community_name: # If combobox is cleared
        # Clear all fields except date (which should remain current)
        comunidad_entry.delete(0, tk.END)
        cif_entry.delete(0, tk.END)
        num_cliente_entry.delete(0, tk.END)
        num_factura_entry.delete(0, tk.END)
        precio_entry.delete(0, tk.END)
        # Set date to current date if cleared
        fecha_entry.delete(0, tk.END)
        fecha_entry.insert(0, datetime.datetime.now().strftime("%d/%m/%Y"))

def sanitize_filename(name):
    name = re.sub(r'[<>:"/\\|?*]', '_', name)
    name = re.sub(r'\s+', '_', name)
    return name

def select_template_docx():
    global TEMPLATE_DOCX_PATH
    filepath = filedialog.askopenfilename(
        title="Seleccionar Plantilla DOCX",
        filetypes=(("Archivos Word", "*.docx"), ("Todos los archivos", "*.*"))
    )
    if filepath:
        template_path_var.set(filepath)
        log_message(f"Plantilla DOCX seleccionada: {filepath}")
    else:
        log_message("Selección de plantilla cancelada.")

def select_output_folder():
    folder_path = filedialog.askdirectory(title="Seleccionar carpeta de destino")
    if folder_path:
        output_folder_var.set(folder_path)
        log_message(f"Carpeta de destino seleccionada: {folder_path}")
    else:
        log_message("Selección de carpeta de destino cancelada.")

def log_message(message):
    log_area.config(state=tk.NORMAL)
    log_area.insert(tk.END, message + "\n")
    log_area.see(tk.END)
    log_area.config(state=tk.DISABLED)

def save_pdf():
    template_path = template_path_var.get()
    output_folder = output_folder_var.get()

    if not template_path or not os.path.exists(template_path):
        messagebox.showerror("Error", "Por favor, selecciona una plantilla DOCX válida.")
        return
    if not output_folder:
        messagebox.showerror("Error", "Por favor, selecciona una carpeta de destino.")
        return

    # --- Get data from UI ---
    fecha_str = fecha_entry.get()
    num_cliente = num_cliente_entry.get()
    num_factura = num_factura_entry.get()
    cif_val = cif_entry.get()
    comunidad = comunidad_entry.get()
    precio_base_str = precio_entry.get()
    concepto_plus_text = concepto_plus_entry.get()
    precio_concepto_plus_str = precio_concepto_plus_entry.get()

    # --- Validation ---
    if not all([fecha_str, num_cliente, num_factura, cif_val, comunidad, precio_base_str]):
        messagebox.showerror("Error", "Todos los campos obligatorios deben estar rellenos (excepto los de concepto adicional).")
        return

    if concepto_plus_text and not precio_concepto_plus_str:
        messagebox.showerror("Error", "Si se añade un concepto, su precio es obligatorio.")
        return

    # --- Calculations ---
    try:
        precio_base_decimal = decimal.Decimal(precio_base_str.replace(',', '.'))
        precio_concepto_plus_decimal = decimal.Decimal(precio_concepto_plus_str.replace(',', '.') if precio_concepto_plus_str else '0')
    except decimal.InvalidOperation:
        messagebox.showerror("Error de Formato", "Los precios deben ser números válidos.")
        return

    precio_total_base = precio_base_decimal + precio_concepto_plus_decimal
    iva_decimal = (precio_total_base * decimal.Decimal('0.21')).quantize(decimal.Decimal('0.01'), rounding=decimal.ROUND_HALF_UP)
    precio_final_decimal = precio_total_base + iva_decimal

    log_message("Procesando factura...")

    # --- Create context dictionary for replacements ---
    context = {
        '{{FECHA_FACTURA}}': fecha_str,
        '{{NUM_CLIENTE}}': num_cliente,
        '{{NUM_FACTURA}}': num_factura,
        '{{CIF}}': cif_val,
        '{{COMUNIDAD}}': comunidad,
        '{{PRECIO_BASE}}': f"{precio_base_decimal:.2f}",
        '{{IVA}}': f"{iva_decimal:.2f}",
        '{{PRECIO_FINAL}}': f"{precio_final_decimal:.2f}",
    }

    if concepto_plus_text:
        context['{{CONCEPTO+}}'] = concepto_plus_text
        context['{{+1}}'] = '1'
        context['{{PRECIO_CONCEPTO}}'] = f"{precio_concepto_plus_decimal:.2f}"
    else:
        context['{{CONCEPTO+}}'] = ''
        context['{{+1}}'] = ''
        context['{{PRECIO_CONCEPTO}}'] = ''

    # --- File Handling ---
    safe_comunidad = sanitize_filename(comunidad)
    safe_factura_nro = sanitize_filename(num_factura)
    safe_fecha = sanitize_filename(fecha_str.replace('/', '-'))
    
    output_filename_base = f"{safe_comunidad}_{safe_factura_nro}_{safe_fecha}"
    output_pdf_path = os.path.join(output_folder, f"{output_filename_base}.pdf")
    temp_docx_path = os.path.join(output_folder, f"_temp_{output_filename_base}.docx")

    try:
        document = Document(template_path)

        for key, value in context.items():
            for paragraph in document.paragraphs:
                if key in paragraph.text:
                    inline = paragraph.runs
                    for i in range(len(inline)):
                        if key in inline[i].text:
                            inline[i].text = inline[i].text.replace(key, value)
            
            for table in document.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            if key in paragraph.text:
                                inline = paragraph.runs
                                for i in range(len(inline)):
                                    if key in inline[i].text:
                                        inline[i].text = inline[i].text.replace(key, value)
        
        document.save(temp_docx_path)
        log_message(f"Documento temporal DOCX guardado en: {temp_docx_path}")

        pdf_conversion_successful = False
        try:
            convert(temp_docx_path, output_pdf_path)
            log_message(f"PDF guardado como: {output_pdf_path}")
            messagebox.showinfo("Éxito", f"Factura guardada como {os.path.basename(output_pdf_path)}")
            pdf_conversion_successful = True

            # --- Add to generated list on success ---
            invoice_data = {
                "invoice_num": num_factura,
                "community": comunidad,
                "final_price": f"{precio_final_decimal:.2f} €",
                "path": output_pdf_path
            }
            generated_invoices.append(invoice_data)
            refresh_invoice_list()

        except Exception as e_convert:
            log_message(f"Error DURANTE LA CONVERSIÓN A PDF: {e_convert}")
            messagebox.showerror("Error de Conversión", f"No se pudo convertir a PDF. El archivo temporal .docx se ha conservado para revisión.")

    except Exception as e_general:
        log_message(f"Error general al procesar la factura: {e_general}")
        messagebox.showerror("Error", f"No se pudo procesar la factura: {e_general}")
    finally:
        if pdf_conversion_successful and os.path.exists(temp_docx_path):
            try:
                os.remove(temp_docx_path)
                log_message(f"Archivo DOCX temporal eliminado.")
            except Exception as e_delete:
                log_message(f"Error al eliminar archivo DOCX temporal: {e_delete}")

def refresh_invoice_list():
    for item in invoice_tree.get_children():
        invoice_tree.delete(item)
    
    for invoice in generated_invoices:
        invoice_tree.insert('', 'end', values=(
            invoice['invoice_num'],
            invoice['community'],
            invoice['final_price'],
            invoice['path']
        ))

def open_selected_pdf(event):
    if not invoice_tree.selection():
        return
    selected_item = invoice_tree.selection()[0]
    item_values = invoice_tree.item(selected_item, 'values')
    pdf_path = item_values[3] # Path is the 4th value
    try:
        log_message(f"Abriendo archivo: {pdf_path}")
        os.startfile(pdf_path)
    except Exception as e:
        log_message(f"Error al abrir el archivo: {e}")
        messagebox.showerror("Error", f"No se pudo abrir el archivo {pdf_path}\n{e}")

root = tk.Tk()
root.title("Editor de Facturas PDF")

input_frame = tk.Frame(root, padx=10, pady=10)
input_frame.pack(fill=tk.X)

ttk.Label(input_frame, text="Seleccionar Comunidad Predefinida:").grid(row=0, column=0, padx=5, pady=5, sticky="w")
community_combobox = ttk.Combobox(input_frame, values=list(PREDEFINED_COMMUNITIES.keys()), width=47)
community_combobox.grid(row=0, column=1, columnspan=3, padx=5, pady=5, sticky="ew")
community_combobox.bind("<<ComboboxSelected>>", autofill_community_data)
community_combobox.bind("<FocusOut>", lambda e: autofill_community_data() if not community_combobox.get() else None) # Handle clearing
community_combobox.bind("<KeyRelease>", lambda e: autofill_community_data() if not community_combobox.get() else None) # Handle clearing by backspace/delete

tk.Label(input_frame, text="FECHA (AAAA-MM-DD) PRUEBA FINAL:").grid(row=1, column=0, sticky=tk.W, pady=2) # PRUEBA FINAL ETIQUETA
fecha_entry = tk.Entry(input_frame, width=40)
fecha_entry.insert(0, datetime.datetime.now().strftime("%d/%m/%Y")) # Default to current date
fecha_entry.grid(row=1, column=1, sticky=tk.EW, pady=2)

tk.Label(input_frame, text="Número de Cliente:").grid(row=2, column=0, sticky=tk.W, pady=2)
num_cliente_entry = tk.Entry(input_frame, width=40)
num_cliente_entry.grid(row=2, column=1, sticky=tk.EW, pady=2)

tk.Label(input_frame, text="Número de Factura:").grid(row=3, column=0, sticky=tk.W, pady=2)
num_factura_entry = tk.Entry(input_frame, width=40)
num_factura_entry.grid(row=3, column=1, sticky=tk.EW, pady=2)

tk.Label(input_frame, text="C.I.F.:").grid(row=4, column=0, sticky=tk.W, pady=2)
cif_entry = tk.Entry(input_frame, width=40)
cif_entry.grid(row=4, column=1, sticky=tk.EW, pady=2)

tk.Label(input_frame, text="Comunidad de Propietarios:").grid(row=5, column=0, sticky=tk.W, pady=2)
comunidad_entry = tk.Entry(input_frame, width=40)
comunidad_entry.grid(row=5, column=1, sticky=tk.EW, pady=2)

tk.Label(input_frame, text="Precio:").grid(row=6, column=0, sticky=tk.W, pady=2)
precio_entry = tk.Entry(input_frame, width=40)
precio_entry.grid(row=6, column=1, sticky=tk.EW, pady=2)

# --- Optional Concept Fields ---
tk.Label(input_frame, text="Concepto Adicional:").grid(row=7, column=0, sticky=tk.W, pady=2)
concepto_plus_entry = tk.Entry(input_frame, width=40)
concepto_plus_entry.grid(row=7, column=1, sticky=tk.EW, pady=2)

tk.Label(input_frame, text="Precio Concepto Adicional (€):").grid(row=8, column=0, sticky=tk.W, pady=2)
precio_concepto_plus_entry = tk.Entry(input_frame, width=40)
precio_concepto_plus_entry.grid(row=8, column=1, sticky=tk.EW, pady=2)

tk.Label(input_frame, text="Precio Concepto Adicional (€):").grid(row=8, column=0, sticky=tk.W, pady=2)
precio_concepto_plus_entry = tk.Entry(input_frame, width=40)
precio_concepto_plus_entry.grid(row=8, column=1, sticky=tk.EW, pady=2)

input_frame.columnconfigure(1, weight=1)

path_frame = tk.Frame(root, padx=10, pady=5)
path_frame.pack(fill=tk.X)

template_button = tk.Button(root, text="Seleccionar Plantilla DOCX", command=select_template_docx, width=25).pack(side=tk.LEFT, padx=5)
template_path_var = tk.StringVar()
template_path_label = tk.Label(path_frame, textvariable=template_path_var, relief=tk.SUNKEN, width=50)
template_path_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

action_frame = tk.Frame(root, padx=10, pady=10)
action_frame.pack(fill=tk.X)

tk.Button(action_frame, text="Seleccionar Carpeta Destino", command=select_output_folder).pack(side=tk.LEFT, padx=5)
output_folder_var = tk.StringVar()
output_folder_label = tk.Label(action_frame, textvariable=output_folder_var, relief=tk.SUNKEN, width=40)
output_folder_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

tk.Button(action_frame, text="Guardar PDF", command=save_pdf, bg="lightblue").pack(side=tk.LEFT, padx=5)

log_frame = tk.Frame(root, padx=10, pady=5)
log_frame.pack(fill=tk.BOTH, expand=True)
tk.Label(log_frame, text="Registro de actividad:").pack(anchor=tk.W)
log_area = scrolledtext.ScrolledText(log_frame, height=8, state=tk.DISABLED, wrap=tk.WORD)
log_area.pack(fill=tk.BOTH, expand=True, pady=5)

# --- Invoice List Frame ---
list_frame = tk.Frame(root, bd=2, relief=tk.GROOVE)
list_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(5, 10))

list_label = tk.Label(list_frame, text="Facturas Generadas (Doble clic en una fila para abrir)", font=("Arial", 10, "bold"))
list_label.pack(pady=(5, 5))

columns = ("Nº Factura", "Comunidad", "Total", "Ruta")
invoice_tree = ttk.Treeview(list_frame, columns=columns, show='headings')

invoice_tree.heading("Nº Factura", text="Nº Factura")
invoice_tree.heading("Comunidad", text="Comunidad")
invoice_tree.heading("Total", text="Total (€)")
invoice_tree.heading("Ruta", text="Ruta") # Hidden column

invoice_tree.column("Nº Factura", width=80, anchor='center')
invoice_tree.column("Comunidad", width=300, anchor='w')
invoice_tree.column("Total", width=100, anchor='w')
invoice_tree.column("Ruta", width=0, stretch=tk.NO) # Hide Ruta column

scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=invoice_tree.yview)
invoice_tree.configure(yscroll=scrollbar.set)

invoice_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

invoice_tree.bind('<Double-1>', open_selected_pdf)

root.mainloop()
