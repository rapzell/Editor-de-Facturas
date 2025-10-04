# Editor de Facturas PDF

Aplicación GUI en Python (Tkinter) para generar facturas PDF a partir de plantillas de Word y una lista de comunidades/empresas en Excel.

## Requisitos

- Python 3.11 (recomendado)
- Microsoft Excel (para conversión a PDF vía Word/COM y para algunos fallbacks de lectura)

Paquetes Python principales (también en `requirements.txt`):

- reportlab
- pypdf
- python-docx
- docx2pdf

Paquetes adicionales usados por el código:

- pandas
- openpyxl
- pywin32
- lxml
- xlwings (fallback robusto de lectura Excel)

Instalación rápida:

```powershell
py -m pip install -r requirements.txt
py -m pip install pandas openpyxl pywin32 lxml xlwings
```

## Ejecución

```powershell
py pdf_editor_app.2.py
```

## Uso

1. Selecciona la carpeta de destino.
2. Carga comunidades desde Excel (primera fila: marcadores/columnas, primera columna: nombres de comunidad).
3. Selecciona plantillas (Comunidades y Empresas).
4. Completa/valida los campos y genera facturas individuales o por lote.

## Estructura relevante

- `pdf_editor_app.2.py`: script principal con la GUI y lógica.
- `plantilla.docx`: plantilla base de Word.
- `templates/`: otras plantillas si aplica.
- `invoice_app.log`: log de la aplicación (ignorado por Git).

## Notas

- La conversión a PDF usa Microsoft Word vía COM (Windows requerido).
- La lectura de Excel incluye varios fallbacks (openpyxl, COM, xlwings) para manejar libros con fórmulas/objetos.
- El archivo `last_invoice_number.txt` almacena el último número de factura usado (ignorado por Git).
