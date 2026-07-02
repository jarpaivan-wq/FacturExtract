import os
import sys
import base64
import json
import threading
import unicodedata
from datetime import datetime
from pathlib import Path
from dotenv import load_dotenv
from anthropic import Anthropic
from openpyxl import Workbook, load_workbook
import certifi
import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox
from tkinter import ttk

# Configure UTF-8 output for Windows
if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8')

# Try to import tkinterdnd2 for drag & drop
try:
    from tkinterdnd2 import DND_FILES, DND_TEXT
    HAS_DND = True
except ImportError:
    HAS_DND = False

# ==============================================================================
# 1. IMPORTS Y CONFIGURACIÓN
# ==============================================================================

# Configure SSL certificates for Windows
os.environ['SSL_CERT_FILE'] = certifi.where()

# Base directory for portable paths (relative to facturextract.py location)
BASE_DIR = Path(__file__).parent

load_dotenv()

ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY")
if not ANTHROPIC_API_KEY:
    raise ValueError("ANTHROPIC_API_KEY no encontrada en .env")

# Create clients with custom httpx configuration for Windows SSL issues
import httpx

http_client = httpx.Client(verify=False)
cliente_sonnet = Anthropic(api_key=ANTHROPIC_API_KEY, http_client=http_client)
cliente_haiku = Anthropic(api_key=ANTHROPIC_API_KEY, http_client=http_client)

# ==============================================================================
# 2. DEFINICIÓN DE TOOLS (esquemas JSON)
# ==============================================================================

TOOLS = [
    {
        "name": "save_invoice_lines",
        "description": "OBLIGATORIO: Guarda TODAS las líneas de una factura en Excel. Una entrada en 'lineas' = una fila en el Excel.",
        "input_schema": {
            "type": "object",
            "properties": {
                "folio": {"type": "string", "description": "Número de folio"},
                "rut_emisor": {"type": "string", "description": "RUT del emisor"},
                "razon_social_emisor": {"type": "string", "description": "Nombre empresa emisora"},
                "rut_receptor": {"type": "string", "description": "RUT del receptor"},
                "razon_social_receptor": {"type": "string", "description": "Nombre empresa receptora"},
                "fecha_emision": {"type": "string", "description": "Fecha emisión YYYY-MM-DD"},
                "fecha_vencimiento": {"type": "string", "description": "Fecha vencimiento YYYY-MM-DD"},
                "medio_pago": {"type": "string", "description": "Forma de pago"},
                "monto_neto_factura": {"type": "number", "description": "Subtotal sin IVA"},
                "iva_factura": {"type": "number", "description": "Monto IVA"},
                "total_factura": {"type": "number", "description": "Total"},
                "estado_validacion": {"type": "string", "description": "válido/advertencia/error"},
                "observaciones": {"type": "string", "description": "Notas adicionales"},
                "lineas": {
                    "type": "array",
                    "description": "Array de líneas de productos. IMPORTANTE: debe haber una entrada por CADA producto.",
                    "minItems": 1,
                    "items": {
                        "type": "object",
                        "description": "Una línea de producto",
                        "properties": {
                            "cantidad": {"type": "number", "description": "Cant. de esta línea"},
                            "detalle_producto": {"type": "string", "description": "Descripción del producto"},
                            "precio_unitario": {"type": "number", "description": "Precio unitario"},
                            "descuento": {"type": "number", "description": "Descuento (si aplica)"},
                            "total_linea": {"type": "number", "description": "Total de esta línea"}
                        },
                        "required": ["detalle_producto"]
                    }
                }
            },
            "required": ["folio", "rut_emisor", "rut_receptor", "fecha_emision", "monto_neto_factura", "iva_factura", "total_factura", "lineas"]
        }
    },
    {
        "name": "validate_invoice_math",
        "description": "Valida que los cálculos matemáticos de una factura sean correctos",
        "input_schema": {
            "type": "object",
            "properties": {
                "folio": {
                    "type": "string",
                    "description": "Número de folio de la factura"
                },
                "monto_neto": {
                    "type": "number",
                    "description": "Monto neto de la factura"
                },
                "iva": {
                    "type": "number",
                    "description": "Monto de IVA"
                },
                "total_factura": {
                    "type": "number",
                    "description": "Total de la factura"
                }
            },
            "required": ["folio", "monto_neto", "iva", "total_factura"]
        }
    }
]

# ==============================================================================
# 3. NORMALIZACIÓN DE CAMPOS
# ==============================================================================

def normalize_medio_pago(valor):
    """
    Normaliza el campo medio_pago:
    1. Convierte a mayúsculas
    2. Elimina acentos
    3. Mapea a valores estandarizados
    """
    if not valor:
        return "NO ESPECIFICADO"

    # Convertir a mayúsculas y eliminar espacios
    valor = str(valor).upper().strip()

    # Eliminar acentos usando NFD normalization
    valor = ''.join(
        c for c in unicodedata.normalize('NFD', valor)
        if unicodedata.category(c) != 'Mn'
    )

    # Mapear a valores estandarizados
    if valor in ["CONTADO", "EFECTIVO"]:
        return "CONTADO"
    elif "CHEQUE" in valor:
        return "CHEQUE"
    elif "CREDITO" in valor:
        return "CREDITO"
    elif "TARJETA" in valor:
        return "TARJETA"
    elif "TRANSFERENCIA" in valor:
        return "TRANSFERENCIA"
    else:
        return "NO ESPECIFICADO"

# ==============================================================================
# 4. IMPLEMENTACIÓN DE TOOLS
# ==============================================================================

current_excel_data = []

def save_invoice_lines(rut_emisor, rut_receptor, folio, fecha_emision, fecha_vencimiento, medio_pago,
                       razon_social_emisor, razon_social_receptor, monto_neto_factura, iva_factura,
                       total_factura, estado_validacion, observaciones, lineas):
    """Guarda TODAS las líneas de una factura. Cada línea se guarda en una fila separada."""
    try:
        if not lineas or len(lineas) == 0:
            return {"error": "No hay líneas de productos"}

        # Normalizar medio_pago antes de guardar
        medio_pago_normalizado = normalize_medio_pago(medio_pago)

        for linea in lineas:
            current_excel_data.append({
                "rut_emisor": rut_emisor,
                "razon_social_emisor": razon_social_emisor,
                "rut_receptor": rut_receptor,
                "razon_social_receptor": razon_social_receptor,
                "folio": folio,
                "fecha_emision": fecha_emision,
                "fecha_vencimiento": fecha_vencimiento,
                "medio_pago": medio_pago_normalizado,
                "cantidad": linea.get("cantidad"),
                "detalle_producto": linea.get("detalle_producto"),
                "precio_unitario": linea.get("precio_unitario"),
                "descuento": linea.get("descuento"),
                "total_linea": linea.get("total_linea"),
                "monto_neto_factura": monto_neto_factura,
                "iva_factura": iva_factura,
                "total_factura": total_factura,
                "estado_validacion": estado_validacion,
                "observaciones": observaciones
            })

        rows_added = len(lineas)
        return {"status": "success", "message": f"Guardadas {rows_added} líneas de factura {folio}"}
    except Exception as e:
        return {"error": str(e)}

def validate_invoice_math(folio, monto_neto, iva, total_factura):
    """Valida que monto_neto + iva = total_factura"""
    try:
        calculated_total = monto_neto + iva
        is_valid = abs(calculated_total - total_factura) < 0.01
        return {
            "folio": folio,
            "is_valid": is_valid,
            "calculated_total": calculated_total,
            "expected_total": total_factura
        }
    except Exception as e:
        return {"error": str(e)}

def save_to_excel(rut_emisor, razon_social_emisor, rut_receptor, razon_social_receptor, folio,
                   fecha_emision, fecha_vencimiento, medio_pago, cantidad, detalle_producto,
                   precio_unitario, descuento, total_linea, monto_neto_factura, iva_factura,
                   total_factura, estado_validacion, observaciones):
    """Agrega una fila de datos al buffer de Excel"""
    try:
        # Normalizar medio_pago antes de guardar
        medio_pago_normalizado = normalize_medio_pago(medio_pago)

        current_excel_data.append({
            "rut_emisor": rut_emisor,
            "razon_social_emisor": razon_social_emisor,
            "rut_receptor": rut_receptor,
            "razon_social_receptor": razon_social_receptor,
            "folio": folio,
            "fecha_emision": fecha_emision,
            "fecha_vencimiento": fecha_vencimiento,
            "medio_pago": medio_pago_normalizado,
            "cantidad": cantidad,
            "detalle_producto": detalle_producto,
            "precio_unitario": precio_unitario,
            "descuento": descuento,
            "total_linea": total_linea,
            "monto_neto_factura": monto_neto_factura,
            "iva_factura": iva_factura,
            "total_factura": total_factura,
            "estado_validacion": estado_validacion,
            "observaciones": observaciones
        })
        return {"status": "success", "message": f"Factura {folio} guardada en buffer"}
    except Exception as e:
        return {"error": str(e)}

def save_file():
    """Guarda el buffer en un archivo Excel con nombre facturas_YYYY_MM.xlsx en estructura BASE_DIR/facturas/YYYY/MM/"""
    try:
        now = datetime.now()
        year = now.year
        month = now.month

        # Crear estructura de carpetas: BASE_DIR/facturas/YYYY/MM/
        dir_path = BASE_DIR / "facturas" / str(year) / f"{month:02d}"
        dir_path.mkdir(parents=True, exist_ok=True)

        filename = dir_path / f"facturas_{year}_{month:02d}.xlsx"

        if filename.exists():
            wb = load_workbook(filename)
            ws = wb.active
            start_row = ws.max_row + 1
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "Facturas"
            headers = [
                "RUT Emisor", "Razón Social Emisor", "RUT Receptor", "Razón Social Receptor",
                "Folio", "Fecha Emisión", "Fecha Vencimiento", "Medio Pago",
                "Cantidad", "Detalle Producto", "Precio Unitario", "Descuento",
                "Total Línea", "Monto Neto", "IVA", "Total Factura",
                "Estado Validación", "Observaciones"
            ]
            ws.append(headers)
            start_row = 2

        for idx, data in enumerate(current_excel_data):
            ws.append([
                data["rut_emisor"],
                data["razon_social_emisor"],
                data["rut_receptor"],
                data["razon_social_receptor"],
                data["folio"],
                data["fecha_emision"],
                data["fecha_vencimiento"],
                data["medio_pago"],
                data["cantidad"],
                data["detalle_producto"],
                data["precio_unitario"],
                data["descuento"],
                data["total_linea"],
                data["monto_neto_factura"],
                data["iva_factura"],
                data["total_factura"],
                data["estado_validacion"],
                data["observaciones"]
            ])

        wb.save(filename)
        rows_saved = len(current_excel_data)
        current_excel_data.clear()

        return {"status": "success", "filename": str(filename), "rows_saved": rows_saved}
    except Exception as e:
        return {"error": str(e)}

def process_tool_call(tool_name, tool_input):
    """Dispatcher que mapea nombre de tool a función Python"""
    try:
        if tool_name == "save_invoice_lines":
            result = save_invoice_lines(
                tool_input.get("rut_emisor"),
                tool_input.get("rut_receptor"),
                tool_input.get("folio"),
                tool_input.get("fecha_emision"),
                tool_input.get("fecha_vencimiento"),
                tool_input.get("medio_pago"),
                tool_input.get("razon_social_emisor"),
                tool_input.get("razon_social_receptor"),
                tool_input.get("monto_neto_factura"),
                tool_input.get("iva_factura"),
                tool_input.get("total_factura"),
                tool_input.get("estado_validacion"),
                tool_input.get("observaciones"),
                tool_input.get("lineas", [])
            )
            # Guardar archivo automáticamente después de procesar las líneas
            file_result = save_file()
            result["file_result"] = file_result
            return result
        elif tool_name == "validate_invoice_math":
            return validate_invoice_math(
                tool_input["folio"],
                tool_input["monto_neto"],
                tool_input["iva"],
                tool_input["total_factura"]
            )
        else:
            return {"error": f"Tool desconocida: {tool_name}"}
    except Exception as e:
        return {"error": f"Error ejecutando {tool_name}: {str(e)}"}

# ==============================================================================
# 5. TOKEN COUNTER
# ==============================================================================

class TokenCounter:
    """Acumula usage de tokens de todas las llamadas"""
    def __init__(self):
        self.input_tokens = 0
        self.output_tokens = 0
        self.cache_read_tokens = 0
        self.cache_creation_tokens = 0

    def add_usage(self, usage):
        """Agrega usage de una respuesta API"""
        if hasattr(usage, 'input_tokens'):
            self.input_tokens += usage.input_tokens
        if hasattr(usage, 'output_tokens'):
            self.output_tokens += usage.output_tokens
        if hasattr(usage, 'cache_read_input_tokens'):
            self.cache_read_tokens += usage.cache_read_input_tokens
        if hasattr(usage, 'cache_creation_input_tokens'):
            self.cache_creation_tokens += usage.cache_creation_input_tokens

    def get_summary(self):
        """Retorna resumen formateado de tokens"""
        return {
            "input_tokens": self.input_tokens,
            "output_tokens": self.output_tokens,
            "cache_read_tokens": self.cache_read_tokens,
            "cache_creation_tokens": self.cache_creation_tokens,
            "total_tokens": self.input_tokens + self.output_tokens + self.cache_read_tokens + self.cache_creation_tokens
        }

    def reset(self):
        """Resetea los contadores"""
        self.input_tokens = 0
        self.output_tokens = 0
        self.cache_read_tokens = 0
        self.cache_creation_tokens = 0

token_counter = TokenCounter()

# ==============================================================================
# 6. AGENTIC LOOP
# ==============================================================================

def run_agent(messages, log_callback=None):
    """Implementa el agentic loop con Sonnet (primera llamada) + Haiku (loop)"""

    system_prompt = """Tu ÚNICA tarea:
1. validate_invoice_math(folio, monto_neto, iva, total_factura)
2. save_invoice_lines(folio, rut_emisor, ..., lineas=[...])

FLUJO OBLIGATORIO:
Paso 1: Llama validate_invoice_math para validar que monto_neto + iva ≈ total_factura.
Paso 2: Extrae TODOS los datos de la factura.
Paso 3: Identifica CADA LÍNEA DE PRODUCTO en la factura.
Paso 4: Llama save_invoice_lines CON el array "lineas" que contiene TODAS las líneas de productos.

REGLA DE GRANULARIDAD:
Un elemento en el array "lineas" = UNA fila en el Excel.
Si factura tiene 10 productos → array tiene 10 elementos → Excel tendrá 10 filas.
SI TIENES 10 PRODUCTOS Y SOLO PASAS 1 EN EL ARRAY, SOLO SE GUARDARÁ 1 FILA. ESO ES UN ERROR.

ESTRUCTURA DE LLAMADA A save_invoice_lines:
{
  "folio": "75864",
  "rut_emisor": "96.888.220-1",
  "razon_social_emisor": "EXTRUDER S.A.",
  "rut_receptor": "77.025.642-9",
  "razon_social_receptor": "SOCIEDAD AGRICOLA",
  "fecha_emision": "2026-06-23",
  "fecha_vencimiento": "2026-07-23",
  "medio_pago": "CHEQUE",
  "monto_neto_factura": 1766640,
  "iva_factura": 335662,
  "total_factura": 2102302,
  "estado_validacion": "válido",
  "observaciones": "Notas",
  "lineas": [
    {"cantidad": 100, "detalle_producto": "PRODUCTO 1", "precio_unitario": 10000, "descuento": null, "total_linea": 1000000},
    {"cantidad": 50, "detalle_producto": "PRODUCTO 2", "precio_unitario": 8000, "descuento": null, "total_linea": 400000},
    {"cantidad": 3, "detalle_producto": "PRODUCTO 3", "precio_unitario": 55546, "descuento": null, "total_linea": 166638}
  ]
}

CRÍTICO: El array "lineas" DEBE tener un elemento por CADA producto de la factura.
No resumas. No agrupes. Una línea = un elemento."""

    # Primera llamada: Sonnet con imagen (cache control)
    response = cliente_sonnet.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=2000,
        temperature=0,
        thinking={"type": "disabled"},
        system=[{
            "type": "text",
            "text": system_prompt,
            "cache_control": {"type": "ephemeral"}
        }],
        tools=TOOLS,
        messages=messages
    )

    token_counter.add_usage(response.usage)

    # Loop agentic
    while response.stop_reason == "tool_use":
        messages.append({"role": "assistant", "content": response.content})

        tool_results = []
        for block in response.content:
            if block.type == "tool_use":
                tool_result = process_tool_call(block.name, block.input)
                tool_results.append({
                    "type": "tool_result",
                    "tool_use_id": block.id,
                    "content": json.dumps(tool_result)
                })

        messages.append({"role": "user", "content": tool_results})

        # Llamadas siguientes: Haiku sin imagen
        response = cliente_haiku.messages.create(
            model="claude-haiku-4-5-20251001",
            max_tokens=4000,
            temperature=0,
            thinking={"type": "disabled"},
            system=system_prompt,
            tools=TOOLS,
            messages=messages
        )

        token_counter.add_usage(response.usage)

    # Extraer texto final
    final_text = ""
    for block in response.content:
        if hasattr(block, "text"):
            final_text += block.text

    return final_text

# ==============================================================================
# 7. UTILIDADES
# ==============================================================================

def image_to_base64(image_path):
    """Convierte una imagen a base64"""
    with open(image_path, "rb") as image_file:
        return base64.standard_b64encode(image_file.read()).decode("utf-8")

def get_image_media_type(image_path):
    """Retorna el media type según la extensión"""
    ext = Path(image_path).suffix.lower()
    media_types = {
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".png": "image/png",
        ".gif": "image/gif",
        ".webp": "image/webp"
    }
    return media_types.get(ext, "image/jpeg")

def process_single_image(image_path, log_callback=None):
    """Procesa una única imagen y retorna resultado"""
    try:
        if log_callback:
            log_callback(f"⏳ Procesando: {Path(image_path).name}...")

        image_base64 = image_to_base64(image_path)
        media_type = get_image_media_type(image_path)

        messages = [
            {
                "role": "user",
                "content": [
                    {
                        "type": "text",
                        "text": "Extrae todos los datos de esta factura chilena. Valida los cálculos y guarda en Excel."
                    },
                    {
                        "type": "image",
                        "source": {
                            "type": "base64",
                            "media_type": media_type,
                            "data": image_base64
                        }
                    }
                ]
            }
        ]

        result = run_agent(messages, log_callback)

        if log_callback:
            log_callback(f"✅ {Path(image_path).name} procesado exitosamente")

        return True, result
    except Exception as e:
        if log_callback:
            log_callback(f"❌ Error procesando {Path(image_path).name}: {str(e)}")
        return False, str(e)

def process_grouped_images(image_paths, log_callback=None):
    """Procesa 2 imágenes como una sola factura (ej: frente y reverso)"""
    try:
        if len(image_paths) != 2:
            raise ValueError("Se esperan exactamente 2 imágenes")

        if log_callback:
            log_callback(f"⏳ Procesando grupo: {Path(image_paths[0]).name} + {Path(image_paths[1]).name}...")

        # Convertir ambas imágenes a base64
        images_content = [
            {
                "type": "text",
                "text": "Procesa las siguientes 2 imágenes como una sola factura (frente y reverso). Extrae todos los datos, valida los cálculos y guarda en Excel."
            }
        ]

        for image_path in image_paths:
            image_base64 = image_to_base64(image_path)
            media_type = get_image_media_type(image_path)
            images_content.append({
                "type": "image",
                "source": {
                    "type": "base64",
                    "media_type": media_type,
                    "data": image_base64
                }
            })

        messages = [
            {
                "role": "user",
                "content": images_content
            }
        ]

        result = run_agent(messages, log_callback)

        if log_callback:
            log_callback(f"✅ Grupo procesado exitosamente")

        return True, result
    except Exception as e:
        if log_callback:
            log_callback(f"❌ Error procesando grupo: {str(e)}")
        return False, str(e)

# ==============================================================================
# 7. INTERFAZ GRÁFICA CON TKINTER
# ==============================================================================

class FacturExtractGUI:
    """Interfaz gráfica para FacturExtract usando Tkinter"""

    def __init__(self, root):
        self.root = root
        self.root.title("FacturExtract — Extractor de Facturas")
        self.root.geometry("900x700")
        self.root.minsize(700, 500)

        # Variables
        self.file_list = []
        self.grouped_files = {}  # { group_id: [file1, file2] }
        self.next_group_id = 0
        self.processing = False

        # Estilos
        self.root.configure(bg="#f5f5f5")

        # Crear interfaz
        self.create_widgets()

    def create_widgets(self):
        """Crea los widgets de la interfaz"""
        # Encabezado
        header = tk.Frame(self.root, bg="#2c3e50", height=60)
        header.pack(fill=tk.X, pady=0)
        header.pack_propagate(False)

        title_label = tk.Label(
            header,
            text="FacturExtract",
            font=("Segoe UI", 20, "bold"),
            bg="#2c3e50",
            fg="white"
        )
        title_label.pack(pady=10)

        # Contenedor principal
        main_container = tk.Frame(self.root, bg="#f5f5f5")
        main_container.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)

        # ===== SECCIÓN 1: DRAG & DROP =====
        drop_frame = tk.LabelFrame(
            main_container,
            text="1. Selecciona las facturas",
            font=("Segoe UI", 10, "bold"),
            bg="white",
            padx=15,
            pady=15
        )
        drop_frame.pack(fill=tk.BOTH, expand=False, pady=(0, 10))

        # Área de drag & drop
        self.drop_area = tk.Frame(
            drop_frame,
            bg="white",
            relief=tk.SOLID,
            borderwidth=2,
            height=80
        )
        self.drop_area.pack(fill=tk.X, pady=(0, 10))
        self.drop_area.pack_propagate(False)

        # Crear estilo dashed border con canvas
        self.drop_canvas = tk.Canvas(
            self.drop_area,
            bg="white",
            highlightthickness=0,
            height=80
        )
        self.drop_canvas.pack(fill=tk.BOTH, expand=True)
        self.drop_canvas.create_rectangle(
            2, 2, -2, -2,
            outline="#3498db",
            dash=(4, 4),
            width=2,
            tags="border"
        )

        drop_label = tk.Label(
            self.drop_canvas,
            text="Arrastra tus facturas aquí o haz clic para seleccionar",
            font=("Segoe UI", 10),
            bg="white",
            fg="#7f8c8d"
        )
        self.drop_canvas.create_window(
            0.5, 0.5,
            window=drop_label,
            tags="label",
            anchor=tk.CENTER
        )

        # Bind click y drag & drop
        self.drop_area.bind("<Button-1>", self.on_drop_click)
        self.drop_canvas.bind("<Button-1>", self.on_drop_click)
        drop_label.bind("<Button-1>", self.on_drop_click)

        if HAS_DND:
            try:
                self.drop_area.drop_target_register(DND_FILES)
                self.drop_area.dnd_bind("<<Drop>>", self.on_drop)
                self.drop_canvas.drop_target_register(DND_FILES)
                self.drop_canvas.dnd_bind("<<Drop>>", self.on_drop)
            except Exception as e:
                pass  # Drag & drop no disponible, usar solo clic

        # ===== LISTA DE ARCHIVOS =====
        list_frame = tk.Frame(drop_frame, bg="white")
        list_frame.pack(fill=tk.BOTH, expand=True)

        list_label = tk.Label(
            list_frame,
            text="Archivos cargados: (Ctrl+clic para seleccionar múltiples)",
            font=("Segoe UI", 9, "bold"),
            bg="white",
            fg="#2c3e50"
        )
        list_label.pack(anchor=tk.W, pady=(5, 0))

        # Scrollbar para lista
        scrollbar = tk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.file_listbox = tk.Listbox(
            list_frame,
            yscrollcommand=scrollbar.set,
            font=("Segoe UI", 9),
            height=4,
            bg="#fafafa",
            activestyle="none",
            selectmode=tk.EXTENDED
        )
        self.file_listbox.pack(fill=tk.BOTH, expand=True, pady=(5, 0))
        scrollbar.config(command=self.file_listbox.yview)

        # Botones de control de archivos
        button_frame = tk.Frame(list_frame, bg="white")
        button_frame.pack(fill=tk.X, pady=(5, 0))

        self.delete_btn = tk.Button(
            button_frame,
            text="🗑 Eliminar seleccionado",
            font=("Segoe UI", 9),
            bg="#e74c3c",
            fg="white",
            activebackground="#c0392b",
            command=self.delete_selected,
            relief=tk.FLAT,
            padx=10,
            pady=5
        )
        self.delete_btn.pack(side=tk.LEFT, padx=(0, 5))

        self.group_btn = tk.Button(
            button_frame,
            text="🔗 Agrupar como una factura",
            font=("Segoe UI", 9),
            bg="#3498db",
            fg="white",
            activebackground="#2980b9",
            command=self.group_selected,
            relief=tk.FLAT,
            padx=10,
            pady=5
        )
        self.group_btn.pack(side=tk.LEFT, padx=(0, 5))

        self.ungroup_btn = tk.Button(
            button_frame,
            text="🔓 Desagrupar",
            font=("Segoe UI", 9),
            bg="#9b59b6",
            fg="white",
            activebackground="#8e44ad",
            command=self.ungroup_selected,
            relief=tk.FLAT,
            padx=10,
            pady=5
        )
        self.ungroup_btn.pack(side=tk.LEFT, padx=(0, 5))

        clear_btn = tk.Button(
            button_frame,
            text="🗑 Limpiar todo",
            font=("Segoe UI", 9),
            bg="#95a5a6",
            fg="white",
            activebackground="#7f8c8d",
            command=self.clear_all,
            relief=tk.FLAT,
            padx=10,
            pady=5
        )
        clear_btn.pack(side=tk.LEFT)

        # ===== SECCIÓN 2: BOTÓN DE PROCESAMIENTO =====
        process_frame = tk.Frame(main_container, bg="#f5f5f5")
        process_frame.pack(fill=tk.X, pady=10)

        self.process_btn = tk.Button(
            process_frame,
            text="▶ Procesar Facturas",
            font=("Segoe UI", 12, "bold"),
            bg="#27ae60",
            fg="white",
            activebackground="#229954",
            command=self.process_files,
            relief=tk.FLAT,
            padx=20,
            pady=12
        )
        self.process_btn.pack(fill=tk.X)

        # ===== SECCIÓN 3: PANEL DE LOG =====
        log_frame = tk.LabelFrame(
            main_container,
            text="2. Estado del procesamiento",
            font=("Segoe UI", 10, "bold"),
            bg="white",
            padx=5,
            pady=5
        )
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            font=("Courier New", 9),
            bg="#1e1e1e",
            fg="#00ff00",
            insertbackground="#00ff00",
            height=15,
            state=tk.DISABLED
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

        # Configurar tags para colores
        self.log_text.tag_config("success", foreground="#00ff00")
        self.log_text.tag_config("error", foreground="#ff3333")
        self.log_text.tag_config("info", foreground="#00ccff")
        self.log_text.tag_config("summary", foreground="#ffff00")

        # Pie de página
        footer = tk.Frame(self.root, bg="#ecf0f1", height=30)
        footer.pack(fill=tk.X, side=tk.BOTTOM)
        footer.pack_propagate(False)

        footer_label = tk.Label(
            footer,
            text="FacturExtract v1.0 — Extracción de datos de facturas chilenas",
            font=("Segoe UI", 8),
            bg="#ecf0f1",
            fg="#7f8c8d"
        )
        footer_label.pack(pady=5)

    def log(self, message, tag="info"):
        """Agrega mensaje al panel de log"""
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n", tag)
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
        self.root.update()

    def on_drop_click(self, event):
        """Abre el diálogo de selección de archivos"""
        files = filedialog.askopenfilenames(
            title="Selecciona facturas",
            filetypes=[
                ("Imágenes", "*.jpg *.jpeg *.png"),
                ("JPG", "*.jpg *.jpeg"),
                ("PNG", "*.png"),
                ("Todos", "*.*")
            ]
        )
        for file in files:
            if file not in self.file_list:
                self.file_list.append(file)
        self.update_file_list()

    def on_drop(self, event):
        """Maneja archivos arrastrados (drag & drop)"""
        files = event.data.replace("{", "").replace("}", "").split()
        for file in files:
            if file.lower().endswith((".jpg", ".jpeg", ".png")):
                if file not in self.file_list:
                    self.file_list.append(file)
        self.update_file_list()

    def update_file_list(self):
        """Actualiza la lista de archivos en la GUI con indicadores de grupos"""
        self.file_listbox.delete(0, tk.END)

        # Crear un set de archivos ya agrupados para identificarlos
        grouped_files_set = set()
        for group_id, files in self.grouped_files.items():
            grouped_files_set.update(files)

        # Mostrar archivos
        for idx, file in enumerate(self.file_list):
            filename = Path(file).name

            # Buscar si este archivo está en un grupo
            group_indicator = ""
            for group_id, files in self.grouped_files.items():
                if file in files:
                    position = files.index(file) + 1
                    total = len(files)
                    group_indicator = f" [{position}/{total}]"
                    break

            display_name = filename + group_indicator
            self.file_listbox.insert(tk.END, display_name)

    def delete_selected(self):
        """Elimina el archivo seleccionado (con validación de grupos)"""
        try:
            selected_indices = list(self.file_listbox.curselection())
            if not selected_indices:
                messagebox.showwarning("Sin selección", "Por favor selecciona un archivo para eliminar")
                return

            # Obtener los archivos a eliminar
            files_to_delete = [self.file_list[i] for i in sorted(selected_indices, reverse=True)]

            # Verificar que no estén en grupos
            for file in files_to_delete:
                for group_id, files in self.grouped_files.items():
                    if file in files:
                        messagebox.showwarning(
                            "Archivo agrupado",
                            f"No puedes eliminar {Path(file).name} porque está en un grupo.\n"
                            f"Desagrúpalo primero."
                        )
                        return

            # Eliminar los archivos
            for file in files_to_delete:
                self.file_list.remove(file)

            self.update_file_list()
        except IndexError:
            messagebox.showwarning("Error", "Por favor selecciona un archivo para eliminar")

    def clear_all(self):
        """Limpia toda la lista de archivos"""
        self.file_list.clear()
        self.grouped_files.clear()
        self.next_group_id = 0
        self.update_file_list()

    def group_selected(self):
        """Agrupa exactamente 2 archivos seleccionados como una sola factura"""
        selected_indices = list(self.file_listbox.curselection())

        if len(selected_indices) == 0:
            messagebox.showwarning(
                "Sin selección",
                "Por favor selecciona al menos 1 archivo primero"
            )
            return

        if len(selected_indices) == 1:
            messagebox.showwarning(
                "Selección incompleta",
                f"Seleccionaste 1 archivo. Necesitas seleccionar 2.\n\n"
                f"Usa Ctrl+Clic para agregar otro archivo a la selección.\n\n"
                f"Pasos:\n"
                f"1. Haz clic en el primer archivo\n"
                f"2. Mantén Ctrl presionado y haz clic en el segundo\n"
                f"3. Luego haz clic en 'Agrupar'"
            )
            return

        if len(selected_indices) > 2:
            messagebox.showwarning(
                "Demasiados archivos",
                f"Seleccionaste {len(selected_indices)} archivos.\n"
                f"Solo puedo agrupar exactamente 2.\n\n"
                f"Haz clic en uno de ellos para deseleccionar los otros."
            )
            return

        # Obtener los 2 archivos seleccionados
        selected_files = [self.file_list[i] for i in selected_indices]

        # Verificar que no estén ya agrupados
        for file in selected_files:
            for group_id, files in self.grouped_files.items():
                if file in files:
                    messagebox.showwarning(
                        "Archivo agrupado",
                        "Uno de los archivos seleccionados ya está en un grupo.\n"
                        "Desagrúpalo primero."
                    )
                    return

        # Crear nuevo grupo
        group_id = self.next_group_id
        self.next_group_id += 1
        self.grouped_files[group_id] = selected_files

        self.update_file_list()
        messagebox.showinfo("Éxito", f"Agrupados:\n{Path(selected_files[0]).name}\n{Path(selected_files[1]).name}\n\nSe procesarán como una sola factura")

    def ungroup_selected(self):
        """Desagrupa un archivo seleccionado que está en un grupo"""
        selected_indices = list(self.file_listbox.curselection())

        if len(selected_indices) == 0:
            messagebox.showwarning(
                "Sin selección",
                "Por favor selecciona un archivo que esté agrupado"
            )
            return

        # Buscar si está en un grupo
        selected_file = self.file_list[selected_indices[0]]
        group_to_remove = None

        for group_id, files in self.grouped_files.items():
            if selected_file in files:
                group_to_remove = group_id
                break

        if group_to_remove is None:
            messagebox.showwarning(
                "No agrupado",
                "El archivo seleccionado no está en un grupo"
            )
            return

        # Remover el grupo
        del self.grouped_files[group_to_remove]
        self.update_file_list()
        messagebox.showinfo("Éxito", "El grupo ha sido desagrupado")

    def process_files(self):
        """Procesa los archivos en un hilo separado"""
        if not self.file_list:
            messagebox.showwarning("Sin archivos", "Por favor selecciona al menos una factura")
            return

        if self.processing:
            return

        self.processing = True
        self.process_btn.config(state=tk.DISABLED, bg="#95a5a6")
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state=tk.DISABLED)

        # Iniciar procesamiento en hilo separado
        thread = threading.Thread(target=self._process_thread)
        thread.daemon = True
        thread.start()

    def _process_thread(self):
        """Hilo de procesamiento que maneja archivos individuales y agrupados"""
        try:
            token_counter.reset()
            self.log("📂 Iniciando procesamiento de facturas...\n", "info")

            processed_count = 0
            processed_files = set()

            # Procesar grupos de imágenes
            for group_id, grouped_images in self.grouped_files.items():
                # Verificar que ambos archivos existan
                if not all(Path(f).exists() for f in grouped_images):
                    for f in grouped_images:
                        if not Path(f).exists():
                            self.log(f"❌ Archivo no encontrado: {Path(f).name}", "error")
                    continue

                success, result = process_grouped_images(grouped_images, log_callback=self.log)
                if success:
                    processed_count += 1
                    processed_files.update(grouped_images)

            # Procesar archivos individuales (no agrupados)
            for image_path in self.file_list:
                if image_path in processed_files:
                    # Este archivo ya fue procesado como parte de un grupo
                    continue

                if not Path(image_path).exists():
                    self.log(f"❌ Archivo no encontrado: {Path(image_path).name}", "error")
                    continue

                success, result = process_single_image(image_path, log_callback=self.log)
                if success:
                    processed_count += 1
                    processed_files.add(image_path)

            # Resumen de costos
            self.log("\n" + "─" * 50, "summary")
            self.log("📊 RESUMEN DE COSTOS", "summary")
            self.log("─" * 50, "summary")

            usage = token_counter.get_summary()
            self.log(f"Facturas procesadas : {processed_count}", "summary")
            self.log(f"Input tokens        : {usage['input_tokens']:,}", "summary")
            self.log(f"Output tokens       : {usage['output_tokens']:,}", "summary")
            self.log(f"Cache read tokens   : {usage['cache_read_tokens']:,}", "summary")
            self.log("─" * 50, "summary")

            # Verificar archivo Excel
            excel_files = list((BASE_DIR / "facturas").glob("**/*.xlsx"))
            if excel_files:
                latest_file = sorted(excel_files, key=lambda p: p.stat().st_mtime)[-1]
                self.log(f"\n✅ Excel generado: {latest_file.relative_to(BASE_DIR)}", "success")
            else:
                self.log("\n✅ Procesamiento completado", "success")

        except Exception as e:
            self.log(f"\n❌ Error: {str(e)}", "error")
        finally:
            self.processing = False
            self.process_btn.config(state=tk.NORMAL, bg="#27ae60")

# ==============================================================================
# 8. MODO CLI (compatibilidad hacia atrás)
# ==============================================================================

def main_cli():
    """Modo CLI - procesa imágenes desde línea de comandos"""
    if len(sys.argv) < 2:
        print("Uso: python facturextract.py <imagen1> [imagen2] ...")
        print("     python facturextract.py --gui")
        sys.exit(1)

    # Detectar si se solicita GUI
    if sys.argv[1] == "--gui":
        main_gui()
        return

    image_paths = sys.argv[1:]
    processed_count = 0

    for image_path in image_paths:
        if not Path(image_path).exists():
            print(f"Error: {image_path} no existe")
            continue

        print(f"\nProcesando: {image_path}")
        print("-" * 50)

        success, result = process_single_image(image_path)
        if success:
            print(result)
            processed_count += 1

    print("\n" + "=" * 50)
    print("Procesamiento completado.")

    # Imprimir resumen de costos
    print("\n" + "─" * 50)
    print("📊 RESUMEN DE COSTOS")
    print("─" * 50)
    usage = token_counter.get_summary()
    print(f"Facturas procesadas : {processed_count}")
    print(f"Input tokens        : {usage['input_tokens']:,}")
    print(f"Output tokens       : {usage['output_tokens']:,}")
    print(f"Cache read tokens   : {usage['cache_read_tokens']:,}")
    print("─" * 50)

def main_gui():
    """Modo GUI - interfaz gráfica"""
    root = tk.Tk()
    app = FacturExtractGUI(root)
    root.mainloop()

# ==============================================================================
# 9. PUNTO DE ENTRADA
# ==============================================================================

if __name__ == "__main__":
    # Si no hay argumentos o se pasa --gui, iniciar GUI
    if len(sys.argv) <= 1 or sys.argv[1] == "--gui":
        main_gui()
    else:
        main_cli()
