from pathlib import Path
import shutil, json

BASE = Path.cwd()

def write(path: Path, content: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")
    print("✓", path)

# __init__ para paquetes
write(BASE/"app/__init__.py", "")
write(BASE/"app/core/__init__.py", "")

# requirements (sin pandas)
write(BASE/"requirements.txt", "openpyxl==3.1.5\nxlwings==0.32.1\n")

# anchors.py
write(BASE/"app/core/anchors.py", '''from openpyxl.utils import get_column_letter

def find_label(ws, text_upper: str, col_hint: str | None = None, max_rows: int = 200, max_cols: int = 80):
    text_upper = text_upper.upper()
    col_idx_hint = None
    if col_hint:
        col_idx_hint = ord(col_hint.upper()) - ord('A') + 1
    for r in range(1, max_rows+1):
        for c in range(1, max_cols+1):
            if col_idx_hint and c != col_idx_hint:
                continue
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and text_upper in v.upper():
                return (r, c, v)
    return None

def ensure_rows_before(ws, anchor_row: int, needed_rows: int, start_row: int, template_row: int):
    capacity = (anchor_row - start_row)
    if capacity >= needed_rows:
        return 0
    to_insert = needed_rows - capacity
    ws.insert_rows(anchor_row, amount=to_insert)
    return to_insert

def top_left_of_merged(ws, row: int, col: int):
    cell = ws.cell(row=row, column=col)
    if cell.merge_cells:
        for m in ws.merged_cells.ranges:
            if (row, col) in m.cells:
                return (m.min_row, m.min_col, m.max_row, m.max_col)
    return (row, col, row, col)
''')

# number_to_text_es.py
write(BASE/"app/core/number_to_text_es.py", '''UNIDADES = ['','UNO','DOS','TRES','CUATRO','CINCO','SEIS','SIETE','OCHO','NUEVE']
DECENAS = ['','DIEZ','VEINTE','TREINTA','CUARENTA','CINCUENTA','SESENTA','SETENTA','OCHENTA','NOVENTA']
DECENAS_COMP = {11:'ONCE',12:'DOCE',13:'TRECE',14:'CATORCE',15:'QUINCE',16:'DIECISÉIS',17:'DIECISIETE',18:'DIECIOCHO',19:'DIECINUEVE'}
CENTENAS = ['','CIEN','DOSCIENTOS','TRESCIENTOS','CUATROCIENTOS','QUINIENTOS','SEISCIENTOS','SETECIENTOS','OCHOCIENTOS','NOVECIENTOS']

def _centenas(n):
    c = n // 100; d = (n % 100) // 10; u = n % 10
    partes = []
    if c:
        if c == 1 and (d or u): partes.append('CIENTO')
        else: partes.append(CENTENAS[c])
    if d == 1 and u > 0:
        partes.append(DECENAS_COMP[10+u]); return ' '.join(partes).strip()
    if d:
        if d == 2 and u: return ('VEINTI' + ( 'UNO' if u==1 else UNIDADES[u].lower() )).upper()
        partes.append(DECENAS[d])
    if u:
        partes.append(('Y ' if d>=3 else '') + UNIDADES[u])
    return ' '.join(partes).strip()

def numero_a_letras_entero(n: int) -> str:
    if n == 0: return 'CERO'
    pref = ''
    if n < 0: n = -n; pref = 'MENOS '
    partes = []
    grupos = [(1_000_000_000,'MIL MILLONES'),(1_000_000,'MILLON'),(1_000,'MIL'),(1,'')]
    resto = n
    for valor, nombre in grupos:
        if resto >= valor:
            q = resto // valor; resto %= valor
            if valor == 1_000_000:
                partes.append('UN MILLON' if q==1 else _centenas(q) + ' MILLONES')
            elif valor == 1_000_000_000:
                partes.append(_centenas(q) + ' MIL MILLONES')
            elif valor == 1_000:
                partes.append('MIL' if q==1 else _centenas(q) + ' MIL')
            else:
                partes.append(_centenas(q))
    return (pref + ' '.join([p for p in partes if p]).replace('  ',' ').strip()).strip()

def importe_a_letras(value: float) -> str:
    entero = int(value)
    centavos = int(round((value - entero) * 100)) % 100
    return f"{numero_a_letras_entero(entero)} PESOS {centavos:02d}/100 MXN"
''')

# schema.py
write(BASE/"app/core/schema.py", '''import json, datetime
from pathlib import Path

def load_schema(path: str | Path):
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)

def normalize_date(s):
    if s == "today":
        return datetime.date.today()
    if isinstance(s, (datetime.date, datetime.datetime)):
        return s.date() if isinstance(s, datetime.datetime) else s
    return datetime.datetime.strptime(str(s), "%Y-%m-%d").date()

def apply_defaults(encabezado, schema_head):
    out = dict(encabezado)
    for k, spec in schema_head.items():
        if k not in out and spec.get('default') == 'today':
            out[k] = normalize_date('today')
    return out
''')

# utils.py
write(BASE/"app/core/utils.py", '''from datetime import datetime
from pathlib import Path

def out_filename(pattern: str, ctx: dict) -> str:
    fecha = ctx.get('fecha') or datetime.now().date().isoformat()
    safe_resp = (ctx.get('responsable','').replace(' ', '_'))
    safe_proj = (ctx.get('proyecto_clave','').replace(' ', '_'))
    name = pattern.replace('${fecha}', str(fecha)).replace('${responsable}', safe_resp).replace('${proyecto_clave}', safe_proj)
    return name

def mkdirp(path):
    Path(path).mkdir(parents=True, exist_ok=True)
''')

# excel_engine.py
write(BASE/"app/core/excel_engine.py", '''from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from openpyxl.drawing.image import Image as XLImage
from pathlib import Path
from .anchors import find_label, ensure_rows_before
from .number_to_text_es import importe_a_letras
from .schema import normalize_date

def copy_row_style(ws, src_row: int, dst_row: int, max_cols: int = 80):
    for c in range(1, max_cols+1):
        sc = ws.cell(row=src_row, column=c)
        dc = ws.cell(row=dst_row, column=c)
        dc.font = sc.font; dc.fill = sc.fill; dc.border = sc.border
        dc.alignment = sc.alignment; dc.number_format = sc.number_format

def sum_column(ws, col_letter: str, start_row: int, end_row: int) -> float:
    total = 0.0
    for r in range(start_row, end_row+1):
        v = ws.cell(row=r, column=column_index_from_string(col_letter)).value
        if isinstance(v, (int, float)):
            total += float(v)
    return round(total, 2)

def write_observaciones(ws, anchor_row: int, text: str, lines: int = 4):
    if not text: return
    s = text.strip()
    parts = [s[i:i+115] for i in range(0, min(len(s), 115*lines), 115)]
    for i in range(lines):
        row = anchor_row + 1 + i
        ws.cell(row=row, column=1, value=(parts[i] if i < len(parts) else ""))

def insert_signature(ws, label_row: int, png_path: Path, max_height_px: int = 90):
    if not png_path or not Path(png_path).exists(): return
    target_row = label_row - 2 if label_row > 2 else label_row
    img = XLImage(str(png_path))
    img.height = max_height_px
    ws.add_image(img, f"A{target_row}")

def write_importe_en_letra(ws, total_value: float, label_hit):
    text = importe_a_letras(total_value).upper()
    if label_hit:
        r, c, _ = label_hit
        ws.cell(row=r+1, column=column_index_from_string("AP"), value=text)
    else:
        ws.cell(row=35, column=column_index_from_string("AP"), value=text)

def _export_pdf_excel_with_xlwings(xlsx_path: Path, out_dir: Path) -> bool:
    try:
        import xlwings as xw
        app = xw.App(visible=False)
        ok = False
        try:
            wb = app.books.open(str(xlsx_path))
            pdf_path = out_dir / (xlsx_path.stem + ".pdf")
            wb.api.ExportAsFixedFormat(0, str(pdf_path))
            wb.close(); app.quit()
            ok = True
        except Exception:
            try: wb.close()
            except Exception: pass
            app.quit()
        return ok
    except Exception:
        return False

def _export_pdf_libreoffice(xlsx_path: Path, out_dir: Path) -> bool:
    try:
        import subprocess, shutil as _sh
        candidates = ["soffice", r"C:\\Program Files\\LibreOffice\\program\\soffice.com"]
        exe = None
        for cand in candidates:
            if _sh.which(cand) or Path(cand).exists():
                exe = cand; break
        if not exe: return False
        subprocess.run([exe,"--headless","--convert-to","pdf","--outdir",str(out_dir),str(xlsx_path)], check=True)
        return True
    except Exception:
        return False

def generar_rendicion(xlsx_template_path: Path, schema: dict, data: dict, firma_png: Path | None, out_xlsx: Path, to_pdf: bool = False):
    wb = load_workbook(xlsx_template_path)
    ws = wb["RENDICION"]

    # 1) Encabezado
    head = data.get("encabezado", {})
    for k, spec in schema["encabezado"].items():
        val = head.get(k)
        if val is None and spec.get("default") == "today":
            val = normalize_date("today")
        if k == "fecha" and isinstance(val, str):
            val = normalize_date(val)
        ws[spec["xlsx"]] = val

    # 2) Anclas
    obs_hit   = find_label(ws, schema["anchors"]["observaciones_label"]["text"], schema["anchors"]["observaciones_label"]["col"])
    total_hit = find_label(ws, schema["anchors"]["total_label"]["text"], schema["anchors"]["total_label"]["col"])
    firma_hit = find_label(ws, schema["anchors"]["firma_resp_label"]["text"], schema["anchors"]["firma_resp_label"]["col"])
    letra_hit = find_label(ws, schema["anchors"]["importe_letra_label"]["text"], schema["anchors"]["importe_letra_label"]["col"])

    start_row = schema["tabla_items"]["start_row"]
    row_tmpl  = schema["tabla_items"]["row_template"]
    cols_spec = schema["tabla_items"]["columns"]
    items     = data.get("gastos", [])

    # 3) Garantizar espacio antes de total
    if total_hit:
        ensure_rows_before(ws, total_hit[0], len(items), start_row, row_tmpl)

    # 4) Escribir filas
    for i, item in enumerate(items):
        r = start_row + i
        copy_row_style(ws, row_tmpl, r, max_cols=80)

        no_fact = (item.get("no_factura") or "").strip()
        if not item.get("facturable"):
            item["facturable"] = "SI" if no_fact else "NO"
        if not item.get("deducible"):
            item["deducible"] = "SI" if no_fact else "NO"

        for field, spec in cols_spec.items():
            col_letter = spec["col"]
            val = item.get(field)
            if field == "fecha" and isinstance(val, str):
                try: val = normalize_date(val)
                except Exception: pass
            if field == "importe" and isinstance(val, str):
                try: val = float(val.replace(',', ''))
                except Exception: pass
            ws.cell(row=r, column=column_index_from_string(col_letter), value=val)

    # 5) Observaciones
    if obs_hit:
        write_observaciones(ws, obs_hit[0], data.get("observaciones", ""), lines=schema["observaciones"]["lines_below_label"])

    # 6) Totales
    end_row = start_row + len(items) - 1 if items else start_row - 1
    total_value = sum_column(ws, schema["totales"]["value_col"], start_row, end_row) if items else 0.0
    if total_hit:
        ws.cell(row=total_hit[0], column=column_index_from_string(schema["totales"]["value_col"]), value=total_value)

    # 7) Firma
    if firma_hit and firma_png:
        insert_signature(ws, firma_hit[0], Path(firma_png), max_height_px=schema["firma"]["max_height_px"])

    # 8) Importe en letra
    write_importe_en_letra(ws, total_value, letra_hit)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_xlsx)

    if to_pdf:
        ok = _export_pdf_excel_with_xlwings(out_xlsx, out_xlsx.parent)
        if not ok:
            ok = _export_pdf_libreoffice(out_xlsx, out_xlsx.parent)
        if not ok:
            print("[WARN] No se pudo exportar a PDF: instala Excel (xlwings) o LibreOffice.")
''')

# schema JSON
schema_json = {
  "plantilla": "RENDICION",
  "version": 4,
  "encabezado": {
    "fecha":          {"type":"date","xlsx":"A4","default":"today","required": True},
    "responsable":    {"type":"string","xlsx":"F4","required": True},
    "area":           {"type":"string","xlsx":"D5","required": True},
    "cliente_nombre": {"type":"string","xlsx":"O9","required": True},
    "proyecto_clave": {"type":"string","xlsx":"Z9","required": True}
  },
  "tabla_items": {
    "name":"gastos","headers_row":8,"start_row":9,"row_template":9,"max_rows":400,
    "columns": {
      "fecha":        {"type":"date","col":"A","required": True},
      "proveedor":    {"type":"string","col":"D","required": True},
      "cliente_proj": {"type":"string","col":"O"},
      "lugar":        {"type":"string","col":"U"},
      "proy_clave":   {"type":"string","col":"Z"},
      "no_factura":   {"type":"string","col":"AG"},
      "facturable":   {"type":"enum","col":"AK","choices":["SI","NO"],"default_rule":"IF(no_factura!='','SI','NO')"},
      "descripcion":  {"type":"enum","col":"AN","choices":["Alimentos","Hospedajes","Casetas","Transportes","Materiales / Herramientas","Gastos Diversos","Estacionamiento","Mensajeria","Combustible"],"required": True},
      "deducible":    {"type":"enum","col":"AW","choices":["SI","NO"],"default_rule":"IF(no_factura!='','SI','NO')"},
      "importe":      {"type":"number","col":"AY","required": True,"min":0}
    }
  },
  "anchors": {
    "observaciones_label": {"text":"OBSERVACIONES","col":"A"},
    "total_label": {"text":"IMPORTE TOTAL","col":"AW"},
    "firma_resp_label": {"text":"RESPONSABLE DEL GASTO","col":"A"},
    "importe_letra_label": {"text":"IMPORTE EN LETRA","col":"AP"}
  },
  "observaciones": {"lines_below_label":4,"wrap": True,"merge_until_col":"AV"},
  "totales": {"value_col":"AY","calc":"sum(gastos.importe)","write_at_row_of":"total_label"},
  "firma": {"empleado_field":"responsable","png_from_catalog": True,"anchor_above_label":"firma_resp_label","max_height_px":90,"keep_aspect": True},
  "importe_en_letra": {"label":"importe_letra_label","format":"MAYUSCULAS_PESOS_CC_100_MXN"},
  "salida": {"folder":"salidas/RENDICION","filename":"RENDICION_${fecha}_${proyecto_clave}_${responsable}"}
}
write(BASE/"data/schemas/RENDICION.json", json.dumps(schema_json, indent=2, ensure_ascii=False))

# GUI runner
write(BASE/"scripts/run_rendicion_gui.py", '''import sys, json, os
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

BASE = Path(__file__).resolve().parent.parent
if hasattr(sys, "_MEIPASS"):
    BASE = Path(sys._MEIPASS)

if str(BASE) not in sys.path:
    sys.path.insert(0, str(BASE))

from app.core.schema import load_schema
from app.core.excel_engine import generar_rendicion
from app.core.utils import out_filename, mkdirp

SCHEMA = BASE / "data" / "schemas" / "RENDICION.json"
TPL    = BASE / "assets" / "plantillas.xlsx"

def main():
    root = tk.Tk()
    root.withdraw()
    messagebox.showinfo("Rendiciones", "Selecciona un archivo JSON con los datos de RENDICIÓN.")
    json_path = filedialog.askopenfilename(title="Selecciona JSON de datos", filetypes=[("JSON","*.json")])
    if not json_path:
        return
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    schema = load_schema(SCHEMA)
    out_dir = BASE / schema["salida"]["folder"]
    mkdirp(out_dir)
    fname = out_filename(schema["salida"]["filename"], data.get("encabezado", {})) + ".xlsx"
    out_xlsx = out_dir / fname

    firma = data.get("firma_png")
    if firma:
        firma = (BASE / firma) if not Path(firma).is_absolute() else Path(firma)

    generar_rendicion(
        xlsx_template_path=TPL,
        schema=schema,
        data=data,
        firma_png=firma,
        out_xlsx=out_xlsx,
        to_pdf=data.get("pdf", False)
    )

    messagebox.showinfo("Rendiciones", f"Generado:\\n{out_xlsx}\\n\\nSe abrirá la carpeta de salida.")
    os.startfile(out_dir)

if __name__ == "__main__":
    main()
''')

# JSON de ejemplo
example = {
  "plantilla": "RENDICION",
  "encabezado": {
    "fecha": "2025-08-14",
    "responsable": "ENRIQUE CUAN MARTINEZ",
    "area": "TECNOLOGIA",
    "cliente_nombre": "LIVERPOOL MANTENIMIENTO",
    "proyecto_clave": "MX0000MTTLIV170424X3"
  },
  "gastos": [
    {"fecha":"2025-07-14","proveedor":"TELEN MEXICO","cliente_proj":"LIVERPOOL MANTENIMIENTO","lugar":"MEXICALI","proy_clave":"MX0000MTTLIV170424X3","no_factura":"6982","descripcion":"Alimentos","importe":59.00},
    {"fecha":"2025-07-15","proveedor":"CADENA COMERCIAL OXXO","cliente_proj":"LIVERPOOL MANTENIMIENTO","lugar":"MEXICALI","proy_clave":"MX0000MTTLIV170424X3","no_factura":"29721","descripcion":"Alimentos","importe":59.00},
    {"fecha":"2025-07-15","proveedor":"VALE EN BLANCO ALIMENTOS","cliente_proj":"LIVERPOOL MANTENIMIENTO","lugar":"MEXICALI","proy_clave":"MX0000MTTLIV170424X3","no_factura":"","descripcion":"Alimentos","importe":165.00}
  ],
  "observaciones": "Texto de ejemplo de observaciones que puede ocupar hasta cuatro renglones.",
  "firma_png": "assets/firmas/ENRIQUE_CUAN_MARTINEZ.png",
  "pdf": False
}
write(BASE/"data/examples/rendicion_ejemplo.json", json.dumps(example, indent=2, ensure_ascii=False))

# Copiar plantilla si existe en raíz con este nombre
src_tpl = BASE/"Formato viáticos.xlsx"
dst_tpl = BASE/"assets/plantillas.xlsx"
if src_tpl.exists():
    dst_tpl.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy(src_tpl, dst_tpl)
    print("✓ Copiada plantilla:", src_tpl, "→", dst_tpl)
else:
    print("⚠ No encontré 'Formato viáticos.xlsx' en esta carpeta.")
    print("   Copia tu plantilla a: assets\\plantillas.xlsx")

print("\nListo. Ahora instala deps y corre la GUI:")
print("  pip install -r requirements.txt")
print("  python scripts\\run_rendicion_gui.py")
