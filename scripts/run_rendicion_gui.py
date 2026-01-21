import sys, json, os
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

    messagebox.showinfo("Rendiciones", f"Generado:\n{out_xlsx}\n\nSe abrirá la carpeta de salida.")
    os.startfile(out_dir)

if __name__ == "__main__":
    main()
