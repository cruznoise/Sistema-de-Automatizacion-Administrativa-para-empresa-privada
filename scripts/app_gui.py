import sys, os, json
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import date
from tkcalendar import DateEntry

BASE = Path(__file__).resolve().parent.parent
if str(BASE) not in sys.path:
    sys.path.insert(0, str(BASE))

from app.core.schema import load_schema
from app.core.excel_engine import generar_rendicion
from app.core.utils import mkdirp, out_filename

SCHEMA_PATH = BASE / "data" / "schemas" / "RENDICION.json"
TPL_PATH    = BASE / "assets" / "plantillas.xlsx"

DESCRIPCIONES = ["Alimentos","Hospedajes","Casetas","Transportes","Materiales / Herramientas","Gastos Diversos","Estacionamiento","Mensajeria","Combustible"]
EMPLEADO = ["ENRIQUE CUAN MARTINEZ"]
NUM_EMPL = ["60489"]   

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Rendiciones — RENDICIÓN")
        self.geometry("980x640")

        self.schema = load_schema(SCHEMA_PATH)
        self._build_ui()

    def _build_ui(self):
        # Encabezado
        frm_top = ttk.LabelFrame(self, text="Encabezado")
        frm_top.pack(fill="x", padx=10, pady=8)

        self.var_fecha = tk.StringVar(value=str(date.today()))
        self.var_resp  = tk.StringVar(value="ENRIQUE CUAN MARTINEZ")
        self.var_empl  = tk.StringVar(value="")
        self.var_area  = tk.StringVar(value="")
        self.var_cli   = tk.StringVar(value="")
        self.var_proy  = tk.StringVar(value="")
        self.var_obs   = tk.StringVar(value="")
        self.var_tipo = tk.StringVar(value="REEMBOLSO DE GASTOS")
        frm_top2 = ttk.Frame(frm_top); frm_top2.pack(fill="x", pady=3)

        ttk.Label(frm_top2, text="Tipo de rendición:", width=22).pack(side="left")
        combo_tipo = ttk.Combobox(frm_top2, textvariable=self.var_tipo,
                                values=["REEMBOLSO DE GASTOS","COMPROBACION DE GASTOS"],
                                state="readonly", width=35)
        combo_tipo.pack(side="left", padx=4)
        frm_top3 = ttk.Frame(frm_top); frm_top3.pack(fill="x", pady=3)

        ttk.Label(frm_top3, text="Periodo (DEL / AL):", width=22).pack(side="left")
        self.de_del = DateEntry(frm_top3, date_pattern="yyyy-mm-dd", locale="es_ES")
        self.de_del.pack(side="left", padx=4)
        ttk.Label(frm_top3, text=" a ").pack(side="left")
        self.de_al  = DateEntry(frm_top3, date_pattern="yyyy-mm-dd", locale="es_ES")
        self.de_al.pack(side="left", padx=4)


        def add_row(lbl, var):
            row = ttk.Frame(frm_top); row.pack(fill="x", pady=3)
            ttk.Label(row, text=lbl, width=22).pack(side="left")
            ent = ttk.Entry(row, textvariable=var)
            ent.pack(side="left", fill="x", expand=True)
            return ent

        add_row("Fecha (YYYY-MM-DD):", self.var_fecha)
        add_row("Responsable:", self.var_resp)
        add_row("Num empleado: ", self.var_empl)
        add_row("Área:", self.var_area)
        add_row("Cliente / Proyecto:", self.var_cli)
        add_row("No. Proyecto / Cliente:", self.var_proy)


        # Observaciones
        frm_obs = ttk.LabelFrame(self, text="Observaciones (máx 4 renglones en el PDF)")
        frm_obs.pack(fill="x", padx=10, pady=8)
        self.txt_obs = tk.Text(frm_obs, height=4)
        self.txt_obs.pack(fill="x", padx=6, pady=6)

        # Tabla de gastos
        frm_tbl = ttk.LabelFrame(self, text="Gastos")
        frm_tbl.pack(fill="both", expand=True, padx=10, pady=8)

        cols = ("fecha","proveedor","cliente","lugar","proy","no_factura","descripcion","importe")
        self.tree = ttk.Treeview(frm_tbl, columns=cols, show="headings", height=10)
        for c, w in zip(cols, (100,180,180,120,150,100,180,90)):
            self.tree.heading(c, text=c.upper())
            self.tree.column(c, width=w, anchor="w")
        self.tree.pack(side="left", fill="both", expand=True)

        vs = ttk.Scrollbar(frm_tbl, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        vs.pack(side="right", fill="y")

        # Botonera de filas
        frm_btns = ttk.Frame(self)
        frm_btns.pack(fill="x", padx=10, pady=4)

        ttk.Button(frm_btns, text="Agregar gasto", command=self.add_gasto_dialog).pack(side="left")
        ttk.Button(frm_btns, text="Eliminar seleccionado", command=self.del_selected).pack(side="left", padx=6)

        # Firma + PDF + Generar
        frm_bottom = ttk.Frame(self)
        frm_bottom.pack(fill="x", padx=10, pady=8)

        self.var_firma = tk.StringVar(value="")
        ttk.Label(frm_bottom, text="Firma PNG:").pack(side="left")
        ttk.Entry(frm_bottom, textvariable=self.var_firma, width=50).pack(side="left", padx=4)
        ttk.Button(frm_bottom, text="Buscar...", command=self.pick_firma).pack(side="left", padx=4)

        self.var_pdf = tk.BooleanVar(value=False)
        ttk.Checkbutton(frm_bottom, text="Exportar también a PDF", variable=self.var_pdf).pack(side="left", padx=12)

        ttk.Button(frm_bottom, text="Generar XLSX / PDF", command=self.generar).pack(side="right")

        # Ayuda mínima de atajos
        tip = ttk.Label(self, text="Doble click en una fila para editarla.", foreground="#666")
        tip.pack(fill="x", padx=10)

        self.tree.bind("<Double-1>", self.on_edit_row)

    def pick_firma(self):
        p = filedialog.askopenfilename(title="Selecciona firma PNG", filetypes=[("Imagen PNG","*.png")])
        if p: self.var_firma.set(p)

    def add_gasto_dialog(self, existing=None, iid=None):
        dlg = tk.Toplevel(self); dlg.title("Gasto")
        dlg.transient(self); dlg.grab_set()

        vars = {}
        def row(lbl, key, w=40):
            frame = ttk.Frame(dlg); frame.pack(fill="x", padx=10, pady=4)
            ttk.Label(frame, text=lbl, width=20).pack(side="left")
            v = tk.StringVar(value = (existing.get(key,"") if existing else ""))
            ent = ttk.Entry(frame, textvariable=v, width=w); ent.pack(side="left")
            vars[key] = v
            return ent

        e1 = row("Fecha (YYYY-MM-DD):", "fecha")
        row("Proveedor:", "proveedor")
        row("Cliente/Proyecto:", "cliente")
        row("Lugar:", "lugar")
        row("No. Proyecto/Cliente:", "proy")
        row("No. Factura:", "no_factura")

        # Descripción como combo
        frame = ttk.Frame(dlg); frame.pack(fill="x", padx=10, pady=4)
        ttk.Label(frame, text="Descripción:", width=20).pack(side="left")
        vdesc = tk.StringVar(value=(existing.get("descripcion","") if existing else DESCRIPCIONES[0]))
        combo = ttk.Combobox(frame, textvariable=vdesc, values=DESCRIPCIONES, state="readonly", width=37)
        combo.pack(side="left")
        vars["descripcion"] = vdesc

        # Importe
        row("Importe:", "importe")

        # Botones
        btns = ttk.Frame(dlg); btns.pack(fill="x", padx=10, pady=8)
        def aceptar():
            data = {k:v.get().strip() for k,v in vars.items()}
            # validaciones mínimas
            if not data["fecha"] or not data["proveedor"] or not data["importe"]:
                messagebox.showerror("Error", "Fecha, Proveedor e Importe son obligatorios.")
                return
            try:
                float(data["importe"].replace(",",""))
            except:
                messagebox.showerror("Error", "Importe inválido.")
                return
            if iid:
                self.tree.item(iid, values=(data["fecha"],data["proveedor"],data["cliente"],data["lugar"],data["proy"],data["no_factura"],data["descripcion"],data["importe"]))
            else:
                self.tree.insert("", "end", values=(data["fecha"],data["proveedor"],data["cliente"],data["lugar"],data["proy"],data["no_factura"],data["descripcion"],data["importe"]))
            dlg.destroy()
        ttk.Button(btns, text="Aceptar", command=aceptar).pack(side="right")
        ttk.Button(btns, text="Cancelar", command=dlg.destroy).pack(side="right", padx=6)

        e1.focus_set()
        dlg.wait_window()

    def on_edit_row(self, event):
        iid = self.tree.focus()
        if not iid: return
        vals = self.tree.item(iid, "values")
        existing = {
            "fecha":vals[0], "proveedor":vals[1], "cliente":vals[2], "lugar":vals[3],
            "proy":vals[4], "no_factura":vals[5], "descripcion":vals[6], "importe":vals[7]
        }
        self.add_gasto_dialog(existing=existing, iid=iid)

    def del_selected(self):
        iid = self.tree.focus()
        if iid: self.tree.delete(iid)

    def generar(self):
        # Construir diccionario de datos
        encabezado = {
            "fecha": self.var_fecha.get().strip() or str(date.today()),
            "responsable": self.var_resp.get().strip(),
            "area": self.var_area.get().strip(),
            "cliente_nombre": self.var_cli.get().strip(),
            "proyecto_clave": self.var_proy.get().strip(),
            "tipo_rendicion": self.var_tipo.get().strip().upper(),
            "periodo_del": self.de_del.get_date().isoformat(),
            "periodo_al":  self.de_al.get_date().isoformat(),
        }
        if not encabezado["responsable"] or not encabezado["proyecto_clave"]:
            messagebox.showerror("Error", "Responsable y No. Proyecto/Cliente son obligatorios.")
            return

        gastos = []
        for iid in self.tree.get_children():
            f, prov, cli, lug, proy, nf, desc, imp = self.tree.item(iid, "values")
            gastos.append({
                "fecha": f, "proveedor": prov, "cliente_proj": cli, "lugar": lug,
                "proy_clave": proy, "no_factura": nf, "descripcion": desc, "importe": imp
            })

        data = {
            "plantilla": "RENDICION",
            "encabezado": encabezado,
            "gastos": gastos,
            "observaciones": self.txt_obs.get("1.0", "end").strip(),
            "firma_png": self.var_firma.get().strip() or None,
            "pdf": bool(self.var_pdf.get())
        }

        out_dir = BASE / self.schema["salida"]["folder"]
        mkdirp(out_dir)
        fname = out_filename(self.schema["salida"]["filename"], encabezado) + ".xlsx"
        out_xlsx = out_dir / fname

        try:
            generar_rendicion(
                xlsx_template_path=TPL_PATH,
                schema=self.schema,
                data=data,
                firma_png=(Path(data["firma_png"]) if data["firma_png"] else None),
                out_xlsx=out_xlsx,
                to_pdf=data["pdf"]
            )
        except Exception as e:
            messagebox.showerror("Error al generar", str(e))
            return

        messagebox.showinfo("Listo", f"Generado:\n{out_xlsx}")
        try:
            os.startfile(out_dir)
        except Exception:
            pass

if __name__ == "__main__":
    app = App()
    app.mainloop()
