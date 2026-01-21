"""
GUI Principal - Sistema de Rendiciones
Soporta múltiples plantillas con funciones avanzadas
"""
import sys
import os
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import date, datetime
from tkcalendar import DateEntry
import json

# Configurar paths
BASE = Path(__file__).resolve().parent
if str(BASE) not in sys.path:
    sys.path.insert(0, str(BASE))

from app.core.schema import load_schema
from app.core.excel_engine import generar_rendicion
from app.core.utils import mkdirp, out_filename
from app.core.config import ConfigManager, get_template_defaults
from app.core.validation import Validator, ValidationError
from app.core.drafts import DraftManager
from app.core.pdf_export import get_pdf_exporter

# Constantes
DESCRIPCIONES = [
    "Alimentos",
    "Hospedajes",
    "Casetas",
    "Transportes",
    "Materiales / Herramientas",
    "Gastos Diversos",
    "Estacionamiento",
    "Mensajeria",
    "Combustible"
]

EMPLEADOS = ["ENRIQUE CUAN MARTINEZ"]
NUM_EMPLEADOS = ["60489"]


class RendicionesApp(tk.Tk):
    """Aplicación principal de rendiciones"""
    
    def __init__(self):
        super().__init__()
        self.title("Sistema de Rendiciones v2.0")
        self.geometry("1100x750")
        
        # Managers
        self.config_mgr = ConfigManager(BASE)
        self.draft_mgr = DraftManager(BASE)
        self.pdf_exporter = get_pdf_exporter()
        
        # Schema actual
        self.schema = load_schema(BASE / "data" / "schemas" / "RENDICION.json")
        
        # Auto-save timer
        self.autosave_id = None
        
        self._build_ui()
        self._setup_autosave()
        self._try_load_autosave()
        
        # Bind cierre de ventana
        self.protocol("WM_DELETE_WINDOW", self._on_closing)
    
    def _build_ui(self):
        """Construye la interfaz principal"""
        
        # === MENÚ ===
        menubar = tk.Menu(self)
        self.config(menu=menubar)
        
        # Menú Archivo
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Archivo", menu=file_menu)
        file_menu.add_command(label="Guardar borrador...", command=self.save_draft_dialog)
        file_menu.add_command(label="Cargar borrador...", command=self.load_draft_dialog)
        file_menu.add_separator()
        file_menu.add_command(label="Salir", command=self._on_closing)
        
        # Menú Ayuda
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Ayuda", menu=help_menu)
        help_menu.add_command(label="Acerca de...", command=self.show_about)
        
        # === STATUS BAR ===
        self.status_bar = ttk.Label(self, text=self.pdf_exporter.get_status_message(), 
                                    relief=tk.SUNKEN, anchor=tk.W)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        
        # === CONTENEDOR PRINCIPAL ===
        main_frame = ttk.Frame(self)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # === ENCABEZADO ===
        self._build_header(main_frame)
        
        # === OBSERVACIONES ===
        self._build_observaciones(main_frame)
        
        # === TABLA DE GASTOS ===
        self._build_gastos_table(main_frame)
        
        # === PANEL INFERIOR ===
        self._build_bottom_panel(main_frame)
    
    def _build_header(self, parent):
        """Construye la sección de encabezado"""
        frm_top = ttk.LabelFrame(parent, text="Encabezado")
        frm_top.pack(fill="x", padx=5, pady=5)
        
        # Variables
        self.var_fecha = tk.StringVar(value=str(date.today()))
        self.var_resp = tk.StringVar(value="ENRIQUE CUAN MARTINEZ")
        self.var_num_empl = tk.StringVar(value="60489")
        self.var_area = tk.StringVar(value="")
        self.var_cli = tk.StringVar(value="")
        self.var_proy = tk.StringVar(value="")
        self.var_tipo = tk.StringVar(value="REEMBOLSO DE GASTOS")
        
        # Grid layout
        row = 0
        
        # Tipo de rendición
        ttk.Label(frm_top, text="Tipo de rendición:").grid(row=row, column=0, sticky="w", padx=5, pady=3)
        combo_tipo = ttk.Combobox(frm_top, textvariable=self.var_tipo,
                                  values=["REEMBOLSO DE GASTOS", "COMPROBACION DE GASTOS"],
                                  state="readonly", width=35)
        combo_tipo.grid(row=row, column=1, sticky="ew", padx=5, pady=3)
        row += 1
        
        # Periodo
        ttk.Label(frm_top, text="Periodo (DEL / AL):").grid(row=row, column=0, sticky="w", padx=5, pady=3)
        periodo_frame = ttk.Frame(frm_top)
        periodo_frame.grid(row=row, column=1, sticky="ew", padx=5, pady=3)
        
        self.de_del = DateEntry(periodo_frame, date_pattern="yyyy-mm-dd", locale="es_ES")
        self.de_del.pack(side="left", padx=2)
        ttk.Label(periodo_frame, text=" a ").pack(side="left")
        self.de_al = DateEntry(periodo_frame, date_pattern="yyyy-mm-dd", locale="es_ES")
        self.de_al.pack(side="left", padx=2)
        row += 1
        
        # Fecha
        ttk.Label(frm_top, text="Fecha:").grid(row=row, column=0, sticky="w", padx=5, pady=3)
        ttk.Entry(frm_top, textvariable=self.var_fecha).grid(row=row, column=1, sticky="ew", padx=5, pady=3)
        row += 1
        
        # Responsable
        ttk.Label(frm_top, text="Responsable:").grid(row=row, column=0, sticky="w", padx=5, pady=3)
        combo_resp = ttk.Combobox(frm_top, textvariable=self.var_resp, values=EMPLEADOS)
        combo_resp.grid(row=row, column=1, sticky="ew", padx=5, pady=3)
        row += 1
        
        # Número de empleado
        ttk.Label(frm_top, text="Núm. empleado:").grid(row=row, column=0, sticky="w", padx=5, pady=3)
        combo_num = ttk.Combobox(frm_top, textvariable=self.var_num_empl, values=NUM_EMPLEADOS)
        combo_num.grid(row=row, column=1, sticky="ew", padx=5, pady=3)
        row += 1
        
        # Área
        ttk.Label(frm_top, text="Área:").grid(row=row, column=0, sticky="w", padx=5, pady=3)
        ttk.Entry(frm_top, textvariable=self.var_area).grid(row=row, column=1, sticky="ew", padx=5, pady=3)
        row += 1
        
        # Cliente/Proyecto
        ttk.Label(frm_top, text="Cliente / Proyecto:").grid(row=row, column=0, sticky="w", padx=5, pady=3)
        ttk.Entry(frm_top, textvariable=self.var_cli).grid(row=row, column=1, sticky="ew", padx=5, pady=3)
        row += 1
        
        # No. Proyecto/Cliente
        ttk.Label(frm_top, text="No. Proyecto / Cliente:").grid(row=row, column=0, sticky="w", padx=5, pady=3)
        ttk.Entry(frm_top, textvariable=self.var_proy).grid(row=row, column=1, sticky="ew", padx=5, pady=3)
        
        # Configurar columnas
        frm_top.columnconfigure(1, weight=1)
    
    def _build_observaciones(self, parent):
        """Construye la sección de observaciones"""
        frm_obs = ttk.LabelFrame(parent, text="Observaciones (máx 4 renglones en PDF)")
        frm_obs.pack(fill="x", padx=5, pady=5)
        
        self.txt_obs = tk.Text(frm_obs, height=4, wrap=tk.WORD)
        self.txt_obs.pack(fill="x", padx=6, pady=6)
    
    def _build_gastos_table(self, parent):
        """Construye la tabla de gastos"""
        frm_tbl = ttk.LabelFrame(parent, text="Gastos")
        frm_tbl.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Frame para tabla y scrollbar
        tbl_container = ttk.Frame(frm_tbl)
        tbl_container.pack(fill=tk.BOTH, expand=True)
        
        cols = ("fecha", "proveedor", "cliente", "lugar", "proy", "no_factura", "descripcion", "importe")
        self.tree = ttk.Treeview(tbl_container, columns=cols, show="headings", height=10)
        
        # Configurar columnas
        headers = {
            "fecha": ("FECHA", 100),
            "proveedor": ("PROVEEDOR", 180),
            "cliente": ("CLIENTE", 180),
            "lugar": ("LUGAR", 120),
            "proy": ("PROYECTO", 150),
            "no_factura": ("NO. FACTURA", 100),
            "descripcion": ("DESCRIPCIÓN", 180),
            "importe": ("IMPORTE", 90)
        }
        
        for col, (text, width) in headers.items():
            self.tree.heading(col, text=text)
            self.tree.column(col, width=width, anchor="w")
        
        self.tree.pack(side="left", fill=tk.BOTH, expand=True)
        
        # Scrollbar
        vs = ttk.Scrollbar(tbl_container, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        vs.pack(side="right", fill="y")
        
        # Botones de tabla
        btn_frame = ttk.Frame(frm_tbl)
        btn_frame.pack(fill="x", padx=6, pady=6)
        
        ttk.Button(btn_frame, text="Agregar gasto", command=self.add_gasto_dialog).pack(side="left", padx=2)
        ttk.Button(btn_frame, text="Editar seleccionado", command=self.edit_selected).pack(side="left", padx=2)
        ttk.Button(btn_frame, text="Eliminar seleccionado", command=self.del_selected).pack(side="left", padx=2)
        
        # Total label
        self.lbl_total = ttk.Label(btn_frame, text="Total: $0.00", font=("Arial", 10, "bold"))
        self.lbl_total.pack(side="right", padx=10)
        
        # Bind doble click
        self.tree.bind("<Double-1>", lambda e: self.edit_selected())
        
        # Bind para actualizar total
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.update_total_display())
    
    def _build_bottom_panel(self, parent):
        """Construye el panel inferior con firma y botones"""
        frm_bottom = ttk.Frame(parent)
        frm_bottom.pack(fill="x", padx=5, pady=5)
        
        # Firma
        firma_frame = ttk.LabelFrame(frm_bottom, text="Firma")
        firma_frame.pack(side="left", fill="x", expand=True, padx=5)
        
        self.var_firma = tk.StringVar(value="")
        ttk.Entry(firma_frame, textvariable=self.var_firma).pack(side="left", fill="x", expand=True, padx=5, pady=5)
        ttk.Button(firma_frame, text="Buscar...", command=self.pick_firma).pack(side="left", padx=5, pady=5)
        
        # Opciones
        opts_frame = ttk.LabelFrame(frm_bottom, text="Opciones")
        opts_frame.pack(side="left", padx=5)
        
        self.var_pdf = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts_frame, text="Exportar a PDF", variable=self.var_pdf).pack(padx=10, pady=5)
        
        # Botón generar
        btn_frame = ttk.Frame(frm_bottom)
        btn_frame.pack(side="right", padx=5)
        
        ttk.Button(btn_frame, text="GENERAR", command=self.generar, 
                  style="Accent.TButton").pack(pady=5, ipadx=20, ipady=10)
    
    def _setup_autosave(self):
        """Configura el auto-guardado periódico"""
        def do_autosave():
            try:
                data = self._collect_data()
                self.draft_mgr.auto_save("RENDICION", data)
                self.status_bar.config(text="Auto-guardado realizado")
                self.after(2000, lambda: self.status_bar.config(text=self.pdf_exporter.get_status_message()))
            except Exception as e:
                print(f"Auto-save error: {e}")
            
            # Programar próximo auto-save (cada 2 minutos)
            self.autosave_id = self.after(120000, do_autosave)
        
        # Iniciar después de 2 minutos
        self.autosave_id = self.after(120000, do_autosave)
    
    def _try_load_autosave(self):
        """Intenta cargar el último auto-guardado"""
        try:
            draft_data = self.draft_mgr.load_auto_save("RENDICION")
            if draft_data:
                response = messagebox.askyesno(
                    "Auto-guardado encontrado",
                    "Se encontró un borrador auto-guardado. ¿Deseas cargarlo?"
                )
                if response:
                    self._load_draft_data(draft_data['data'])
        except Exception as e:
            print(f"Failed to load auto-save: {e}")
    
    def _on_closing(self):
        """Maneja el cierre de la aplicación"""
        if self.autosave_id:
            self.after_cancel(self.autosave_id)
        
        # Preguntar si guardar
        if self.tree.get_children():
            response = messagebox.askyesnocancel(
                "Salir",
                "¿Deseas guardar el borrador antes de salir?"
            )
            if response is None:  # Cancel
                return
            elif response:  # Yes
                self.save_draft_dialog()
        
        self.destroy()
    
    def pick_firma(self):
        """Selecciona archivo de firma"""
        p = filedialog.askopenfilename(
            title="Selecciona firma PNG",
            filetypes=[("Imagen PNG", "*.png"), ("Todas las imágenes", "*.png;*.jpg;*.jpeg")]
        )
        if p:
            self.var_firma.set(p)
    
    def add_gasto_dialog(self):
        """Abre diálogo para agregar un gasto"""
        GastoDialog(self, self.schema, callback=self.on_gasto_added)
    
    def edit_selected(self):
        """Edita el gasto seleccionado"""
        iid = self.tree.focus()
        if not iid:
            messagebox.showwarning("Sin selección", "Selecciona un gasto para editar")
            return
        
        vals = self.tree.item(iid, "values")
        existing = {
            "fecha": vals[0],
            "proveedor": vals[1],
            "cliente": vals[2],
            "lugar": vals[3],
            "proy": vals[4],
            "no_factura": vals[5],
            "descripcion": vals[6],
            "importe": vals[7]
        }
        
        GastoDialog(self, self.schema, existing=existing, iid=iid, 
                   callback=lambda data, id=iid: self.on_gasto_edited(data, id))
    
    def del_selected(self):
        """Elimina el gasto seleccionado"""
        iid = self.tree.focus()
        if iid:
            if messagebox.askyesno("Confirmar", "¿Eliminar este gasto?"):
                self.tree.delete(iid)
                self.update_total_display()
    
    def on_gasto_added(self, data):
        """Callback cuando se agrega un gasto"""
        self.tree.insert("", "end", values=(
            data["fecha"], data["proveedor"], data["cliente"],
            data["lugar"], data["proy"], data["no_factura"],
            data["descripcion"], data["importe"]
        ))
        self.update_total_display()
    
    def on_gasto_edited(self, data, iid):
        """Callback cuando se edita un gasto"""
        self.tree.item(iid, values=(
            data["fecha"], data["proveedor"], data["cliente"],
            data["lugar"], data["proy"], data["no_factura"],
            data["descripcion"], data["importe"]
        ))
        self.update_total_display()
    
    def update_total_display(self):
        """Actualiza el display del total"""
        total = 0.0
        for iid in self.tree.get_children():
            try:
                imp = self.tree.item(iid, "values")[7]
                total += float(str(imp).replace(',', ''))
            except:
                pass
        
        self.lbl_total.config(text=f"Total: ${total:,.2f}")
    
    def _collect_data(self) -> dict:
        """Recopila todos los datos del formulario"""
        encabezado = {
            "fecha": self.var_fecha.get().strip() or str(date.today()),
            "responsable": self.var_resp.get().strip(),
            "num_empleado": self.var_num_empl.get().strip(),
            "area": self.var_area.get().strip(),
            "cliente_nombre": self.var_cli.get().strip(),
            "proyecto_clave": self.var_proy.get().strip(),
            "tipo_rendicion": self.var_tipo.get().strip().upper(),
            "periodo_del": self.de_del.get_date().isoformat(),
            "periodo_al": self.de_al.get_date().isoformat(),
        }
        
        gastos = []
        for iid in self.tree.get_children():
            f, prov, cli, lug, proy, nf, desc, imp = self.tree.item(iid, "values")
            gastos.append({
                "fecha": f,
                "proveedor": prov,
                "cliente_proj": cli,
                "lugar": lug,
                "proy_clave": proy,
                "no_factura": nf,
                "descripcion": desc,
                "importe": imp
            })
        
        return {
            "plantilla": "RENDICION",
            "encabezado": encabezado,
            "gastos": gastos,
            "observaciones": self.txt_obs.get("1.0", "end").strip(),
            "firma_png": self.var_firma.get().strip() or None,
            "pdf": bool(self.var_pdf.get())
        }
    
    def _load_draft_data(self, data: dict):
        """Carga datos desde un borrador"""
        # Encabezado
        enc = data.get("encabezado", {})
        if "fecha" in enc:
            self.var_fecha.set(enc["fecha"])
        if "responsable" in enc:
            self.var_resp.set(enc["responsable"])
        if "num_empleado" in enc:
            self.var_num_empl.set(enc["num_empleado"])
        if "area" in enc:
            self.var_area.set(enc["area"])
        if "cliente_nombre" in enc:
            self.var_cli.set(enc["cliente_nombre"])
        if "proyecto_clave" in enc:
            self.var_proy.set(enc["proyecto_clave"])
        if "tipo_rendicion" in enc:
            self.var_tipo.set(enc["tipo_rendicion"])
        
        # Periodos
        if "periodo_del" in enc:
            try:
                self.de_del.set_date(datetime.fromisoformat(enc["periodo_del"]).date())
            except:
                pass
        if "periodo_al" in enc:
            try:
                self.de_al.set_date(datetime.fromisoformat(enc["periodo_al"]).date())
            except:
                pass
        
        # Observaciones
        if "observaciones" in data:
            self.txt_obs.delete("1.0", "end")
            self.txt_obs.insert("1.0", data["observaciones"])
        
        # Firma
        if "firma_png" in data and data["firma_png"]:
            self.var_firma.set(data["firma_png"])
        
        # Gastos
        self.tree.delete(*self.tree.get_children())
        for gasto in data.get("gastos", []):
            self.tree.insert("", "end", values=(
                gasto.get("fecha", ""),
                gasto.get("proveedor", ""),
                gasto.get("cliente_proj", ""),
                gasto.get("lugar", ""),
                gasto.get("proy_clave", ""),
                gasto.get("no_factura", ""),
                gasto.get("descripcion", ""),
                gasto.get("importe", "")
            ))
        
        self.update_total_display()
    
    def save_draft_dialog(self):
        """Diálogo para guardar borrador"""
        name = tk.simpledialog.askstring(
            "Guardar borrador",
            "Nombre del borrador:",
            initialvalue=f"Rendicion_{date.today().isoformat()}"
        )
        
        if name:
            try:
                data = self._collect_data()
                path = self.draft_mgr.save_draft("RENDICION", data, name)
                messagebox.showinfo("Guardado", f"Borrador guardado:\n{path.name}")
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo guardar:\n{str(e)}")
    
    def load_draft_dialog(self):
        """Diálogo para cargar borrador"""
        drafts = self.draft_mgr.list_drafts("RENDICION")
        
        if not drafts:
            messagebox.showinfo("Sin borradores", "No hay borradores guardados")
            return
        
        # Crear diálogo de selección
        dlg = tk.Toplevel(self)
        dlg.title("Cargar borrador")
        dlg.geometry("600x400")
        dlg.transient(self)
        dlg.grab_set()
        
        ttk.Label(dlg, text="Selecciona un borrador:").pack(padx=10, pady=10)
        
        # Lista
        frame = ttk.Frame(dlg)
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        listbox = tk.Listbox(frame)
        listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        listbox.configure(yscrollcommand=scrollbar.set)
        
        for draft in drafts:
            listbox.insert(tk.END, f"{draft['name']} - {draft['preview']}")
        
        # Botones
        btn_frame = ttk.Frame(dlg)
        btn_frame.pack(fill=tk.X, padx=10, pady=10)
        
        def on_load():
            selection = listbox.curselection()
            if selection:
                draft = drafts[selection[0]]
                try:
                    draft_data = self.draft_mgr.load_draft(draft['path'])
                    self._load_draft_data(draft_data['data'])
                    dlg.destroy()
                    messagebox.showinfo("Cargado", "Borrador cargado exitosamente")
                except Exception as e:
                    messagebox.showerror("Error", f"No se pudo cargar:\n{str(e)}")
        
        ttk.Button(btn_frame, text="Cargar", command=on_load).pack(side=tk.RIGHT, padx=5)
        ttk.Button(btn_frame, text="Cancelar", command=dlg.destroy).pack(side=tk.RIGHT)
        
        listbox.focus_set()
    
    def generar(self):
        """Genera el documento XLSX/PDF"""
        try:
            # Recopilar datos
            data = self._collect_data()
            
            # Validar encabezado
            validator = Validator()
            is_valid, error_msg = validator.validate_encabezado(data["encabezado"], self.schema)
            if not is_valid:
                messagebox.showerror("Error de validación", error_msg)
                return
            
            # Validar que haya gastos
            if not data["gastos"]:
                messagebox.showwarning("Sin gastos", "Agrega al menos un gasto")
                return
            
            # Preparar salida
            out_dir = BASE / self.schema["salida"]["folder"]
            mkdirp(out_dir)
            
            fname = out_filename(self.schema["salida"]["filename"], data["encabezado"]) + ".xlsx"
            out_xlsx = out_dir / fname
            
            # Generar
            self.status_bar.config(text="Generando documento...")
            self.update()
            
            generar_rendicion(
                xlsx_template_path=BASE / "assets" / "plantillas.xlsx",
                schema=self.schema,
                data=data,
                firma_png=(Path(data["firma_png"]) if data["firma_png"] else None),
                out_xlsx=out_xlsx,
                to_pdf=data["pdf"]
            )
            
            self.status_bar.config(text="¡Documento generado exitosamente!")
            
            messagebox.showinfo("Éxito", f"Documento generado:\n{out_xlsx.name}")
            
            # Abrir carpeta
            try:
                if sys.platform == "win32":
                    os.startfile(out_dir)
                elif sys.platform == "darwin":
                    os.system(f'open "{out_dir}"')
                else:
                    os.system(f'xdg-open "{out_dir}"')
            except:
                pass
            
        except Exception as e:
            messagebox.showerror("Error", f"Error al generar:\n{str(e)}")
            self.status_bar.config(text="Error al generar documento")
            import traceback
            traceback.print_exc()
    
    def show_about(self):
        """Muestra información del programa"""
        about_text = """Sistema de Rendiciones v2.0

Desarrollo: Angel Cruz
Para: Enrique Cuan Martinez

Características:
• Generación automática de formatos
• Exportación a PDF multiplataforma
• Auto-guardado
• Guardado/carga de borradores
• Validación de datos

© 2025"""
        messagebox.showinfo("Acerca de", about_text)


class GastoDialog(tk.Toplevel):
    """Diálogo para agregar/editar un gasto"""
    
    def __init__(self, parent, schema, existing=None, iid=None, callback=None):
        super().__init__(parent)
        self.title("Gasto" if not existing else "Editar Gasto")
        self.transient(parent)
        self.grab_set()
        
        self.schema = schema
        self.existing = existing or {}
        self.iid = iid
        self.callback = callback
        self.vars = {}
        
        self._build_ui()
        self.focus_set()
    
    def _build_ui(self):
        """Construye la interfaz del diálogo"""
        # Grid layout
        row = 0
        
        # Fecha
        ttk.Label(self, text="Fecha (YYYY-MM-DD):").grid(row=row, column=0, sticky="w", padx=10, pady=5)
        self.vars["fecha"] = tk.StringVar(value=self.existing.get("fecha", str(date.today())))
        ttk.Entry(self, textvariable=self.vars["fecha"], width=40).grid(row=row, column=1, sticky="ew", padx=10, pady=5)
        row += 1
        
        # Proveedor
        ttk.Label(self, text="Proveedor:").grid(row=row, column=0, sticky="w", padx=10, pady=5)
        self.vars["proveedor"] = tk.StringVar(value=self.existing.get("proveedor", ""))
        ttk.Entry(self, textvariable=self.vars["proveedor"], width=40).grid(row=row, column=1, sticky="ew", padx=10, pady=5)
        row += 1
        
        # Cliente/Proyecto
        ttk.Label(self, text="Cliente/Proyecto:").grid(row=row, column=0, sticky="w", padx=10, pady=5)
        self.vars["cliente"] = tk.StringVar(value=self.existing.get("cliente", ""))
        ttk.Entry(self, textvariable=self.vars["cliente"], width=40).grid(row=row, column=1, sticky="ew", padx=10, pady=5)
        row += 1
        
        # Lugar
        ttk.Label(self, text="Lugar:").grid(row=row, column=0, sticky="w", padx=10, pady=5)
        self.vars["lugar"] = tk.StringVar(value=self.existing.get("lugar", ""))
        ttk.Entry(self, textvariable=self.vars["lugar"], width=40).grid(row=row, column=1, sticky="ew", padx=10, pady=5)
        row += 1
        
        # No. Proyecto/Cliente
        ttk.Label(self, text="No. Proyecto/Cliente:").grid(row=row, column=0, sticky="w", padx=10, pady=5)
        self.vars["proy"] = tk.StringVar(value=self.existing.get("proy", ""))
        ttk.Entry(self, textvariable=self.vars["proy"], width=40).grid(row=row, column=1, sticky="ew", padx=10, pady=5)
        row += 1
        
        # No. Factura
        ttk.Label(self, text="No. Factura:").grid(row=row, column=0, sticky="w", padx=10, pady=5)
        self.vars["no_factura"] = tk.StringVar(value=self.existing.get("no_factura", ""))
        ttk.Entry(self, textvariable=self.vars["no_factura"], width=40).grid(row=row, column=1, sticky="ew", padx=10, pady=5)
        row += 1
        
        # Descripción
        ttk.Label(self, text="Descripción:").grid(row=row, column=0, sticky="w", padx=10, pady=5)
        self.vars["descripcion"] = tk.StringVar(value=self.existing.get("descripcion", DESCRIPCIONES[0]))
        combo = ttk.Combobox(self, textvariable=self.vars["descripcion"], 
                            values=DESCRIPCIONES, state="readonly", width=37)
        combo.grid(row=row, column=1, sticky="ew", padx=10, pady=5)
        row += 1
        
        # Importe
        ttk.Label(self, text="Importe:").grid(row=row, column=0, sticky="w", padx=10, pady=5)
        self.vars["importe"] = tk.StringVar(value=self.existing.get("importe", ""))
        ttk.Entry(self, textvariable=self.vars["importe"], width=40).grid(row=row, column=1, sticky="ew", padx=10, pady=5)
        row += 1
        
        # Botones
        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=row, column=0, columnspan=2, pady=15)
        
        ttk.Button(btn_frame, text="Aceptar", command=self.on_accept).pack(side=tk.RIGHT, padx=5)
        ttk.Button(btn_frame, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=5)
        
        self.columnconfigure(1, weight=1)
    
    def on_accept(self):
        """Valida y acepta el gasto"""
        try:
            # Recopilar datos
            data = {k: v.get().strip() for k, v in self.vars.items()}
            
            # Validar
            validator = Validator()
            is_valid, error_msg = validator.validate_gasto(data, self.schema)
            
            if not is_valid:
                messagebox.showerror("Error de validación", error_msg)
                return
            
            # Callback
            if self.callback:
                self.callback(data)
            
            self.destroy()
            
        except ValidationError as e:
            messagebox.showerror("Error de validación", str(e))
        except Exception as e:
            messagebox.showerror("Error", f"Error inesperado:\n{str(e)}")


def main():
    """Punto de entrada principal"""
    try:
        app = RendicionesApp()
        app.mainloop()
    except Exception as e:
        messagebox.showerror("Error fatal", f"Error al iniciar la aplicación:\n{str(e)}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main()
