import os
import platform
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import main as backend


class SeleccionHojaDialog(tk.Toplevel):
    def __init__(self, parent, hojas):
        super().__init__(parent)
        self.title("Seleccionar hoja de origen")
        self.geometry("360x400")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.resultado = None

        ttk.Label(
            self, text="El libro contiene varias hojas.\nSeleccione la hoja de token original:",
            font=("Segoe UI", 10, "bold"), justify="left"
        ).pack(padx=16, pady=(16, 8), anchor="w")

        self.listbox = tk.Listbox(self, font=("Segoe UI", 10), height=12, activestyle="dotbox")
        for hoja in hojas:
            self.listbox.insert(tk.END, hoja)
        self.listbox.selection_set(0)
        self.listbox.pack(fill="both", expand=True, padx=16, pady=8)

        botones = ttk.Frame(self)
        botones.pack(fill="x", padx=16, pady=(0, 16))
        ttk.Button(botones, text="Confirmar", command=self._confirmar).pack(side="right")
        ttk.Button(botones, text="Cancelar", command=self._cancelar).pack(side="right", padx=(0, 8))

        self.protocol("WM_DELETE_WINDOW", self._cancelar)
        self.wait_window(self)

    def _confirmar(self):
        seleccion = self.listbox.curselection()
        if not seleccion:
            messagebox.showwarning("Aviso", "Debe seleccionar una hoja.")
            return
        self.resultado = self.listbox.get(seleccion[0])
        self.destroy()

    def _cancelar(self):
        self.resultado = None
        self.destroy()


class AplicacionExcel(tk.Tk):
    COLOR_FONDO = "#f4f6f8"
    COLOR_PRIMARIO = "#2f6f4f"
    COLOR_TEXTO = "#22313f"

    def __init__(self):
        super().__init__()
        self.title("Procesador de Auditoría - AUD-COMP")
        self.geometry("980x680")
        self.minsize(860, 600)
        self.configure(bg=self.COLOR_FONDO)

        self.ruta_archivo = tk.StringVar()
        self.hoja_origen = tk.StringVar()
        self.nombre_hoja_nueva = tk.StringVar(value="AUD-COMP")

        self._configurar_estilos()
        self._construir_interfaz()

    def _configurar_estilos(self):
        estilo = ttk.Style(self)
        estilo.theme_use("clam")

        estilo.configure("TFrame", background=self.COLOR_FONDO)
        estilo.configure("TLabel", background=self.COLOR_FONDO, foreground=self.COLOR_TEXTO, font=("Segoe UI", 10))
        estilo.configure("Titulo.TLabel", font=("Segoe UI", 15, "bold"), foreground=self.COLOR_PRIMARIO)
        estilo.configure("Subtitulo.TLabel", font=("Segoe UI", 10, "bold"), foreground=self.COLOR_TEXTO)
        estilo.configure("TButton", font=("Segoe UI", 10), padding=6)
        estilo.configure(
            "Accion.TButton", font=("Segoe UI", 10, "bold"),
            background=self.COLOR_PRIMARIO, foreground="white", padding=8
        )
        estilo.map("Accion.TButton", background=[("active", "#255a3f")])
        estilo.configure("Treeview", font=("Segoe UI", 9), rowheight=24)
        estilo.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        estilo.configure("TNotebook.Tab", font=("Segoe UI", 10), padding=(14, 6))

    def _construir_interfaz(self):
        contenedor = ttk.Frame(self, padding=16)
        contenedor.pack(fill="both", expand=True)

        ttk.Label(contenedor, text="Procesador de Auditoría de Comprobantes", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(
            contenedor, text="Selecciona el archivo Excel, la hoja de origen y genera la hoja consolidada.",
        ).pack(anchor="w", pady=(2, 14))

        panel_archivo = ttk.Frame(contenedor)
        panel_archivo.pack(fill="x", pady=(0, 10))

        ttk.Button(panel_archivo, text="Buscar archivo Excel", command=self._buscar_archivo).pack(side="left")
        self.lbl_archivo = ttk.Label(panel_archivo, text="Ningún archivo seleccionado", foreground="#666")
        self.lbl_archivo.pack(side="left", padx=12)

        panel_config = ttk.Frame(contenedor)
        panel_config.pack(fill="x", pady=(0, 10))

        ttk.Label(panel_config, text="Hoja de origen:").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.lbl_hoja_origen = ttk.Label(panel_config, text="-", foreground=self.COLOR_PRIMARIO, font=("Segoe UI", 10, "bold"))
        self.lbl_hoja_origen.grid(row=0, column=1, sticky="w", padx=(0, 24))

        ttk.Label(panel_config, text="Nombre de la hoja nueva:").grid(row=0, column=2, sticky="w", padx=(0, 6))
        ttk.Entry(panel_config, textvariable=self.nombre_hoja_nueva, width=24).grid(row=0, column=3, sticky="w")

        self.btn_procesar = ttk.Button(
            contenedor, text="Procesar y generar hoja", style="Accion.TButton",
            command=self._procesar, state="disabled"
        )
        self.btn_procesar.pack(anchor="e", pady=(0, 12))

        self.btn_guardar_abrir = ttk.Button(
            contenedor, text="Guardar y abrir", style="Accion.TButton",
            command=self._guardar_y_abrir, state="disabled"
        )
        self.btn_guardar_abrir.pack(anchor="e", pady=(0, 12))

        self.notebook = ttk.Notebook(contenedor)
        self.notebook.pack(fill="both", expand=True)

        self.tab_original = ttk.Frame(self.notebook)
        self.tab_aud_comp = ttk.Frame(self.notebook)
        self.tab_aud_vs_cont = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_original, text="Vista previa")
        self.notebook.add(self.tab_aud_comp, text="Vista previa")
        self.notebook.add(self.tab_aud_vs_cont, text="Vista previa")

        self.tree_original = self._crear_treeview(self.tab_original)
        self.tree_aud_comp = self._crear_treeview(self.tab_aud_comp)
        self.tree_aud_vs_cont = self._crear_treeview(self.tab_aud_vs_cont)

        self.barra_estado = ttk.Label(contenedor, text="Listo.", foreground="#666")
        self.barra_estado.pack(anchor="w", pady=(8, 0))

    def _crear_treeview(self, contenedor_padre):
        marco = ttk.Frame(contenedor_padre, padding=8)
        marco.pack(fill="both", expand=True)

        scroll_y = ttk.Scrollbar(marco, orient="vertical")
        scroll_x = ttk.Scrollbar(marco, orient="horizontal")

        tree = ttk.Treeview(marco, yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set, show="headings")
        scroll_y.config(command=tree.yview)
        scroll_x.config(command=tree.xview)

        tree.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")

        marco.rowconfigure(0, weight=1)
        marco.columnconfigure(0, weight=1)

        return tree

    def _poblar_treeview(self, tree, df):
        tree.delete(*tree.get_children())
        tree["columns"] = list(df.columns)

        for columna in df.columns:
            tree.heading(columna, text=columna)
            tree.column(columna, width=140, anchor="w")

        for _, fila in df.iterrows():
            tree.insert("", tk.END, values=list(fila))

    def _buscar_archivo(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar archivo Excel",
            filetypes=[("Archivos Excel", "*.xlsx *.xlsm *.xls")]
        )
        if not ruta:
            return

        if backend.es_formato_xls_antiguo(ruta):
            self.barra_estado.config(text="Convirtiendo archivo .xls a .xlsx...")
            self.update_idletasks()
            try:
                ruta = backend.convertir_a_xlsx(ruta)
            except Exception as error:
                messagebox.showerror("Error al convertir el archivo", str(error))
                self.barra_estado.config(text="Ocurrió un error en la conversión.")
                return

        try:
            hojas = backend.listar_hojas(ruta)
        except Exception as error:
            messagebox.showerror("Error al abrir el archivo", str(error))
            return

        if not hojas:
            messagebox.showerror("Error", "El archivo no contiene hojas.")
            return

        if len(hojas) > 1:
            dialogo = SeleccionHojaDialog(self, hojas)
            hoja_seleccionada = dialogo.resultado
            if not hoja_seleccionada:
                return
        else:
            hoja_seleccionada = hojas[0]

        self.ruta_archivo.set(ruta)
        self.hoja_origen.set(hoja_seleccionada)

        self.lbl_archivo.config(text=ruta.split("/")[-1].split("\\")[-1], foreground=self.COLOR_TEXTO)
        self.lbl_hoja_origen.config(text=hoja_seleccionada)

        self._cargar_vista_previa_origen()
        self.btn_procesar.config(state="normal")
        self.btn_guardar_abrir.config(state="disabled")
        self.barra_estado.config(text="Archivo cargado. Listo para procesar.")

    def _cargar_vista_previa_origen(self):
        try:
            df = backend.obtener_vista_previa(self.ruta_archivo.get(), self.hoja_origen.get())
            self._poblar_treeview(self.tree_original, df)
            self.notebook.tab(self.tab_original, text=f"Vista previa - {self.hoja_origen.get()}")
        except Exception as error:
            messagebox.showerror("Error al leer la hoja", str(error))

    def _procesar(self):
        nombre_nueva = self.nombre_hoja_nueva.get().strip()
        if not nombre_nueva:
            messagebox.showwarning("Aviso", "Debe indicar el nombre de la hoja nueva.")
            return

        self.barra_estado.config(text="Procesando AUD-COMP...")
        self.update_idletasks()

        try:
            df_aud_comp, df_aud_vs_cont = backend.ejecutar_flujo_completo(
                self.ruta_archivo.get(), self.hoja_origen.get(), nombre_nueva
            )
        except Exception as error:
            messagebox.showerror("Error durante el procesamiento", str(error))
            self.barra_estado.config(text="Ocurrió un error.")
            return

        self._poblar_treeview(self.tree_aud_comp, df_aud_comp)
        self.notebook.tab(self.tab_aud_comp, text=f"Vista previa - {nombre_nueva}")

        self._poblar_treeview(self.tree_aud_vs_cont, df_aud_vs_cont)
        self.notebook.tab(self.tab_aud_vs_cont, text=f"Vista previa - {backend.NOMBRE_HOJA_AUD_VS_CONT}")

        self.notebook.select(self.tab_aud_vs_cont)
        self.barra_estado.config(text=f"Hojas '{nombre_nueva}' y '{backend.NOMBRE_HOJA_AUD_VS_CONT}' generadas correctamente.")
        self.btn_guardar_abrir.config(state="normal")
        messagebox.showinfo(
            "Proceso completado",
            f"Las hojas '{nombre_nueva}' y '{backend.NOMBRE_HOJA_AUD_VS_CONT}' fueron creadas exitosamente."
        )

    def _guardar_y_abrir(self):
        ruta = self.ruta_archivo.get()
        if not ruta or not os.path.exists(ruta):
            messagebox.showwarning("Aviso", "No hay un archivo generado para abrir.")
            return

        try:
            sistema = platform.system()
            if sistema == "Windows":
                os.startfile(ruta)
            elif sistema == "Darwin":
                subprocess.Popen(["open", ruta])
            else:
                subprocess.Popen(["xdg-open", ruta])
            self.barra_estado.config(text="Archivo abierto correctamente.")
        except Exception as error:
            messagebox.showerror("Error al abrir el archivo", str(error))


if __name__ == "__main__":
    app = AplicacionExcel()
    app.mainloop()