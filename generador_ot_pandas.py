import tkinter as tk
from tkinter import ttk, messagebox
from tkcalendar import Calendar
import pandas as pd
import re
import os

class GeneradorOT:
    def __init__(self, root):
        self.root = root
        self.root.title("Generador de Órdenes de Trabajo")
        self.root.geometry("1100x780")

        # ===== Variables =====
        self.numero_ot = tk.StringVar()
        self.cliente = tk.StringVar()
        self.obra = tk.StringVar()
        self.equipo = tk.StringVar()
        self.sintoma = tk.StringVar()
        self.sistema = tk.StringVar()
        self.descripcion = tk.StringVar()
        self.fecha_seleccionada = tk.StringVar()
        self.estado = tk.StringVar(value="Pendiente")
        self.responsable = tk.StringVar()

        # Para combos de adición
        self.tarea_var = tk.StringVar()
        self.tecnico_var = tk.StringVar()
        self.repuesto_var = tk.StringVar()

        # Listas dinámicas
        # Cada tarea: [tarea, estimado(min), real(min), tecnico]
        self.tareas_agregadas = []
        self.repuestos_agregados = []

        # ===== Archivos =====
        self.excel_file = "base_datos_ot.xlsx"
        self.equipos_file = "EQUIPOS.xlsx"
        self.clientes_file = "CLIENTES.xlsx"     # Col A: cliente, Col B: obra
        self.sintomas_file = "SINTOMAS.xlsx"     # Col A
        self.tareas_file = "TAREAS.xlsx"         # Col A: repuesto, B: tarea, C: tiempo(min)
        self.responsable_file = "RESPONSABLE.xlsx"  # Col A
        self.sistemas_file = "SISTEMAS.xlsx"     # Col A
        self.tecnicos_file = "TECNICOS.xlsx"     # Col A

        # Crear archivo principal si no existe
        self.crear_archivo_excel()

        # ===== Cargar catálogos =====
        self.equipos = self.leer_columna_excel(self.equipos_file, 1)
        self.clientes_obras = self.leer_clientes_obras()
        self.sintomas = self.leer_columna_excel(self.sintomas_file, 1)
        self.tareas, self.tiempos_por_tarea, self.repuestos = self.leer_tareas_y_repuestos()
        self.responsables = self.leer_columna_excel(self.responsable_file, 1)
        self.sistemas = self.leer_columna_excel(self.sistemas_file, 1)
        self.tecnicos = self.leer_columna_excel(self.tecnicos_file, 1)

        # ===== Interfaz =====
        self.crear_interfaz()

        # Generar primer N° OT
        self.generar_numero_ot()

    # ---------------------------------------------------------------------
    #                 LECTURA / CREACIÓN DE ARCHIVOS
    # ---------------------------------------------------------------------
    def crear_archivo_excel(self):
        """Crea el archivo principal de OT si no existe.
           El modelo guarda UNA FILA POR TAREA (asocia técnico por tarea)."""
        if not os.path.exists(self.excel_file):
            columnas = [
                "N° OT", "Cliente", "Obra", "Equipo", "Síntoma", "Sistema",
                "Descripción", "Fecha", "Estado", "Responsable",
                "Tarea", "Tiempo Estimado (min)", "Tiempo Real (min)", "Técnico",
                "Repuestos", "Observaciones"
            ]
            df = pd.DataFrame(columns=columnas)
            df.to_excel(self.excel_file, index=False)

    def leer_columna_excel(self, filename, col_index):
        """Lee valores (únicos) de una columna (1-index) desde Excel, sin depender de encabezados."""
        if not os.path.exists(filename):
            return []
        try:
            df = pd.read_excel(filename, header=None)
            serie = df.iloc[1:, col_index - 1] if df.shape[0] > 1 else pd.Series([], dtype=object)
            col = serie.dropna().astype(str).str.strip()
            return col[col != ""].drop_duplicates().tolist()
        except Exception as e:
            messagebox.showerror("Error", f"Error al leer {filename}:\n{e}")
            return []

    def leer_clientes_obras(self):
        """Lee CLIENTES.xlsx -> dict cliente: [obras]. (A: Cliente, B: Obra)"""
        if not os.path.exists(self.clientes_file):
            return {}
        try:
            df = pd.read_excel(self.clientes_file, header=None)
            # Ignora encabezado de la primera fila asumiendo títulos allí
            df = df.iloc[1:, :2]
            df.columns = ["Cliente", "Obra"]
            df = df.dropna(subset=["Cliente"])
            df["Cliente"] = df["Cliente"].astype(str).str.strip()
            df["Obra"] = df["Obra"].astype(str).str.strip()
            return df.groupby("Cliente")["Obra"].apply(lambda x: sorted([o for o in x.unique() if o])).to_dict()
        except Exception as e:
            messagebox.showerror("Error", f"Error al leer {self.clientes_file}:\n{e}")
            return {}

    def leer_tareas_y_repuestos(self):
        """
        Lee TAREAS.xlsx:
          - Col A: Repuesto
          - Col B: Tarea
          - Col C: Tiempo estimado (min)
        """
        if not os.path.exists(self.tareas_file):
            return [], {}, []
        try:
            df = pd.read_excel(self.tareas_file, header=None)
            df = df.iloc[1:, :3]  # ignora encabezado
            df.columns = ["Repuesto", "Tarea", "Tiempo"]
            df["Tarea"] = df["Tarea"].astype(str).str.strip()
            df["Tiempo"] = pd.to_numeric(df["Tiempo"], errors="coerce").fillna(0).astype(int)
            tareas = df["Tarea"].dropna().tolist()
            tiempos = pd.Series(df["Tiempo"].values, index=df["Tarea"]).to_dict()
            repuestos = df["Repuesto"].dropna().astype(str).str.strip().unique().tolist()
            return tareas, tiempos, sorted(repuestos)
        except Exception as e:
            messagebox.showerror("Error", f"Error al leer {self.tareas_file}:\n{e}")
            return [], {}, []

    # ---------------------------------------------------------------------
    #                          INTERFAZ GRÁFICA
    # ---------------------------------------------------------------------
    def crear_interfaz(self):
        main = ttk.Frame(self.root, padding="10")
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, text="Generador de Órdenes de Trabajo", font=("Helvetica", 16, "bold")).grid(row=0, column=0, columnspan=6, pady=(0, 10))

        # --------- Fila 1 ----------
        ttk.Label(main, text="N° OT:").grid(row=1, column=0, sticky="w")
        ttk.Entry(main, textvariable=self.numero_ot, state="readonly").grid(row=1, column=1, sticky="ew")

        ttk.Label(main, text="Cliente:").grid(row=1, column=2, sticky="w")
        cb_cliente = ttk.Combobox(main, textvariable=self.cliente, values=sorted(list(self.clientes_obras.keys())), state="readonly")
        cb_cliente.grid(row=1, column=3, sticky="ew")
        cb_cliente.bind("<<ComboboxSelected>>", self.actualizar_obras)

        ttk.Label(main, text="Obra:").grid(row=1, column=4, sticky="w")
        self.cb_obras = ttk.Combobox(main, textvariable=self.obra, state="readonly")
        self.cb_obras.grid(row=1, column=5, sticky="ew")

        # --------- Fila 2 ----------
        ttk.Label(main, text="Equipo:").grid(row=2, column=0, sticky="w")
        ttk.Combobox(main, textvariable=self.equipo, values=self.equipos).grid(row=2, column=1, sticky="ew")

        ttk.Label(main, text="Síntoma:").grid(row=2, column=2, sticky="w")
        ttk.Combobox(main, textvariable=self.sintoma, values=self.sintomas).grid(row=2, column=3, sticky="ew")

        ttk.Label(main, text="Sistema:").grid(row=2, column=4, sticky="w")
        ttk.Combobox(main, textvariable=self.sistema, values=self.sistemas).grid(row=2, column=5, sticky="ew")

        # --------- Fila 3 ----------
        ttk.Label(main, text="Responsable:").grid(row=3, column=0, sticky="w")
        ttk.Combobox(main, textvariable=self.responsable, values=self.responsables).grid(row=3, column=1, sticky="ew")

        ttk.Label(main, text="Descripción:").grid(row=3, column=2, sticky="w")
        ttk.Entry(main, textvariable=self.descripcion).grid(row=3, column=3, columnspan=3, sticky="ew")

        # --------- Fila 4 ----------
        ttk.Label(main, text="Fecha:").grid(row=4, column=0, sticky="w")
        ttk.Button(main, text="Seleccionar Fecha", command=self.mostrar_calendario).grid(row=4, column=1, sticky="w")
        ttk.Label(main, textvariable=self.fecha_seleccionada).grid(row=4, column=2, sticky="w")

        ttk.Label(main, text="Estado:").grid(row=4, column=4, sticky="w")
        ttk.Combobox(main, textvariable=self.estado, values=["Pendiente", "En Proceso", "Completada", "Cancelada"], state="readonly").grid(row=4, column=5, sticky="ew")

        # --------- TAREAS ----------
        ttk.Separator(main).grid(row=5, column=0, columnspan=6, sticky="ew", pady=10)
        ttk.Label(main, text="Tareas").grid(row=6, column=0, sticky="w")

        self.cb_tareas = ttk.Combobox(main, textvariable=self.tarea_var, values=self.tareas)
        self.cb_tareas.grid(row=6, column=1, sticky="ew")

        ttk.Label(main, text="Técnico:").grid(row=6, column=2, sticky="e")
        self.cb_tecnico = ttk.Combobox(main, textvariable=self.tecnico_var, values=self.tecnicos, state="readonly")
        self.cb_tecnico.grid(row=6, column=3, sticky="ew")

        ttk.Button(main, text="Agregar Tarea", command=self.agregar_tarea).grid(row=6, column=4, padx=(5,0), sticky="w")
        ttk.Button(main, text="Quitar Tarea", command=self.quitar_tarea).grid(row=6, column=5, padx=(5,0), sticky="w")

        # Treeview de tareas con técnicos
        cols = ("Tarea", "Estimado", "Real", "Técnico")
        self.tree_tareas = ttk.Treeview(main, columns=cols, show="headings", height=7)
        for c in cols:
            self.tree_tareas.heading(c, text=c)
        self.tree_tareas.column("Tarea", width=320, anchor="w")
        self.tree_tareas.column("Estimado", width=100, anchor="center")
        self.tree_tareas.column("Real", width=100, anchor="center")
        self.tree_tareas.column("Técnico", width=200, anchor="center")
        self.tree_tareas.grid(row=7, column=0, columnspan=6, sticky="nsew", pady=5)

        # Scrollbars del tree
        vsb = ttk.Scrollbar(main, orient="vertical", command=self.tree_tareas.yview)
        hsb = ttk.Scrollbar(main, orient="horizontal", command=self.tree_tareas.xview)
        self.tree_tareas.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.grid(row=7, column=6, sticky="ns")
        hsb.grid(row=8, column=0, columnspan=6, sticky="ew")

        # Doble clic para editar Real o Técnico
        self.tree_tareas.bind("<Double-1>", self.editar_celda_tarea)

        # Totales
        self.total_estimado_var = tk.StringVar(value="0")
        self.total_real_var = tk.StringVar(value="0")
        ttk.Label(main, text="Total Estimado (min):").grid(row=9, column=4, sticky="e")
        ttk.Label(main, textvariable=self.total_estimado_var, font=("Helvetica", 10, "bold")).grid(row=9, column=5, sticky="w")
        ttk.Label(main, text="Total Real (min):").grid(row=10, column=4, sticky="e")
        ttk.Label(main, textvariable=self.total_real_var, font=("Helvetica", 10, "bold")).grid(row=10, column=5, sticky="w")

        # --------- REPUESTOS ----------
        ttk.Separator(main).grid(row=11, column=0, columnspan=6, sticky="ew", pady=10)
        ttk.Label(main, text="Repuestos").grid(row=12, column=0, sticky="w")
        self.cb_repuestos = ttk.Combobox(main, textvariable=self.repuesto_var, values=self.repuestos)
        self.cb_repuestos.grid(row=12, column=1, sticky="ew")
        ttk.Button(main, text="Agregar Repuesto", command=self.agregar_repuesto).grid(row=12, column=2, padx=(5,0), sticky="w")
        ttk.Button(main, text="Quitar Repuesto", command=self.quitar_repuesto).grid(row=12, column=3, padx=(5,0), sticky="w")

        self.listbox_repuestos = tk.Listbox(main, height=5)
        self.listbox_repuestos.grid(row=13, column=0, columnspan=6, sticky="nsew", pady=5)

        # --------- OBSERVACIONES ----------
        ttk.Separator(main).grid(row=14, column=0, columnspan=6, sticky="ew", pady=10)
        ttk.Label(main, text="Observaciones").grid(row=15, column=0, sticky="nw")
        self.txt_observaciones = tk.Text(main, height=4)
        self.txt_observaciones.grid(row=15, column=1, columnspan=5, sticky="nsew")

        # --------- BOTONES ----------
        ttk.Separator(main).grid(row=16, column=0, columnspan=6, sticky="ew", pady=10)
        btns = ttk.Frame(main)
        btns.grid(row=17, column=0, columnspan=6, pady=10)
        ttk.Button(btns, text="Guardar OT", command=self.guardar_ot).pack(side="left", padx=5)
        ttk.Button(btns, text="Nueva OT", command=self.nueva_ot).pack(side="left", padx=5)
        ttk.Button(btns, text="Ver Historial", command=self.ver_historial).pack(side="left", padx=5)

        # Pesos de columnas/filas
        for c in range(6):
            main.columnconfigure(c, weight=1)
        main.rowconfigure(7, weight=1)   # tree tareas
        main.rowconfigure(13, weight=1)  # listbox repuestos
        main.rowconfigure(15, weight=1)  # observaciones

    # ---------------------------------------------------------------------
    #                            LÓGICA UI
    # ---------------------------------------------------------------------
    def generar_numero_ot(self):
        """Genera el número de OT secuencial con formato OT-0001."""
        if not os.path.exists(self.excel_file):
            self.numero_ot.set("OT-0001")
            return
        try:
            df = pd.read_excel(self.excel_file)
            if df.empty or "N° OT" not in df.columns:
                self.numero_ot.set("OT-0001")
                return
            # Extrae parte numérica de valores tipo "OT-0001"
            numeros = []
            for val in df["N° OT"].dropna().astype(str):
                m = re.search(r"(\d+)$", val)
                if m:
                    numeros.append(int(m.group(1)))
            siguiente = (max(numeros) + 1) if numeros else 1
            self.numero_ot.set(f"OT-{siguiente:04d}")
        except Exception:
            self.numero_ot.set("OT-0001")

    def actualizar_obras(self, event=None):
        cliente = self.cliente.get()
        self.cb_obras["values"] = self.clientes_obras.get(cliente, [])
        self.obra.set("")

    def mostrar_calendario(self):
        """Muestra un calendario y cierra al seleccionar."""
        top = tk.Toplevel(self.root)
        top.title("Seleccionar Fecha")
        cal = Calendar(top, selectmode="day", date_pattern="yyyy-mm-dd")
        cal.pack(padx=10, pady=10)
        ttk.Button(top, text="Seleccionar", command=lambda: self._set_fecha(cal, top)).pack(pady=10)

    def _set_fecha(self, cal, top):
        self.fecha_seleccionada.set(cal.get_date())
        top.destroy()

    # ----- TAREAS -----
    def agregar_tarea(self):
        tarea = self.tarea_var.get()
        tecnico = self.tecnico_var.get()
        if not tarea:
            messagebox.showwarning("Atención", "Seleccione una tarea.")
            return
        # Evitar duplicados por nombre de tarea
        if any(t[0] == tarea for t in self.tareas_agregadas):
            messagebox.showwarning("Atención", "La tarea ya fue agregada.")
            return
        estimado = self.tiempos_por_tarea.get(tarea, 0)
        self.tareas_agregadas.append([tarea, int(estimado), 0, tecnico if tecnico else ""])
        self.tree_tareas.insert("", "end", values=(tarea, estimado, 0, tecnico if tecnico else ""))
        self.tarea_var.set("")
        self.tecnico_var.set("")
        self.actualizar_totales()

    def quitar_tarea(self):
        sel = self.tree_tareas.selection()
        if not sel:
            return
        item = sel[0]
        valores = self.tree_tareas.item(item, "values")
        tarea = valores[0]
        # Eliminar de la lista interna
        self.tareas_agregadas = [t for t in self.tareas_agregadas if t[0] != tarea]
        # Eliminar del tree
        self.tree_tareas.delete(item)
        self.actualizar_totales()

    def editar_celda_tarea(self, event):
        """Doble clic: si es columna Real -> editar número; si es Técnico -> elegir de lista."""
        item_id = self.tree_tareas.identify_row(event.y)
        col_id = self.tree_tareas.identify_column(event.x)  # '#1', '#2', ...
        if not item_id or not col_id:
            return
        col_index = int(col_id.replace("#", "")) - 1  # 0-based
        vals = list(self.tree_tareas.item(item_id, "values"))
        if not vals:
            return

        tarea_nombre = vals[0]

        # Editar tiempo real
        if col_index == 2:  # 'Real'
            top = tk.Toplevel(self.root)
            top.title("Editar Tiempo Real (min)")
            top.resizable(False, False)
            ttk.Label(top, text=f"Tarea: {tarea_nombre}", font=("Helvetica", 10, "bold")).grid(row=0, column=0, columnspan=2, padx=10, pady=(10, 5))
            ttk.Label(top, text="Tiempo Real (min):").grid(row=1, column=0, padx=10, pady=5, sticky="e")
            tiempo_real_var = tk.StringVar(value=str(vals[2]))
            ent = ttk.Entry(top, textvariable=tiempo_real_var)
            ent.grid(row=1, column=1, padx=10, pady=5, sticky="w")
            ent.focus()

            def guardar():
                val_txt = tiempo_real_var.get().strip()
                try:
                    nuevo_real = int(val_txt)
                    if nuevo_real < 0:
                        raise ValueError
                except Exception:
                    messagebox.showerror("Error", "Ingrese un número entero no negativo (minutos).")
                    return
                # Actualizar Treeview
                vals[2] = nuevo_real
                self.tree_tareas.item(item_id, values=vals)
                # Actualizar lista interna
                for t in self.tareas_agregadas:
                    if t[0] == tarea_nombre:
                        t[2] = nuevo_real
                        break
                self.actualizar_totales()
                top.destroy()

            ttk.Button(top, text="Guardar", command=guardar).grid(row=2, column=0, columnspan=2, pady=10)

        # Editar técnico
        elif col_index == 3:  # 'Técnico'
            top = tk.Toplevel(self.root)
            top.title("Asignar Técnico")
            top.resizable(False, False)
            ttk.Label(top, text=f"Tarea: {tarea_nombre}", font=("Helvetica", 10, "bold")).grid(row=0, column=0, columnspan=2, padx=10, pady=(10, 5))
            ttk.Label(top, text="Técnico:").grid(row=1, column=0, padx=10, pady=5, sticky="e")
            tecnico_var_local = tk.StringVar(value=str(vals[3]))
            cb = ttk.Combobox(top, textvariable=tecnico_var_local, values=self.tecnicos, state="readonly")
            cb.grid(row=1, column=1, padx=10, pady=5, sticky="w")

            def guardar_tec():
                vals[3] = tecnico_var_local.get()
                self.tree_tareas.item(item_id, values=vals)
                for t in self.tareas_agregadas:
                    if t[0] == tarea_nombre:
                        t[3] = vals[3]
                        break
                top.destroy()

            ttk.Button(top, text="Guardar", command=guardar_tec).grid(row=2, column=0, columnspan=2, pady=10)

    def actualizar_totales(self):
        total_est = sum(int(t[1]) for t in self.tareas_agregadas)
        total_real = sum(int(t[2]) for t in self.tareas_agregadas)
        self.total_estimado_var.set(str(total_est))
        self.total_real_var.set(str(total_real))

    # ----- REPUESTOS -----
    def agregar_repuesto(self):
        rep = self.repuesto_var.get()
        if rep and rep not in self.repuestos_agregados:
            self.repuestos_agregados.append(rep)
            self.listbox_repuestos.insert(tk.END, rep)
        self.repuesto_var.set("")

    def quitar_repuesto(self):
        sel = self.listbox_repuestos.curselection()
        if not sel:
            return
        idx = sel[0]
        rep = self.listbox_repuestos.get(idx)
        self.listbox_repuestos.delete(idx)
        if rep in self.repuestos_agregados:
            self.repuestos_agregados.remove(rep)

    # ----- GUARDAR / NUEVA / HISTORIAL -----
    def guardar_ot(self):
        # Validación mínima
        if not self.numero_ot.get():
            messagebox.showerror("Error", "No se generó el número de OT.")
            return
        if not self.cliente.get():
            messagebox.showerror("Error", "Seleccione un Cliente.")
            return
        if not self.equipo.get():
            messagebox.showerror("Error", "Ingrese/seleccione un Equipo.")
            return
        if not self.fecha_seleccionada.get():
            messagebox.showerror("Error", "Seleccione la Fecha.")
            return
        if not self.tareas_agregadas:
            messagebox.showerror("Error", "Agregue al menos una tarea.")
            return

        try:
            if os.path.exists(self.excel_file):
                df = pd.read_excel(self.excel_file)
            else:
                df = pd.DataFrame(columns=[
                    "N° OT", "Cliente", "Obra", "Equipo", "Síntoma", "Sistema",
                    "Descripción", "Fecha", "Estado", "Responsable",
                    "Tarea", "Tiempo Estimado (min)", "Tiempo Real (min)", "Técnico",
                    "Repuestos", "Observaciones"
                ])

            observaciones = self.txt_observaciones.get("1.0", tk.END).strip()
            repuestos_str = ", ".join(self.repuestos_agregados)

            # Guardar una fila por tarea
            nuevas = []
            for tarea, est, real, tec in self.tareas_agregadas:
                nuevas.append({
                    "N° OT": self.numero_ot.get(),
                    "Cliente": self.cliente.get(),
                    "Obra": self.obra.get(),
                    "Equipo": self.equipo.get(),
                    "Síntoma": self.sintoma.get(),
                    "Sistema": self.sistema.get(),
                    "Descripción": self.descripcion.get(),
                    "Fecha": self.fecha_seleccionada.get(),
                    "Estado": self.estado.get(),
                    "Responsable": self.responsable.get(),
                    "Tarea": tarea,
                    "Tiempo Estimado (min)": int(est),
                    "Tiempo Real (min)": int(real),
                    "Técnico": tec,
                    "Repuestos": repuestos_str,
                    "Observaciones": observaciones
                })
            df = pd.concat([df, pd.DataFrame(nuevas)], ignore_index=True)
            df.to_excel(self.excel_file, index=False)
            messagebox.showinfo("Éxito", f"OT {self.numero_ot.get()} guardada correctamente.")
            self.nueva_ot()
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar la OT:\n{e}")

    def nueva_ot(self):
        self.cliente.set("")
        self.obra.set("")
        self.equipo.set("")
        self.sintoma.set("")
        self.sistema.set("")
        self.descripcion.set("")
        self.fecha_seleccionada.set("")
        self.estado.set("Pendiente")
        self.responsable.set("")
        self.tarea_var.set("")
        self.tecnico_var.set("")
        self.repuesto_var.set("")
        self.tareas_agregadas.clear()
        self.repuestos_agregados.clear()
        # Limpiar tree y listbox
        for i in self.tree_tareas.get_children():
            self.tree_tareas.delete(i)
        self.listbox_repuestos.delete(0, tk.END)
        # Limpiar observaciones
        self.txt_observaciones.delete("1.0", tk.END)
        # Totales
        self.total_estimado_var.set("0")
        self.total_real_var.set("0")
        # Nuevo número OT
        self.generar_numero_ot()

    def ver_historial(self):
        if not os.path.exists(self.excel_file):
            messagebox.showinfo("Información", "No hay órdenes registradas.")
            return

        top = tk.Toplevel(self.root)
        top.title("Historial de Órdenes de Trabajo")
        top.geometry("1100x500")

        tree = ttk.Treeview(top, show="headings")
        tree.pack(fill=tk.BOTH, expand=True)

        try:
            df = pd.read_excel(self.excel_file)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el historial:\n{e}")
            top.destroy()
            return

        columnas = list(df.columns)
        tree["columns"] = columnas
        for col in columnas:
            tree.heading(col, text=col)
            tree.column(col, width=120, anchor="center")

        # Scrollbars
        vsb = ttk.Scrollbar(top, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(top, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")

        for _, row in df.iterrows():
            tree.insert("", "end", values=[row.get(c, "") for c in columnas])

# ====== Ejecutar App ======
if __name__ == "__main__":
    root = tk.Tk()
    app = GeneradorOT(root)
    root.mainloop()
