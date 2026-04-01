import tkinter as tk
from tkinter import messagebox, ttk
import customtkinter as ctk
import openpyxl
import os
from datetime import datetime

# --- CONFIGURACIÓN DE ARCHIVOS ---
ARCHIVO_MUNI_LOC = "catalogo.xlsx"
ARCHIVO_TIPOS = "Tipo.xlsx"
ARCHIVO_SALIDA = "Base_Datos_Captura.xlsx"

# Configuración de apariencia
ctk.set_appearance_mode("System")  # "System", "Dark", "Light"
ctk.set_default_color_theme("blue") # "blue", "green", "dark-blue"

class SistemaCapturaINE(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Sistema de Gestión de Apoyos v2.0 - Pro")
        self.geometry("900x850")

        # Variables de datos
        self.catalogo_completo = {} 
        self.apoyos_data = {}
        self.lista_loc_municipio = []
        self.apoyos_agregados = []

        if self.cargar_catalogos():
            self.crear_interfaz()
        else:
            self.after(4000, self.destroy)

    def cargar_catalogos(self):
        try:
            wb1 = openpyxl.load_workbook(ARCHIVO_MUNI_LOC, data_only=True, read_only=True)
            ws1 = wb1["Consulta"]
            for f in ws1.iter_rows(min_row=2, values_only=True):
                if not f[0]: continue
                id_m, nom_m, id_l, nom_l = str(f[0]).strip().zfill(3), str(f[1]).strip().upper(), str(f[2]).strip().zfill(4), str(f[3]).strip().upper()
                if nom_m not in self.catalogo_completo:
                    self.catalogo_completo[nom_m] = {'id': id_m, 'locs': []}
                self.catalogo_completo[nom_m]['locs'].append({'id': id_l, 'nom': nom_l})
            wb1.close()

            wb2 = openpyxl.load_workbook(ARCHIVO_TIPOS, data_only=True, read_only=True)
            ws2 = wb2["Apoyos"]
            for f in ws2.iter_rows(min_row=2, values_only=True):
                if not f[0]: continue
                self.apoyos_data[str(f[1]).strip().upper()] = str(f[0]).strip().zfill(3)
            wb2.close()
            return True
        except Exception as e:
            messagebox.showerror("Error Crítico", f"No se pudieron cargar los Excel:\n{e}")
            return False

    # --- LÓGICA DE FECHAS ---
    def clear_placeholder(self, event):
        if event.widget.get() == "DD/MM/AAAA":
            event.widget.delete(0, tk.END)

    def add_placeholder(self, event):
        if not event.widget.get():
            event.widget.insert(0, "DD/MM/AAAA")

    def formatear_fecha(self, event):
        if event.keysym in ['BackSpace', 'Delete', 'Left', 'Right', 'Tab']: return
        widget = event.widget
        texto = "".join(filter(str.isdigit, widget.get()))
        if len(texto) > 8: texto = texto[:8]
        
        formateado = ""
        for i, digito in enumerate(texto):
            if i in [2, 4]: formateado += "/"
            formateado += digito
        widget.delete(0, tk.END)
        widget.insert(0, formateado)

    def crear_interfaz(self):
        # Grid layout
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        main_frame = ctk.CTkScrollableFrame(self, corner_radius=0, fg_color="transparent")
        main_frame.grid(row=0, column=0, sticky="nsew", padx=20, pady=20)

        # TITULO
        self.lbl_titulo = ctk.CTkLabel(main_frame, text="REGISTRO NACIONAL DE APOYOS", font=ctk.CTkFont(size=24, weight="bold"))
        self.lbl_titulo.pack(pady=(0, 20))

        # --- SECCIÓN 1: DATOS PERSONALES ---
        f_personal = ctk.CTkFrame(main_frame)
        f_personal.pack(fill="x", padx=10, pady=10)
        
        ctk.CTkLabel(f_personal, text="1. INFORMACIÓN DEL BENEFICIARIO", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, columnspan=2, padx=20, pady=10, sticky="w")

        # Sexo
        self.v_sex = ctk.StringVar(value="Hombre")
        ctk.CTkRadioButton(f_personal, text="Hombre", variable=self.v_sex, value="Hombre").grid(row=1, column=0, padx=20, pady=5)
        ctk.CTkRadioButton(f_personal, text="Mujer", variable=self.v_sex, value="Mujer").grid(row=1, column=1, padx=20, pady=5)

        # Nombre
        self.enom = ctk.CTkEntry(f_personal, placeholder_text="Nombre Completo del Jefe de Familia", width=500)
        self.enom.grid(row=2, column=0, columnspan=2, padx=20, pady=10)

        # Fechas (Usamos frames para ponerlas alineadas)
        f_fechas = ctk.CTkFrame(f_personal, fg_color="transparent")
        f_fechas.grid(row=3, column=0, columnspan=2, padx=20, pady=10, sticky="w")

        ctk.CTkLabel(f_fechas, text="F. Nacimiento:").pack(side="left")
        self.enac = ctk.CTkEntry(f_fechas, width=120)
        self.enac.pack(side="left", padx=10)
        self.enac.insert(0, "DD/MM/AAAA")
        self.enac.bind("<FocusIn>", self.clear_placeholder)
        self.enac.bind("<FocusOut>", self.add_placeholder)
        self.enac.bind("<KeyRelease>", self.formatear_fecha)

        ctk.CTkLabel(f_fechas, text="F. Entrega:").pack(side="left", padx=(20,0))
        self.efen = ctk.CTkEntry(f_fechas, width=120)
        self.efen.pack(side="left", padx=10)
        self.efen.insert(0, "DD/MM/AAAA")
        self.efen.bind("<FocusIn>", self.clear_placeholder)
        self.efen.bind("<FocusOut>", self.add_placeholder)
        self.efen.bind("<KeyRelease>", self.formatear_fecha)

        self.edom = ctk.CTkEntry(f_personal, placeholder_text="Domicilio Actual (Calle, Número, Colonia)", width=500)
        self.edom.grid(row=4, column=0, columnspan=2, padx=20, pady=10)

        # --- SECCIÓN 2: UBICACIÓN ---
        f_ubic = ctk.CTkFrame(main_frame)
        f_ubic.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(f_ubic, text="2. UBICACIÓN GEOGRÁFICA", font=ctk.CTkFont(weight="bold")).pack(padx=20, pady=10, anchor="w")

        self.combo_mun = ctk.CTkComboBox(f_ubic, values=sorted(list(self.catalogo_completo.keys())), width=300, command=self.on_municipio_selected)
        self.combo_mun.pack(padx=20, pady=5, anchor="w")
        self.combo_mun.set("Selecciona Municipio")

        f_busqueda = ctk.CTkFrame(f_ubic, fg_color="transparent")
        f_busqueda.pack(fill="x", padx=20, pady=5)
        
        self.ent_search = ctk.CTkEntry(f_busqueda, placeholder_text="Escribe nombre de localidad para buscar...", width=350)
        self.ent_search.pack(side="left")
        self.ent_search.bind("<KeyRelease>", self.realizar_busqueda)

        self.btn_manual = ctk.CTkButton(f_busqueda, text="Registro Manual", fg_color="#f39c12", hover_color="#d68910", width=120, command=self.activar_manual, state="disabled")
        self.btn_manual.pack(side="left", padx=10)

        # Listbox (Tkinter estándar dentro de CTkFrame para resultados)
        self.list_results = tk.Listbox(f_ubic, height=4, font=("Arial", 10), relief="flat", border=0)
        self.list_results.pack(fill="x", padx=20, pady=5)
        self.list_results.bind("<Double-Button-1>", self.seleccionar_localidad)

        self.ent_selected_loc = ctk.CTkEntry(f_ubic, placeholder_text="Localidad Seleccionada", state="disabled", width=500)
        self.ent_selected_loc.pack(padx=20, pady=10)

        # Zona
        f_zona = ctk.CTkFrame(f_ubic, fg_color="transparent")
        f_zona.pack(fill="x", padx=20, pady=5)
        self.v_zona = ctk.StringVar(value="Sindicatura")
        ctk.CTkRadioButton(f_zona, text="Sindicatura", variable=self.v_zona, value="Sindicatura").pack(side="left")
        ctk.CTkRadioButton(f_zona, text="Comisaría", variable=self.v_zona, value="Comisaría").pack(side="left", padx=20)
        ctk.CTkRadioButton(f_zona, text="Localidad", variable=self.v_zona, value="Localidad").pack(side="left")

        # --- SECCIÓN 3: APOYOS ---
        f_apoyos = ctk.CTkFrame(main_frame)
        f_apoyos.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(f_apoyos, text="3. GESTIÓN DE APOYOS", font=ctk.CTkFont(weight="bold")).pack(padx=20, pady=10, anchor="w")

        f_ap_ctrl = ctk.CTkFrame(f_apoyos, fg_color="transparent")
        f_ap_ctrl.pack(fill="x", padx=20, pady=5)

        self.combo_ap = ctk.CTkComboBox(f_ap_ctrl, values=sorted(list(self.apoyos_data.keys())), width=300)
        self.combo_ap.pack(side="left")
        self.combo_ap.set("Tipo de Apoyo")

        self.entry_cantidad = ctk.CTkEntry(f_ap_ctrl, width=60, placeholder_text="Cant.")
        self.entry_cantidad.pack(side="left", padx=10)
        self.entry_cantidad.insert(0, "1")

        self.btn_add = ctk.CTkButton(f_ap_ctrl, text="+", width=40, font=("Arial", 18, "bold"), command=self.agregar_apoyo)
        self.btn_add.pack(side="left")

        # Tabla de apoyos (Treeview)
        style = ttk.Style()
        style.configure("Treeview", font=("Arial", 10), rowheight=25)
        self.tree_apoyos = ttk.Treeview(f_apoyos, columns=("ID", "Apoyo", "Cant"), show="headings", height=4)
        self.tree_apoyos.pack(fill="x", padx=20, pady=10)
        self.tree_apoyos.heading("ID", text="ID")
        self.tree_apoyos.heading("Apoyo", text="Nombre del Apoyo")
        self.tree_apoyos.heading("Cant", text="Cant.")
        self.tree_apoyos.column("ID", width=50)
        self.tree_apoyos.column("Cant", width=50)

        self.btn_del = ctk.CTkButton(f_apoyos, text="Eliminar Seleccionado", fg_color="#e74c3c", hover_color="#c0392b", command=self.quitar_apoyo)
        self.btn_del.pack(padx=20, pady=(0, 10), anchor="e")

        # BOTÓN FINAL
        self.btn_guardar = ctk.CTkButton(main_frame, text="GUARDAR REGISTRO COMPLETO", height=50, font=ctk.CTkFont(size=16, weight="bold"), fg_color="#27ae60", hover_color="#1e8449", command=self.guardar)
        self.btn_guardar.pack(fill="x", padx=10, pady=20)

    # --- FUNCIONES DE LÓGICA (Adaptadas de tu código previo) ---

    def on_municipio_selected(self, value):
        m = value.upper()
        if m in self.catalogo_completo:
            self.lista_loc_municipio = self.catalogo_completo[m]['locs']
            self.ent_search.delete(0, tk.END)
            self.list_results.delete(0, tk.END)

    def realizar_busqueda(self, event):
        query = self.ent_search.get().upper().strip()
        self.list_results.delete(0, tk.END)
        if not query:
            self.btn_manual.configure(state="disabled")
            return
        matches = [l for l in self.lista_loc_municipio if query in l['nom']]
        for m in matches[:50]:
            self.list_results.insert(tk.END, f"{m['id']} - {m['nom']}")
        
        self.btn_manual.configure(state="normal" if not matches else "disabled")

    def seleccionar_localidad(self, event):
        try:
            seleccion = self.list_results.get(self.list_results.curselection())
            self.ent_selected_loc.configure(state="normal")
            self.ent_selected_loc.delete(0, tk.END)
            self.ent_selected_loc.insert(0, seleccion)
            self.ent_selected_loc.configure(state="disabled")
        except: pass

    def activar_manual(self):
        texto = self.ent_search.get().upper().strip()
        if not texto: return
        self.ent_selected_loc.configure(state="normal")
        self.ent_selected_loc.delete(0, tk.END)
        self.ent_selected_loc.insert(0, f"9999 - {texto}")
        self.ent_selected_loc.configure(state="disabled")

    def agregar_apoyo(self):
        ap = self.combo_ap.get()
        cant = self.entry_cantidad.get()
        if ap == "Tipo de Apoyo" or not cant.isdigit(): return
        id_a = self.apoyos_data.get(ap.upper(), "000")
        self.apoyos_agregados.append({"id": id_a, "nombre": ap, "cantidad": cant})
        self.tree_apoyos.insert("", "end", values=(id_a, ap, cant))

    def quitar_apoyo(self):
        for item in self.tree_apoyos.selection():
            val = self.tree_apoyos.item(item, "values")
            self.apoyos_agregados = [a for a in self.apoyos_agregados if not (a['id'] == val[0] and a['nombre'] == val[1])]
            self.tree_apoyos.delete(item)

    def guardar(self):
        # Aquí va tu misma lógica de guardado en Excel...
        # Se mantienen las validaciones que ya tenías
        if not self.enom.get() or self.ent_selected_loc.get() == "":
            messagebox.showwarning("Atención", "Nombre y Localidad son campos obligatorios.")
            return

        try:
            # Lógica simplificada de guardado
            if not os.path.exists(ARCHIVO_SALIDA):
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.append(["Fecha_Cap", "Nombre", "Sexo", "F_Nac", "F_Ent", "Dom", "Mun", "ID_Loc", "Nom_Loc", "Zona", "Ayuda", "ID_A", "Cant"])
            else:
                wb = openpyxl.load_workbook(ARCHIVO_SALIDA)
                ws = wb.active

            for ap in self.apoyos_agregados:
                ws.append([
                    datetime.now().strftime("%d/%m/%Y"),
                    self.enom.get().upper(),
                    self.v_sex.get(),
                    self.enac.get(),
                    self.efen.get(),
                    self.edom.get().upper(),
                    self.combo_mun.get(),
                    self.ent_selected_loc.get().split(" - ")[0],
                    self.ent_selected_loc.get().split(" - ")[1],
                    self.v_zona.get(),
                    ap['nombre'], ap['id'], ap['cantidad']
                ])
            wb.save(ARCHIVO_SALIDA)
            messagebox.showinfo("Éxito", "Registro guardado correctamente.")
            self.limpiar_campos()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def limpiar_campos(self):
        self.enom.delete(0, tk.END)
        self.edom.delete(0, tk.END)
        self.enac.delete(0, tk.END); self.enac.insert(0, "DD/MM/AAAA")
        self.efen.delete(0, tk.END); self.efen.insert(0, "DD/MM/AAAA")
        self.ent_selected_loc.configure(state="normal")
        self.ent_selected_loc.delete(0, tk.END)
        self.ent_selected_loc.configure(state="disabled")
        for item in self.tree_apoyos.get_children(): self.tree_apoyos.delete(item)
        self.apoyos_agregados = []

if __name__ == "__main__":
    app = SistemaCapturaINE()
    app.mainloop()