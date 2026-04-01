import tkinter as tk
from tkinter import messagebox, ttk
import openpyxl
import os
from datetime import datetime

# --- CONFIGURACIÓN DE ARCHIVOS ---
ARCHIVO_MUNI_LOC = "catalogo.xlsx"
ARCHIVO_TIPOS = "Tipo.xlsx"
ARCHIVO_SALIDA = "Base_Datos_Captura.xlsx"

class SistemaCapturaINE:
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema de Captura v18 - Doble Fecha")
        self.root.geometry("760x820") 
        self.root.configure(background="#ececec")

        style = ttk.Style()
        if "clam" in style.theme_names():
            style.theme_use("clam")
        
        style.configure("TLabelframe.Label", font=("Arial", 10, "bold"), foreground="#1a5276")
        style.configure("TLabelframe", background="#ececec")
        style.configure("TFrame", background="#ececec")
        style.configure("TLabel", background="#ececec")
        style.configure("TRadiobutton", background="#ececec")

        self.catalogo_completo = {} 
        self.apoyos_data = {}
        self.lista_loc_municipio = []
        self.apoyos_agregados = []

        if self.cargar_catalogos():
            self.crear_interfaz()
        else:
            self.root.after(4000, self.root.destroy)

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

    # --- FUNCIONES DE FORMATEO DE FECHA GENÉRICAS ---
    def clear_placeholder(self, event):
        if event.widget.get() == "DD/MM/AAAA":
            event.widget.delete(0, tk.END)

    def add_placeholder(self, event):
        if not event.widget.get():
            event.widget.insert(0, "DD/MM/AAAA")

    def formatear_fecha(self, event):
        teclas_ignoradas = ['BackSpace', 'Delete', 'Left', 'Right', 'Up', 'Down', 'Shift_L', 'Shift_R', 'Tab']
        if event.keysym in teclas_ignoradas:
            return
        
        widget = event.widget
        texto = widget.get()
        
        if texto == "DD/MM/AAAA" or not texto:
            return
            
        numeros = "".join(filter(str.isdigit, texto))
        numeros = numeros[:8]
        formateado = ""
        for i, digito in enumerate(numeros):
            if i == 2 or i == 4:
                formateado += "/"
            formateado += digito
            
        widget.delete(0, tk.END)
        widget.insert(0, formateado)

    def on_municipio_selected(self, event):
        m = self.combo_mun.get().upper()
        if m in self.catalogo_completo:
            self.lista_loc_municipio = self.catalogo_completo[m]['locs']
            self.lbl_id_mun.config(text=f"ID MUN: {self.catalogo_completo[m]['id']}")
            self.ent_search.delete(0, tk.END)
            self.list_results.delete(0, tk.END)
            self.lbl_loc_status.config(text="Escribe para buscar localidad...", foreground="black")
            self.ent_search.focus()

    def realizar_busqueda(self, event):
        query = self.ent_search.get().upper().strip()
        self.list_results.delete(0, tk.END)
        if not query:
            self.lbl_loc_status.config(text="Esperando búsqueda...")
            self.btn_manual.config(state="disabled")
            return
        matches = [l for l in self.lista_loc_municipio if query in l['nom']]
        for m in matches[:50]:
            self.list_results.insert(tk.END, f"{m['id']} - {m['nom']}")
        if not matches:
            self.lbl_loc_status.config(text="⚠ No encontrada.", foreground="orange")
            self.btn_manual.config(state="normal")
        else:
            self.lbl_loc_status.config(text=f"Encontrados: {len(matches)} resultados", foreground="black")
            self.btn_manual.config(state="disabled")

    def seleccionar_localidad(self, event):
        try:
            seleccion = self.list_results.get(self.list_results.curselection())
            cve, nom = seleccion.split(" - ", 1)
            self.ent_selected_loc.config(state="normal")
            self.ent_selected_loc.delete(0, tk.END)
            self.ent_selected_loc.insert(0, f"{cve} | {nom}")
            self.ent_selected_loc.config(state="readonly")
            self.lbl_loc_status.config(text="LOCALIDAD SELECCIONADA OK", foreground="green")
        except:
            pass

    def activar_manual(self):
        texto = self.ent_search.get().upper().strip()
        if not texto:
            messagebox.showwarning("Atención", "Escribe el nombre de la localidad.")
            return
        self.ent_selected_loc.config(state="normal")
        self.ent_selected_loc.delete(0, tk.END)
        self.ent_selected_loc.insert(0, f"9999 | {texto}")
        self.ent_selected_loc.config(state="readonly")
        self.lbl_loc_status.config(text="LOCALIDAD MANUAL (9999)", foreground="blue")

    def crear_interfaz(self):
        main_frame = ttk.Frame(self.root, padding="15 10 15 10")
        main_frame.pack(fill="both", expand=True)

        # ================= SECCIÓN 1: DATOS PERSONALES =================
        f_datos = ttk.LabelFrame(main_frame, text=" 1. DATOS DEL JEFE DE FAMILIA ", padding="15 10 15 10")
        f_datos.pack(fill="x", pady=(0, 10))

        self.v_sex = tk.StringVar(value="Hombre")
        ttk.Label(f_datos, text="Sexo:").grid(row=0, column=0, sticky="e", padx=(0, 10), pady=2)
        fs = ttk.Frame(f_datos)
        fs.grid(row=0, column=1, sticky="w")
        ttk.Radiobutton(fs, text="Hombre", variable=self.v_sex, value="Hombre").pack(side="left")
        ttk.Radiobutton(fs, text="Mujer", variable=self.v_sex, value="Mujer").pack(side="left", padx=20)
        
        ttk.Label(f_datos, text="Nombre Completo:").grid(row=1, column=0, sticky="e", padx=(0, 10), pady=4)
        self.enom = ttk.Entry(f_datos, width=55)
        self.enom.grid(row=1, column=1, sticky="w", pady=4)

        # FECHA NACIMIENTO
        ttk.Label(f_datos, text="Fecha Nacimiento:").grid(row=2, column=0, sticky="e", padx=(0, 10), pady=4)
        self.enac = ttk.Entry(f_datos, width=20)
        self.enac.grid(row=2, column=1, sticky="w", pady=4)
        self.enac.insert(0, "DD/MM/AAAA")
        self.enac.bind("<FocusIn>", self.clear_placeholder)
        self.enac.bind("<FocusOut>", self.add_placeholder)
        self.enac.bind("<KeyRelease>", self.formatear_fecha)

        # NUEVA: FECHA ENTREGA
        ttk.Label(f_datos, text="Fecha Entrega:").grid(row=3, column=0, sticky="e", padx=(0, 10), pady=4)
        self.efen = ttk.Entry(f_datos, width=20)
        self.efen.grid(row=3, column=1, sticky="w", pady=4)
        self.efen.insert(0, "DD/MM/AAAA")
        self.efen.bind("<FocusIn>", self.clear_placeholder)
        self.efen.bind("<FocusOut>", self.add_placeholder)
        self.efen.bind("<KeyRelease>", self.formatear_fecha)

        ttk.Label(f_datos, text="Domicilio:").grid(row=4, column=0, sticky="e", padx=(0, 10), pady=4)
        self.edom = ttk.Entry(f_datos, width=55)
        self.edom.grid(row=4, column=1, sticky="w", pady=4)

        # ================= SECCIÓN 2: UBICACIÓN =================
        f_ubic = ttk.LabelFrame(main_frame, text=" 2. BUSCADOR DE UBICACIÓN ", padding="15 10 15 10")
        f_ubic.pack(fill="x", pady=(0, 10))

        ttk.Label(f_ubic, text="Municipio:").grid(row=0, column=0, sticky="e", padx=(0, 10), pady=4)
        fm = ttk.Frame(f_ubic)
        fm.grid(row=0, column=1, sticky="w")
        self.combo_mun = ttk.Combobox(fm, values=sorted(list(self.catalogo_completo.keys())), state="readonly", width=40)
        self.combo_mun.pack(side="left")
        self.combo_mun.bind("<<ComboboxSelected>>", self.on_municipio_selected)
        self.lbl_id_mun = ttk.Label(fm, text="ID: ---", font=("Arial", 9, "bold"), foreground="#7f8c8d")
        self.lbl_id_mun.pack(side="left", padx=10)

        ttk.Label(f_ubic, text="Buscar Localidad:").grid(row=1, column=0, sticky="e", padx=(0, 10), pady=4)
        fsr = ttk.Frame(f_ubic)
        fsr.grid(row=1, column=1, sticky="w")
        self.ent_search = ttk.Entry(fsr, width=42)
        self.ent_search.pack(side="left")
        self.ent_search.bind("<KeyRelease>", self.realizar_busqueda)
        self.btn_manual = tk.Button(fsr, text="Reg. Manual", bg="#f39c12", fg="white", relief="flat", command=self.activar_manual, state="disabled")
        self.btn_manual.pack(side="left", padx=10)

        self.list_results = tk.Listbox(f_ubic, height=4, width=65, relief="solid", borderwidth=1)
        self.list_results.grid(row=2, column=1, sticky="w", pady=(2, 0))
        self.list_results.bind("<Double-Button-1>", self.seleccionar_localidad)

        self.lbl_loc_status = ttk.Label(f_ubic, text="Escribe para buscar localidad...", font=("Arial", 8))
        self.lbl_loc_status.grid(row=3, column=1, sticky="w", pady=(0, 5))

        ttk.Label(f_ubic, text="Loc. Confirmada:").grid(row=4, column=0, sticky="e", padx=(0, 10), pady=4)
        fc = ttk.Frame(f_ubic)
        fc.grid(row=4, column=1, sticky="w")
        self.ent_selected_loc = ttk.Entry(fc, width=30, state="readonly")
        self.ent_selected_loc.pack(side="left")
        ttk.Label(fc, text="Nota (Manual):").pack(side="left", padx=(10, 5))
        self.ent_manual = ttk.Entry(fc, width=23)
        self.ent_manual.pack(side="left")

        self.v_zona = tk.StringVar(value="Sindicatura")
        ttk.Label(f_ubic, text="Zona:").grid(row=5, column=0, sticky="e", padx=(0, 10), pady=4)
        fz = ttk.Frame(f_ubic)
        fz.grid(row=5, column=1, sticky="w")
        ttk.Radiobutton(fz, text="Sindicatura", variable=self.v_zona, value="Sindicatura").pack(side="left")
        ttk.Radiobutton(fz, text="Comisaría", variable=self.v_zona, value="Comisaría").pack(side="left", padx=20)
        ttk.Radiobutton(fz, text="Localidad", variable=self.v_zona, value="Localidad").pack(side="left")

        # ================= SECCIÓN 3: APOYOS MULTIPLES =================
        f_apoyos = ttk.LabelFrame(main_frame, text=" 3. TIPOS DE APOYO RECIBIDOS ", padding="15 10 15 10")
        f_apoyos.pack(fill="both", expand=True)

        frame_apoyo_ctrl = ttk.Frame(f_apoyos)
        frame_apoyo_ctrl.pack(fill="x", pady=(0, 10))

        ttk.Label(frame_apoyo_ctrl, text="Tipo de Apoyo:").pack(side="left", padx=(0, 5))
        self.combo_ap = ttk.Combobox(frame_apoyo_ctrl, values=sorted(list(self.apoyos_data.keys())), state="readonly", width=40)
        self.combo_ap.pack(side="left", padx=(0, 15))

        ttk.Label(frame_apoyo_ctrl, text="Cantidad:").pack(side="left", padx=(0, 5))
        self.entry_cantidad = ttk.Entry(frame_apoyo_ctrl, width=8)
        self.entry_cantidad.pack(side="left", padx=(0, 15))
        self.entry_cantidad.insert(0, "1")

        btn_add = tk.Button(frame_apoyo_ctrl, text="➕ Agregar", bg="#3498db", fg="white", relief="flat", font=("Arial", 9, "bold"), command=self.agregar_apoyo)
        btn_add.pack(side="left", ipadx=10)

        self.tree_apoyos = ttk.Treeview(f_apoyos, columns=("ID", "Apoyo", "Cant"), show="headings", height=4)
        self.tree_apoyos.pack(fill="x")
        self.tree_apoyos.heading("ID", text="ID")
        self.tree_apoyos.heading("Apoyo", text="Nombre del Apoyo")
        self.tree_apoyos.heading("Cant", text="Cantidad")
        self.tree_apoyos.column("ID", width=60, anchor="center")
        self.tree_apoyos.column("Apoyo", width=400, anchor="w")
        self.tree_apoyos.column("Cant", width=80, anchor="center")

        frame_botones = ttk.Frame(f_apoyos)
        frame_botones.pack(fill="x", pady=(10, 0))

        btn_del = tk.Button(frame_botones, text="❌ Quitar Seleccionado", bg="#e74c3c", fg="white", relief="flat", font=("Arial", 9), command=self.quitar_apoyo)
        btn_del.pack(side="left", ipadx=5, ipady=3)

        self.lbl_success = ttk.Label(frame_botones, text="", font=("Arial", 10, "bold"), foreground="green")
        self.lbl_success.pack(side="left", padx=20)

        btn_guardar = tk.Button(frame_botones, text="💾 GUARDAR CAPTURA", bg="#27ae60", fg="white", relief="flat", font=("Arial", 11, "bold"), command=self.guardar)
        btn_guardar.pack(side="right", ipadx=15, ipady=5)

        self.root.bind('<Alt-g>', lambda e: self.guardar())
        self.enom.focus()

    def agregar_apoyo(self):
        apoyo = self.combo_ap.get()
        cantidad = self.entry_cantidad.get()
        if not apoyo:
            messagebox.showwarning("Faltan datos", "Selecciona un apoyo de la lista.")
            return
        if not cantidad.isdigit() or int(cantidad) <= 0:
            messagebox.showwarning("Error", "La cantidad debe ser un número entero mayor a 0.")
            return
        id_a = self.apoyos_data.get(apoyo, "000")
        self.apoyos_agregados.append({"id": id_a, "nombre": apoyo, "cantidad": int(cantidad)})
        self.tree_apoyos.insert("", "end", values=(id_a, apoyo, cantidad))
        self.combo_ap.set('')
        self.entry_cantidad.delete(0, tk.END)
        self.entry_cantidad.insert(0, "1")

    def quitar_apoyo(self):
        seleccionado = self.tree_apoyos.selection()
        if not seleccionado: return
        for item in seleccionado:
            valores = self.tree_apoyos.item(item, "values")
            for ap in self.apoyos_agregados:
                if ap["id"] == str(valores[0]) and ap["nombre"] == valores[1]:
                    self.apoyos_agregados.remove(ap)
                    break
            self.tree_apoyos.delete(item)

    def validar_fecha_formato(self, fecha_str):
        if not fecha_str or fecha_str == "DD/MM/AAAA":
            return ""
        if len(fecha_str) != 10:
            return "ERROR_LENGTH"
        try:
            datetime.strptime(fecha_str, "%d/%m/%Y")
            return fecha_str
        except ValueError:
            return "ERROR_VAL"

    def guardar(self):
        sel_loc_full = self.ent_selected_loc.get()
        if not sel_loc_full or not self.enom.get() or not self.combo_mun.get():
            messagebox.showwarning("Atención", "Rellena todos los datos personales y de ubicación.")
            return
        if len(self.apoyos_agregados) == 0:
            messagebox.showwarning("Atención", "No has agregado ningún apoyo.")
            return

        # Validar Fecha Nacimiento
        f_nac = self.validar_fecha_formato(self.enac.get())
        if f_nac == "ERROR_LENGTH":
            messagebox.showwarning("Fecha Nacimiento", "El formato debe ser DD/MM/AAAA (10 caracteres).")
            return
        elif f_nac == "ERROR_VAL":
            messagebox.showwarning("Fecha Nacimiento", "La fecha ingresada no existe.")
            return

        # Validar Fecha Entrega
        f_ent = self.validar_fecha_formato(self.efen.get())
        if f_ent == "ERROR_LENGTH":
            messagebox.showwarning("Fecha Entrega", "El formato debe ser DD/MM/AAAA (10 caracteres).")
            return
        elif f_ent == "ERROR_VAL":
            messagebox.showwarning("Fecha Entrega", "La fecha de entrega ingresada no existe.")
            return

        id_l, nom_l = sel_loc_full.split(" | ")
        mun = self.combo_mun.get()
        id_m = self.catalogo_completo[mun]['id']
        nota = self.ent_manual.get().upper() if id_l == "9999" else ""
        fecha_captura = datetime.now().strftime("%d/%m/%Y")
        
        try:
            if not os.path.exists(ARCHIVO_SALIDA):
                wb = openpyxl.Workbook()
                ws = wb.active
                # Se agregó F_Entrega al encabezado
                ws.append(["Fecha_Cap", "Nombre", "Sexo", "F_Nacimiento", "F_Entrega", "Domicilio", "Mun", "ID_Mun", "ID_Loc", "Nom_Loc", "Zona", "Ayuda", "ID_A", "Cantidad", "Nota"])
            else:
                wb = openpyxl.load_workbook(ARCHIVO_SALIDA)
                ws = wb.active
            
            for apoyo in self.apoyos_agregados:
                ws.append([
                    fecha_captura, self.enom.get().upper(), self.v_sex.get(), f_nac, f_ent, self.edom.get().upper(),
                    mun, id_m, id_l, nom_l, self.v_zona.get(),
                    apoyo["nombre"], apoyo["id"], apoyo["cantidad"], nota
                ])

            wb.save(ARCHIVO_SALIDA)
            wb.close()

            # LIMPIEZA
            for e in [self.enom, self.edom, self.ent_search, self.ent_manual]:
                e.delete(0, tk.END)
            self.ent_selected_loc.config(state="normal")
            self.ent_selected_loc.delete(0, tk.END)
            self.ent_selected_loc.config(state="readonly")
            
            # Reset fechas
            self.enac.delete(0, tk.END)
            self.enac.insert(0, "DD/MM/AAAA")
            self.efen.delete(0, tk.END)
            self.efen.insert(0, "DD/MM/AAAA")
            
            self.list_results.delete(0, tk.END)
            self.combo_mun.set('')
            self.apoyos_agregados.clear()
            for item in self.tree_apoyos.get_children():
                self.tree_apoyos.delete(item)
            
            self.lbl_success.config(text="¡Guardado Exitoso!")
            self.root.after(3000, lambda: self.lbl_success.config(text=""))
            self.enom.focus()

        except PermissionError:
            messagebox.showerror("Error", f"Cierra el archivo '{ARCHIVO_SALIDA}' antes de guardar.")
        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error: {e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = SistemaCapturaINE(root)
    root.mainloop()