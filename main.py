from __future__ import annotations

import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import generator

APP_NAME = "BYF Envío de Recibos"
WINDOW_SIZE = "1380x900"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME)
        self.geometry(WINDOW_SIZE)
        self.minsize(1180, 760)

        self.excel_path: str = ""
        self.pdf_path: str = ""
        self.employees_df = None
        self.analysis_rows: list[dict] = []
        self.last_generated_count: int = 0

        self.subject_var = tk.StringVar(value="Recibo de sueldo")
        self.excel_var = tk.StringVar(value="No cargada")
        self.pdf_var = tk.StringVar(value="No seleccionado")
        self.status_var = tk.StringVar(value="Listo.")

        self.smtp_host_var = tk.StringVar(value="")
        self.smtp_port_var = tk.StringVar(value="587")
        self.smtp_user_var = tk.StringVar(value="")
        self.smtp_password_var = tk.StringVar(value="")
        self.smtp_from_var = tk.StringVar(value="")
        self.smtp_use_tls_var = tk.BooleanVar(value=True)
        self.smtp_use_ssl_var = tk.BooleanVar(value=False)

        self._build_ui()
        self._load_saved_settings()
        self._auto_load_employees_on_start()

    # ---------------- UI ----------------

    def _build_ui(self):
        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        title = ttk.Label(
            root,
            text="BYF Envío de Recibos",
            font=("Segoe UI", 18, "bold")
        )
        title.pack(anchor="w", pady=(0, 10))

        notebook = ttk.Notebook(root)
        notebook.pack(fill="both", expand=True)

        self.tab_send = ttk.Frame(notebook, padding=10)
        self.tab_employees = ttk.Frame(notebook, padding=10)
        self.tab_settings = ttk.Frame(notebook, padding=10)

        notebook.add(self.tab_send, text="Envío")
        notebook.add(self.tab_employees, text="Empleados")
        notebook.add(self.tab_settings, text="Configuración SMTP")

        self._build_send_tab()
        self._build_employees_tab()
        self._build_settings_tab()

        status_bar = ttk.Label(
            root,
            textvariable=self.status_var,
            anchor="w",
            relief="sunken",
            padding=6
        )
        status_bar.pack(fill="x", pady=(10, 0))

    def _build_send_tab(self):
        top = ttk.Frame(self.tab_send)
        top.pack(fill="x", pady=(0, 10))

        row1 = ttk.Frame(top)
        row1.pack(fill="x", pady=4)

        ttk.Label(row1, text="Planilla empleados:", width=18).pack(side="left")
        ttk.Entry(row1, textvariable=self.excel_var, state="readonly").pack(
            side="left", fill="x", expand=True, padx=(0, 6)
        )
        ttk.Button(row1, text="Cambiar planilla", command=self.load_excel_manual).pack(side="left", padx=(0, 6))
        ttk.Button(row1, text="Recargar planilla", command=self.reload_employees_now).pack(side="left")

        row2 = ttk.Frame(top)
        row2.pack(fill="x", pady=4)

        ttk.Label(row2, text="PDF recibos:", width=18).pack(side="left")
        ttk.Entry(row2, textvariable=self.pdf_var, state="readonly").pack(
            side="left", fill="x", expand=True, padx=(0, 6)
        )
        ttk.Button(row2, text="Cargar PDF", command=self.load_pdf).pack(side="left")

        row3 = ttk.Frame(top)
        row3.pack(fill="x", pady=4)

        ttk.Label(row3, text="Correo remitente:", width=18).pack(side="left")
        ttk.Entry(row3, textvariable=self.smtp_from_var).pack(side="left", fill="x", expand=True)

        row4 = ttk.Frame(top)
        row4.pack(fill="x", pady=4)

        ttk.Label(row4, text="Asunto:", width=18).pack(side="left")
        ttk.Entry(row4, textvariable=self.subject_var).pack(side="left", fill="x", expand=True)

        body_label = ttk.Label(self.tab_send, text="Cuerpo del correo")
        body_label.pack(anchor="w", pady=(10, 4))

        self.body_text = tk.Text(self.tab_send, height=8, wrap="word", font=("Segoe UI", 10))
        self.body_text.pack(fill="x", pady=(0, 10))
        self.body_text.insert(
            "1.0",
            "Estimado/a {nombre},\n\n"
            "Adjuntamos su recibo de sueldo.\n\n"
            "Saludos."
        )

        btns = ttk.Frame(self.tab_send)
        btns.pack(fill="x", pady=(0, 10))

        ttk.Button(btns, text="Analizar PDF", command=self.analyze_pdf).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Generar borradores", command=self.generate_drafts).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Enviar borradores", command=self.send_drafts).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Enviar correos", command=self.send_direct).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Probar SMTP", command=self.test_smtp).pack(side="left", padx=(16, 6))
        ttk.Button(btns, text="Guardar configuración SMTP", command=self.save_smtp_settings).pack(side="left")

        summary_frame = ttk.Frame(self.tab_send)
        summary_frame.pack(fill="x", pady=(0, 8))
        self.lbl_summary = ttk.Label(summary_frame, text="Sin análisis.")
        self.lbl_summary.pack(anchor="w")

        preview_frame = ttk.LabelFrame(self.tab_send, text="Vista previa de envío", padding=8)
        preview_frame.pack(fill="both", expand=True)

        cols = ("pagina", "empleado", "nombre", "correo", "estado", "detalle")
        self.preview_tree = ttk.Treeview(preview_frame, columns=cols, show="headings", height=18)

        headers = {
            "pagina": "Página",
            "empleado": "Empleado",
            "nombre": "Nombre",
            "correo": "Correo",
            "estado": "Estado",
            "detalle": "Detalle",
        }
        widths = {
            "pagina": 70,
            "empleado": 90,
            "nombre": 320,
            "correo": 280,
            "estado": 100,
            "detalle": 420,
        }

        for col in cols:
            self.preview_tree.heading(col, text=headers[col])
            self.preview_tree.column(col, width=widths[col], anchor="w")

        sy = ttk.Scrollbar(preview_frame, orient="vertical", command=self.preview_tree.yview)
        sx = ttk.Scrollbar(preview_frame, orient="horizontal", command=self.preview_tree.xview)
        self.preview_tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)

        self.preview_tree.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")
        sx.pack(side="bottom", fill="x")

    def _build_employees_tab(self):
        top = ttk.Frame(self.tab_employees)
        top.pack(fill="x", pady=(0, 10))

        ttk.Button(top, text="Recargar planilla", command=self.reload_employees_now).pack(side="left")

        frame = ttk.LabelFrame(self.tab_employees, text="Empleados de la planilla", padding=8)
        frame.pack(fill="both", expand=True)

        cols = ("nombre", "empleado", "correo")
        self.emp_tree = ttk.Treeview(frame, columns=cols, show="headings")

        self.emp_tree.heading("nombre", text="Nombre")
        self.emp_tree.heading("empleado", text="Empleado")
        self.emp_tree.heading("correo", text="Correo")

        self.emp_tree.column("nombre", width=350, anchor="w")
        self.emp_tree.column("empleado", width=100, anchor="center")
        self.emp_tree.column("correo", width=340, anchor="w")

        sy = ttk.Scrollbar(frame, orient="vertical", command=self.emp_tree.yview)
        sx = ttk.Scrollbar(frame, orient="horizontal", command=self.emp_tree.xview)
        self.emp_tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)

        self.emp_tree.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")
        sx.pack(side="bottom", fill="x")

    def _build_settings_tab(self):
        frame = ttk.Frame(self.tab_settings)
        frame.pack(fill="both", expand=True)

        smtp_box = ttk.LabelFrame(frame, text="Configuración SMTP", padding=12)
        smtp_box.pack(fill="x", padx=10, pady=10)

        r1 = ttk.Frame(smtp_box)
        r1.pack(fill="x", pady=4)
        ttk.Label(r1, text="Servidor SMTP:", width=18).pack(side="left")
        ttk.Entry(r1, textvariable=self.smtp_host_var).pack(side="left", fill="x", expand=True)

        r2 = ttk.Frame(smtp_box)
        r2.pack(fill="x", pady=4)
        ttk.Label(r2, text="Puerto:", width=18).pack(side="left")
        ttk.Entry(r2, textvariable=self.smtp_port_var, width=10).pack(side="left", anchor="w")

        r3 = ttk.Frame(smtp_box)
        r3.pack(fill="x", pady=4)
        ttk.Label(r3, text="Usuario SMTP:", width=18).pack(side="left")
        ttk.Entry(r3, textvariable=self.smtp_user_var).pack(side="left", fill="x", expand=True)

        r4 = ttk.Frame(smtp_box)
        r4.pack(fill="x", pady=4)
        ttk.Label(r4, text="Contraseña:", width=18).pack(side="left")
        ttk.Entry(r4, textvariable=self.smtp_password_var, show="*").pack(side="left", fill="x", expand=True)

        r5 = ttk.Frame(smtp_box)
        r5.pack(fill="x", pady=4)
        ttk.Label(r5, text="Correo remitente:", width=18).pack(side="left")
        ttk.Entry(r5, textvariable=self.smtp_from_var).pack(side="left", fill="x", expand=True)

        r6 = ttk.Frame(smtp_box)
        r6.pack(fill="x", pady=6)
        ttk.Checkbutton(r6, text="Usar STARTTLS", variable=self.smtp_use_tls_var).pack(side="left", padx=(0, 18))
        ttk.Checkbutton(r6, text="Usar SSL", variable=self.smtp_use_ssl_var).pack(side="left")

        help_box = ttk.LabelFrame(frame, text="Ayuda rápida", padding=12)
        help_box.pack(fill="x", padx=10, pady=(0, 10))

        help_text = (
            "Ejemplos comunes:\n\n"
            "Microsoft 365:\n"
            "Servidor: smtp.office365.com | Puerto: 587 | STARTTLS activado\n\n"
            "Gmail:\n"
            "Servidor: smtp.gmail.com | Puerto: 587 | STARTTLS activado\n"
            "o Puerto 465 con SSL\n\n"
            "Correo corporativo:\n"
            "Consultar con la empresa o proveedor el servidor SMTP, puerto y tipo de seguridad."
        )

        lbl = ttk.Label(help_box, text=help_text, justify="left")
        lbl.pack(anchor="w")

        btns = ttk.Frame(frame)
        btns.pack(fill="x", padx=10, pady=10)
        ttk.Button(btns, text="Guardar configuración SMTP", command=self.save_smtp_settings).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Probar SMTP", command=self.test_smtp).pack(side="left")

    # ---------------- Settings ----------------

    def _load_saved_settings(self):
        try:
            smtp = generator.load_smtp_settings()
            self.smtp_host_var.set(smtp.get("host", ""))
            self.smtp_port_var.set(str(smtp.get("port", "587")))
            self.smtp_user_var.set(smtp.get("user", ""))
            self.smtp_password_var.set(smtp.get("password", ""))
            self.smtp_from_var.set(smtp.get("from_email", ""))
            self.smtp_use_tls_var.set(bool(smtp.get("use_tls", True)))
            self.smtp_use_ssl_var.set(bool(smtp.get("use_ssl", False)))

            mail_cfg = generator.load_mail_content_settings()
            if mail_cfg.get("subject"):
                self.subject_var.set(mail_cfg["subject"])
            if mail_cfg.get("body"):
                self.body_text.delete("1.0", "end")
                self.body_text.insert("1.0", mail_cfg["body"])
        except Exception:
            pass

    def save_smtp_settings(self):
        try:
            port = int(self.smtp_port_var.get().strip())

            generator.save_smtp_settings({
                "host": self.smtp_host_var.get().strip(),
                "port": port,
                "user": self.smtp_user_var.get().strip(),
                "password": self.smtp_password_var.get(),
                "from_email": self.smtp_from_var.get().strip(),
                "use_tls": bool(self.smtp_use_tls_var.get()),
                "use_ssl": bool(self.smtp_use_ssl_var.get()),
            })

            generator.save_mail_content_settings({
                "subject": self.subject_var.get().strip(),
                "body": self.body_text.get("1.0", "end").strip(),
            })

            self.status_var.set("Configuración SMTP guardada.")
            messagebox.showinfo("SMTP", "Configuración guardada correctamente.")
        except ValueError:
            messagebox.showwarning("SMTP", "El puerto SMTP debe ser un número válido.")
        except Exception as e:
            messagebox.showerror("SMTP", f"No se pudo guardar la configuración.\n\n{e}")

    def _get_smtp_config(self) -> dict:
        return {
            "host": self.smtp_host_var.get().strip(),
            "port": int(self.smtp_port_var.get().strip()),
            "user": self.smtp_user_var.get().strip(),
            "password": self.smtp_password_var.get(),
            "from_email": self.smtp_from_var.get().strip(),
            "use_tls": bool(self.smtp_use_tls_var.get()),
            "use_ssl": bool(self.smtp_use_ssl_var.get()),
        }

    def test_smtp(self):
        try:
            cfg = self._get_smtp_config()
            generator.validate_smtp_config(cfg)
            self.status_var.set("Probando SMTP...")
            self.update_idletasks()

            generator.test_smtp_connection(cfg)
            self.status_var.set("Conexión SMTP correcta.")
            messagebox.showinfo("SMTP", "La conexión SMTP fue exitosa.")
        except Exception as e:
            self.status_var.set("Error en SMTP.")
            messagebox.showerror("SMTP", f"No se pudo conectar al servidor SMTP.\n\n{e}")

    # ---------------- Employees file ----------------

    def _auto_load_employees_on_start(self):
        try:
            path = generator.get_saved_employees_path()
            if not path:
                self.status_var.set("Primera vez: cargá la planilla Empleados.")
                return

            if not os.path.exists(path):
                self.status_var.set("La planilla guardada ya no existe. Cargala nuevamente.")
                self.excel_var.set("No encontrada")
                return

            self._load_employees_from_path(path, save_config=False, silent=False)
        except Exception as e:
            self.status_var.set("No se pudo cargar automáticamente la planilla.")
            messagebox.showwarning(
                "Planilla",
                f"No se pudo cargar automáticamente la planilla guardada.\n\n{e}"
            )

    def _load_employees_from_path(self, path: str, save_config: bool, silent: bool):
        df = generator.load_employees_file(path)
        self.employees_df = df
        self.excel_path = path
        self.excel_var.set(path)
        self._fill_employees_tree()

        if save_config:
            generator.save_employees_path(path)

        if not silent:
            self.status_var.set(f"Planilla cargada: {len(df)} empleados.")

    def _ensure_latest_employees_loaded(self):
        path = generator.get_saved_employees_path()

        if not path:
            raise RuntimeError("No hay una planilla de empleados configurada.")

        if not os.path.exists(path):
            raise RuntimeError("La planilla configurada no existe o fue movida.")

        if (
            self.employees_df is None
            or path != self.excel_path
            or generator.employees_file_changed(path)
        ):
            self._load_employees_from_path(path, save_config=False, silent=True)
            self.status_var.set("Planilla actualizada automáticamente.")

    def load_excel_manual(self):
        path = filedialog.askopenfilename(
            title="Seleccionar planilla Empleados",
            filetypes=[
                ("Excel", "*.xlsx *.xls"),
                ("CSV", "*.csv"),
                ("Todos", "*.*"),
            ],
        )
        if not path:
            return

        try:
            self._load_employees_from_path(path, save_config=True, silent=False)
            messagebox.showinfo("Planilla", "Planilla de empleados cargada y guardada correctamente.")
        except Exception as e:
            messagebox.showerror("Planilla", f"No se pudo cargar la planilla.\n\n{e}")

    def reload_employees_now(self):
        try:
            path = generator.get_saved_employees_path()
            if not path:
                messagebox.showwarning("Planilla", "Todavía no hay una planilla guardada.")
                return

            self._load_employees_from_path(path, save_config=False, silent=False)
        except Exception as e:
            messagebox.showerror("Planilla", f"No se pudo recargar la planilla.\n\n{e}")

    # ---------------- PDF ----------------

    def load_pdf(self):
        path = filedialog.askopenfilename(
            title="Seleccionar PDF de recibos",
            filetypes=[("PDF", "*.pdf")],
        )
        if not path:
            return

        self.pdf_path = path
        self.pdf_var.set(path)
        self.status_var.set(f"PDF seleccionado: {os.path.basename(path)}")

    # ---------------- Trees ----------------

    def _fill_employees_tree(self):
        for item in self.emp_tree.get_children():
            self.emp_tree.delete(item)

        if self.employees_df is None:
            return

        for _, row in self.employees_df.iterrows():
            self.emp_tree.insert(
                "",
                "end",
                values=(
                    row.get("Nombre", ""),
                    row.get("Empleado", ""),
                    row.get("Correo", ""),
                ),
            )

    def _fill_preview_tree(self):
        for item in self.preview_tree.get_children():
            self.preview_tree.delete(item)

        for row in self.analysis_rows:
            self.preview_tree.insert(
                "",
                "end",
                values=(
                    row.get("pagina", ""),
                    row.get("empleado", ""),
                    row.get("nombre", ""),
                    row.get("correo", ""),
                    row.get("estado", ""),
                    row.get("detalle", ""),
                ),
            )

    # ---------------- Validations ----------------

    def _validate_smtp_before_send(self) -> bool:
        try:
            cfg = self._get_smtp_config()
            generator.validate_smtp_config(cfg)
            return True
        except Exception as e:
            messagebox.showwarning("SMTP", str(e))
            return False

    def _validate_before_analyze(self) -> bool:
        try:
            self._ensure_latest_employees_loaded()
        except Exception as e:
            messagebox.showwarning("Planilla", str(e))
            return False

        if not self.pdf_path:
            messagebox.showwarning("PDF", "Primero cargá el PDF de recibos.")
            return False

        return True

    def _validate_before_send(self) -> bool:
        try:
            self._ensure_latest_employees_loaded()
        except Exception as e:
            messagebox.showwarning("Planilla", str(e))
            return False

        if not self.analysis_rows:
            messagebox.showwarning("Sin análisis", "Primero analizá el PDF.")
            return False

        ok_rows = [r for r in self.analysis_rows if r.get("estado") == "OK"]
        if not ok_rows:
            messagebox.showwarning("Sin coincidencias", "No hay registros listos para enviar.")
            return False

        if not self._validate_smtp_before_send():
            return False

        return True

    # ---------------- Actions ----------------

    def analyze_pdf(self):
        if not self._validate_before_analyze():
            return

        try:
            self.status_var.set("Analizando PDF...")
            self.update_idletasks()

            self.analysis_rows = generator.analyze_pdf_against_employees(
                pdf_path=self.pdf_path,
                employees_df=self.employees_df,
            )
            self._fill_preview_tree()

            total = len(self.analysis_rows)
            ok = sum(1 for r in self.analysis_rows if r["estado"] == "OK")
            err = total - ok

            self.lbl_summary.config(
                text=f"Total páginas: {total} | Listas para enviar: {ok} | Con error: {err}"
            )
            self.status_var.set("Análisis completado.")

        except Exception as e:
            self.status_var.set("Error en el análisis.")
            messagebox.showerror("Análisis", f"No se pudo analizar el PDF.\n\n{e}")

    def generate_drafts(self):
        if not self._validate_before_send():
            return

        try:
            subject = self.subject_var.get().strip()
            body = self.body_text.get("1.0", "end").strip()

            if not subject:
                messagebox.showwarning("Asunto", "El asunto no puede estar vacío.")
                return
            if not body:
                messagebox.showwarning("Cuerpo", "El cuerpo del correo no puede estar vacío.")
                return

            self.save_smtp_settings()

            self.status_var.set("Generando borradores...")
            self.update_idletasks()

            count = generator.generate_email_files_from_analysis(
                pdf_path=self.pdf_path,
                analysis_rows=self.analysis_rows,
                subject=subject,
                body_template=body,
                from_email=self.smtp_from_var.get().strip(),
            )

            self.last_generated_count = count
            self.status_var.set(f"Borradores generados: {count}")
            messagebox.showinfo(
                "Borradores",
                f"Se generaron {count} borradores .eml en la carpeta Drafts."
            )

        except Exception as e:
            self.status_var.set("Error al generar borradores.")
            messagebox.showerror("Borradores", f"No se pudieron generar los borradores.\n\n{e}")

    def send_drafts(self):
        if not self._validate_before_send():
            return

        try:
            self.save_smtp_settings()
            cfg = self._get_smtp_config()

            self.status_var.set("Enviando borradores...")
            self.update_idletasks()

            count = generator.send_generated_email_drafts(cfg)

            self.status_var.set(f"Borradores enviados: {count}")
            messagebox.showinfo("Enviar borradores", f"Se enviaron {count} borradores.")

        except Exception as e:
            self.status_var.set("Error al enviar borradores.")
            messagebox.showerror("Enviar borradores", f"No se pudieron enviar los borradores.\n\n{e}")

    def send_direct(self):
        if not self._validate_before_send():
            return

        confirm = messagebox.askyesno(
            "Confirmar envío",
            "¿Seguro que querés enviar los correos ahora?\n\n"
            "Se enviarán todos los registros con estado OK."
        )
        if not confirm:
            return

        try:
            subject = self.subject_var.get().strip()
            body = self.body_text.get("1.0", "end").strip()

            if not subject:
                messagebox.showwarning("Asunto", "El asunto no puede estar vacío.")
                return
            if not body:
                messagebox.showwarning("Cuerpo", "El cuerpo del correo no puede estar vacío.")
                return

            self.save_smtp_settings()
            cfg = self._get_smtp_config()

            self.status_var.set("Enviando correos...")
            self.update_idletasks()

            count = generator.send_emails_from_analysis(
                pdf_path=self.pdf_path,
                analysis_rows=self.analysis_rows,
                subject=subject,
                body_template=body,
                smtp_config=cfg,
            )

            self.status_var.set(f"Correos enviados: {count}")
            messagebox.showinfo("Enviar correos", f"Se enviaron {count} correos correctamente.")

        except Exception as e:
            self.status_var.set("Error al enviar correos.")
            messagebox.showerror("Enviar correos", f"No se pudieron enviar los correos.\n\n{e}")


if __name__ == "__main__":
    app = App()
    app.mainloop()