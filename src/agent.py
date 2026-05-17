from __future__ import annotations

import os
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

from client_importer import import_clients_from_excel
from config_manager import ConfigError, load_config
from contacts_manager import create_google_contacts
from email_sender import precheck_email_send, send_pending_emails
from excel_manager import ensure_project_from_config, ensure_tracking_workbook, get_sheet_rows
from responses_sync import sync_responses
from utils import BASE_DIR, LOGS_DIR, TRACKING_FILE, WHATSAPP_DIR, ensure_directories
from whatsapp_generator import generate_whatsapp_document


class NotificationAgentApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Agente de Notificaciones")
        self.geometry("1040x640")
        self.minsize(900, 560)
        ensure_directories()
        self.config_data = self._load_config()
        self.active_module = "archivo"
        self.menu_buttons: dict[str, tk.Button] = {}
        self.activity_items: list[str] = []
        self._build_ui()
        self.refresh_status()

    def _load_config(self) -> dict:
        try:
            return load_config()
        except ConfigError as exc:
            messagebox.showerror("Configuracion", str(exc))
            return {}

    def _build_ui(self) -> None:
        root = ttk.Frame(self)
        root.pack(fill=tk.BOTH, expand=True)
        root.columnconfigure(0, weight=1)
        root.rowconfigure(1, weight=1)

        header = ttk.Frame(root, padding=(16, 12, 16, 10))
        header.grid(row=0, column=0, sticky="ew")
        ttk.Label(header, text="Agente de Notificaciones", font=("Segoe UI", 18, "bold")).pack(anchor=tk.W)
        ttk.Label(header, text="Fuente oficial: data/clientes_tracking.xlsx").pack(anchor=tk.W, pady=(2, 0))

        shell = ttk.Frame(root)
        shell.grid(row=1, column=0, sticky="nsew")
        shell.columnconfigure(1, weight=1)
        shell.rowconfigure(0, weight=1)

        self.sidebar = tk.Frame(shell, bg="#edf2f7", width=210)
        self.sidebar.grid(row=0, column=0, sticky="ns")
        self.sidebar.grid_propagate(False)

        self.main_area = ttk.Frame(shell, padding=(18, 14, 18, 14))
        self.main_area.grid(row=0, column=1, sticky="nsew")
        self.main_area.columnconfigure(0, weight=1)
        self.main_area.rowconfigure(2, weight=1)

        self.footer_var = tk.StringVar(value="Listo | clientes_tracking.xlsx | Proyecto: - | Backup OK")
        footer = ttk.Frame(root, padding=(16, 7, 16, 7))
        footer.grid(row=2, column=0, sticky="ew")
        ttk.Label(footer, textvariable=self.footer_var).pack(anchor=tk.W)

        self._build_sidebar()
        self._select_module(self.active_module)

    def _build_sidebar(self) -> None:
        tk.Label(
            self.sidebar,
            text="MENU",
            bg="#edf2f7",
            fg="#334155",
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill=tk.X, padx=16, pady=(18, 10))

        modules = [
            ("archivo", "Archivo"),
            ("correos", "Correos"),
            ("contactos", "Contactos"),
            ("whatsapp", "WhatsApp"),
            ("respuestas", "Respuestas"),
            ("gestion", "Gestion"),
            ("reportes", "Reportes"),
            ("separator", ""),
            ("configuracion", "Configuracion"),
        ]

        for module_id, label in modules:
            if module_id == "separator":
                tk.Frame(self.sidebar, height=1, bg="#cbd5e1").pack(fill=tk.X, padx=16, pady=12)
                continue
            button = tk.Button(
                self.sidebar,
                text=label,
                anchor="w",
                relief=tk.FLAT,
                bd=0,
                padx=14,
                pady=9,
                bg="#edf2f7",
                fg="#1f2937",
                activebackground="#dbeafe",
                activeforeground="#0f172a",
                font=("Segoe UI", 10),
                command=lambda item=module_id: self._select_module(item),
            )
            button.pack(fill=tk.X, padx=10, pady=2)
            self.menu_buttons[module_id] = button

    def _select_module(self, module_id: str) -> None:
        self.active_module = module_id
        for item, button in self.menu_buttons.items():
            if item == module_id:
                button.configure(bg="#bfdbfe", fg="#0f172a", font=("Segoe UI", 10, "bold"))
            else:
                button.configure(bg="#edf2f7", fg="#1f2937", font=("Segoe UI", 10))
        self._render_module()

    def _render_module(self) -> None:
        for child in self.main_area.winfo_children():
            child.destroy()

        pages = {
            "archivo": {
                "title": "Archivo",
                "description": "Carga, validacion e importacion de archivos Excel de clientes.",
                "actions_title": "Acciones de archivo",
                "actions": [
                    ("Crear / verificar tracking", self.ensure_tracking, tk.NORMAL),
                    ("Seleccionar Excel de clientes", self.import_clients, tk.NORMAL),
                    ("Actualizar resumen", self.refresh_status, tk.NORMAL),
                ],
            },
            "correos": {
                "title": "Correos electronicos",
                "description": "Envio y seguimiento de correos por proyecto.",
                "actions_title": "Acciones de correo",
                "actions": [
                    ("Enviar correo de prueba", None, tk.DISABLED),
                    ("Enviar correos pendientes", self.send_emails, tk.NORMAL),
                ],
                "note": "Regla: no enviar dos veces el mismo Email + Proyecto + TipoMensaje + Canal.",
            },
            "contactos": {
                "title": "Contactos",
                "description": "Creacion de contactos en Google Contacts y asignacion al grupo configurado.",
                "actions_title": "Acciones de contactos",
                "actions": [
                    ("Crear contactos en Google", self.create_contacts, tk.NORMAL),
                    ("Validar contactos existentes", None, tk.DISABLED),
                ],
            },
            "whatsapp": {
                "title": "WhatsApp",
                "description": "Generacion de documentos Word para envio manual por WhatsApp.",
                "actions_title": "Acciones de WhatsApp",
                "actions": [
                    ("Generar documento Word", self.generate_whatsapp, tk.NORMAL),
                    ("Abrir carpeta de documentos", self.open_whatsapp_folder, tk.NORMAL),
                ],
                "note": "Generar el documento no significa que el WhatsApp fue enviado; el envio sigue siendo manual.",
            },
            "respuestas": {
                "title": "Respuestas",
                "description": "Sincronizacion y clasificacion de respuestas recibidas.",
                "actions_title": "Acciones de respuestas",
                "actions": [
                    ("Sincronizar respuestas", self.sync_responses, tk.NORMAL),
                    ("Actualizar resumen", self.refresh_status, tk.NORMAL),
                ],
            },
            "gestion": {
                "title": "Gestion",
                "description": "Revision de respuestas pendientes y registro de gestion manual.",
                "actions_title": "Acciones de gestion",
                "actions": [
                    ("Marcar como gestionada", None, tk.DISABLED),
                    ("Guardar comentario", None, tk.DISABLED),
                    ("Actualizar resumen", self.refresh_status, tk.NORMAL),
                ],
                "note": "La atencion real del cliente ocurre en un sistema externo de la empresa.",
            },
            "reportes": {
                "title": "Reportes",
                "description": "Consulta de reportes de ejecucion, errores, omitidos y actividad.",
                "actions_title": "Acciones de reportes",
                "actions": [
                    ("Abrir carpeta de logs", self.open_logs_folder, tk.NORMAL),
                    ("Actualizar resumen", self.refresh_status, tk.NORMAL),
                ],
            },
            "configuracion": {
                "title": "Configuracion",
                "description": "Revision de configuracion general del proyecto y credenciales.",
                "actions_title": "Acciones de configuracion",
                "actions": [
                    ("Validar configuracion", self.validate_config, tk.NORMAL),
                    ("Abrir config.json", self.open_config_file, tk.NORMAL),
                ],
            },
        }
        page = pages[self.active_module]

        ttk.Label(self.main_area, text=page["title"], font=("Segoe UI", 18, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Label(self.main_area, text=page["description"]).grid(row=1, column=0, sticky="w", pady=(2, 16))

        content = ttk.Frame(self.main_area)
        content.grid(row=2, column=0, sticky="nsew")
        content.columnconfigure(0, weight=1)
        content.rowconfigure(2, weight=1)

        status_card = self._make_card(content, "Estado del proyecto")
        status_card.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        self.status_text = tk.Text(status_card, height=8, wrap=tk.WORD, relief=tk.FLAT, bg="#ffffff")
        self.status_text.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        self.status_text.configure(state=tk.DISABLED)

        actions_card = self._make_card(content, page["actions_title"])
        actions_card.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        buttons = ttk.Frame(actions_card)
        buttons.pack(fill=tk.X, padx=10, pady=(0, 8))
        for label, command, state in page["actions"]:
            ttk.Button(buttons, text=label, command=command, state=state).pack(side=tk.LEFT, padx=(0, 8), pady=2)
        if page.get("note"):
            ttk.Label(actions_card, text=page["note"], wraplength=760).pack(anchor=tk.W, padx=10, pady=(0, 10))

        activity_card = self._make_card(content, "Actividad reciente")
        activity_card.grid(row=2, column=0, sticky="nsew")
        self.activity_text = tk.Text(activity_card, height=8, wrap=tk.WORD, relief=tk.FLAT, bg="#ffffff")
        self.activity_text.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        self.activity_text.configure(state=tk.DISABLED)

        self.refresh_status()
        self._refresh_activity()

    def _make_card(self, parent: ttk.Frame, title: str) -> ttk.Frame:
        card = ttk.Frame(parent, padding=0, relief=tk.GROOVE)
        ttk.Label(card, text=title, font=("Segoe UI", 11, "bold")).pack(anchor=tk.W, padx=10, pady=(10, 6))
        return card

    def _add_activity(self, text: str) -> None:
        self.activity_items.insert(0, text)
        self.activity_items = self.activity_items[:8]
        if hasattr(self, "activity_text"):
            self._refresh_activity()

    def _refresh_activity(self) -> None:
        if not hasattr(self, "activity_text"):
            return
        content = "\n".join(self.activity_items) if self.activity_items else "Sin actividad reciente en esta sesion."
        self.activity_text.configure(state=tk.NORMAL)
        self.activity_text.delete("1.0", tk.END)
        self.activity_text.insert(tk.END, content)
        self.activity_text.configure(state=tk.DISABLED)

    def ensure_tracking(self) -> None:
        self._set_footer_status("Procesando...")
        status = ensure_tracking_workbook(self.config_data)
        if status.created:
            message = f"Workbook creado:\n{status.path}"
        elif status.repaired_sheets:
            message = "Workbook verificado y reparado."
        else:
            message = "Workbook verificado correctamente."
        if status.backup_path:
            message += f"\nBackup creado:\n{status.backup_path}"
        messagebox.showinfo("Tracking", message)
        self._add_activity("Tracking verificado correctamente.")
        self._set_footer_status("Listo")
        self.refresh_status()

    def import_clients(self) -> None:
        self._ensure_tracking_ready()
        path = filedialog.askopenfilename(
            title="Seleccionar Excel de clientes",
            filetypes=[("Archivos Excel", "*.xlsx *.xlsm"), ("Todos los archivos", "*.*")],
        )
        if not path:
            return
        imported_by = simpledialog.askstring("Importado por", "Nombre de la persona que importa:", parent=self) or ""
        try:
            self._set_footer_status("Procesando...")
            result = import_clients_from_excel(Path(path), self.config_data, imported_by)
            messagebox.showinfo(
                "Importacion completada",
                "\n".join([
                    f"Importacion: {result.importacion_id}",
                    f"Filas leidas: {result.total_rows}",
                    f"Clientes nuevos: {result.new_clients}",
                    f"Clientes existentes: {result.existing_clients}",
                    f"Duplicados a revisar: {result.duplicates_review}",
                    f"Errores: {result.errors}",
                    f"Reporte: {result.report_path}",
                ]),
            )
            self._add_activity(f"Importacion completada: {result.new_clients} nuevos, {result.existing_clients} existentes.")
            self._set_footer_status("Listo")
            self.refresh_status()
        except Exception as exc:
            self._set_footer_status("Error")
            self._add_activity(f"Error al importar clientes: {exc}")
            messagebox.showerror("Error al importar", str(exc))

    def send_emails(self) -> None:
        self._ensure_tracking_ready()
        project = ensure_project_from_config(self.config_data)
        tipo_mensaje = simpledialog.askstring(
            "Tipo de mensaje",
            "Ingrese el tipo de mensaje:",
            initialvalue="informacion_inicial",
            parent=self,
        )
        if not tipo_mensaje:
            return

        precheck = precheck_email_send(str(project["ProyectoId"]), tipo_mensaje)
        confirmed = messagebox.askyesno(
            "Confirmar envio",
            "\n".join([
                f"Proyecto: {project['NombreProyecto']}",
                f"Tipo de mensaje: {tipo_mensaje}",
                f"Correos validos por enviar: {precheck.valid_recipients}",
                f"Emails invalidos: {precheck.invalid_recipients}",
                f"Duplicados omitidos: {precheck.duplicate_sends}",
                "",
                "Esta accion enviara correos reales usando Gmail API.",
                "Desea continuar?",
            ]),
        )
        if not confirmed:
            return
        try:
            self._set_footer_status("Procesando...")
            result = send_pending_emails(
                self.config_data,
                str(project["ProyectoId"]),
                str(project["NombreProyecto"]),
                tipo_mensaje,
            )
            messagebox.showinfo(
                "Envio terminado",
                "\n".join([
                    f"Enviados: {result.sent}",
                    f"Omitidos: {result.skipped}",
                    f"Errores: {result.errors}",
                    f"Reporte: {result.report_path}",
                ]),
            )
            self._add_activity(f"Envio terminado: {result.sent} enviados, {result.skipped} omitidos, {result.errors} errores.")
            self._set_footer_status("Listo")
            self.refresh_status()
        except Exception as exc:
            self._set_footer_status("Error")
            self._add_activity(f"Error al enviar correos: {exc}")
            messagebox.showerror("Error al enviar correos", str(exc))

    def sync_responses(self) -> None:
        self._ensure_tracking_ready()
        choice = messagebox.askyesnocancel(
            "Sincronizar respuestas",
            "Seleccione 'Si' para descargar desde Google Apps Script.\n"
            "Seleccione 'No' para escoger un CSV local.\n"
            "Seleccione 'Cancelar' para salir.",
        )
        if choice is None:
            return
        csv_path = None
        if choice is False:
            selected = filedialog.askopenfilename(
                title="Seleccionar CSV de respuestas",
                filetypes=[("Archivos CSV", "*.csv"), ("Todos los archivos", "*.*")],
            )
            if not selected:
                return
            csv_path = Path(selected)
        try:
            self._set_footer_status("Procesando...")
            result = sync_responses(self.config_data, csv_path)
            messagebox.showinfo(
                "Respuestas sincronizadas",
                "\n".join([
                    f"Respuestas nuevas: {result.new_responses}",
                    f"Ignoradas: {result.ignored}",
                    f"Urgentes: {result.urgent}",
                    f"Alta: {result.high}",
                    f"Media: {result.medium}",
                    f"Baja: {result.low}",
                    f"Reporte: {result.report_path}",
                ]),
            )
            self._add_activity(f"Respuestas sincronizadas: {result.new_responses} nuevas, {result.ignored} ignoradas.")
            self._set_footer_status("Listo")
            self.refresh_status()
        except Exception as exc:
            self._set_footer_status("Error")
            self._add_activity(f"Error al sincronizar respuestas: {exc}")
            messagebox.showerror("Error al sincronizar respuestas", str(exc))

    def generate_whatsapp(self) -> None:
        self._ensure_tracking_ready()
        project = ensure_project_from_config(self.config_data)
        tipo_mensaje = simpledialog.askstring(
            "Tipo de mensaje",
            "Ingrese el tipo de mensaje para WhatsApp:",
            initialvalue="informacion_inicial",
            parent=self,
        )
        if not tipo_mensaje:
            return
        generated_by = simpledialog.askstring("Generado por", "Nombre de la persona que genera:", parent=self) or ""
        try:
            self._set_footer_status("Procesando...")
            result = generate_whatsapp_document(
                str(project["ProyectoId"]),
                str(project["NombreProyecto"]),
                tipo_mensaje,
                generated_by,
            )
            if messagebox.askyesno(
                "WhatsApp generado",
                f"Documento creado:\n{result.document_path}\n\nClientes incluidos: {result.total_clients}\n\nDesea abrirlo ahora?",
            ):
                os.startfile(result.document_path)
            self._add_activity(f"Documento WhatsApp generado: {result.total_clients} clientes incluidos.")
            self._set_footer_status("Listo")
            self.refresh_status()
        except Exception as exc:
            self._set_footer_status("Error")
            self._add_activity(f"Error al generar WhatsApp: {exc}")
            messagebox.showerror("Error al generar WhatsApp", str(exc))

    def create_contacts(self) -> None:
        self._ensure_tracking_ready()
        if not messagebox.askyesno(
            "Crear contactos Google",
            "Esta accion creara contactos reales en Google Contacts usando Google People API.\nDesea continuar?",
        ):
            return
        try:
            self._set_footer_status("Procesando...")
            result = create_google_contacts(self.config_data)
            messagebox.showinfo(
                "Contactos Google",
                "\n".join([
                    f"Creados: {result.created}",
                    f"Actualizados: {result.updated}",
                    f"Omitidos: {result.skipped}",
                    f"Errores: {result.errors}",
                    f"Reporte: {result.report_path}",
                ]),
            )
            self._add_activity(f"Contactos Google: {result.created} creados, {result.updated} actualizados, {result.skipped} omitidos.")
            self._set_footer_status("Listo")
            self.refresh_status()
        except Exception as exc:
            self._set_footer_status("Error")
            self._add_activity(f"Error en Google Contacts: {exc}")
            messagebox.showerror("Error en Google Contacts", str(exc))

    def _legacy_refresh_status(self) -> None:
        if not TRACKING_FILE.exists():
            text = "El workbook oficial todavia no existe.\n\nUsa 'Crear / verificar tracking' para inicializarlo."
        else:
            lines = [f"Archivo: {TRACKING_FILE}", ""]
            for sheet_name in (
                "Clientes",
                "Proyectos",
                "CampañasEnvio",
                "Respuestas",
                "WhatsAppGeneraciones",
                "WhatsAppDetalle",
                "Importaciones",
                "DuplicadosRevision",
            ):
                lines.append(f"{sheet_name}: {len(get_sheet_rows(sheet_name))} registros")
            text = "\n".join(lines)
        self.status_text.configure(state=tk.NORMAL)
        self.status_text.delete("1.0", tk.END)
        self.status_text.insert(tk.END, text)
        self.status_text.configure(state=tk.DISABLED)

    def _ensure_tracking_ready(self) -> None:
        if not TRACKING_FILE.exists():
            ensure_tracking_workbook(self.config_data)

    def refresh_status(self) -> None:
        if not TRACKING_FILE.exists():
            text = "El workbook oficial todavia no existe.\n\nUsa 'Crear / verificar tracking' para inicializarlo."
        else:
            project = self.config_data.get("proyecto", {})
            project_name = str(project.get("nombre", "") or "Sin proyecto configurado")
            lines = [
                f"Excel oficial: {TRACKING_FILE.name}",
                f"Proyecto: {project_name}",
                "",
            ]
            sheet_labels = (
                ("Clientes", "Clientes"),
                ("Proyectos", "Proyectos"),
                ("CampaÃ±asEnvio", "Correos registrados"),
                ("Respuestas", "Respuestas"),
                ("WhatsAppGeneraciones", "Documentos WhatsApp"),
                ("WhatsAppDetalle", "Clientes en WhatsApp"),
                ("Importaciones", "Importaciones"),
                ("DuplicadosRevision", "Duplicados en revision"),
            )
            for sheet_name, label in sheet_labels:
                lines.append(f"{label}: {len(get_sheet_rows(sheet_name))}")
            pending = [
                row for row in get_sheet_rows("Respuestas")
                if str(row.get("Gestionada", "")).strip().lower() not in ("si", "sí", "sã­")
            ]
            lines.append(f"Respuestas pendientes de gestion: {len(pending)}")
            text = "\n".join(lines)
        if hasattr(self, "status_text"):
            self.status_text.configure(state=tk.NORMAL)
            self.status_text.delete("1.0", tk.END)
            self.status_text.insert(tk.END, text)
            self.status_text.configure(state=tk.DISABLED)
        self._set_footer_status("Listo")

    def _set_footer_status(self, state: str) -> None:
        project = self.config_data.get("proyecto", {})
        project_name = str(project.get("nombre", "") or "-")
        backup_state = "Backup OK"
        if state == "Error":
            label = "Error"
        elif state == "Procesando...":
            label = "Procesando..."
        elif state == "Requiere revision":
            label = "Requiere revision"
        else:
            label = "Listo"
        if hasattr(self, "footer_var"):
            self.footer_var.set(f"{label} | {TRACKING_FILE.name} | Proyecto: {project_name} | {backup_state}")

    def open_logs_folder(self) -> None:
        ensure_directories()
        os.startfile(LOGS_DIR)
        self._add_activity("Carpeta de logs abierta.")

    def open_whatsapp_folder(self) -> None:
        ensure_directories()
        os.startfile(WHATSAPP_DIR)
        self._add_activity("Carpeta de documentos WhatsApp abierta.")

    def open_config_file(self) -> None:
        config_path = BASE_DIR / "config.json"
        if not config_path.exists():
            config_path = BASE_DIR / "config.json.example"
        os.startfile(config_path)
        self._add_activity(f"Archivo de configuracion abierto: {config_path.name}.")

    def validate_config(self) -> None:
        self.config_data = self._load_config()
        project = self.config_data.get("proyecto", {})
        project_name = project.get("nombre", "Sin proyecto configurado")
        messagebox.showinfo("Configuracion", f"Configuracion cargada correctamente.\nProyecto: {project_name}")
        self._add_activity("Configuracion validada correctamente.")
        self.refresh_status()


def main() -> None:
    app = NotificationAgentApp()
    app.mainloop()


if __name__ == "__main__":
    main()
