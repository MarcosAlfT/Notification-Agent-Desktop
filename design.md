# Design - Agente de Notificaciones

Version base: specification `notificaciones_p_v1.4.md`

Application type: Windows desktop application.

Primary user: non-technical real estate follow-up user.

Primary data store: `data/clientes_tracking.xlsx`.

## 1. Purpose

The application manages notification campaigns for real estate leads.

It centralizes:

- Customer records.
- Project records.
- Email sends.
- Email button responses.
- Manual follow-up status.
- WhatsApp message document generation.
- Google Contacts creation.
- Logs and reports.

The app must reduce manual file handling. The user imports Excel files, but does not manage those files as databases.

## 2. Product Goal

Build a Windows desktop application for managing real estate notification campaigns.

The app must help the user manage:

- Imported leads from Excel.
- Real estate projects.
- Email campaigns.
- Customer responses from email buttons.
- Manual follow-up done in an external company system.
- A generated document with WhatsApp messages.
- Google Contacts creation.
- Logs, reports, and basic audit history.

The app is designed for a non-technical user. Flows must be simple, explicit, and safe.

## 3. Core Principle

The official source of truth is:

`data/clientes_tracking.xlsx`

All imported Excel files are temporary inputs.

The app must copy imported files to the import folder, read them, validate them, then write clean records to the official workbook.

## 4. Runtime Folder Model

The application lives inside:

`Notification-Agent-Desktop`

All runtime paths are relative to the application base folder.

Expected folder structure:

```text
Notification-Agent-Desktop/
|-- config.json
|-- config.json.example
|-- .env
|-- .env.example
|-- credentials.json
|-- google_token.json
|-- requirements.txt
|-- build_exe.bat
|-- README.md
|-- agents.md
|-- design.md
|-- src/
|   |-- agent.py
|   |-- email_sender.py
|   |-- excel_manager.py
|   |-- contacts_manager.py
|   |-- whatsapp_generator.py
|   |-- utils.py
|   |-- config_manager.py
|   `-- google_apps_script.gs
|-- assets/
|-- data/
|-- importaciones/
|-- backups/
|-- logs/
|-- respuestas/
|-- whatsapp_generado/
`-- html_generado/
```

## 5. Technology

Language:

- Python 3.11+

Desktop UI:

- Tkinter

Packaging:

- PyInstaller

Main libraries:

- `pandas`
- `openpyxl`
- `python-dotenv`
- `google-auth`
- `google-auth-oauthlib`
- `google-auth-httplib2`
- `google-api-python-client`
- `python-docx`
- `Pillow`

External APIs:

- Gmail API for sending emails.
- Google People API for contacts.
- Google Apps Script for receiving and exporting button responses.

## 6. Application Modules

### `src/agent.py`

Presentation layer.

Responsibilities:

- Tkinter window.
- Main workflow buttons.
- User confirmations.
- User-facing summaries.
- Calls domain modules.

### `src/excel_manager.py`

Official tracking workbook layer.

Responsibilities:

- Create `clientes_tracking.xlsx`.
- Ensure official sheets exist.
- Ensure headers match the design.
- Sync response catalog.
- Read and append rows.
- Create backups before structural repair.
- Update manual fields such as `Gestionada`.

### `src/config_manager.py`

Configuration loader.

Responsibilities:

- Load `config.json`.
- Fall back to `config.json.example` for development/defaults.
- Expose config helpers.

### `src/utils.py`

Shared utilities.

Responsibilities:

- Application base path.
- Runtime directories.
- Timestamps.
- ID generation.
- Email normalization/validation.
- Phone normalization.
- Text normalization.
- File backup helper.

### `src/email_sender.py`

Email sending flow.

Responsibilities:

- Validate email recipients.
- Enforce duplicate-send rule.
- Generate HTML email content.
- Use Gmail API.
- Register send result in `CampañasEnvio`.
- Write logs for sent, omitted, and errors.

### `src/whatsapp_generator.py`

WhatsApp document flow.

Responsibilities:

- Filter customers with valid phone.
- Generate Word document.
- Register generation in `WhatsAppGeneraciones`.
- Register included customers in `WhatsAppDetalle`.
- Leave manual send confirmation as `No`.

### `src/contacts_manager.py`

Google Contacts flow.

Responsibilities:

- Authenticate with Google People API.
- Ensure the configured contact group exists.
- Create or update contacts.
- Assign contacts to the configured group.
- Log results.

## 7. Workbook Design

Official workbook:

`data/clientes_tracking.xlsx`

Required sheets:

1. `Clientes`
2. `Proyectos`
3. `CampañasEnvio`
4. `Respuestas`
5. `SeguimientoManual`
6. `WhatsAppGeneraciones`
7. `WhatsAppDetalle`
8. `Catalogos`
9. `Importaciones`
10. `DuplicadosRevision`

Do not rename sheets.

Do not rename columns unless the specification changes.

Before changing an existing workbook, create a backup in `backups`.

### Clientes

One row per real customer.

Columns:

- `ClienteId`
- `Cliente`
- `Email`
- `Telefono`
- `Origen`
- `Propietario`
- `FechaCreacionOriginal`
- `FechaImportacion`
- `EstadoGeneral`
- `ComentarioGeneral`

Rules:

- `ClienteId` format: `CLI-000001`.
- `Email` must be normalized lowercase.
- `Telefono` must be normalized using default country code.
- `Cliente` must not contain prefixes before `/`.

### Proyectos

One row per real estate project.

Columns:

- `ProyectoId`
- `NombreProyecto`
- `NombreNormalizado`
- `Ubicacion`
- `Estado`
- `FechaCreacion`
- `Comentario`

Rules:

- `ProyectoId` format: `PROY-000001`.
- `NombreNormalizado` is used for similarity checks.
- Similar project names require user confirmation.

### CampañasEnvio

One row per email send or prepared message.

Columns:

- `EnvioId`
- `ClienteId`
- `ProyectoId`
- `Email`
- `Proyecto`
- `TipoMensaje`
- `Canal`
- `FechaEnvio`
- `Enviado`
- `EstadoEnvio`
- `DetalleEstado`

Duplicate-send key:

`Email + ProyectoId + TipoMensaje + Canal`

If an already sent row exists with this key, skip and log the duplicate.

Different `TipoMensaje` values are allowed for the same customer and project.

### Respuestas

One row per customer response from email buttons.

Columns:

- `RespuestaId`
- `EnvioId`
- `ClienteId`
- `ProyectoId`
- `Email`
- `Proyecto`
- `TipoRespuesta`
- `FechaRespuesta`
- `AccionSugerida`
- `Prioridad`
- `Gestionada`
- `FechaGestionada`
- `ComentarioGestion`

Rules:

- `Gestionada` defaults to `No`.
- The app must not automatically mark responses as managed.
- When the user sets `Gestionada = Sí`, set `FechaGestionada` automatically.

### SeguimientoManual

Manual follow-up actions.

Columns:

- `SeguimientoId`
- `ClienteId`
- `ProyectoId`
- `Accion`
- `Canal`
- `Prioridad`
- `Estado`
- `FechaCreacion`
- `FechaGestion`
- `Comentario`

### WhatsAppGeneraciones

One row per generated WhatsApp Word document.

Columns:

- `WhatsAppGeneracionId`
- `ProyectoId`
- `Proyecto`
- `TipoMensaje`
- `FechaGeneracion`
- `DocumentoGenerado`
- `TotalClientesIncluidos`
- `GeneradoPor`
- `Comentario`

Rules:

- Generating documents can be repeated.
- Do not block generation because a previous document exists.

### WhatsAppDetalle

One row per customer included in a generated WhatsApp document.

Columns:

- `WhatsAppGeneracionId`
- `ClienteId`
- `NombreCliente`
- `Telefono`
- `ProyectoId`
- `Proyecto`
- `MensajeGenerado`
- `WhatsAppEnviadoManual`
- `FechaEnvioManual`
- `ComentarioWhatsApp`

Rules:

- `WhatsAppEnviadoManual` defaults to `No`.
- Manual WhatsApp sending must be confirmed by the user.

### Catalogos

Controlled customer response catalog.

Columns:

- `CodigoRespuesta`
- `DescripcionVisible`
- `AccionSugerida`
- `Prioridad`

Initial catalog:

| CodigoRespuesta      | DescripcionVisible                                 | AccionSugerida                  | Prioridad |
| -------------------- | -------------------------------------------------- | ------------------------------- | --------- |
| `mas_info`           | Quiero mas informacion                             | Enviar email de mas informacion | Media     |
| `contactarme`        | Quiero que una persona me contacte                 | Crear seguimiento manual        | Alta      |
| `no_interesa`        | No estoy interesado ahora                          | No contactar por ahora          | Baja      |
| `desea_calificacion` | Quiero que me realicen una calificacion de credito | Contactar urgente               | Urgente   |

### Importaciones

One row per imported Excel file.

Columns:

- `ImportacionId`
- `ArchivoOrigen`
- `FechaImportacion`
- `TotalFilas`
- `ClientesNuevos`
- `ClientesExistentes`
- `DuplicadosRevision`
- `ImportadoPor`
- `Comentario`

### DuplicadosRevision

Possible duplicates requiring user decision.

Columns:

- `RevisionId`
- `TipoRevision`
- `ValorImportado`
- `ValorExistente`
- `ClienteIdExistente`
- `ProyectoIdExistente`
- `DecisionUsuario`
- `FechaDecision`
- `Comentario`

## 8. Business Rules

### Imported Excel Files

Imported Excel files are input only.

The expected import column for the customer's name is:

`Cliente`

It must contain only the customer's name.

Correct:

`Veronica Cuastumal`

Incorrect:

`INMOBILIARIO / Veronica Cuastumal`

If `Cliente` contains non-alphabetic characters, show a warning. The app may offer to clean the value, but the official expected format is the clean customer name.

### Customer Deduplication

Exact duplicate:

- Same normalized email means same customer.

Probable duplicate:

- Similar name.
- Similar or same normalized phone.
- Missing email but matching phone.

Probable duplicates must be sent to user review. Do not silently merge uncertain records.

### Project Deduplication

Project names must be normalized for similarity checks.

If a new project looks similar to an existing project, ask the user whether to:

- Use existing project.
- Create new project.
- Edit name.

### Email Duplicate Rule

Before sending an email, validate this combination:

`Email + ProyectoId + TipoMensaje + Canal`

If a successful sent row already exists for that exact combination, skip the send and log it as duplicate.

Different `TipoMensaje` values are allowed for the same customer and project.

### Responses

Responses must use controlled catalog values from `Catalogos`.

When syncing responses:

- Insert new response rows.
- Fill `AccionSugerida` and `Prioridad` from catalog.
- Set `Gestionada` to `No`.

Never mark a response as managed automatically.

Only the user can mark:

`Gestionada = Sí`

When this happens, the app must set:

`FechaGestionada = current date/time`

### WhatsApp

WhatsApp is manual.

Generating a Word document does not mean the customer was contacted.

Do not block WhatsApp document generation just because a previous document exists.

Each generated document must be registered in:

- `WhatsAppGeneraciones`
- `WhatsAppDetalle`

Manual confirmation is stored with:

- `WhatsAppEnviadoManual`
- `FechaEnvioManual`
- `ComentarioWhatsApp`

### Google Contacts

Contacts must use the customer's name and normalized phone number.

The default country code comes from:

`config.json -> googleContacts.codigoPaisPorDefecto`

Contacts must be assigned to the group configured by:

`config.json -> googleContacts.grupoNombre`

Default group name:

`MutualistaP`

## 9. Import Excel Design

Expected import columns:

- `Cliente` required.
- `Correo electrónico` recommended.
- `Telefono` recommended.
- `Origen` optional.
- `Propietario` optional.
- `Creado en` optional.
- `Detalles de cierre` optional.

Validation:

- Required columns must exist.
- `Cliente` must not contain `/`.
- Row count should respect `config.json -> validacion.maxFilasExcel`.
- Email and phone should be normalized before comparison.

Import flow:

1. User selects Excel file.
2. App copies file to `importaciones/archivos_excel_importados`.
3. App reads expected columns.
4. App validates basic format.
5. App normalizes email, phone, and name.
6. App detects exact existing customers by email.
7. If email is missing, app checks phone.
8. App detects probable duplicates by similarity.
9. User reviews uncertain duplicates.
10. App inserts new customers.
11. App links existing customers.
12. App writes summary to `Importaciones`.
13. App creates backup and logs.

## 10. Email Design

Email flow:

1. User selects project and message type.
2. User confirms mass send.
3. App validates customers with valid email.
4. App checks duplicate key.
5. Duplicate sends are skipped and logged.
6. Non-duplicates get a new `EnvioId`.
7. App generates personalized HTML.
8. App sends through Gmail API.
9. App writes result to `CampañasEnvio`.
10. App writes logs and summary.

Supported initial message types:

- `informacion_inicial`
- `mas_info`

The app may support more message types later.

## 11. Response Sync Design

Responses arrive through Google Apps Script.

Sync flow:

1. User clicks `Sincronizar respuestas`.
2. App downloads CSV from configured Apps Script URL.
3. CSV includes `EnvioId`, `ClienteId`, `Email`, `TipoRespuesta`, and timestamp.
4. App finds the send in `CampañasEnvio`.
5. App finds response metadata in `Catalogos`.
6. App inserts row in `Respuestas`.
7. App sets `Gestionada = No`.
8. App displays summary to the user.

Expected summary should group responses by priority/action.

## 12. Manual Management Design

Pending response view filters:

`Gestionada = No`

Visible columns:

- `Cliente`
- `Email`
- `Telefono`
- `Proyecto`
- `Respuesta`
- `AccionSugerida`
- `Prioridad`
- `FechaRespuesta`
- `Gestionada`
- `ComentarioGestion`

Manual management flow:

1. User reviews pending response.
2. User completes action in the external company system.
3. User marks response as managed.
4. App sets `FechaGestionada`.
5. User may add `ComentarioGestion`.

## 13. WhatsApp Design

WhatsApp flow:

1. User selects project and message type.
2. User clicks `Generar WhatsApp`.
3. App filters customers with valid phone.
4. App generates a Word document.
5. App registers the document in `WhatsAppGeneraciones`.
6. App registers included customers in `WhatsAppDetalle`.
7. App opens the document for the user.

Important rule:

Generating a Word document does not mean a WhatsApp was sent.

Manual send confirmation is handled later with:

- `WhatsAppEnviadoManual = Sí`
- `FechaEnvioManual`
- `ComentarioWhatsApp`

## 14. Google Contacts Design

Contact creation flow:

1. User clicks `Crear contactos`.
2. App authorizes access with OAuth2.
3. App verifies group from config exists.
4. If the group does not exist, app creates it.
5. For each customer with valid phone:
   - Normalize phone.
   - Create or update contact.
   - Assign contact to configured group.
6. App writes result log.

Default group:

`MutualistaP`

## 15. Configuration Design

Primary config file:

`config.json`

Example file:

`config.json.example`

Main config sections:

- `proyecto`
- `propietario`
- `email`
- `whatsappManual`
- `googleContacts`
- `opcionesRespuesta`
- `googleAppsScript`
- `validacion`
- `envio`

Sensitive or user-specific values should stay in `config.json` or `.env`, not in source code.

## 16. Logs and Reports

Logs are stored in:

`logs`

Recommended files:

- `ejecucion_YYYY-MM-DD_HHMM.csv`
- `omitidos_YYYY-MM-DD_HHMM.csv`
- `errores_YYYY-MM-DD_HHMM.csv`
- `duplicados_revision_YYYY-MM-DD_HHMM.csv`
- `contactos_google_YYYY-MM-DD_HHMM.csv`
- `whatsapp_generados_YYYY-MM-DD_HHMM.csv`
- `resumen_YYYY-MM-DD_HHMM.txt`

Reports should be written in plain Spanish and understandable by the user.

## 17. Security Design

Do not commit or distribute:

- `.env`
- `config.json`
- `credentials.json`
- `google_token.json`
- `google_token_contacts.json`
- `data/clientes_tracking.xlsx`
- `importaciones/`
- `backups/`
- `logs/`

Before modifying `clientes_tracking.xlsx`, create a backup.

Validate emails before sending.

Require user confirmation before mass sending.

Register errors and skipped rows.

## 18. UI Rules

The user flow should stay close to the approved process:

1. Importar clientes desde Excel
2. Revisar duplicados pendientes
3. Seleccionar o confirmar proyecto
4. Enviar correos pendientes
5. Sincronizar respuestas
6. Ver respuestas pendientes de gestion
7. Generar documento WhatsApp
8. Marcar WhatsApp enviados manualmente
9. Crear contactos Google
10. Ver reportes

For risky actions, require confirmation:

- Mass email sending.
- Creating or updating Google contacts.
- Resolving duplicates.
- Changing manual status fields.

Keep screen text in Spanish for end users.

## 19. Side Menu UI Design

The desktop application uses a left side menu as its primary navigation.

The screen is divided into four stable areas:

1. Application header.
2. Left side menu.
3. Main module workspace.
4. Bottom status bar.

The side menu must stay visible while the user works.

Do not use top tabs for the same modules listed in the side menu. The navigation rule is:

`Side menu -> selected module -> central workspace changes`

### Menu Options

The side menu contains these modules:

| Module          | Visible name  | Purpose                                                                   |
| --------------- | ------------- | ------------------------------------------------------------------------- |
| `archivo`       | Archivo       | Load, validate, and import client Excel files.                            |
| `correos`       | Correos       | Send pending emails and enforce duplicate-send validation.                |
| `contactos`     | Contactos     | Create or update Google Contacts and assign them to the configured group. |
| `whatsapp`      | WhatsApp      | Generate Word documents for manual WhatsApp sending.                      |
| `respuestas`    | Respuestas    | Sync and classify responses from Google Apps Script or CSV.               |
| `gestion`       | Gestion       | Review pending responses and record manual follow-up.                     |
| `reportes`      | Reportes      | Open execution logs and review reports.                                   |
| `configuracion` | Configuracion | Review and validate project configuration.                                |

### Layout Rules

The side menu should use a fixed width around 180px to 220px.

It must include:

- A short `MENU` title.
- Vertical module buttons.
- One active module at a time.
- A visual separator before `Configuracion`.
- A clear active state using a different background, font weight, or accent.

The main workspace changes according to the active module. Each module screen should include:

1. Module title.
2. Short module description.
3. Status or project summary card.
4. Main actions card.
5. Recent activity card when useful.

### Module Actions

Initial module actions:

| Module        | Primary actions                                                                |
| ------------- | ------------------------------------------------------------------------------ |
| Archivo       | Crear / verificar tracking; Seleccionar Excel de clientes; Actualizar resumen. |
| Correos       | Enviar correos pendientes.                                                     |
| Contactos     | Crear contactos en Google.                                                     |
| WhatsApp      | Generar documento Word; Abrir carpeta de documentos.                           |
| Respuestas    | Sincronizar respuestas; Actualizar resumen.                                    |
| Gestion       | Marcar como gestionada; Guardar comentario; Actualizar resumen.                |
| Reportes      | Abrir carpeta de logs; Actualizar resumen.                                     |
| Configuracion | Validar configuracion; Abrir config.json.                                      |

If a module action is not implemented yet, the UI may show it disabled instead of wiring a placeholder action.

### Bottom Status Bar

The bottom status bar must always be visible.

It should show a compact application state:

`Listo | clientes_tracking.xlsx | Proyecto: <nombre> | Backup OK`

Supported states:

| State   | Text              |
| ------- | ----------------- |
| Ready   | Listo             |
| Running | Procesando...     |
| Error   | Error             |
| Warning | Requiere revision |

### Recent Activity

Recent activity belongs in the main workspace, not in the side menu.

It can start as session-only UI activity, then later read from the logs folder when report screens are expanded.

## 20. Current Implementation Status

Implemented:

- `Notification-Agent-Desktop` folder model.
- Relative runtime paths.
- Initial Tkinter shell.
- Workbook creation and verification.
- Official workbook sheets.
- Response catalog sync.
- Client import from Excel.
- Duplicate detection for imported clients.
- Email precheck and Gmail API sending.
- Response sync from Apps Script or local CSV.
- WhatsApp document generation from the GUI.
- Google Contacts creation/update flow.
- Left side menu navigation shell.
- Module workspace with status, actions, and recent activity cards.
- Always-visible bottom status bar.

Not yet implemented:

- Duplicate review UI.
- Project selection/creation UI.
- Pending response management UI.
- Manual WhatsApp sent UI.
- Full report screens.
- PyInstaller packaging verification.

## 21. Implementation Priorities

Next recommended milestone:

1. Add project management.
2. Add duplicate customer review.
3. Add duplicate project review.

Second milestone:

1. Add pending response management UI.
2. Add manual WhatsApp sent confirmation UI.
3. Add report screens.
4. Verify PyInstaller packaging.
