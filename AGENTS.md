# AGENTS.md

## Scope of AGENTS.md

This file contains general instructions for AI-assisted development in this project.
Do not add new business requirements, new features, screen definitions, workflows, or functional specifications to this file.
New features, requirements, UI definitions, workbook structures, and business workflows must be documented in `design.md` or a specific specification document before implementation.

## Application Folder

Application folder: `Notification-Agent-Desktop`

All runtime files must be read from and written inside `Notification-Agent-Desktop`, using paths relative to the application base folder.
Source code lives inside: `Notification-Agent-Desktop\src`

## Main Rule

`data/clientes_tracking.xlsx` is the only official source of truth.
Imported Excel files are temporary input files only. Never treat an imported Excel file as the tracking database.

## Path Rules

All paths must be relative to `Notification-Agent-Desktop`.
Use path constants from `utils.py`:
If the app is packaged as an `.exe`, runtime files must still be next to that executable inside the user's `Notification-Agent-Desktop` folder.

## Module Ownership Rules

Keep each module focused on its responsibility.

### `src\agent.py`

Tkinter desktop UI.

Rules:

- Keep it focused on user workflow, dialogs, and display state.
- Do not put workbook business logic here.
- Call domain modules instead of duplicating logic.

### `src\excel_manager.py`

Official workbook management.

Rules:

- This module owns sheet creation, sheet headers, row reads/writes, catalog sync, backups, and tracking workbook repair.
- Before changing an existing workbook, create a backup.

### `src\config_manager.py`

Configuration loading.

Rules:

- Load `config.json`.
- Fall back to `config.json.example` only for development/defaults.

### `src\utils.py`

Shared helpers.

Rules:

- Keep shared paths, normalization, timestamps, IDs, email/phone helpers, and backup helpers here.
- Do not duplicate path logic in other modules.

### `src\email_sender.py`

Email prechecks and Gmail API sending flow.

Rules:

- Must enforce duplicate-send validation before any real email send.
- Must register send results in the official workbook.
- Must write logs.

### `src\whatsapp_generator.py`

Word document generation and WhatsApp tracking rows.

Rules:

- Generating a Word document does not mean WhatsApp was sent.
- Manual send confirmation must remain a separate action.

### `src\contacts_manager.py`

Google People API integration.

Rules:

- Contacts must use normalized phone numbers.
- Contacts must be assigned to the configured group.

### `src\google_apps_script.gs`

Apps Script endpoint for storing/exporting response clicks.

Rules:

- Keep the response contract compatible with the Python sync process.

## Git Validation Before Commit

Before running `git add`, `git commit`, or `git push`, the agent must show the current Git context and wait for explicit user confirmation.

The agent must display:

- Current branch.
- Remote repository URL.
- Remote name, usually `origin`.
- Git user name.
- Git user email.
- Files that will be staged.
- Proposed commit title.
- Proposed commit body.

The agent must not stage, commit, or push until the user confirms.

### Required Pre-Commit Commands

Use these commands to collect the Git context:

````bash
git branch --show-current
git remote -v
git config user.name
git config user.email
git status --short

## Git Rules

- Do not create commits automatically.
- Only commit when the user explicitly requests it.
- Only push when the user explicitly requests it.

### Branch Rules

- Before starting code changes, check the current branch.
- If the current branch is `main`, create a new branch for the requirement.
- The branch name must be based on the requirement name.
- Use lowercase words separated by hyphens.
- Example: `feature/google-contacts-import`
- If the current branch is not `main`, continue using the existing branch unless the user explicitly asks to create a new one.

### Commit Rules

- Commits must have a specific title and a detailed body.
- The commit title must clearly describe the change.
- The commit body must explain:
  - What changed.
  - Why it changed.
  - Any important files or modules affected.
  - Any verification performed.

### Commit Format

Use this format:

```bash
git commit -m "Specific commit title" -m "Detailed commit body explaining what changed, why it changed, affected files, and verification performed."
````

## Coding Rules

- Do not add new features unless explicitly requested.
- Before changing existing behavior, explain the impact.
- Do not modify generated files unless explicitly instructed.
- Do not rename workbook sheets or columns unless the specification changes.
- Do not silently merge uncertain duplicate customers.
- For risky actions, require confirmation.

Risky actions include:

- Mass email sending.
- Creating or updating Google contacts.
- Resolving duplicates.
- Changing manual status fields.

## Coding Style Rules

- Use clear function names that describe the action being performed.
- Keep functions small and focused on one responsibility, max 200 lines.
- Prefer explicit code over clever or highly abstract code.
- Use constants for sheet names, column names, folder names, and repeated text values.
- Do not duplicate business rules in multiple files.
- Validate inputs before writing to the tracking workbook.
- Return clear success/error results from business modules instead of showing UI dialogs inside them.
- Use Spanish for user-facing text.
- Use English for code names, functions, variables, and internal comments unless the existing code already uses Spanish.
- Add comments only when they explain why something exists, not what obvious code does.

## Architecture Rules

- Follow the architecture defined in `design.md`.
- Do not introduce new modules, layers, external services, or storage mechanisms unless they are first documented in `design.md`.
- Keep UI logic in `agent.py`.
- Keep workbook/data logic in `excel_manager.py`.
- Keep email sending logic in `email_sender.py`.
- Keep WhatsApp document logic in `whatsapp_generator.py`.
- Keep Google Contacts logic in `contacts_manager.py`.
- Keep shared helpers in `utils.py`.
- Do not move business rules into the UI layer.

## Security Rules

Never commit or share real sensitive files:

- `.env`
- `config.json`
- `credentials.json`
- `google_token.json`
- `google_token_contacts.json`
- `data/clientes_tracking.xlsx`
- `importaciones/`
- `backups/`
- `logs/`

Do not store Gmail passwords.
Use OAuth or app-specific credentials as appropriate.

## Logging Rules

Generate logs in `logs`.
Logs should be useful for a non-technical user and for later audit.

Recommended log names:

- `ejecucion_YYYY-MM-DD_HHMM.csv`
- `omitidos_YYYY-MM-DD_HHMM.csv`
- `errores_YYYY-MM-DD_HHMM.csv`
- `duplicados_revision_YYYY-MM-DD_HHMM.csv`
- `contactos_google_YYYY-MM-DD_HHMM.csv`
- `whatsapp_generados_YYYY-MM-DD_HHMM.csv`
- `resumen_YYYY-MM-DD_HHMM.txt`

## Verification Checklist

Before ending a coding task, run at least:

```powershell
python -m compileall src
```

When workbook logic changes, verify:

```powershell
python -c "from config_manager import load_config; from excel_manager import ensure_tracking_workbook; print(ensure_tracking_workbook(load_config()))"
```

When path logic changes, verify from outside `Notification-Agent-Desktop` that `TRACKING_FILE` still points into `Notification-Agent-Desktop\data`.
