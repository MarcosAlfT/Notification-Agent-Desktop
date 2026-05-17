# Agente de Notificaciones

Esta aplicacion ayuda a organizar clientes, proyectos inmobiliarios, correos enviados, respuestas recibidas, mensajes de WhatsApp manuales y contactos de Google.

Esta version vive completa dentro de la carpeta `DesktopVersion`. Cada usuario puede tener su propia copia de esa carpeta, con su propia configuracion y su propio archivo de seguimiento.

Todas las rutas de la aplicacion son relativas a `DesktopVersion`. No importa desde que carpeta se abra PowerShell o donde este guardado el proyecto completo: la aplicacion siempre buscara `data`, `logs`, `backups`, `config.json` y los demas archivos dentro de la misma carpeta `DesktopVersion`.

La idea principal es simple:

`data/clientes_tracking.xlsx` es el archivo oficial de seguimiento.

Los archivos Excel que se importan solo sirven como entrada. Despues de importar, el seguimiento real queda dentro de `clientes_tracking.xlsx`.

## Estado actual

Esta version permite:

- Crear la estructura de carpetas del sistema.
- Crear o verificar el archivo oficial `data/clientes_tracking.xlsx`.
- Crear las hojas oficiales del seguimiento.
- Cargar el catalogo inicial de respuestas.
- Abrir una ventana inicial de escritorio.
- Importar clientes desde Excel.
- Enviar correos con Gmail API.
- Sincronizar respuestas desde Google Apps Script o desde un CSV local.
- Generar documentos de WhatsApp desde la pantalla.
- Crear o actualizar contactos en Google Contacts.

## Requisitos antes de empezar

Necesita una computadora con Windows.

Tambien necesita instalar Python. Use Python 3.11 o Python 3.12. No use Python 3.14 para esta aplicacion, porque algunas librerias del proyecto todavia no tienen instalacion sencilla para esa version.

Puede descargar Python desde:

https://www.python.org/downloads/

Durante la instalacion de Python, marque la opcion:

`Add python.exe to PATH`

Esto permite abrir la aplicacion desde la consola de Windows.

## Como abrir una consola en la carpeta del proyecto

1. Abra la carpeta:

   la carpeta `DesktopVersion`

2. Haga clic en la barra de direccion de la carpeta.

3. Escriba:

   `powershell`

4. Presione Enter.

Se abrira una ventana azul o negra de PowerShell ubicada directamente en la carpeta `DesktopVersion`.

## Primera instalacion

En la ventana de PowerShell, escriba estos comandos uno por uno.

Crear un ambiente de trabajo local:

```powershell
py -3.12 -m venv .venv
```

Si tiene Python 3.11, use este comando:

```powershell
py -3.11 -m venv .venv
```

Activar el ambiente:

```powershell
.\.venv\Scripts\Activate.ps1
```

Instalar las librerias necesarias:

```powershell
python -m pip install -r requirements.txt
```

Si PowerShell muestra un error de permisos al activar el ambiente, ejecute este comando y luego intente activar otra vez:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

## Preparar la configuracion

La aplicacion usa un archivo llamado `config.json` dentro de `DesktopVersion`.

Por seguridad, el proyecto trae un ejemplo llamado:

`config.json.example`

Para crear su configuracion:

1. Copie el archivo `config.json.example`.
2. Pegue la copia en la misma carpeta.
3. Cambie el nombre de la copia a:

   `config.json`

4. Abra `config.json` con Bloc de notas.
5. Revise y ajuste los datos del proyecto, la asesora, correo, telefono y opciones de respuesta.

Importante: no suba ni comparta `config.json` si contiene datos reales.

## Preparar Google para correos y contactos

Para enviar correos y crear contactos, la aplicacion necesita un archivo de credenciales de Google llamado:

`credentials.json`

Ese archivo debe estar dentro de `DesktopVersion`.

La primera vez que use correos o contactos, Google abrira una ventana del navegador para autorizar acceso. Despues de autorizar, la aplicacion creara estos archivos:

- `google_token.json` para Gmail.
- `google_token_contacts.json` para Google Contacts.

No comparta esos archivos.

Si solo quiere importar clientes o generar WhatsApp, no necesita configurar Google todavia.

## Abrir la aplicacion

Cada vez que quiera usar la aplicacion:

1. Abra PowerShell en la carpeta del proyecto.
2. Active el ambiente:

```powershell
.\.venv\Scripts\Activate.ps1
```

3. Abra la aplicacion:

```powershell
python src\agent.py
```

Se abrira una ventana llamada:

`Agente de Notificaciones`

## Primer uso dentro de la ventana

Cuando la ventana abra, presione:

`Crear / verificar tracking`

Esto crea o revisa el archivo:

`data\clientes_tracking.xlsx`

Ese archivo tendra estas hojas:

- `Clientes`
- `Proyectos`
- `CampañasEnvio`
- `Respuestas`
- `SeguimientoManual`
- `WhatsAppGeneraciones`
- `WhatsAppDetalle`
- `Catalogos`
- `Importaciones`
- `DuplicadosRevision`

Despues presione:

`Actualizar resumen`

La pantalla mostrara cuantos registros hay en las hojas principales.

## Usar las funciones principales

`Importar clientes`

Seleccione un archivo Excel con la columna `Cliente`. La aplicacion copiara ese archivo a `importaciones`, insertara clientes nuevos en `data\clientes_tracking.xlsx`, omitira existentes y enviara posibles duplicados a revision.

`Enviar correos`

La aplicacion toma el proyecto configurado en `config.json`, pregunta el tipo de mensaje y muestra un resumen antes de enviar. Si ya existe un envio con la misma combinacion `Email + ProyectoId + TipoMensaje + Canal`, ese correo se omite.

`Sincronizar respuestas`

Puede descargar respuestas desde la URL de Google Apps Script configurada en `config.json`, o escoger un CSV local. Las respuestas nuevas quedan con `Gestionada = No`.

`Generar WhatsApp`

Genera un documento Word en `whatsapp_generado`. Esto no marca los mensajes como enviados; el envio por WhatsApp sigue siendo manual.

`Crear contactos Google`

Crea o actualiza contactos con telefono valido y los agrega al grupo configurado, por defecto `MutualistaP`.

## Que significa cada carpeta

`data`

Guarda el archivo oficial `clientes_tracking.xlsx`.

`importaciones`

Guardara copias de los Excel que se importen.

`backups`

Guardara respaldos automaticos antes de cambios importantes.

`logs`

Guardara reportes de ejecucion, errores, omitidos y resumenes.

`respuestas`

Guardara archivos CSV descargados desde Google Apps Script.

`whatsapp_generado`

Guardara documentos Word con mensajes de WhatsApp.

`html_generado`

Guardara vistas previas de correos en HTML.

`assets`

Guardara imagenes como logo y fotos de proyectos.

## Archivo oficial de seguimiento

El archivo mas importante es:

`data\clientes_tracking.xlsx`

No lo borre.

No lo reemplace por un Excel importado.

Si necesita revisar informacion, puede abrirlo en Excel, pero evite cambiar nombres de hojas o columnas.

## Como debe verse el Excel de clientes para importar

Columnas recomendadas:

- `Cliente`
- `Correo electrónico`
- `Telefono`
- `Origen`
- `Propietario`
- `Creado en`
- `Detalles de cierre`

## Reglas importantes

La aplicacion no debe enviar dos veces el mismo correo si ya existe esta combinacion:

`Email + ProyectoId + TipoMensaje + Canal`

La generacion de un documento de WhatsApp no significa que el mensaje ya fue enviado. El envio por WhatsApp se marca manualmente despues.

Las respuestas de clientes no se marcan automaticamente como gestionadas. La usuaria debe revisar el caso en el sistema externo de la empresa y marcarlo manualmente.

## Archivos que no se deben compartir

No comparta estos archivos si contienen informacion real:

- `.env`
- `config.json`
- `credentials.json`
- `google_token.json`
- `google_token_contacts.json`
- `data\clientes_tracking.xlsx`
- Carpeta `importaciones`
- Carpeta `backups`
- Carpeta `logs`

## Problemas comunes

Si aparece un mensaje diciendo que `python` no existe:

- Python no esta instalado, o
- No se marco `Add python.exe to PATH` durante la instalacion.

Si aparece un error con `pandas` o `numpy`:

- Revise que este usando Python 3.11 o 3.12.
- No use Python 3.14 para esta version.

Si la ventana no abre:

- Asegurese de estar en la carpeta correcta.
- Active el ambiente con `.\.venv\Scripts\Activate.ps1`.
- Ejecute otra vez `python src\agent.py`.

## Como cerrar la aplicacion

Cierre la ventana normalmente con la X de Windows.

Si la abrio desde PowerShell, puede cerrar PowerShell despues.

## Siguiente fase de desarrollo

El siguiente bloque de trabajo recomendado es implementar:

1. Importacion real de clientes desde Excel.
2. Validacion de nombres con `/`.
3. Normalizacion de email y telefono.
4. Deteccion de clientes existentes y posibles duplicados.
5. Registro de la importacion en la hoja `Importaciones`.
