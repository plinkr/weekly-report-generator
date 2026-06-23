# Weekly Report Generator - Generador de Reportes Semanal

Este script automatiza por completo la generación y el envío de informes semanales de desarrollo en formato Word (.docx), basándose en el historial de commits convencionales de tus repositorios Git (Es necesario que tus commits usen [Conventional Commits](https://www.conventionalcommits.org/en/v1.0.0/#summary)). Lo puedes usar para quitarte de arriba a administración si quieren reportes.

## Qué hace

1. **Extrae y agrupa los commits:** Utiliza `git-cliff` con la opción `--context` para procesar el JSON de commits convencionales y asociar cada commit a su fecha de autoría real cruzando la información con `git log`. Esto permite agrupar los commits día por día en el informe final.
2. **Detecta subidas a producción:** Identifica los merges realizados desde la rama de desarrollo (por ejemplo, `develop`) hacia la rama de producción (por ejemplo, `main`) dentro del rango de fechas del informe. El script limpia los mensajes de merge y añade los detalles (como el título del merge o la descripción de la pull request) bajo el título de "Subida a Producción" en el día correspondiente.
3. **Crea documento de tipo .docx formateado:** Crea un documento de Word utilizando la fuente Times New Roman y configurando márgenes, tamaños de letra y sangrías específicas para cada sección (título, fechas, días, tareas y descripciones detalladas). A la administración le encantan los .docx formateados, así que les damos el gusto.
4. **Gestiona el estado de forma inteligente:** Guarda el último commit procesado en un archivo local llamado `.weekly_report_state.json`. En las ejecuciones posteriores, si no especificas `--commit-base`, el script arranca de forma automática desde donde se quedó la última vez. Si no hay commits nuevos, finaliza de manera limpia con un código de salida `0` y no envía ningún informe vacío.
5. **Deducción de fechas automática:** Si no configuras `--week-start`, el script intenta determinar el rango de fechas de forma dinámica a partir de los commits nuevos. Si no hay commits que analizar, toma por defecto la semana anterior completa (lunes a domingo).
6. **Envío seguro mediante la API de Gmail:** Envía el informe como archivo adjunto utilizando la API de Gmail con OAuth2. Solo necesitas realizar el flujo de autorización en el navegador una vez. Posteriormente, el script refresca el token de acceso de manera transparente y sin intervención manual.

---

## Instalación y Preparación

### Opción 1: Con uv (Recomendado)
Si utilizas el gestor de paquetes de Python `uv`, puedes sincronizar el entorno virtual de forma directa:

```bash
uv sync
```

A partir de este momento, puedes ejecutar cualquier comando anteponiendo `uv run` (por ejemplo, `uv run python weekly_report.py ...`), o si lo prefieres, activar el entorno virtual que `uv` crea automáticamente:

```bash
source .venv/bin/activate
```

### Opción 2: Con pip
Si prefieres usar pip de forma tradicional, te recomendamos crear y activar un entorno virtual antes de instalar las dependencias:

```bash
python -m venv .venv
source .venv/bin/activate
pip install python-docx google-api-python-client google-auth-httplib2 google-auth-oauthlib
```

> **Importante:** También necesitarás tener instalado el binario de [git-cliff](https://github.com/orhun/git-cliff) en tu sistema para poder extraer el historial de commits.

> **Nota sobre la versión de Python:** El proyecto tiene definido `requires-python = ">=3.13"` en `pyproject.toml`. Definí esa versión porque es la que utilizo en mi ordenador local y tiene soporte oficial hasta octubre de 2029. Pero el script es compatible con versiones anteriores, 3.10 o 3.9.

---

## Configuración de Gmail OAuth2 (Una sola vez)

### 1. Crear el proyecto y descargar credenciales
1. Ve a [Google Cloud Console](https://console.cloud.google.com).
2. Crea un proyecto nuevo o selecciona uno que ya tengas.
3. Activa la API de Gmail: ve a *APIs y servicios* -> *Biblioteca*, busca "Gmail API" y haz clic en *Habilitar*.
4. Configura la pantalla de consentimiento de OAuth (*OAuth consent screen*) indicando que es una aplicación externa (External) y añadiendo tu dirección de correo como usuario de prueba.
5. Crea las credenciales: ve a *APIs y servicios* -> *Credenciales* -> *+ Crear credenciales* -> *ID de cliente de OAuth*.
   * Tipo de aplicación: **Aplicación de escritorio** (Desktop app)
   * Nombre: `weekly-report` (o el que prefieras)
6. Descarga el archivo JSON de credenciales y guárdalo en la raíz de este proyecto con el nombre `credentials.json`.

### 2. Autorización inicial
Ejecuta el script de envío de correo para abrir el navegador y completar la autorización de seguridad.

Si estás usando `uv`:
```bash
uv run python gmail_sender.py --setup
```

Si prefieres activar el entorno virtual previamente:
```bash
source .venv/bin/activate
python gmail_sender.py --setup
```

Una vez que concedas los permisos en el navegador, se creará un archivo llamado `token.json` en la raíz del proyecto. No tendrás que repetir este paso, ya que el token de actualización se usará para renovar el acceso de forma automática en el futuro.

---

## Uso

Para ejecutar los scripts de generación de informes, puedes hacerlo anteponiendo `uv run` o bien activando previamente el entorno virtual con `source .venv/bin/activate`.

### Ejecución desde otro directorio

Si deseas ejecutar el script desde cualquier otra ubicación en tu sistema (sin tener que situarte en el directorio raíz del proyecto), puedes hacerlo de las siguientes maneras:

**Opción A: Usando `uv` con el parámetro `--project`**
```bash
uv run --project ~/git/weekly-report-generator ~/git/weekly-report-generator/weekly_report.py --help
```

**Opción B: Usando el binario de Python del entorno virtual directamente**
```bash
~/git/weekly-report-generator/.venv/bin/python ~/git/weekly-report-generator/weekly_report.py --help
```

### Generación de prueba (Dry Run)
Para generar el archivo `.docx` localmente sin realizar ningún envío por correo y sin guardar el estado actual del commit (ideal para previsualizar y verificar el formato sin alterar el historial de ejecuciones consecutivas):

```bash
uv run python weekly_report.py \
  --repo /ruta/a/tu/repositorio \
  --branch-origen develop \
  --branch-destino main \
  --commit-base abc1234 \
  --week-start 2026-06-15 \
  --output informe_semana.docx \
  --dry-run
```

*(Si no utilizas `uv` y tienes el entorno activo, ejecuta simplemente `python weekly_report.py ...`)*

### Generación y envío real
Una vez configurado y probado, puedes generar el informe y enviarlo por correo utilizando la opción `--send`:

```bash
uv run python weekly_report.py \
  --repo /ruta/a/tu/repositorio \
  --branch-origen develop \
  --branch-destino main \
  --commit-base abc1234 \
  --send
```

> **Nota sobre ejecuciones consecutivas:** A partir de la segunda ejecución, puedes omitir `--commit-base`. El script leerá el último commit guardado en el archivo de estado `.weekly_report_state.json` y continuará de forma automática desde ahí.

### Parámetros completos de `weekly_report.py`

| Parámetro | Valor por defecto | Descripción |
| :--- | :--- | :--- |
| `--repo` | (Requerido) | Ruta absoluta o relativa al repositorio Git que quieres analizar. |
| `--branch-origen` | `develop` | Rama de trabajo de donde se extraerán los commits. |
| `--branch-destino` | `main` | Rama de producción que se usará para buscar los merges de subida. |
| `--commit-base` | `None` | Hash del commit base inicial (obligatorio en la primera ejecución si no hay estado previo). |
| `--cliff-bin` | `None` | Ruta al binario ejecutable de `git-cliff` (por defecto se busca en el PATH). |
| `--week-start` | `None` | Fecha de inicio del informe (YYYY-MM-DD). Si no se indica, se calcula automáticamente. |
| `--locale` | `None` | Configuración regional para los nombres de días y fechas (ej. `es_ES.UTF-8`, `en_US.UTF-8`). |
| `--date-format` | `%d/%m/%Y` | Formato de fecha para el documento (ej. `%d/%m/%Y` genera "20/06/2026"). |
| `--output` | `None` | Nombre o ruta del archivo de salida (por defecto se guarda en `reports/informe_semana_YYYYMMDD.docx`). |
| `--send` | `False` | Genera el informe, envía el correo automáticamente tras la generación del documento y guarda el estado (baseline de commits). Mutuamente excluyente con `--dry-run`. |
| `--dry-run` | `False` | Genera el informe `.docx` localmente para previsualización, pero evita el envío del correo y evita guardar el estado actual del commit (es de solo lectura). Mutuamente excluyente con `--send`. |
| `--to` | `None` | Destinatarios del correo (ej: `aliet.exposito@proton.me`). Soporta varias direcciones separadas por comas, punto y coma o espacios. |
| `--from-email` | `None` | Dirección del remitente (ej: `plinkr.coder@gmail.com`). Debe coincidir con la cuenta del login de Google. |
| `--sender-name` | `None` | Nombre que se mostrará en la bandeja de entrada (si se omite, se deduce del correo). |
| `--credentials` | `credentials.json` | Ruta al archivo JSON con las credenciales de la API de Google Cloud. |
| `--token` | `token.json` | Ruta al archivo JSON donde se almacenará el token de sesión OAuth2. |

---

## Automatización con Cron

Dado que el script guarda su propio estado y determina las fechas por sí mismo, es idóneo para programarse en tareas automatizadas de cron.

Para programar la ejecución todos los lunes en una hora aleatoria entre las 8:30 AM y las 10:00 AM (ideal para que no parezca un envío automatizado rígido):

1. Abre el editor de cron:
   ```bash
   crontab -e
   ```
2. Añade la siguiente línea, la cual se activa los lunes a las 8:30 AM e introduce un retraso aleatorio de hasta 90 minutos (5400 segundos) antes de ejecutar el script:
   ```cron
   30 8 * * 1 cd /ruta/a/weekly-report-generator && sleep $(shuf -i 0-5400 -n 1) && uv run python weekly_report.py --repo /ruta/a/tu/repositorio --send >> /var/log/weekly_report.log 2>&1
   ```

   *Nota:* Si tu shell de cron no tiene disponible el comando `shuf`, puedes usar `$RANDOM` de bash de la siguiente manera:
   ```cron
   30 8 * * 1 cd /ruta/a/weekly-report-generator && sleep $(( RANDOM % 5400 )) && uv run python weekly_report.py --repo /ruta/a/tu/repositorio --send >> /var/log/weekly_report.log 2>&1
   ```

*Nota adicional:* No es necesario pasar `--commit-base` en el cron si ya realizaste una ejecución manual exitosa desde la terminal, ya que el estado almacenado en `.weekly_report_state.json` se encargará de realizar el seguimiento de los commits nuevos de manera transparente.

---

## Licencia

Este proyecto está bajo la licencia MIT. Para más detalles, puedes consultar el archivo [LICENSE.md](LICENSE.md).
