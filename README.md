# CT_automatic — Corte automático de Oportunidades MDY → WhatsApp

Ejecutable portable para Windows (`CorteOportunidades.exe`) que toma el correo más reciente
"OPORTUNIDADES DE MIGRACION - FULL CLARO / PREMIUM - MDY - AAAAMMDD Corte HH" (desde Thunderbird o IMAP),
calcula los indicadores del dashboard y envía el corte (texto + 2 imágenes) por la WhatsApp Business Cloud API.

La guía completa del proyecto está en [`CLAUDE.md`](CLAUDE.md). La especificación original con el código de
referencia está en [`CORTE_OPORTUNIDADES.md`](CORTE_OPORTUNIDADES.md). Para el usuario final: [`LEEME.txt`](LEEME.txt).

## Descargar el ejecutable

Cada push compila el `.exe` en GitHub Actions: **Actions → Build portable Windows → Artifacts**
(`CorteOportunidades-Windows`). Con una etiqueta `vX.Y.Z` se publica además en **Releases**.

## Configuración

1. Copia `config.ejemplo.yaml` como `config.yaml` (el `.exe` lo crea solo la primera vez).
2. **Thunderbird** (`correo.origen: thunderbird`): con `thunderbird_carpeta: auto` el programa busca las
   bandejas en los perfiles de `%APPDATA%\Thunderbird` (profiles.ini, ImapMail, Mail y los "Directorio local"
   de prefs.js); si hay varias, pregunta cuál y la guarda en `config.yaml`. A mano: la ruta del *archivo* de la
   carpeta, sin extensión. Se ve en Thunderbird → Configuración de cuentas → Configuración del servidor →
   "Directorio local"; agrega `/INBOX` al final y usa `/` en lugar de `\`.
3. **IMAP** (`correo.origen: imap`): completa `servidor_imap`, `puerto`, `usuario` y `carpeta`.
4. Copia el dashboard (hoja `CRUCE`) a `personal/` o ajusta `excel.personal_archivo`.
5. Completa `whatsapp.phone_number_id`, `whatsapp.destinatarios` y `whatsapp.numero_prueba`
   (con `confirmar: true` cada corte llega primero solo a ese número y se envía al confirmar).

### WhatsApp

- **`metodo: web`** (por defecto): tu propio WhatsApp por WhatsApp Web automatizado en Microsoft Edge.
  En la interfaz, *Configuración → Vincular WhatsApp* y escanea el QR una vez. Destinatarios: números o
  nombres exactos de chats/grupos. No necesita token.
- Cada destinatario recibe **todas las campañas** o **solo una** (`{destino: ..., campana: Clientes Premium}`
  en `config.yaml`, o el desplegable *Campaña* en la interfaz).
- **`metodo: api`**: WhatsApp Business Cloud API (necesita `phone_number_id` y `WHATSAPP_TOKEN`).

### Tipos de corte y programación

- **Acumulado del mes** (`--tipo acumulado`) o **avance del día** (`--tipo dia`: solo hoy, vs. ayer a la misma hora).
- Con `programacion.activa: true` la tarea programada elige sola: acumulado desde `acumulado` (una vez por día)
  y avance del día entre `dia_desde` y `dia_hasta`; fuera de horario no envía.

### Credenciales (nunca en `config.yaml`)

En `credenciales.env` junto al `.exe` (formato `CLAVE=valor`) o como variables de entorno:

| Variable          | Uso                                            |
|-------------------|------------------------------------------------|
| `WHATSAPP_TOKEN`  | token de acceso de la WhatsApp Cloud API       |
| `CORREO_PASSWORD` | contraseña del correo (solo con `origen: imap`) |

## Uso

```bash
pip install -r requirements.txt
python reporte.py                         # abre la interfaz en el navegador (= doble clic en el .exe)
python prueba_simulada.py                 # prueba con datos inventados; debe terminar en "OK —"
python reporte.py --prueba                # busca el correo real, no envía
python reporte.py --consola               # sin interfaz; con confirmar: true → prueba a numero_prueba
python reporte.py --confirmar             # envía a los destinatarios el corte probado
python reporte.py --descartar             # no lo envía
python reporte.py --programar 30          # tarea de Windows cada 30 min (sin administrador)
```

En Linux/Mac, en lugar de `--programar`, usa cron, por ejemplo:

```cron
*/30 * * * * cd /ruta/CT_automatic && python3 reporte.py --sin-pausa
```

## Compilar a mano (Windows)

```bash
pip install -r requirements.txt pyinstaller
python build_exe.py                       # → dist/CorteOportunidades/ y dist/CorteOportunidades-windows-x64.zip
```
