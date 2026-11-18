# Corte automático de Oportunidades MDY → WhatsApp (ejecutable portable)

> **Cómo usar este archivo en un repositorio nuevo de GitHub con Claude Code**
>
> 1. Crea el repositorio vacío, clónalo y copia este archivo en la raíz como `CORTE_OPORTUNIDADES.md`.
> 2. Abre Claude Code en esa carpeta y pídele:
>    *"Lee CORTE_OPORTUNIDADES.md. Crea cada archivo del Anexo A con su contenido exacto, crea
>    CLAUDE.md con las secciones 1 a 10 (sin el anexo), ejecuta `pip install -r requirements.txt`
>    y `python prueba_simulada.py` hasta que termine en "OK —", y haz commit y push."*
> 3. Al hacer push, GitHub Actions compila `CorteOportunidades.exe` y deja el `.zip` en
>    **Actions → Build portable Windows → Artifacts**.
>
> Las secciones 1 a 10 son la guía permanente del proyecto (el futuro `CLAUDE.md`).
> El Anexo A es la implementación de referencia, ya validada contra datos reales.

---

Idioma del proyecto: **español**, en código, comentarios, mensajes al usuario y commits.

## 1. Qué hace

Un ejecutable portable para Windows (`CorteOportunidades.exe`) que, en la PC del analista:

1. Busca el correo más reciente con asunto
   `OPORTUNIDADES DE MIGRACION - FULL CLARO / PREMIUM - MDY - AAAAMMDD Corte HH`,
   leyéndolo de **Thunderbird** (buzón local mbox/maildir) o por **IMAP**.
2. Extrae el adjunto `OPORTUNIDADES_FC_PREMIUM_MDY_AAAAMMDD_HH.xlsx`.
3. Reproduce los indicadores del dashboard de Excel del área (`Dashboard_OPORTUNIDADES_FC_PREMIUM_MDY_<MES>.xlsx`).
4. Arma el corte (texto con formato de WhatsApp y 2 imágenes PNG) y lo envía por la
   **WhatsApp Business Cloud API** oficial de Meta.
5. Recuerda qué correos ya envió para no repetir, y acumula un historial para comparar contra el mes anterior.

Se ejecuta con doble clic, por consola o desde una tarea programada de Windows (`--programar 30`).

## 2. Estructura

```
(raíz del repositorio)
├── CLAUDE.md            # esta guía (sin el anexo de código)
├── reporte.py           # CLI y flujo: correo (Thunderbird/IMAP/.eml) → corte → WhatsApp; entrada del .exe
├── oportunidades.py     # lógica de negocio: lectura, cruce con personal, KPIs, rankings, motivos, texto
├── graficos.py          # imágenes PNG (matplotlib, backend Agg)
├── prueba_simulada.py   # prueba de punta a punta con datos INVENTADOS y servicios simulados
├── build_exe.py         # empaqueta con PyInstaller → dist/CorteOportunidades/ + .zip
├── config.ejemplo.yaml  # plantilla de configuración (va dentro del .exe)
├── LEEME.txt            # instrucciones para el usuario final (va en el .zip)
├── README.md            # documentación para quien instala/configura
├── requirements.txt
├── .gitignore
└── .github/workflows/build.yml   # compila y prueba el .exe en windows-latest
```

Responsabilidades: `oportunidades.py` no sabe nada de correo ni de WhatsApp; `graficos.py` solo
recibe un `Corte`; `reporte.py` orquesta. Mantén esa separación.

## 3. Datos de entrada

### Correo
- Remitente: buzón automático del cliente. Llega varias veces al día ("Corte 14" = 14:00).
- Cuerpo HTML con una tabla "avance diario de Oportunidad Cumplida… (últimos 10 días)". **Sirve
  para validar**: los % y los "Cumpl./Tot." por día y campaña deben coincidir con lo que calculamos.
- 1 adjunto `.xlsx` (llega como `application/octet-stream`).

### Adjunto `OPORTUNIDADES_FC_PREMIUM_MDY_AAAAMMDD_HH.xlsx`
- Hojas `BPO`, `RESUMEN` (tablas dinámicas, **no usar**) y **`BASE`** (registros).
- `BASE` trae el **acumulado del mes en curso** hasta la hora del corte. Columnas:
  `asesor` (código, ej. `E30xxxxx`), `dia_registro` (fecha), `nro_interaccion` (ID único),
  `campana_fija`, `cargo` (`Asesor Full Claro Black Mdy` / `Asesor Clientes Premium Mdy`),
  `bpo`, `clase`, `subclase`, `oportunidad` (`OPORTUNIDAD CUMPLIDA` / `OPORTUNIDAD DESPERDICIADA`),
  `customer_id`, `linea`, `fecha_hora`, `customer_movil`.
- `openpyxl` advierte "Unknown extension / Conditional Formatting extension": es normal.

### Planilla de personal (hoja `CRUCE` del dashboard)
- Columnas usadas: `CODIGO` (= `asesor`), `NOMBRE`, `POSICION`
  (`Asesor Full Claro Black MDY`, `Asesor Clientes Premium MDY`, supervisores, etc.).
- Se configura en `excel.personal_archivo` (por defecto `personal/…xlsx`).

## 4. Reglas de negocio (validadas contra el dashboard)

- **Campaña** = la de la `POSICION` en CRUCE (igual que el dashboard con BUSCARV); si el asesor
  no está en CRUCE, se usa `cargo`. Mapeo por subcadena en `excel.campanas`:
  `Full Claro Black: Full Claro`, `Clientes Premium: Premium`. Lo demás es "Otra" y se excluye.
- **% aprovechamiento** = `cumplidas / (cumplidas + desperdiciadas)`.
- **Acumulado del mes**: registros del mes del corte hasta la fecha del corte.
- **Hoy**: `dia_registro` = día del corte y `fecha_hora` < hora del corte.
  **Ayer a la misma hora**: día anterior con `fecha_hora` < hora del corte − 1 día.
- **Hora del corte**: del nombre del adjunto (`_AAAAMMDD_HH`), si no del asunto
  (`AAAAMMDD Corte HH`), si no la última `fecha_hora`.
- **vs. mes anterior**: % del mes anterior completo, tomado de `historial.csv`. El adjunto solo trae
  el mes en curso, por eso existe el historial. Sin datos previos no se muestra.
- **Top cumplidas** por campaña: ordenar por `cumplidas` desc y luego `%` desc.
  **Top desperdicio**: `desperdiciadas` desc y luego `%` asc. Igual que las hojas RANKING del dashboard.
- **Motivos de desperdicio**: conteo de `clase` sobre las desperdiciadas del mes (también `subclase`).
- **Nombres** se muestran con `nombre_legible()` (`APELLIDO,NOMBRE` → `Apellido, Nombre`, en Title Case).
- **No repetir envíos**: el `Message-ID` del correo enviado se guarda en `procesados.json`. Si el
  correo más reciente ya fue enviado, no se hace nada (aunque existan correos más viejos sin enviar).

> Error conocido del dashboard de Excel (no de este programa): las hojas MOTIVOS DESPERDICIO,
> TENDENCIA MENSUAL y "vs. mes anterior" usan rangos `DATA!$x$2:$x$714`, pero DATA ya tiene
> más filas. Por eso esas cifras difieren de las nuestras. La corrección es usar `$4925`.

### Cómo validar un cambio en los cálculos
1. Con el adjunto real: los totales por campaña del día deben coincidir con la tabla del cuerpo
   del correo (`--eml` + comparar `salida/corte.txt`).
2. Con el dashboard: filtrando la hoja DATA a las mismas fechas, los KPIs de la hoja DASHBOARD
   (Total, Cumplidas, Desperdiciadas, %) y el Top 5 deben ser idénticos.

## 5. Comandos

```bash
pip install -r requirements.txt            # pandas, openpyxl, xlrd, matplotlib, requests, PyYAML
python prueba_simulada.py                  # SIEMPRE antes de commitear; debe terminar en "OK —"
python reporte.py --autoprueba             # lo mismo, por el punto de entrada del .exe
python reporte.py --eml correo.eml --prueba
python reporte.py --archivo OPORTUNIDADES_..._14.xlsx --prueba
python reporte.py --prueba                 # busca el correo real (según config.yaml), no envía
pip install pyinstaller && python build_exe.py   # genera dist/CorteOportunidades/ y el .zip
```

Opciones del CLI: `--config`, `--archivo`, `--eml`, `--prueba`, `--reenviar`, `--programar MIN`,
`--desprogramar`, `--autoprueba`, `--sin-pausa`, `--version`.

## 6. Requisitos del ejecutable portable (no romper)

- **Un solo `.exe` (PyInstaller `--onefile --console`)** distribuido en una carpeta/zip con:
  `CorteOportunidades.exe`, `config.yaml`, `config.ejemplo.yaml`, `credenciales.env`,
  `LEEME.txt`, `personal/`. Sin instalador, sin Python, **sin permisos de administrador**.
- **Rutas**: todo lo del usuario se lee y se escribe junto al `.exe` → usar siempre `reporte.BASE`
  (`Path(sys.executable).parent` si `sys.frozen`). Los archivos empaquetados se leen de
  `reporte.RECURSOS` (`sys._MEIPASS`). **Nunca** `Path.cwd()` ni `__file__` para datos del
  usuario: la tarea programada no arranca en la carpeta del programa.
- **Primera ejecución**: si falta `config.yaml`, se crea desde la plantilla y se explica qué hacer.
- **Doble clic**: al terminar espera Enter para que se lea el resultado; `--sin-pausa` lo evita
  (lo usa la tarea programada). Todo lo que se imprime también va a `log.txt`.
- **Errores**: nunca dejar que el `.exe` se cierre con un traceback sin registrarlo;
  `ejecutar()` captura todo, lo escribe en `log.txt` y devuelve código 1.
- **Credenciales**: `credenciales.env` (CLAVE=valor) junto al `.exe` o variables de entorno.
  Nunca dentro de `config.yaml` ni en el código.
- **Tarea programada**: `schtasks /Create /SC MINUTE` para el usuario actual (sin admin).
- **Tamaño**: ~70 MB. Si agregas dependencias, revisa `EXCLUIR` en `build_exe.py`; no metas Qt,
  tkinter ni scipy. El backend de matplotlib debe seguir siendo `Agg`.
- **Compilación**: PyInstaller no compila de forma cruzada. El `.exe` de Windows lo genera
  `.github/workflows/build.yml` (Artifacts; con etiqueta `vX.Y.Z` → Releases).
  El workflow ejecuta la autoprueba del `.exe` con un PATH **sin Python**: si falla, no se publica.
- Al cambiar la versión, actualiza `__version__` en `reporte.py`.

## 7. Privacidad y seguridad (reglas duras)

Los datos tienen nombres de asesores, DNI, IDs y teléfonos de clientes.

- **Nunca** commitear Excel, `.eml`, `config.yaml`, `credenciales.env`, `historial.csv`,
  `procesados.json`, `log.txt`, `salida/` ni `personal/` (ya están en `.gitignore`).
- **Nunca** poner nombres, códigos de asesor, correos, servidores o cifras reales en código,
  comentarios, docstrings, pruebas o commits. En ejemplos usa datos inventados
  (`MARIA,JOSE PEREZGOMEZ`, `E9000`, `mail.tuempresa.com`).
- `historial.csv` guarda solo `COLS_HISTORIAL` (sin `customer_id`, `linea` ni `customer_movil`).
  `prueba_simulada.py` verifica esto.
- Antes de cada commit: `git diff --cached | grep -iE "E30[0-9]{5}|@|claro|mdy.*\.com"` no debe
  mostrar datos reales.

## 8. WhatsApp Cloud API

- `POST https://graph.facebook.com/<version>/<phone_number_id>/messages`, y `/media` para subir PNG.
- **Regla de 24 h**: texto e imágenes libres solo llegan si el destinatario escribió en las
  últimas 24 h. Para iniciar la conversación hay que usar una **plantilla aprobada**
  (`whatsapp.modo: plantilla`, una variable `{{1}}` = `resumen_corto()`, máximo 1024 caracteres).
- Texto ≤ 4096 caracteres. No hay envío a grupos.
- En pruebas, `requests.post` se simula con `unittest.mock`: **nunca** llamar a la API real en tests.

## 9. Convenciones

- Python ≥ 3.10, `from __future__ import annotations`, tipado en firmas públicas.
- Nombres en español (`armar_texto`, `cargar_base`). Sin dependencias nuevas sin necesidad.
- Gráficos: colores fijos de `graficos.py` (verde = cumplidas, rojo = desperdiciadas, azul y
  naranja = campañas en orden fijo); nunca un gráfico con dos ejes Y. Después de tocar una
  imagen, genérala y **mírala** (`salida/*.png`): revisa que no haya textos encimados.
- Todo cambio de lógica va con su caso en `prueba_simulada.py`.
- Commits en español, en imperativo ("Agregar…", "Corregir…").

## 10. Pendientes / ideas

- [ ] Destinatarios por campaña (cada supervisor recibe solo su campaña) → `whatsapp.destinatarios`
      como lista de `{numero, campanas}`.
- [ ] Plantilla de WhatsApp aprobada y probada con la cuenta real (`modo: plantilla`).
- [ ] Horario de envío (no enviar fuera de un rango, ej. 08:00–23:00).
- [ ] Resumen de cierre de mes (último corte del mes) con tendencia mensual desde `historial.csv`.
- [ ] Alertas: avisar si un corte esperado no llegó en X minutos.
- [ ] Firma digital del `.exe` (certificado de firma de código) para evitar el aviso de SmartScreen.
- [ ] Opcional: dashboard HTML local generado en `salida/` con la misma información.

---

# Anexo A — Código de referencia

Cada bloque es un archivo completo. Ruta = título del bloque. Créalos tal cual en la raíz del repositorio.

## `requirements.txt`

```text
pandas>=2.0
openpyxl>=3.1
xlrd>=2.0
matplotlib>=3.7
requests>=2.31
PyYAML>=6.0
```

## `.gitignore`

```gitignore
config.yaml
salida/
personal/
procesados.json
historial.csv
log.txt
__pycache__/
# nunca subir datos reales
*.xlsx
*.xls
*.xlsm
credenciales.env
*.eml
dist/
build/
*.spec
```

## `config.ejemplo.yaml`

```yaml
# Copia este archivo como config.yaml y ajústalo.
# Las contraseñas y tokens NO van aquí: van en variables de entorno (ver README).

correo:
  # Texto que debe contener el asunto. El correo llega como:
  # "OPORTUNIDADES DE MIGRACION - FULL CLARO / PREMIUM - MDY - 20261118 Corte 14"
  asunto: "OPORTUNIDADES DE MIGRACION - FULL CLARO / PREMIUM - MDY"
  extensiones: [".xlsx", ".xlsm", ".xls"]

  # De dónde leer el correo:
  #   thunderbird -> de las carpetas que Thunderbird guarda en esta PC (sin contraseñas)
  #   imap        -> directo del servidor de correo
  origen: thunderbird

  # Si origen = thunderbird: ruta del ARCHIVO de la carpeta (sin extensión). Ver README.
  # Windows: C:/Users/TU_USUARIO/AppData/Roaming/Thunderbird/Profiles/xxxx.default-release/ImapMail/mail.tuempresa.com/INBOX
  thunderbird_carpeta: "C:/Users/TU_USUARIO/AppData/Roaming/Thunderbird/Profiles/xxxx.default-release/ImapMail/mail.tuempresa.com/INBOX"

  # Si origen = imap:
  servidor_imap: mail.tuempresa.com
  puerto: 993
  usuario: tu_usuario@tuempresa.com
  carpeta: INBOX
  solo_no_leidos: false

excel:
  hoja: BASE                         # hoja con los registros en el Excel que llega
  # Planilla de personal (CODIGO → NOMBRE, POSICION). Puede ser tu mismo
  # dashboard: se lee solo la hoja CRUCE. Ruta absoluta o relativa a esta carpeta.
  personal_archivo: personal/Dashboard_OPORTUNIDADES_FC_PREMIUM_MDY.xlsx
  personal_hoja: CRUCE
  # Campañas: nombre a mostrar → texto que aparece en la POSICION (o en 'cargo')
  campanas:
    Full Claro Black: Full Claro
    Clientes Premium: Premium

reporte:
  carpeta_salida: salida             # adjunto descargado, imágenes y texto del corte
  historial: historial.csv           # acumulado de todos los cortes (para "vs mes anterior")
  top: 5                             # asesores en cada ranking
  top_motivos: 3                     # motivos de desperdicio en el texto
  imagenes: true                     # enviar las 2 imágenes (resumen y ranking)

whatsapp:
  # WhatsApp Business Cloud API (oficial de Meta)
  version_api: v23.0
  phone_number_id: "123456789012345" # ID del número emisor (panel de Meta)
  destinatarios:                     # formato internacional sin "+" ni espacios
    - "51987654321"
  # modo:
  #   texto     -> texto completo + imágenes (solo si el destinatario escribió en las últimas 24 h)
  #   plantilla -> plantilla aprobada con el resumen en {{1}} (para iniciar conversación)
  modo: texto
  plantilla:
    nombre: corte_oportunidades
    idioma: es
```

## `reporte.py`

```python
"""Corte automático de OPORTUNIDADES FC PREMIUM MDY.

Busca el correo con el asunto configurado, descarga el Excel adjunto, calcula
los indicadores del dashboard y envía el corte por WhatsApp (Cloud API de Meta).

Uso (igual con CorteOportunidades.exe en lugar de "python reporte.py"):
    python reporte.py                                  # flujo completo
    python reporte.py --prueba                         # todo menos el envío
    python reporte.py --archivo OPORTUNIDADES_..._20261118_14.xlsx --prueba
    python reporte.py --eml correo.eml --prueba
    python reporte.py --programar 30                   # tarea de Windows cada 30 min
    python reporte.py --desprogramar
    python reporte.py --autoprueba                     # prueba con datos inventados
"""
from __future__ import annotations

import argparse
import email
import imaplib
import json
import mailbox
import os
import shutil
import subprocess
import sys
import traceback
from datetime import datetime
from email.header import decode_header, make_header
from email.utils import parsedate_to_datetime
from pathlib import Path

import requests
import yaml

import graficos
import oportunidades as op

__version__ = "1.0.0"
NOMBRE_TAREA = "Corte Oportunidades MDY"
CONGELADO = getattr(sys, "frozen", False)          # True cuando corre como .exe (PyInstaller)
# Carpeta de trabajo: junto al .exe (portable) o junto a este archivo.
BASE = Path(sys.executable).resolve().parent if CONGELADO else Path(__file__).resolve().parent
# Archivos empaquetados dentro del .exe (config.ejemplo.yaml).
RECURSOS = Path(getattr(sys, "_MEIPASS", BASE))
ESTADO = BASE / "procesados.json"   # Message-IDs ya enviados, para no repetir


# ----------------------------------------------------------------- utilidades
def cargar_config(ruta: Path) -> dict:
    if not ruta.exists():
        ejemplo = RECURSOS / "config.ejemplo.yaml"
        if ruta == BASE / "config.yaml" and ejemplo.exists():
            shutil.copy(ejemplo, ruta)
            sys.exit(f"Primera ejecución: se creó {ruta}\n"
                     "Ábrelo con el Bloc de notas, completa tus datos y vuelve a ejecutar.")
        sys.exit(f"No existe {ruta}. Copia config.ejemplo.yaml como config.yaml.")
    return yaml.safe_load(ruta.read_text(encoding="utf-8"))


def cargar_credenciales(ruta: Path) -> None:
    """Lee credenciales.env (CLAVE=valor) junto al programa, sin pisar variables ya definidas."""
    if not ruta.exists():
        return
    for linea in ruta.read_text(encoding="utf-8-sig").splitlines():
        linea = linea.strip()
        if linea and not linea.startswith("#") and "=" in linea:
            clave, valor = (x.strip() for x in linea.split("=", 1))
            os.environ.setdefault(clave, valor.strip('"').strip("'"))


def leer_estado() -> set[str]:
    try:
        return set(json.loads(ESTADO.read_text()))
    except (FileNotFoundError, ValueError):
        return set()


def guardar_estado(ids: set[str]) -> None:
    ESTADO.write_text(json.dumps(sorted(ids), indent=2))


def decodificar(valor: str | None) -> str:
    return str(make_header(decode_header(valor))) if valor else ""


def env_obligatoria(nombre: str) -> str:
    valor = os.environ.get(nombre)
    if not valor:
        sys.exit(f"Falta {nombre}: agrégalo en {BASE / 'credenciales.env'} o como variable de entorno.")
    return valor


def ruta_local(valor: str | None) -> Path | None:
    if not valor:
        return None
    p = Path(valor).expanduser()
    return p if p.is_absolute() else BASE / p


# --------------------------------------------------------------------- correo
def _mensajes_imap(c: dict):
    """Correos del servidor (IMAP) con el asunto buscado, del más reciente al más viejo."""
    imap = imaplib.IMAP4_SSL(c["servidor_imap"], c.get("puerto", 993))
    try:
        imap.login(c["usuario"], env_obligatoria("CORREO_PASSWORD"))
        imap.select(f'"{c.get("carpeta", "INBOX")}"', readonly=True)
        criterio = ["UNSEEN"] if c.get("solo_no_leidos") else []
        if c["asunto"].isascii():
            _, datos = imap.search(None, *criterio, "SUBJECT", f'"{c["asunto"]}"')
        else:  # asunto con acentos/ñ: se manda como literal UTF-8
            imap.literal = c["asunto"].encode("utf-8")
            _, datos = imap.search("UTF-8", *criterio, "SUBJECT")
        ids = datos[0].split()
        print(f"Correos con asunto '{c['asunto']}': {len(ids)}")
        for num in reversed(ids):
            _, partes = imap.fetch(num, "(RFC822)")
            yield email.message_from_bytes(partes[0][1])
    finally:
        try:
            imap.logout()
        except Exception:
            pass


def _mensajes_thunderbird(c: dict):
    """Correos guardados por Thunderbird en esta PC (archivo mbox o carpeta maildir)."""
    ruta = Path(c["thunderbird_carpeta"]).expanduser()
    if not ruta.exists():
        sys.exit(f"No existe la carpeta de Thunderbird: {ruta} (ver README).")
    buzon = mailbox.Maildir(ruta, create=False) if ruta.is_dir() else mailbox.mbox(ruta, create=False)
    asunto = c["asunto"].lower()
    encontrados = []
    for msg in buzon:
        try:
            if int(msg.get("X-Mozilla-Status", "0"), 16) & 0x0008:
                continue                                 # marcado como borrado en Thunderbird
        except ValueError:
            pass
        if asunto in decodificar(msg["Subject"]).lower():
            try:
                fecha = parsedate_to_datetime(msg["Date"]).timestamp()
            except (TypeError, ValueError):
                fecha = 0
            encontrados.append((fecha, len(encontrados), msg))   # empate → el último guardado
    print(f"Correos con asunto '{c['asunto']}' en Thunderbird: {len(encontrados)}")
    for *_, msg in sorted(encontrados, key=lambda x: x[:2], reverse=True):
        yield msg


def _guardar_adjunto(msg, salida: Path, extensiones: tuple[str, ...]) -> Path | None:
    for parte in msg.walk():
        nombre = decodificar(parte.get_filename())
        if nombre and nombre.lower().endswith(extensiones):
            destino = salida / Path(nombre).name
            destino.write_bytes(parte.get_payload(decode=True))
            print(f"Adjunto guardado: {destino}\n  asunto: {decodificar(msg['Subject'])}")
            return destino
    return None


def descargar_adjunto(cfg: dict, salida: Path, eml: Path | None = None) -> tuple[Path, str, str] | None:
    """Devuelve (ruta_excel, message_id, asunto) del correo más reciente no procesado."""
    c = cfg["correo"]
    extensiones = tuple(e.lower() for e in c.get("extensiones", [".xlsx", ".xls"]))
    if eml:
        mensajes = [email.message_from_bytes(eml.read_bytes())]
    elif c.get("origen", "imap") == "thunderbird":
        mensajes = _mensajes_thunderbird(c)
    else:
        mensajes = _mensajes_imap(c)

    procesados = set() if eml else leer_estado()
    for msg in mensajes:
        msg_id = msg.get("Message-ID") or decodificar(msg["Subject"])
        if msg_id in procesados:
            return None                                  # el más reciente ya se envió
        if adjunto := _guardar_adjunto(msg, salida, extensiones):
            return adjunto, msg_id, decodificar(msg["Subject"])
    return None


# ------------------------------------------------------------------- whatsapp
class WhatsApp:
    def __init__(self, cfg: dict):
        w = cfg["whatsapp"]
        self.cfg = w
        self.url = f"https://graph.facebook.com/{w.get('version_api', 'v23.0')}/{w['phone_number_id']}"
        self.headers = {"Authorization": f"Bearer {env_obligatoria('WHATSAPP_TOKEN')}"}

    def _post(self, payload: dict) -> dict:
        r = requests.post(f"{self.url}/messages", headers=self.headers, json=payload, timeout=30)
        if not r.ok:
            raise RuntimeError(f"WhatsApp {r.status_code}: {r.text}")
        return r.json()

    def subir_imagen(self, ruta: Path) -> str:
        with ruta.open("rb") as f:
            r = requests.post(f"{self.url}/media", headers=self.headers, timeout=60,
                              data={"messaging_product": "whatsapp", "type": "image/png"},
                              files={"file": (ruta.name, f, "image/png")})
        if not r.ok:
            raise RuntimeError(f"Subida de imagen {r.status_code}: {r.text}")
        return r.json()["id"]

    def enviar(self, texto: str, corto: str, imagenes: list[Path]) -> None:
        media = [self.subir_imagen(p) for p in imagenes]
        for numero in self.cfg["destinatarios"]:
            base = {"messaging_product": "whatsapp", "to": str(numero)}
            if self.cfg.get("modo") == "plantilla":
                p = self.cfg["plantilla"]
                self._post({**base, "type": "template", "template": {
                    "name": p["nombre"], "language": {"code": p.get("idioma", "es")},
                    "components": [{"type": "body",
                                    "parameters": [{"type": "text", "text": corto[:1000]}]}]}})
            else:
                self._post({**base, "type": "text", "text": {"body": texto[:4096]}})
            for media_id in media:   # las imágenes solo llegan si la ventana de 24 h está abierta
                self._post({**base, "type": "image", "image": {"id": media_id}})
            print(f"Enviado a {numero}")


# ---------------------------------------------------------- tarea programada
def comando_propio() -> str:
    if CONGELADO:
        return f'"{sys.executable}" --sin-pausa'
    return f'"{sys.executable}" "{Path(__file__).resolve()}" --sin-pausa'


def programar(minutos: int) -> None:
    """Crea (o reemplaza) una tarea del Programador de tareas de Windows para el
    usuario actual; no requiere permisos de administrador."""
    if os.name != "nt":
        sys.exit("--programar solo funciona en Windows. En Linux/Mac usa cron (ver README).")
    subprocess.run(["schtasks", "/Create", "/F", "/SC", "MINUTE", "/MO", str(minutos),
                    "/TN", NOMBRE_TAREA, "/TR", comando_propio()], check=True)
    print(f"Listo: '{NOMBRE_TAREA}' se ejecutará cada {minutos} minutos mientras tu sesión esté abierta.")


def desprogramar() -> None:
    if os.name != "nt":
        sys.exit("--desprogramar solo funciona en Windows.")
    subprocess.run(["schtasks", "/Delete", "/F", "/TN", NOMBRE_TAREA], check=True)
    print(f"Se eliminó la tarea '{NOMBRE_TAREA}'.")


# ----------------------------------------------------------------------- main
def argumentos(argv: list[str] | None = None) -> argparse.Namespace:
    ap = argparse.ArgumentParser(prog="CorteOportunidades" if CONGELADO else "reporte.py",
                                 description=__doc__, formatter_class=argparse.RawTextHelpFormatter)
    ap.add_argument("--config", default=BASE / "config.yaml", type=Path)
    ap.add_argument("--archivo", type=Path, help="usar un Excel local en vez de buscar el correo")
    ap.add_argument("--eml", type=Path, help="usar un correo guardado (.eml) en vez de buscarlo")
    ap.add_argument("--prueba", action="store_true", help="no envía por WhatsApp")
    ap.add_argument("--reenviar", action="store_true", help="ignora el registro de procesados")
    ap.add_argument("--programar", type=int, metavar="MIN", help="crear tarea de Windows cada MIN minutos")
    ap.add_argument("--desprogramar", action="store_true", help="eliminar la tarea de Windows")
    ap.add_argument("--autoprueba", action="store_true", help="prueba completa con datos inventados")
    ap.add_argument("--sin-pausa", action="store_true", help="no esperar Enter al terminar (tareas programadas)")
    ap.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return ap.parse_args(argv)


def main() -> None:
    args = argumentos()
    cargar_credenciales(BASE / "credenciales.env")
    cfg = cargar_config(args.config)
    e, r = cfg["excel"], cfg["reporte"]
    salida = ruta_local(r.get("carpeta_salida", "salida"))
    salida.mkdir(parents=True, exist_ok=True)

    msg_id, asunto = None, ""
    if args.archivo:
        excel = args.archivo
    else:
        if args.reenviar and ESTADO.exists():
            ESTADO.unlink()
        encontrado = descargar_adjunto(cfg, salida, args.eml)
        if not encontrado:
            print("No hay correos nuevos con Excel adjunto. Nada que hacer.")
            return
        excel, msg_id, asunto = encontrado

    personal = op.cargar_personal(ruta_local(e.get("personal_archivo")), e.get("personal_hoja", "CRUCE"))
    if personal.empty:
        print("Aviso: no se cargó la planilla de personal; los asesores saldrán con su código.")
    df = op.cargar_base(excel, e.get("hoja", "BASE"))
    df = op.asignar_campana(df, personal, e["campanas"])
    historial = op.actualizar_historial(df, ruta_local(r.get("historial", "historial.csv")))
    corte = op.calcular(df, op.hora_de_corte(excel, df, asunto), list(e["campanas"]), historial)

    top, top_m = r.get("top", 5), r.get("top_motivos", 3)
    texto = op.armar_texto(corte, top, top_m)
    corto = op.resumen_corto(corte)
    imagenes = []
    if r.get("imagenes", True):
        imagenes = [graficos.imagen_resumen(corte, salida / "corte_resumen.png"),
                    graficos.imagen_ranking(corte, salida / "corte_ranking.png", top)]
    (salida / "corte.txt").write_text(texto, encoding="utf-8")

    print("\n" + "-" * 50 + "\n" + texto + "\n" + "-" * 50)
    for p in imagenes:
        print(f"Imagen: {p}")

    if args.prueba:
        print("\nModo prueba: no se envió nada por WhatsApp.")
        return

    WhatsApp(cfg).enviar(texto, corto, imagenes)
    if msg_id and not args.eml:
        guardar_estado(leer_estado() | {msg_id})


class _Duplicar:
    """Escribe en la consola y en log.txt a la vez."""
    def __init__(self, *salidas):
        self.salidas = [s for s in salidas if s]

    def write(self, texto):
        for s in self.salidas:
            try:
                s.write(texto)
            except (UnicodeEncodeError, ValueError):
                s.write(texto.encode("ascii", "replace").decode())
        return len(texto)

    def flush(self):
        for s in self.salidas:
            s.flush()


def ejecutar() -> int:
    """Punto de entrada del .exe: log, manejo de errores y pausa al hacer doble clic."""
    for flujo in (sys.stdout, sys.stderr):
        if flujo and hasattr(flujo, "reconfigure"):
            flujo.reconfigure(encoding="utf-8", errors="replace")
    args = argumentos()
    log = open(BASE / "log.txt", "a", encoding="utf-8")
    sys.stdout = _Duplicar(sys.__stdout__, log)
    sys.stderr = _Duplicar(sys.__stderr__, log)
    print(f"\n===== {datetime.now():%Y-%m-%d %H:%M:%S} · CorteOportunidades {__version__} =====")
    codigo = 0
    try:
        if args.programar:
            programar(args.programar)
        elif args.desprogramar:
            desprogramar()
        elif args.autoprueba:
            import prueba_simulada
            prueba_simulada.main()
        else:
            main()
    except SystemExit as e:
        if e.code not in (None, 0):
            print(e.code if isinstance(e.code, str) else f"Terminó con código {e.code}")
            codigo = 1
    except Exception:
        traceback.print_exc()
        codigo = 1
    finally:
        sys.stdout.flush()
        log.close()
        sys.stdout, sys.stderr = sys.__stdout__, sys.__stderr__
    if CONGELADO and not args.sin_pausa and sys.stdin and sys.stdin.isatty():
        input("\nPresiona Enter para cerrar...")
    return codigo


if __name__ == "__main__":
    sys.exit(ejecutar())
```

## `oportunidades.py`

```python
"""Cálculos del corte de OPORTUNIDADES FC PREMIUM MDY.

Reproduce los indicadores del dashboard de Excel (hojas DASHBOARD, RANKING y
MOTIVOS DESPERDICIO) a partir de la hoja BASE que llega por correo y de la
planilla de personal (hoja CRUCE).
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

CUMPLIDA = "OPORTUNIDAD CUMPLIDA"
DESPERDICIADA = "OPORTUNIDAD DESPERDICIADA"
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
         "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
# Columnas que se guardan en el historial (sin datos del cliente)
COLS_HISTORIAL = ["nro_interaccion", "asesor", "dia_registro", "fecha_hora",
                  "campana", "clase", "subclase", "oportunidad"]


# ------------------------------------------------------------------- lectura
def cargar_base(ruta: Path, hoja: str | int = "BASE") -> pd.DataFrame:
    try:
        df = pd.read_excel(ruta, sheet_name=hoja)
    except ValueError:  # la hoja no se llama así: busca la que tenga la columna
        hojas = pd.read_excel(ruta, sheet_name=None)
        df = next((h for h in hojas.values() if "oportunidad" in h.columns), None)
        if df is None:
            raise SystemExit(f"{ruta.name}: no encontré una hoja con la columna 'oportunidad'.")
    df = df.dropna(subset=["asesor", "oportunidad"])
    df["asesor"] = df["asesor"].astype(str).str.strip()
    df["oportunidad"] = df["oportunidad"].astype(str).str.strip().str.upper()
    df["dia_registro"] = pd.to_datetime(df["dia_registro"]).dt.normalize()
    df["fecha_hora"] = pd.to_datetime(df["fecha_hora"], errors="coerce")
    df["nro_interaccion"] = df["nro_interaccion"].astype(str)
    return df


def cargar_personal(ruta: Path | None, hoja: str = "CRUCE") -> pd.DataFrame:
    """CODIGO → NOMBRE, POSICION (planilla de personal)."""
    if not ruta or not Path(ruta).exists():
        return pd.DataFrame(columns=["NOMBRE", "POSICION"])
    p = pd.read_excel(ruta, sheet_name=hoja, usecols=["CODIGO", "NOMBRE", "POSICION"])
    p["CODIGO"] = p["CODIGO"].astype(str).str.strip()
    p["NOMBRE"] = p["NOMBRE"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
    return p.drop_duplicates("CODIGO", keep="last").set_index("CODIGO")


def asignar_campana(df: pd.DataFrame, personal: pd.DataFrame, campanas: dict[str, str]) -> pd.DataFrame:
    """Campaña según la POSICION de la planilla (igual que el dashboard);
    si el asesor no está en la planilla, se usa la columna 'cargo'."""
    origen = df["asesor"].map(personal["POSICION"]) if len(personal) else pd.Series(index=df.index, dtype=object)
    origen = origen.fillna(df.get("cargo", ""))
    df["campana"] = "Otra"
    for nombre, patron in campanas.items():
        df.loc[origen.str.contains(patron, case=False, na=False), "campana"] = nombre
    df["agente"] = df["asesor"].map(personal["NOMBRE"]).fillna(df["asesor"]) if len(personal) else df["asesor"]
    return df


def hora_de_corte(ruta: Path, df: pd.DataFrame, asunto: str = "") -> datetime:
    """Hora del corte, en este orden:
    nombre del adjunto  …_20261118_14.xlsx        → 18/11/2026 14:00
    asunto del correo   … - 20261118 Corte 14     → 18/11/2026 14:00
    si no hay ninguno, la hora del último registro."""
    for patron, texto in [(r"_(\d{8})_(\d{1,2})(?:\D|$)", ruta.stem),
                          (r"(\d{8})\s*Corte\s*(\d{1,2})", asunto)]:
        if m := re.search(patron, texto, re.IGNORECASE):
            return datetime.strptime(m[1], "%Y%m%d") + timedelta(hours=int(m[2]))
    return df["fecha_hora"].max().to_pydatetime()


# ------------------------------------------------------------------ historial
def actualizar_historial(df: pd.DataFrame, ruta: Path) -> pd.DataFrame:
    """Acumula los registros de todos los cortes (para 'vs. mes anterior' y la
    tendencia mensual). No guarda datos del cliente."""
    nuevo = df[COLS_HISTORIAL]
    if ruta.exists():
        viejo = pd.read_csv(ruta, dtype={"nro_interaccion": str},
                            parse_dates=["dia_registro", "fecha_hora"])
        nuevo = pd.concat([viejo, nuevo]).drop_duplicates("nro_interaccion", keep="last")
    nuevo.sort_values("fecha_hora").to_csv(ruta, index=False)
    return nuevo


# ----------------------------------------------------------------- indicadores
@dataclass
class Kpi:
    total: int = 0
    cumplidas: int = 0
    desperdiciadas: int = 0

    @property
    def pct(self) -> float | None:
        base = self.cumplidas + self.desperdiciadas
        return self.cumplidas / base if base else None


def kpi(df: pd.DataFrame) -> Kpi:
    return Kpi(len(df), int((df["oportunidad"] == CUMPLIDA).sum()),
               int((df["oportunidad"] == DESPERDICIADA).sum()))


@dataclass
class Corte:
    corte: datetime
    campanas: list[str]
    mes: dict[str, Kpi]                 # acumulado del mes, por campaña + "Total"
    hoy: dict[str, Kpi]                 # día del corte hasta la hora del corte
    ayer: dict[str, Kpi]                # ayer hasta la misma hora
    mes_anterior: dict[str, Kpi]        # mes anterior completo (del historial)
    diario: pd.DataFrame                # por día y campaña: cumplidas, desperdiciadas, pct
    ranking: dict[str, pd.DataFrame]    # por campaña: agente, cumplidas, desperdiciadas, total, pct
    motivos: pd.DataFrame               # desperdiciadas por clase
    submotivos: pd.DataFrame            # desperdiciadas por subclase
    sin_campana: int = 0
    extra: dict = field(default_factory=dict)


def _por_campana(df: pd.DataFrame, campanas: list[str]) -> dict[str, Kpi]:
    res = {c: kpi(df[df["campana"] == c]) for c in campanas}
    res["Total"] = kpi(df[df["campana"].isin(campanas)])
    return res


def _tabla(df: pd.DataFrame, por: str | list[str]) -> pd.DataFrame:
    t = (df.assign(c=df["oportunidad"].eq(CUMPLIDA), d=df["oportunidad"].eq(DESPERDICIADA))
           .groupby(por).agg(cumplidas=("c", "sum"), desperdiciadas=("d", "sum"), total=("c", "size")))
    t["pct"] = t["cumplidas"] / (t["cumplidas"] + t["desperdiciadas"]).replace(0, pd.NA)
    return t


def calcular(df: pd.DataFrame, corte: datetime, campanas: list[str],
             historial: pd.DataFrame | None = None) -> Corte:
    mes_ini = pd.Timestamp(corte).to_period("M").start_time
    datos = df[df["campana"].isin(campanas)]
    mes = datos[(datos["dia_registro"] >= mes_ini) & (datos["dia_registro"] <= pd.Timestamp(corte))]

    dia = pd.Timestamp(corte).normalize()
    hoy = mes[(mes["dia_registro"] == dia) & (mes["fecha_hora"] < pd.Timestamp(corte))]
    ayer_src = historial if historial is not None else datos
    ayer = ayer_src[(ayer_src["dia_registro"] == dia - pd.Timedelta(days=1)) &
                    (ayer_src["fecha_hora"] < pd.Timestamp(corte) - pd.Timedelta(days=1))]

    prev = pd.DataFrame(columns=datos.columns)
    if historial is not None:
        prev_ini = (mes_ini - pd.Timedelta(days=1)).to_period("M").start_time
        prev = historial[(historial["dia_registro"] >= prev_ini) & (historial["dia_registro"] < mes_ini)]

    ranking = {}
    for c in campanas:
        r = _tabla(mes[mes["campana"] == c], "agente").reset_index()
        ranking[c] = r

    desp = mes[mes["oportunidad"] == DESPERDICIADA]
    motivos = desp["clase"].value_counts().rename("cantidad").to_frame()
    motivos["pct"] = motivos["cantidad"] / max(len(desp), 1)
    submotivos = desp["subclase"].value_counts().rename("cantidad").to_frame()
    submotivos["pct"] = submotivos["cantidad"] / max(len(desp), 1)

    return Corte(
        corte=corte, campanas=campanas,
        mes=_por_campana(mes, campanas), hoy=_por_campana(hoy, campanas),
        ayer=_por_campana(ayer, campanas), mes_anterior=_por_campana(prev, campanas),
        diario=_tabla(mes, ["dia_registro", "campana"]).reset_index(),
        ranking=ranking, motivos=motivos, submotivos=submotivos,
        sin_campana=int((df["campana"] == "Otra").sum()),
    )


# ---------------------------------------------------------------------- texto
def nombre_legible(nombre: str) -> str:
    """'MARIA,JOSE PEREZGOMEZ' → 'Maria, Jose Perezgomez'."""
    return " ".join(str(nombre).replace(",", ", ").split()).title()


def pct(v: float | None) -> str:
    return "—" if v is None else f"{v:.1%}"


def delta_pp(actual: float | None, previo: float | None) -> str:
    if actual is None or previo is None:
        return ""
    d = (actual - previo) * 100
    flecha = "🔺" if d > 0.05 else "🔻" if d < -0.05 else "▪️"
    return f"{flecha} {d:+.1f} pp"


def armar_texto(c: Corte, top: int = 5, top_motivos: int = 3) -> str:
    hora = f"{c.corte:%H:%M}"
    L = [f"📊 *OPORTUNIDADES MDY — Corte {c.corte:%d/%m} {hora}*", ""]

    L.append(f"*Acumulado {MESES[c.corte.month - 1]}* (al {c.corte:%d/%m} {hora})")
    for nombre in [*c.campanas, "Total"]:
        k, p = c.mes[nombre], c.mes_anterior[nombre]
        vs = delta_pp(k.pct, p.pct)
        L.append(f"• *{nombre}*: {k.total:,} int. | ✅ {k.cumplidas:,} | ❌ {k.desperdiciadas:,}"
                 f" | *{pct(k.pct)}*" + (f"  ({vs} vs mes ant.)" if vs else ""))

    L += ["", f"*Hoy {c.corte:%d/%m} hasta las {hora}*"]
    for nombre in [*c.campanas, "Total"]:
        k, a = c.hoy[nombre], c.ayer[nombre]
        vs = delta_pp(k.pct, a.pct)
        L.append(f"• {nombre}: {k.total:,} int. | ✅ {k.cumplidas:,} | *{pct(k.pct)}*"
                 + (f"  (ayer a esta hora {pct(a.pct)} {vs})" if vs else ""))

    for nombre in c.campanas:
        r = c.ranking[nombre]
        if r.empty:
            continue
        mejores = r.sort_values(["cumplidas", "pct"], ascending=False).head(top)
        peores = r.sort_values(["desperdiciadas", "pct"], ascending=[False, True]).head(top)
        L += ["", f"🏆 *Top {top} cumplidas — {nombre}*"]
        L += [f"{i}. {nombre_legible(f.agente)} — {f.cumplidas} ({pct(f.pct)})"
              for i, f in enumerate(mejores.itertuples(), 1)]
        L += [f"⚠️ *Top {top} desperdicio — {nombre}*"]
        L += [f"{i}. {nombre_legible(f.agente)} — {f.desperdiciadas} ({pct(f.pct)})"
              for i, f in enumerate(peores.itertuples(), 1)]

    if not c.motivos.empty:
        L += ["", "🔎 *Principales motivos de desperdicio*"]
        L += [f"{i}. {clase.title()} — {int(f.cantidad):,} ({f.pct:.0%})"
              for i, (clase, f) in enumerate(c.motivos.head(top_motivos).iterrows(), 1)]
    if c.sin_campana:
        L += ["", f"_({c.sin_campana} registros sin campaña reconocida no se incluyen)_"]
    return "\n".join(L)


def resumen_corto(c: Corte) -> str:
    """Una línea para la variable {{1}} de una plantilla de WhatsApp."""
    partes = [f"{n}: {pct(c.mes[n].pct)} ({c.mes[n].cumplidas}/{c.mes[n].cumplidas + c.mes[n].desperdiciadas})"
              for n in [*c.campanas, "Total"]]
    return f"Corte {c.corte:%d/%m %H:%M} · " + " · ".join(partes)
```

## `graficos.py`

```python
"""Imágenes PNG del corte, pensadas para verse en el celular (WhatsApp)."""
from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter, MaxNLocator

from oportunidades import MESES, Corte, nombre_legible, pct

SUPERFICIE = "#fcfcfb"
TEXTO = "#0b0b0b"
TEXTO_2 = "#52514e"
TEXTO_3 = "#8a8983"
REJILLA = "#e6e5e0"
TARJETA = "#f2f1ed"
BUENO = "#0ca30c"        # cumplidas
CRITICO = "#d03b3b"      # desperdiciadas
SERIES = ["#2a78d6", "#eb6834", "#1baf7a", "#6250d6"]   # una por campaña, orden fijo

plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 9, "text.color": TEXTO,
    "axes.edgecolor": REJILLA, "axes.labelcolor": TEXTO_2, "axes.facecolor": SUPERFICIE,
    "xtick.color": TEXTO_2, "ytick.color": TEXTO_2, "figure.facecolor": SUPERFICIE,
})


def _ejes_limpios(ax):
    ax.spines[["top", "right", "left"]].set_visible(False)
    ax.grid(axis="y", color=REJILLA, linewidth=0.8)
    ax.set_axisbelow(True)
    ax.tick_params(length=0)


def _encabezado(fig, c: Corte, subtitulo: str):
    fig.text(0.05, 0.975, "Oportunidades MDY", fontsize=17, fontweight="bold", va="top")
    fig.text(0.05, 0.945, f"Corte {c.corte:%d/%m/%Y %H:%M} · {subtitulo}",
             fontsize=10, color=TEXTO_2, va="top")


def _tarjeta(fig, x, y, w, h, titulo, k_mes, k_hoy, k_prev, color):
    ax = fig.add_axes([x, y, w, h])
    ax.set_axis_off()
    ax.add_patch(plt.Rectangle((0, 0), 1, 1, transform=ax.transAxes, color=TARJETA, zorder=0))
    ax.add_patch(plt.Rectangle((0, 0.93), 1, 0.07, transform=ax.transAxes, color=color, zorder=1))
    ax.text(0.07, 0.82, titulo, fontsize=9.5, fontweight="bold", color=TEXTO, va="top")
    ax.text(0.07, 0.62, pct(k_mes.pct), fontsize=22, fontweight="bold", va="top")
    ax.text(0.07, 0.30, f"{k_mes.cumplidas:,} cumplidas de {k_mes.cumplidas + k_mes.desperdiciadas:,}",
            fontsize=8, color=TEXTO_2, va="top")
    linea = f"Hoy: {pct(k_hoy.pct)} ({k_hoy.cumplidas}/{k_hoy.cumplidas + k_hoy.desperdiciadas})"
    if k_prev.pct is not None and k_mes.pct is not None:
        linea += f" · vs mes ant. {(k_mes.pct - k_prev.pct) * 100:+.1f} pp"
    ax.text(0.07, 0.14, linea, fontsize=8, color=TEXTO_2, va="top")


def imagen_resumen(c: Corte, ruta: Path) -> Path:
    fig = plt.figure(figsize=(7.2, 9.6), dpi=150)
    _encabezado(fig, c, f"acumulado de {MESES[c.corte.month - 1]}")

    # Tarjetas de indicadores
    nombres = [*c.campanas, "Total"]
    colores = [*SERIES[:len(c.campanas)], TEXTO_2]
    ancho, sep = (0.90 - 0.02 * (len(nombres) - 1)) / len(nombres), 0.02
    for i, (n, col) in enumerate(zip(nombres, colores)):
        _tarjeta(fig, 0.05 + i * (ancho + sep), 0.77, ancho, 0.145,
                 n, c.mes[n], c.hoy[n], c.mes_anterior[n], col)

    d = c.diario
    dias = sorted(d["dia_registro"].unique())
    etiquetas = [f"{x:%d}" for x in dias]

    # % de aprovechamiento diario por campaña
    ax1 = fig.add_axes([0.08, 0.43, 0.80, 0.27])
    _ejes_limpios(ax1)
    finales = []
    for n, col in zip(c.campanas, SERIES):
        s = d[d["campana"] == n].set_index("dia_registro")["pct"].reindex(dias).astype(float)
        ax1.plot(range(len(dias)), s.values, color=col, linewidth=2, marker="o", markersize=4,
                 markeredgecolor=SUPERFICIE, markeredgewidth=1, label=n)
        ult = s.last_valid_index()
        if ult is not None:
            finales.append([s[ult], dias.index(ult), f"{s[ult]:.0%}"])
    # último valor de cada línea, separando etiquetas que quedarían encimadas
    finales.sort()
    for i in range(1, len(finales)):
        finales[i][0] = max(finales[i][0], finales[i - 1][0] + 0.035)
    for y, x, txt in finales:
        ax1.annotate(txt, (x, y), xytext=(7, 0), textcoords="offset points",
                     va="center", fontsize=8, color=TEXTO, fontweight="bold")
    ax1.legend(loc="lower left", bbox_to_anchor=(0, 1.0), ncol=len(c.campanas), frameon=False,
               fontsize=8, handlelength=1.5)
    ax1.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0%}"))
    ax1.set_ylim(bottom=0)
    ax1.set_xticks(range(len(dias)), etiquetas, fontsize=7.5)
    ax1.set_xlim(-0.5, len(dias) - 0.5)
    ax1.set_title("% de aprovechamiento por día", loc="left", fontsize=11, fontweight="bold", pad=24)

    # Interacciones por día: cumplidas vs desperdiciadas (todas las campañas)
    ax2 = fig.add_axes([0.08, 0.06, 0.80, 0.27])
    _ejes_limpios(ax2)
    tot = d.groupby("dia_registro")[["cumplidas", "desperdiciadas"]].sum().reindex(dias, fill_value=0)
    x = range(len(dias))
    ax2.bar(x, tot["cumplidas"], color=BUENO, width=0.7, label="Cumplidas",
            edgecolor=SUPERFICIE, linewidth=1)
    ax2.bar(x, tot["desperdiciadas"], bottom=tot["cumplidas"], color=CRITICO, width=0.7,
            label="Desperdiciadas", edgecolor=SUPERFICIE, linewidth=1)
    ax2.set_xticks(list(x), etiquetas, fontsize=7.5)
    ax2.set_xlim(-0.5, len(dias) - 0.5)
    ax2.yaxis.set_major_locator(MaxNLocator(5, integer=True))
    ax2.set_title("Oportunidades por día (todas las campañas)", loc="left",
                  fontsize=11, fontweight="bold", pad=24)
    ax2.legend(loc="lower left", bbox_to_anchor=(0, 1.0), ncol=2, frameon=False, fontsize=8,
               handlelength=1, handleheight=1)
    ax2.set_xlabel(f"Día de {MESES[c.corte.month - 1]}", fontsize=8)

    fig.savefig(ruta)
    plt.close(fig)
    return ruta


def _corta(nombre: str, n: int = 31) -> str:
    return nombre if len(nombre) <= n else nombre[: n - 1] + "…"





def imagen_ranking(c: Corte, ruta: Path, top: int = 5, top_motivos: int = 7) -> Path:
    fig = plt.figure(figsize=(7.2, 9.6), dpi=150)
    _encabezado(fig, c, "ranking de asesores y motivos")

    alto_bloque = 0.23
    for i, (n, col) in enumerate(zip(c.campanas, SERIES)):
        r = c.ranking[n]
        y0 = 0.885 - i * (alto_bloque + 0.02)
        fig.add_artist(plt.Rectangle((0.05, y0 - 0.004), 0.012, 0.022, color=col,
                                     transform=fig.transFigure))
        fig.text(0.07, y0, n, fontsize=12, fontweight="bold", va="bottom")
        mejores = r.sort_values(["cumplidas", "pct"], ascending=False).head(top)
        peores = r.sort_values(["desperdiciadas", "pct"], ascending=[False, True]).head(top)
        for j, (titulo, tabla, campo, color) in enumerate([
                ("Top cumplidas", mejores, "cumplidas", BUENO),
                ("Top desperdicio", peores, "desperdiciadas", CRITICO)]):
            x0 = 0.05 + j * 0.47
            fig.text(x0, y0 - 0.035, f"● {titulo}", color=color, fontsize=9, fontweight="bold")
            fig.text(x0 + 0.42, y0 - 0.035, "cant. · %aprov.", color=TEXTO_3, fontsize=7, ha="right")
            for k, f in enumerate(tabla.itertuples(), 1):
                yy = y0 - 0.035 - k * 0.034
                fig.text(x0, yy, f"{k}.", color=TEXTO_3, fontsize=8.5)
                fig.text(x0 + 0.03, yy, _corta(nombre_legible(f.agente)), fontsize=7.5)
                fig.text(x0 + 0.42, yy, f"{getattr(f, campo)} · {pct(f.pct)}",
                         fontsize=8, ha="right", fontweight="bold")

    # Motivos de desperdicio
    m = c.motivos.head(top_motivos).iloc[::-1]
    ax = fig.add_axes([0.42, 0.05, 0.50, 0.24])
    ax.barh(range(len(m)), m["cantidad"], color=CRITICO, height=0.65)
    ax.set_yticks(range(len(m)), [_corta(t.title(), 40) for t in m.index], fontsize=7.5)
    for k, (v, p) in enumerate(zip(m["cantidad"], m["pct"])):
        ax.text(v, k, f"  {int(v):,} ({p:.0%})", va="center", fontsize=7.5, color=TEXTO)
    ax.spines[["top", "right", "bottom"]].set_visible(False)
    ax.xaxis.set_visible(False)
    ax.tick_params(length=0)
    ax.margins(x=0.25)
    fig.text(0.05, 0.33, "Motivos de oportunidades desperdiciadas (clase)",
             fontsize=11, fontweight="bold")

    fig.savefig(ruta)
    plt.close(fig)
    return ruta
```

## `prueba_simulada.py`

```python
"""Prueba de punta a punta con datos INVENTADOS (no usa información real).

Genera un Excel con el mismo formato de OPORTUNIDADES_FC_PREMIUM_MDY y una
planilla de personal falsa, simula el buzón IMAP y la API de WhatsApp, y
ejecuta reporte.py dos veces (octubre y noviembre) para validar el historial.

    python prueba_simulada.py
"""
from __future__ import annotations

import email.encoders
import random
import sys
import tempfile
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from pathlib import Path
from unittest import mock

import pandas as pd
import yaml

import oportunidades as op
import reporte

CLASES = ["INFORMACIÓN - INFORMACIÓN GENERAL", "VARIACIÓN - FALLAS TÉCNICAS",
          "VARIACIÓN - ESTADO DEL SERVICIO/CLIENTE", "SOLICITUD ANTICIPADA"]
NOMBRES = ["ANA LUCIA PRUEBA", "BRUNO,ELIAS EJEMPLO", "CARLA FICTICIA", "DIEGO,MARIO DEMO",
           "ELENA SIMULADA", "FABIO,LUIS MUESTRA", "GLORIA TEST", "HUGO,RAUL FALSO"]


def generar(dir_: Path, anio: int, mes: int, ultimo_dia: int, hora: int) -> Path:
    rnd = random.Random(mes)
    personal = pd.DataFrame({
        "CODIGO": [f"E{9000 + i}" for i in range(len(NOMBRES))], "NOMBRE": NOMBRES,
        "POSICION": ["Asesor Full Claro Black MDY"] * 5 + ["Asesor Clientes Premium MDY"] * 3})
    filas = []
    for dia in range(1, ultimo_dia + 1):
        for _ in range(rnd.randint(20, 40)):
            i = rnd.randrange(len(NOMBRES))
            h = rnd.randint(8, hora - 1 if dia == ultimo_dia else 22)
            filas.append({
                "asesor": f"E{9000 + i}", "dia_registro": pd.Timestamp(anio, mes, dia),
                "nro_interaccion": f"{anio}{mes:02d}{len(filas):06d}",
                "campana_fija": "x", "cargo": personal.POSICION[i].replace("MDY", "Mdy"), "bpo": "Mdy",
                "clase": rnd.choice(CLASES), "subclase": "MIGRACIÓN DE TECNOLOGÍA",
                "oportunidad": op.CUMPLIDA if rnd.random() < (0.30 if mes == 11 else 0.22) else op.DESPERDICIADA,
                "customer_id": rnd.randint(1, 10**8), "linea": None,
                "fecha_hora": pd.Timestamp(anio, mes, dia, h, rnd.randint(0, 59)), "customer_movil": None})
    archivo = dir_ / f"OPORTUNIDADES_FC_PREMIUM_MDY_{anio}{mes:02d}{ultimo_dia:02d}_{hora}.xlsx"
    with pd.ExcelWriter(archivo) as w:
        pd.DataFrame({"x": []}).to_excel(w, sheet_name="RESUMEN", index=False)
        pd.DataFrame(filas).to_excel(w, sheet_name="BASE", index=False)
    with pd.ExcelWriter(dir_ / "personal.xlsx") as w:
        personal.to_excel(w, sheet_name="CRUCE", index=False)
    return archivo


def correo_con(archivo: Path, msg_id: str) -> bytes:
    m = MIMEMultipart()
    fecha, hora = archivo.stem.split("_")[-2:]
    m["Subject"] = f"OPORTUNIDADES DE MIGRACION - FULL CLARO / PREMIUM - MDY - {fecha} Corte {hora}"
    m["Message-ID"] = msg_id
    a = MIMEBase("application", "octet-stream")
    a.set_payload(archivo.read_bytes())
    email.encoders.encode_base64(a)
    a.add_header("Content-Disposition", "attachment", filename=archivo.name)
    m.attach(a)
    return m.as_bytes()


def main() -> None:
    tmp = Path(tempfile.mkdtemp(prefix="corte_"))
    cfg = yaml.safe_load((reporte.RECURSOS / "config.ejemplo.yaml").read_text(encoding="utf-8"))
    cfg["correo"]["origen"] = "imap"
    cfg["excel"]["personal_archivo"] = str(tmp / "personal.xlsx")
    cfg["reporte"].update(carpeta_salida=str(tmp / "salida"), historial=str(tmp / "historial.csv"))
    (tmp / "config.yaml").write_text(yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False), encoding="utf-8")
    reporte.ESTADO = tmp / "procesados.json"

    buzon: list[bytes] = []
    llamadas: list[str] = []

    class IMAPFalso:
        def __init__(self, *a): self.literal = None
        def login(self, *a): pass
        def select(self, *a, **k): return "OK", [b""]
        def search(self, *a): return "OK", [" ".join(str(i + 1) for i in range(len(buzon))).encode()]
        def fetch(self, n, q): return "OK", [(n, buzon[int(n) - 1])]
        def logout(self): pass

    def post_falso(url, **kw):
        llamadas.append(url.rsplit("/", 1)[-1] + ":" + str(kw.get("json", {}).get("type", "media")))
        r = mock.Mock(ok=True)
        r.json.return_value = {"id": "MEDIA1"}
        return r

    env = {"CORREO_PASSWORD": "x", "WHATSAPP_TOKEN": "x"}
    with mock.patch("imaplib.IMAP4_SSL", IMAPFalso), mock.patch("requests.post", post_falso), \
            mock.patch.dict("os.environ", env), \
            mock.patch.object(sys, "argv", ["reporte.py", "--config", str(tmp / "config.yaml")]):
        buzon.append(correo_con(generar(tmp, 2026, 10, 31, 23), "<oct@x>"))
        reporte.main()
        buzon.append(correo_con(generar(tmp, 2026, 11, 18, 14), "<nov@x>"))
        reporte.main()
        n = len(llamadas)
        reporte.main()                      # 3ra vez: ya procesado, no debe enviar
        assert len(llamadas) == n, "reenvió un correo ya procesado"

        # Thunderbird: buzón mbox local con un correo viejo, uno borrado y el más reciente
        import mailbox
        mb = mailbox.mbox(tmp / "INBOX")
        for i, raw in enumerate([buzon[0], buzon[1], buzon[1]]):
            m = mailbox.mboxMessage(raw)
            m["X-Mozilla-Status"] = "0009" if i == 2 else "0001"
            if i == 2:
                m.replace_header("Message-ID", "<borrado@x>")
                m["Date"] = "Thu, 19 Nov 2026 10:00:00 -0500"
            mb.add(m)
        mb.flush()
        cfg["correo"].update(origen="thunderbird", thunderbird_carpeta=str(tmp / "INBOX"))
        (tmp / "config.yaml").write_text(yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False), encoding="utf-8")
        reporte.ESTADO.unlink()
        n = len(llamadas)
        reporte.main()
        assert len(llamadas) > n, "no leyó el correo desde Thunderbird"
        assert "<nov@x>" in reporte.ESTADO.read_text(), "tomó un correo borrado o viejo"

    texto = (tmp / "salida" / "corte.txt").read_text(encoding="utf-8")
    assert "vs mes ant." in texto, "no comparó contra el mes anterior"
    assert "Ana Lucia" in texto.title() or "ANA LUCIA" in texto, "no cruzó nombres de la planilla"
    assert llamadas.count("messages:image") == 6 and llamadas.count("messages:text") == 3
    hist = pd.read_csv(tmp / "historial.csv")
    assert "customer_id" not in hist.columns, "el historial no debe guardar datos del cliente"
    print(f"\nOK — prueba simulada superada. Archivos generados en {tmp}")


if __name__ == "__main__":
    main()
```

## `build_exe.py`

```python
"""Genera CorteOportunidades portable (Python, pandas y matplotlib van dentro).

El resultado no necesita Python, instalación ni permisos de administrador.
Normalmente lo compila GitHub Actions (.github/workflows/build.yml).
Para compilarlo a mano, en Windows y con Python instalado solo en esa máquina:

    pip install -r requirements.txt pyinstaller
    python build_exe.py

Resultado en dist/:
    CorteOportunidades/                   carpeta lista para copiar (exe + config + LEEME)
    CorteOportunidades-<so>.zip           la misma carpeta comprimida

PyInstaller no compila de forma cruzada: el .exe de Windows se genera en Windows.
"""
from __future__ import annotations

import os
import platform
import shutil
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
NOMBRE = "CorteOportunidades"

EXCLUIR = [  # módulos que arrastra el entorno pero el programa no usa
    "tkinter", "PySide6", "PyQt5", "PyQt6", "IPython", "jupyter", "notebook", "scipy",
    "pytest", "fitz", "pymupdf", "pymupdf4llm", "sqlalchemy", "numba", "pyarrow",
    "matplotlib.backends.backend_qtagg", "matplotlib.backends.backend_tkagg",
]


def etiqueta_so() -> str:
    if platform.system() == "Windows":
        return "windows-x64" if platform.machine().endswith("64") else "windows-x86"
    return f"{platform.system().lower()}-{platform.machine().lower()}"


def main() -> int:
    try:
        import PyInstaller.__main__ as pyinstaller
    except ImportError:
        print("Falta PyInstaller:  python -m pip install pyinstaller", file=sys.stderr)
        return 1

    dist, build = AQUI / "dist", AQUI / "build"
    opciones = [
        str(AQUI / "reporte.py"), "--name", NOMBRE, "--onefile", "--console",
        "--noconfirm", "--clean", "--paths", str(AQUI),
        "--distpath", str(build / "exe"), "--workpath", str(build), "--specpath", str(build),
        "--add-data", f"{AQUI / 'config.ejemplo.yaml'}{os.pathsep}.",
        "--hidden-import", "prueba_simulada", "--hidden-import", "openpyxl",
        *[x for m in EXCLUIR for x in ("--exclude-module", m)],
    ]
    if (AQUI / "icono.ico").exists():
        opciones += ["--icon", str(AQUI / "icono.ico")]
    pyinstaller.run(opciones)

    # Carpeta portable: el .exe junto a sus archivos de trabajo
    sufijo = ".exe" if sys.platform.startswith("win") else ""
    carpeta = dist / NOMBRE
    shutil.rmtree(carpeta, ignore_errors=True)
    (carpeta / "personal").mkdir(parents=True)
    shutil.copy(build / "exe" / (NOMBRE + sufijo), carpeta / (NOMBRE + sufijo))
    shutil.copy(AQUI / "config.ejemplo.yaml", carpeta / "config.ejemplo.yaml")
    shutil.copy(AQUI / "config.ejemplo.yaml", carpeta / "config.yaml")
    shutil.copy(AQUI / "LEEME.txt", carpeta / "LEEME.txt")
    (carpeta / "credenciales.env").write_text(
        "# Credenciales (no compartas este archivo)\n"
        "WHATSAPP_TOKEN=\n"
        "# Solo si en config.yaml usas origen: imap\n"
        "CORREO_PASSWORD=\n", encoding="utf-8")
    (carpeta / "personal" / "COPIA_AQUI_EL_DASHBOARD.txt").write_text(
        "Copia aquí tu Dashboard_OPORTUNIDADES...xlsx (solo se lee la hoja CRUCE)\n"
        "y revisa que el nombre coincida con 'personal_archivo' en config.yaml.\n", encoding="utf-8")

    zip_ = shutil.make_archive(str(dist / f"{NOMBRE}-{etiqueta_so()}"), "zip", dist, NOMBRE)
    print(f"\nListo:\n  {carpeta}\n  {zip_}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
```

## `LEEME.txt`

```text
CORTE OPORTUNIDADES MDY - versión portable
==========================================

No necesita instalación ni Python. Copia esta carpeta completa donde quieras
(por ejemplo C:\CorteOportunidades o un USB) en la PC donde está Thunderbird.

Contenido
---------
  CorteOportunidades.exe   el programa
  config.yaml              TU configuración (ábrelo con el Bloc de notas)
  credenciales.env         token de WhatsApp (y contraseña si usas IMAP)
  personal\                copia aquí el Dashboard_OPORTUNIDADES...xlsx (hoja CRUCE)
  config.ejemplo.yaml      copia de referencia, no se usa

Se crean solos al usarlo:
  salida\                  Excel descargado, corte.txt y las 2 imágenes
  historial.csv            acumulado para comparar contra el mes anterior
  procesados.json          correos ya enviados (para no repetir)
  log.txt                  registro de cada ejecución

Primeros pasos
--------------
1. config.yaml -> en "thunderbird_carpeta" pon la ruta de tu bandeja de Thunderbird:
   Thunderbird > Configuración de cuentas > Configuración del servidor >
   "Directorio local", y agrega /INBOX al final. Usa / en lugar de \.
2. Copia el dashboard a la carpeta personal\ (o cambia "personal_archivo").
3. Prueba sin enviar nada: abre una ventana de comandos en esta carpeta
   (en la barra de direcciones del Explorador escribe cmd y Enter) y ejecuta:
       CorteOportunidades.exe --prueba
   Revisa salida\corte.txt y las imágenes.
4. Pon el token en credenciales.env y los números en config.yaml (whatsapp).
5. Programa el envío automático cada 30 minutos (no requiere administrador):
       CorteOportunidades.exe --programar 30
   Para quitarlo:  CorteOportunidades.exe --desprogramar

Otras opciones
--------------
  CorteOportunidades.exe                  busca el último correo y envía el corte
  CorteOportunidades.exe --eml correo.eml --prueba
  CorteOportunidades.exe --archivo OPORTUNIDADES_..._14.xlsx --prueba
  CorteOportunidades.exe --reenviar       vuelve a enviar el último corte
  CorteOportunidades.exe --autoprueba     verifica el programa con datos inventados
  CorteOportunidades.exe --help

Notas
-----
- Windows puede mostrar "Windows protegió su PC" la primera vez porque el
  programa no está firmado: "Más información" > "Ejecutar de todas formas".
- Thunderbird debe estar abierto para que lleguen los correos nuevos.
- Si algo falla, revisa log.txt.
```

## `.github/workflows/build.yml`

```yaml
name: Build portable Windows

# Compila el ejecutable portable para Windows: Python, pandas y matplotlib van
# dentro, así que el PC de destino no necesita Python, instalación ni permisos
# de administrador. El .zip queda en "Artifacts" de cada ejecución; con una
# etiqueta v* (p. ej. v1.0.0) se publica en Releases.

on:
  push:
    branches: ["**"]
    tags: ["v*"]
  pull_request:
  workflow_dispatch:

permissions:
  contents: write

concurrency:
  group: build-${{ github.ref }}
  cancel-in-progress: true

jobs:
  windows:
    runs-on: windows-latest
    steps:
      - uses: actions/checkout@v4

      - uses: actions/setup-python@v5
        with:
          python-version: "3.12"

      - name: Instalar dependencias
        run: |
          python -m pip install --upgrade pip
          python -m pip install -r requirements.txt pyinstaller

      - name: Prueba simulada (con Python)
        run: python prueba_simulada.py

      - name: Construir ejecutable portable
        run: python build_exe.py

      # Con un PATH sin Python, para demostrar que el .exe no depende de él.
      - name: Autoprueba del ejecutable sin Python
        shell: pwsh
        run: |
          $exe = (Resolve-Path "dist\CorteOportunidades\CorteOportunidades.exe").Path
          $env:PATH = "C:\Windows\system32;C:\Windows"
          & $exe --version
          & $exe --autoprueba --sin-pausa
          if ($LASTEXITCODE -ne 0) { exit 1 }
          Get-ChildItem dist\*.zip | Format-Table Name, @{n="MB";e={[math]::Round($_.Length/1MB,1)}}

      - uses: actions/upload-artifact@v4
        with:
          name: CorteOportunidades-Windows
          path: dist/*.zip
          if-no-files-found: error

      - name: Publicar en Releases
        if: startsWith(github.ref, 'refs/tags/v')
        uses: softprops/action-gh-release@v2
        with:
          files: dist/*.zip
```
