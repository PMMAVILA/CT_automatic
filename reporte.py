"""Corte automático de OPORTUNIDADES FC PREMIUM MDY.

Busca el correo con el asunto configurado, descarga el Excel adjunto, calcula
los indicadores del dashboard y envía el corte por WhatsApp (Cloud API de Meta).

Uso (igual con CorteOportunidades.exe en lugar de "python reporte.py"):
    python reporte.py                                  # abre la interfaz en el navegador
    python reporte.py --consola                        # flujo completo en la consola
    python reporte.py --prueba                         # todo menos el envío
    python reporte.py --archivo OPORTUNIDADES_..._20261118_14.xlsx --prueba
    python reporte.py --eml correo.eml --prueba
    python reporte.py --programar 30                   # tarea de Windows cada 30 min
    python reporte.py --desprogramar
    python reporte.py --autoprueba                     # prueba con datos inventados
    python reporte.py --confirmar                      # envía a los destinatarios el corte ya probado
    python reporte.py --descartar                      # no envía el corte pendiente

Con whatsapp.confirmar: true cada corte nuevo se envía primero a whatsapp.numero_prueba
y solo llega a los destinatarios después de confirmarlo.
"""
from __future__ import annotations

import argparse
import configparser
import email
import email.parser
import imaplib
import json
import os
import re
import shutil
import subprocess
import sys
import time
import traceback
from datetime import datetime, timedelta
from email.header import decode_header, make_header
from pathlib import Path

import requests
import yaml

import graficos
import oportunidades as op

__version__ = "1.9.1"
NOMBRE_TAREA = "Corte Oportunidades MDY"
CONGELADO = getattr(sys, "frozen", False)          # True cuando corre como .exe (PyInstaller)
# Carpeta de trabajo: junto al .exe (portable) o junto a este archivo.
BASE = Path(sys.executable).resolve().parent if CONGELADO else Path(__file__).resolve().parent
# Archivos empaquetados dentro del .exe (config.ejemplo.yaml).
RECURSOS = Path(getattr(sys, "_MEIPASS", BASE))
ESTADO = BASE / "procesados.json"   # Message-IDs ya enviados, para no repetir
PENDIENTE = BASE / "pendiente"      # corte enviado de prueba, esperando confirmación
ENVIOS = BASE / "envios.json"       # último acumulado enviado y avance de envíos a medias
TIPOS = {"acumulado": "mes", "dia": "dia"}   # tipo de corte → período que se calcula
NOMBRE_TIPO = {"acumulado": "Acumulado del mes", "dia": "Avance del día"}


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


def clave_proc(msg_id: str, tipo: str) -> str:
    """Un mismo correo puede enviarse como acumulado y como avance del día: se registra por tipo."""
    return f"{msg_id}#{tipo}"


def ya_procesado(msg_id: str, tipo: str, procesados: set[str]) -> bool:
    # registros de versiones anteriores (sin '#tipo') eran siempre el acumulado
    return clave_proc(msg_id, tipo) in procesados or (tipo == "acumulado" and msg_id in procesados)


def leer_envios() -> dict:
    try:
        return json.loads(ENVIOS.read_text(encoding="utf-8"))
    except (FileNotFoundError, ValueError):
        return {}


def guardar_envios(datos: dict) -> None:
    ENVIOS.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")


def registrar_envio(msg_id: str, tipo: str) -> None:
    guardar_estado(leer_estado() | {clave_proc(msg_id, tipo)})
    if tipo == "acumulado":                      # el acumulado va una vez por día
        guardar_envios({**leer_envios(), "acumulado": f"{datetime.now():%Y-%m-%d}"})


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


# Valores de thunderbird_carpeta que significan "búscala tú" (incluye la ruta de ejemplo)
_TB_AUTO = ("", "auto", "automatico", "automático")
_TB_EJEMPLO = ("TU_USUARIO", "xxxx.default")


def _es_auto(valor: str | None) -> bool:
    v = str(valor or "").strip()
    return v.lower() in _TB_AUTO or any(x in v for x in _TB_EJEMPLO)


def _perfiles_thunderbird(raiz: Path) -> list[Path]:
    """Carpetas de perfil: las de profiles.ini y las que haya en Profiles/."""
    perfiles: list[Path] = []
    ini = raiz / "profiles.ini"
    if ini.exists():
        cp = configparser.ConfigParser(strict=False, interpolation=None)
        try:
            cp.read(ini, encoding="utf-8")
        except configparser.Error:
            pass
        for sec in cp.sections():
            if cp.has_option(sec, "Path"):
                p = Path(cp.get(sec, "Path").replace("\\", "/"))
                perfiles.append(raiz / p if cp.get(sec, "IsRelative", fallback="1") == "1" else p)
    if (raiz / "Profiles").is_dir():
        perfiles += [p for p in (raiz / "Profiles").iterdir() if p.is_dir()]
    vistos, unicos = set(), []
    for p in perfiles:
        if p.is_dir() and (k := str(p.resolve()).lower()) not in vistos:
            vistos.add(k)
            unicos.append(p)
    return unicos


def _carpetas_de_cuentas(perfil: Path) -> list[Path]:
    """Carpetas locales de cada cuenta: ImapMail/*, Mail/* y las de prefs.js
    (cuando en la cuenta se cambió el 'Directorio local')."""
    dirs = [d for sub in ("ImapMail", "Mail") if (perfil / sub).is_dir()
            for d in (perfil / sub).iterdir() if d.is_dir()]
    prefs = perfil / "prefs.js"
    if prefs.exists():
        texto = prefs.read_text(encoding="utf-8", errors="ignore")
        for m in re.finditer(r'user_pref\("mail\.server\.server\d+\.directory",\s*"([^"]+)"\)', texto):
            d = Path(m[1].replace("\\\\", "/"))
            if d.is_dir():
                dirs.append(d)
    return dirs


def buscar_carpetas_thunderbird(raiz: Path | None = None) -> list[Path]:
    """Bandejas de Thunderbird en esta PC (archivos mbox con su índice .msf).
    Primero las carpetas cuyo nombre contiene "oportunidad", luego las INBOX."""
    if raiz is None:
        appdata = os.environ.get("APPDATA")
        raiz = Path(appdata) / "Thunderbird" if appdata else Path.home() / ".thunderbird"
    encontradas = []
    for perfil in _perfiles_thunderbird(raiz):
        for cuenta in _carpetas_de_cuentas(perfil):
            for msf in cuenta.rglob("*.msf"):
                mbox = msf.with_suffix("")
                nombre = mbox.name.lower()
                if mbox.is_file() and ("oportunidad" in nombre or nombre == "inbox"):
                    encontradas.append(mbox)
    vistas = {str(p.resolve()).lower(): p for p in encontradas}
    return sorted(vistas.values(), key=lambda p: ("oportunidad" not in p.name.lower(), str(p).lower()))


def guardar_carpeta_en_config(ruta_config: Path, carpeta: Path) -> bool:
    """Reemplaza la línea thunderbird_carpeta de config.yaml (conserva los comentarios)."""
    try:
        texto = ruta_config.read_text(encoding="utf-8")
    except OSError:
        return False
    valor = carpeta.as_posix().replace('"', '\\"')
    nuevo, n = re.subn(r'(?m)^(\s*thunderbird_carpeta:).*$', lambda m: f'{m[1]} "{valor}"', texto, count=1)
    if n:
        ruta_config.write_text(nuevo, encoding="utf-8")
    return bool(n)


def resolver_carpeta_thunderbird(c: dict, ruta_config: Path, interactivo_: bool) -> Path:
    """Devuelve la bandeja a leer. Si thunderbird_carpeta es 'auto' (o la ruta de
    ejemplo, o no existe) la busca en esta PC; con varias opciones pregunta cuál."""
    valor = c.get("thunderbird_carpeta")
    if not _es_auto(valor) and Path(str(valor)).expanduser().exists():
        return Path(str(valor)).expanduser()

    candidatas = buscar_carpetas_thunderbird()
    if not _es_auto(valor):
        print(f"No existe la carpeta de Thunderbird configurada: {valor}")
    if not candidatas:
        sys.exit("No encontré bandejas de Thunderbird en esta PC. Abre Thunderbird al menos una vez, "
                 "o pon la ruta a mano en 'thunderbird_carpeta' de config.yaml (ver LEEME.txt).")
    if len(candidatas) == 1 and _es_auto(valor):
        print(f"Bandeja de Thunderbird detectada: {candidatas[0]}")
        return candidatas[0]

    print("Bandejas de Thunderbird encontradas en esta PC:")
    for i, p in enumerate(candidatas, 1):
        print(f"  {i}. {p}  ({p.stat().st_size / 2**20:,.0f} MB)")
    if not interactivo_:
        sys.exit("Hay varias: copia la ruta de la correcta en 'thunderbird_carpeta' de config.yaml "
                 "(usa / en lugar de \\) o ejecuta el programa con doble clic para elegirla.")
    resp = input(f"¿Cuál es la bandeja donde llegan los correos de Oportunidades? (1-{len(candidatas)}): ").strip()
    if not resp.isdigit() or not 1 <= int(resp) <= len(candidatas):
        sys.exit("Opción no válida. Vuelve a ejecutar el programa.")
    elegida = candidatas[int(resp) - 1]
    if guardar_carpeta_en_config(ruta_config, elegida):
        print(f"Guardado en {ruta_config}: thunderbird_carpeta = {elegida.as_posix()}")
    else:
        print(f"No pude guardarla en {ruta_config}; ponla a mano en 'thunderbird_carpeta'.")
    return elegida


_BLOQUE_MBOX = 8 * 2**20        # se lee el mbox de atrás hacia adelante en bloques de 8 MB


def _mbox_al_reves(ruta: Path):
    """Mensajes crudos de un archivo mbox, del ÚLTIMO al primero, sin cargar el archivo entero.
    Thunderbird agrega los correos nuevos al final, así que el más reciente sale enseguida."""
    with ruta.open("rb") as f:
        pos = f.seek(0, 2)
        cola = b""                               # inicio aún incompleto del mensaje en curso
        while pos > 0:
            leer = min(_BLOQUE_MBOX, pos)
            pos -= leer
            f.seek(pos)
            bloque = f.read(leer) + cola
            fin = len(bloque)
            i = bloque.rfind(b"\nFrom ", 0, fin)
            while i != -1:
                yield bloque[i + 1:fin]
                fin = i
                i = bloque.rfind(b"\nFrom ", 0, fin)
            cola = bloque[:fin]
        if cola.startswith(b"From "):
            yield cola


def _encabezados(crudo: bytes):
    """Solo los encabezados de un mensaje mbox crudo (sin la línea 'From ')."""
    corte = crudo.find(b"\n") + 1
    fin = min((x for x in (crudo.find(b"\r\n\r\n", corte), crudo.find(b"\n\n", corte)) if x != -1),
              default=len(crudo))
    return email.parser.BytesHeaderParser().parsebytes(crudo[corte:fin]), crudo[corte:]


def _borrado(encab) -> bool:
    try:
        return bool(int(encab.get("X-Mozilla-Status", "0"), 16) & 0x0008)   # borrado en Thunderbird
    except ValueError:
        return False


def _mensajes_thunderbird(c: dict):
    """Correos de Thunderbird con el asunto buscado, del más reciente al más viejo.
    mbox: se recorre desde el final y solo se leen los encabezados hasta encontrarlo.
    maildir (un archivo por correo): por fecha de modificación, del más nuevo."""
    ruta = Path(c["thunderbird_carpeta"]).expanduser()
    if not ruta.exists():
        sys.exit(f"No existe la carpeta de Thunderbird: {ruta} (ver README).")
    asunto = c["asunto"].lower()
    inicio, revisados = time.time(), 0
    if ruta.is_dir():
        archivos = sorted((p for sub in ("cur", "new") if (ruta / sub).is_dir() for p in (ruta / sub).iterdir()),
                          key=lambda p: p.stat().st_mtime, reverse=True)
        crudos = (b"From -\n" + p.read_bytes() for p in archivos)
    else:
        print(f"Revisando la bandeja de Thunderbird ({ruta.stat().st_size / 2**20:,.0f} MB) desde el final...")
        crudos = _mbox_al_reves(ruta)
    for crudo in crudos:
        revisados += 1
        encab, cuerpo = _encabezados(crudo)
        if _borrado(encab) or asunto not in decodificar(encab["Subject"]).lower():
            continue
        print(f"Correo encontrado en {time.time() - inicio:.1f} s (revisados {revisados:,} correos).")
        yield email.message_from_bytes(cuerpo)
    print(f"Revisados {revisados:,} correos de Thunderbird en {time.time() - inicio:.1f} s.")


def _guardar_adjunto(msg, salida: Path, extensiones: tuple[str, ...]) -> Path | None:
    for parte in msg.walk():
        nombre = decodificar(parte.get_filename())
        if nombre and nombre.lower().endswith(extensiones):
            destino = salida / Path(nombre).name
            destino.write_bytes(parte.get_payload(decode=True))
            print(f"Adjunto guardado: {destino}\n  asunto: {decodificar(msg['Subject'])}")
            return destino
    return None


def descargar_adjunto(cfg: dict, salida: Path, eml: Path | None = None,
                      tipo: str = "acumulado") -> tuple[Path, str, str] | None:
    """Devuelve (ruta_excel, message_id, asunto) del correo más reciente no procesado para este
    tipo de corte. El corte pendiente de confirmación cuenta como procesado (su prueba ya salió)."""
    c = cfg["correo"]
    extensiones = tuple(e.lower() for e in c.get("extensiones", [".xlsx", ".xls"]))
    if eml:
        mensajes = [email.message_from_bytes(eml.read_bytes())]
    elif c.get("origen", "imap") == "thunderbird":
        mensajes = _mensajes_thunderbird(c)
    else:
        mensajes = _mensajes_imap(c)

    procesados = set() if eml else leer_estado()
    if not eml and (p := leer_pendiente()):
        procesados.add(clave_proc(p["msg_id"], p.get("tipo", "acumulado")))
    for msg in mensajes:
        msg_id = msg.get("Message-ID") or decodificar(msg["Subject"])
        if ya_procesado(msg_id, tipo, procesados):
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

    def enviar(self, texto: str, corto: str, imagenes: list[Path],
               numeros: list[str] | None = None) -> None:
        """Envía a 'numeros' (por defecto, a los destinatarios configurados)."""
        media = [self.subir_imagen(p) for p in imagenes]
        for numero in (self.cfg["destinatarios"] if numeros is None else numeros):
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

    def enviar_lotes(self, lotes, omitir: set[str] | None = None, progreso=None) -> None:
        """lotes = [(texto, corto, imagenes, destinos), ...]: cada grupo recibe su versión.
        omitir/progreso: claves '<lote>|<destino>|texto|imagenes' ya enviadas (para reintentos)."""
        import whatsapp_web
        omitir = omitir or set()
        for texto, corto, imagenes, destinos in lotes:
            for d in destinos:
                base = f"{whatsapp_web.clave_lote(texto)}|{d}"
                if f"{base}|texto" in omitir and (not imagenes or f"{base}|imagenes" in omitir):
                    continue
                self.enviar(texto, corto, imagenes, [d])
                if progreso:
                    progreso(f"{base}|texto")
                    if imagenes:
                        progreso(f"{base}|imagenes")


def cliente_whatsapp(cfg: dict):
    """whatsapp.metodo: web (WhatsApp Web automatizado, por defecto) o api (Cloud API de Meta)."""
    if str(cfg["whatsapp"].get("metodo", "web")).lower() == "api":
        return WhatsApp(cfg)
    import whatsapp_web
    return whatsapp_web.WhatsAppWeb(cfg, BASE)


# ------------------------------------------------------------- programación de envíos
def decidir_tipo(cfg: dict, ahora: datetime | None = None) -> str | None:
    """Qué corte toca enviar ahora según config 'programacion':
      - acumulado: desde la hora 'acumulado' (p. ej. 08:00), el primer envío del día es el
        acumulado del mes (una vez por día);
      - dia: entre 'dia_desde' y 'dia_hasta', cada corte nuevo va como avance del día;
      - fuera de esos horarios → None (no se envía nada).
    Sin programación activa siempre es el acumulado (como antes)."""
    prog = cfg.get("programacion") or {}
    if not prog.get("activa"):
        return "acumulado"
    ahora = ahora or datetime.now()
    hora, hoy = f"{ahora:%H:%M}", f"{ahora:%Y-%m-%d}"
    acum = str(prog.get("acumulado") or "").strip()
    if acum and hora >= acum.zfill(5) and leer_envios().get("acumulado") != hoy:
        return "acumulado"
    desde, hasta = str(prog.get("dia_desde") or "00:00").zfill(5), str(prog.get("dia_hasta") or "23:59").zfill(5)
    if desde <= hora <= hasta:
        return "dia"
    return None


def _enviar_con_avance(cfg: dict, lotes, clave: str) -> None:
    """Envía los lotes guardando qué parte (texto / imágenes) ya salió a cada destinatario:
    si algo falla y se reintenta, no se repite lo ya enviado."""
    envios = leer_envios()
    hechos = set((envios.get("parciales") or {}).get(clave, []))

    def progreso(parte: str) -> None:
        hechos.add(parte)
        datos = leer_envios()
        datos.setdefault("parciales", {})[clave] = sorted(hechos)
        guardar_envios(datos)

    if hechos:
        print(f"  Reintento: se omite lo que ya se había enviado ({len(hechos)} parte(s)).")
    try:
        cliente_whatsapp(cfg).enviar_lotes(lotes, omitir=hechos, progreso=progreso)
    except Exception:
        print("  Lo que sí se envió quedó registrado: al reintentar no se repite.")
        raise
    datos = leer_envios()
    (datos.get("parciales") or {}).pop(clave, None)
    guardar_envios(datos)


# ------------------------------------------------------ versiones por campaña
TODAS = "Todas"          # versión con todas las campañas (la de siempre)


def carpeta_variante(nombre: str) -> str:
    """'Clientes Premium' → 'clientes-premium' (subcarpeta de salida/ y de pendiente/)."""
    return re.sub(r"[^a-z0-9]+", "-", nombre.lower()).strip("-") or "campana"


def destinos_por_variante(cfg: dict) -> dict[str, list[str]]:
    """Agrupa los destinatarios por la versión que reciben. Cada destinatario es un texto
    (recibe todas las campañas) o {destino: ..., campana: "Clientes Premium"}."""
    campanas = list(cfg["excel"]["campanas"])
    grupos: dict[str, list[str]] = {}
    for d in cfg["whatsapp"].get("destinatarios") or []:
        if isinstance(d, dict):
            destino = str(d.get("destino") or d.get("numero") or "").strip()
            campana = str(d.get("campana") or TODAS).strip()
        else:
            destino, campana = str(d).strip(), TODAS
        if not destino:
            continue
        if campana.lower() in ("", "todas"):
            campana = TODAS
        elif campana not in campanas:
            sys.exit(f"El destinatario {destino} tiene la campaña '{campana}', que no existe. "
                     f"Usa una de: {', '.join(campanas)} (o Todas).")
        grupos.setdefault(campana, []).append(destino)
    return grupos


def armar_variante(df, momento, campanas: list[str], historial, carpeta: Path, r: dict,
                   solo: str | None = None, periodo: str = "mes") -> dict:
    """Texto, resumen e imágenes de una versión del corte (todas las campañas o una sola;
    acumulado del mes o avance del día)."""
    carpeta.mkdir(parents=True, exist_ok=True)
    for viejo in carpeta.glob("corte_*.png"):        # no mezclar imágenes de un corte anterior
        viejo.unlink()
    corte = op.calcular(df, momento, campanas, historial, solo=solo, periodo=periodo)
    top, top_m = r.get("top", 5), r.get("top_motivos", 3)
    texto = op.armar_texto(corte, top, top_m)
    imagenes = []
    if r.get("imagenes", True):
        imagenes = [graficos.imagen_resumen(corte, carpeta / "corte_resumen.png"),
                    graficos.imagen_ranking(corte, carpeta / "corte_ranking.png", top)]
        if sup := graficos.imagen_supervisores(corte, carpeta / "corte_supervisores.png"):
            imagenes.append(sup)
        modo = str(r.get("equipos", "completo")).lower()   # completo | top | no
        if modo == "completo":
            imagenes += graficos.imagenes_equipos_completos(corte, carpeta)
        elif modo == "top" and (eq := graficos.imagen_equipos(corte, carpeta / "corte_equipos.png", top)):
            imagenes.append(eq)
    (carpeta / "corte.txt").write_text(texto, encoding="utf-8")
    return {"corte": corte, "texto": texto, "corto": op.resumen_corto(corte), "imagenes": imagenes}


# ------------------------------------------------- envío de prueba y confirmación
def leer_pendiente() -> dict | None:
    try:
        return json.loads((PENDIENTE / "pendiente.json").read_text(encoding="utf-8"))
    except (FileNotFoundError, ValueError):
        return None


def _variantes_pendiente(p: dict) -> dict:
    """Versiones guardadas en el pendiente (formato anterior: una sola, 'Todas')."""
    if "variantes" in p:
        return p["variantes"]
    return {TODAS: {"texto": p["texto"], "corto": p["corto"], "imagenes": p.get("imagenes", [])}}


def guardar_pendiente(datos: dict, variantes: dict, grupos: dict[str, list[str]]) -> None:
    """Copia cada versión del corte (texto e imágenes) a PENDIENTE, para que confirmar envíe
    exactamente lo que se probó, a quienes se anunció, aunque 'salida' o la config cambien."""
    anterior = leer_pendiente()
    if anterior:
        print(f"Aviso: se reemplaza el corte pendiente sin confirmar ({anterior['asunto'] or anterior['msg_id']}).")
    shutil.rmtree(PENDIENTE, ignore_errors=True)
    PENDIENTE.mkdir(parents=True)
    guardadas = {}
    for nombre, v in variantes.items():
        carpeta = PENDIENTE / carpeta_variante(nombre) if nombre != TODAS else PENDIENTE
        carpeta.mkdir(parents=True, exist_ok=True)
        rel = []
        for img in v["imagenes"]:
            shutil.copy(img, carpeta / img.name)
            rel.append((carpeta / img.name).relative_to(PENDIENTE).as_posix())
        guardadas[nombre] = {"texto": v["texto"], "corto": v["corto"], "imagenes": rel}
    datos = {**datos, "variantes": guardadas, "grupos": grupos,
             "imagenes": guardadas.get(TODAS, next(iter(guardadas.values())))["imagenes"],
             "creado": f"{datetime.now():%Y-%m-%d %H:%M:%S}"}
    (PENDIENTE / "pendiente.json").write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")


def _cerrar_pendiente(p: dict) -> None:
    if p.get("registrar"):
        registrar_envio(p["msg_id"], p.get("tipo", "acumulado"))
    shutil.rmtree(PENDIENTE, ignore_errors=True)


def texto_de_prueba(texto: str, n_destinatarios: int, variante: str = TODAS, tipo: str = "acumulado") -> str:
    version = "todas las campañas" if variante == TODAS else f"solo {variante}"
    aviso = (f"🧪 *ENVÍO DE PRUEBA* ({NOMBRE_TIPO.get(tipo, tipo)} · {version}) — aún no se envió a nadie más.\n"
             f"Si está bien, confírmalo en la PC (en la interfaz o con CONFIRMAR_ENVIO.bat) y se enviará "
             f"a {n_destinatarios} destinatario(s).\n\n")
    return aviso + texto


def enviar_prueba(cfg: dict, variantes: dict, grupos: dict[str, list[str]], datos: dict) -> None:
    numero = str(cfg["whatsapp"].get("numero_prueba") or "").strip()
    if not numero:
        sys.exit("Falta whatsapp.numero_prueba en config.yaml (o pon whatsapp.confirmar: false).")
    guardar_pendiente(datos, variantes, grupos)
    tipo = datos.get("tipo", "acumulado")
    lotes = [(texto_de_prueba(variantes[v]["texto"], len(d), v, tipo), f"PRUEBA · {variantes[v]['corto']}",
              variantes[v]["imagenes"], [numero]) for v, d in grupos.items()]
    if len(lotes) > 1:
        print(f"  Tu número de prueba recibirá {len(lotes)} versiones (una por cada grupo de destinatarios).")
    _enviar_con_avance(cfg, lotes, f"prueba:{clave_proc(datos['msg_id'], tipo)}")
    versiones = ", ".join(grupos)
    print(f"\nEnvío de PRUEBA hecho a {numero} ({len(lotes)} versión(es): {versiones}). "
          "Revisa el WhatsApp de ese número.")


def confirmar_pendiente(cfg: dict) -> bool:
    """Envía a cada destinatario la versión del corte que se probó. True si envió algo.
    Un candado en pendiente/ evita que dos procesos (la tarea programada y la interfaz, o la
    confirmación automática y un clic en Confirmar) lo envíen dos veces."""
    p = leer_pendiente()
    if not p:
        print("No hay ningún corte pendiente de confirmar.")
        return False
    candado = PENDIENTE / "confirmando.lock"
    try:
        fd = os.open(candado, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(fd, f"{os.getpid()} {datetime.now():%Y-%m-%d %H:%M:%S}".encode())
        os.close(fd)
    except FileExistsError:
        if time.time() - candado.stat().st_mtime < 15 * 60:
            print("Este corte ya se está enviando desde otra ventana o tarea; no se envía de nuevo.")
            return False
        candado.write_text(f"{os.getpid()}", encoding="utf-8")   # candado viejo (proceso que murió)
    try:
        return _confirmar(cfg, p)
    finally:
        candado.unlink(missing_ok=True)


def _confirmar(cfg: dict, p: dict) -> bool:
    variantes = _variantes_pendiente(p)
    grupos = p.get("grupos") or destinos_por_variante(cfg)
    lotes = [(variantes[v]["texto"], variantes[v]["corto"], [PENDIENTE / x for x in variantes[v]["imagenes"]], d)
             for v, d in grupos.items() if v in variantes and d]
    _enviar_con_avance(cfg, lotes, f"confirmar:{clave_proc(p['msg_id'], p.get('tipo', 'acumulado'))}")
    _cerrar_pendiente(p)
    n = sum(len(d) for *_, d in lotes)
    print(f"Confirmado: se envió '{p['asunto'] or p['msg_id']}' a {n} destinatario(s).")
    return True


def minutos_auto(cfg: dict) -> float:
    """whatsapp.auto_confirmar_min: minutos tras la prueba para enviar solo si nadie confirma (0 = nunca)."""
    try:
        return max(0.0, float(cfg.get("whatsapp", {}).get("auto_confirmar_min", 5)))
    except (TypeError, ValueError):
        return 5.0


def vence_pendiente(cfg: dict, p: dict | None = None) -> datetime | None:
    """Cuándo se envía solo el corte pendiente (None si no hay o está desactivado)."""
    p = p or leer_pendiente()
    n = minutos_auto(cfg)
    if not p or not n:
        return None
    try:
        return datetime.strptime(p["creado"], "%Y-%m-%d %H:%M:%S") + timedelta(minutes=n)
    except (KeyError, ValueError):
        return None


MAX_INTENTOS_AUTO = 3


def permitir_intento_auto(p: dict | None = None) -> bool:
    """Cuenta los envíos automáticos de un mismo pendiente: si fallan, no reintentar sin fin
    (la interfaz revisa cada 15 s). Tras MAX_INTENTOS_AUTO queda esperando a que lo confirmes."""
    p = p or leer_pendiente()
    if not p:
        return False
    n = int(p.get("auto_intentos", 0))
    if n >= MAX_INTENTOS_AUTO:
        return False
    p["auto_intentos"] = n + 1
    (PENDIENTE / "pendiente.json").write_text(json.dumps(p, ensure_ascii=False, indent=2), encoding="utf-8")
    return True


def auto_confirmar_si_vencio(cfg: dict) -> bool:
    """Si la prueba lleva más de auto_confirmar_min sin confirmarse ni descartarse, se envía."""
    vence = vence_pendiente(cfg)
    if vence and datetime.now() >= vence:
        if not permitir_intento_auto():
            print(f"El envío automático ya falló {MAX_INTENTOS_AUTO} veces: queda pendiente hasta que lo "
                  "confirmes o descartes.")
            return False
        print(f"Pasaron {minutos_auto(cfg):g} min sin confirmación: se envía automáticamente a los destinatarios.")
        return confirmar_pendiente(cfg)
    return False


def esperar_y_auto_confirmar(cfg: dict) -> None:
    """Tras la prueba (tarea programada, sin interfaz): espera hasta auto_confirmar_min. Si en ese
    tiempo se confirma o descarta (interfaz, CONFIRMAR_ENVIO.bat, DESCARTAR_ENVIO.bat), termina;
    si no, lo envía solo."""
    p = leer_pendiente()
    vence = vence_pendiente(cfg, p)
    if not vence:
        return
    print(f"Si no lo confirmas o descartas, se enviará solo a las {vence:%H:%M}.", flush=True)
    while datetime.now() < vence:
        time.sleep(max(0.2, min(10.0, (vence - datetime.now()).total_seconds())))
        actual = leer_pendiente()
        if not actual or actual.get("creado") != p.get("creado"):
            print("El corte ya se confirmó, descartó o reemplazó. No se envía automáticamente.")
            return
    auto_confirmar_si_vencio(cfg)


def descartar_pendiente() -> None:
    p = leer_pendiente()
    if not p:
        print("No hay ningún corte pendiente de confirmar.")
        return
    _cerrar_pendiente(p)          # queda como procesado: no se vuelve a probar
    print(f"Descartado: '{p['asunto'] or p['msg_id']}' no se enviará.")


def interactivo(args: argparse.Namespace) -> bool:
    """Hay alguien frente a la consola (doble clic o cmd), no una tarea programada."""
    return not args.sin_pausa and sys.stdin is not None and sys.stdin.isatty()


def preguntar_confirmacion(cfg: dict) -> None:
    n = len(cfg["whatsapp"]["destinatarios"])
    resp = input(f"\n¿La prueba se ve bien? S = enviar a {n} destinatario(s) · D = descartar · "
                 "Enter = dejar pendiente: ").strip().lower()
    if resp in ("s", "si", "sí"):
        confirmar_pendiente(cfg)
    elif resp == "d":
        descartar_pendiente()
    else:
        print("Queda pendiente. Para enviarlo: CorteOportunidades.exe --confirmar "
              "(o doble clic en CONFIRMAR_ENVIO.bat).")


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
    ap.add_argument("--confirmar", action="store_true", help="enviar a los destinatarios el corte ya probado")
    ap.add_argument("--descartar", action="store_true", help="no enviar el corte pendiente de confirmación")
    ap.add_argument("--programar", type=int, metavar="MIN", help="crear tarea de Windows cada MIN minutos")
    ap.add_argument("--desprogramar", action="store_true", help="eliminar la tarea de Windows")
    ap.add_argument("--autoprueba", action="store_true", help="prueba completa con datos inventados")
    ap.add_argument("--sin-pausa", action="store_true", help="no esperar Enter al terminar (tareas programadas)")
    ap.add_argument("--interfaz", action="store_true", help="abrir la interfaz en el navegador (lo mismo que doble clic)")
    ap.add_argument("--consola", action="store_true", help="ejecutar el flujo en la consola, sin interfaz")
    ap.add_argument("--sin-espera", action="store_true",
                    help="tras la prueba no esperar la confirmación automática (lo usa la interfaz)")
    ap.add_argument("--tipo", choices=["auto", "acumulado", "dia"], default="auto",
                    help="acumulado del mes, avance del día, o auto (según 'programacion' en config.yaml)")
    ap.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return ap.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    args = argumentos(argv)
    cargar_credenciales(BASE / "credenciales.env")
    cfg = cargar_config(args.config)
    if not (args.confirmar or args.descartar or args.prueba):
        auto_confirmar_si_vencio(cfg)          # una prueba vieja sin respuesta: se envía ya
    if args.confirmar:
        confirmar_pendiente(cfg)
        return
    if args.descartar:
        descartar_pendiente()
        return
    e, r = cfg["excel"], cfg["reporte"]
    salida = ruta_local(r.get("carpeta_salida", "salida"))
    salida.mkdir(parents=True, exist_ok=True)

    manual = bool(args.archivo or args.eml or args.prueba or args.reenviar)
    tipo = args.tipo if args.tipo != "auto" else decidir_tipo(cfg)
    if tipo is None:
        if not manual:
            prog = cfg.get("programacion") or {}
            print(f"Fuera del horario de envío (avance del día de {prog.get('dia_desde', '00:00')} a "
                  f"{prog.get('dia_hasta', '23:59')}). Nada que hacer.")
            return
        tipo = "acumulado"
    periodo = TIPOS[tipo]
    print(f"Tipo de corte: {NOMBRE_TIPO[tipo]}")

    msg_id, asunto = None, ""
    if args.archivo:
        excel = args.archivo
    else:
        if args.reenviar:
            ESTADO.unlink(missing_ok=True)
            shutil.rmtree(PENDIENTE, ignore_errors=True)
        if not args.eml and cfg["correo"].get("origen", "imap") == "thunderbird":
            cfg["correo"]["thunderbird_carpeta"] = str(
                resolver_carpeta_thunderbird(cfg["correo"], args.config, interactivo(args)))
        encontrado = descargar_adjunto(cfg, salida, args.eml, tipo)
        if not encontrado:
            print("No hay correos nuevos con Excel adjunto. Nada que hacer.")
            if p := leer_pendiente():
                print(f"Pendiente de confirmar desde {p['creado']}: {p['asunto'] or p['msg_id']}\n"
                      "  → CorteOportunidades.exe --confirmar  (o --descartar)")
                if interactivo(args):
                    preguntar_confirmacion(cfg)
            return
        excel, msg_id, asunto = encontrado

    personal = op.cargar_personal(ruta_local(e.get("personal_archivo")), e.get("personal_hoja", "CRUCE"))
    if personal.empty:
        print("Aviso: no se cargó la planilla de personal; los asesores saldrán con su código.")
    df = op.cargar_base(excel, e.get("hoja", "BASE"))
    df = op.asignar_campana(df, personal, e["campanas"])
    historial = op.actualizar_historial(df, ruta_local(r.get("historial", "historial.csv")))
    momento = op.hora_de_corte(excel, df, asunto)
    campanas = list(e["campanas"])
    grupos = destinos_por_variante(cfg)
    # Siempre la versión con todas las campañas (en salida/) y una por campaña (salida/<campaña>/)
    variantes = {TODAS: armar_variante(df, momento, campanas, historial, salida, r, periodo=periodo)}
    for camp in campanas:
        variantes[camp] = armar_variante(df, momento, campanas, historial,
                                         salida / carpeta_variante(camp), r, solo=camp, periodo=periodo)
    (salida / "tipo.txt").write_text(tipo, encoding="utf-8")
    corte, texto = variantes[TODAS]["corte"], variantes[TODAS]["texto"]
    detalle = op.detalle_equipos(corte)
    if not detalle.empty:   # utf-8-sig y ';' para que Excel en español lo abra bien
        detalle.to_csv(salida / "asesores_por_supervisor.csv", index=False, sep=";",
                       decimal=",", encoding="utf-8-sig")

    print("\n" + "-" * 50 + "\n" + texto + "\n" + "-" * 50)
    for p in variantes[TODAS]["imagenes"]:
        print(f"Imagen: {p}")
    print("Versiones por campaña en: " + ", ".join(str(salida / carpeta_variante(c)) for c in campanas))
    for v, d in grupos.items():
        print(f"  {v}: {len(d)} destinatario(s)")

    if args.prueba:
        print("\nModo prueba: no se envió nada por WhatsApp.")
        return
    if not grupos:
        sys.exit("No hay destinatarios configurados (whatsapp.destinatarios).")

    registrar = bool(msg_id) and not args.eml        # con --eml/--archivo no se marca procesado
    clave_msg = msg_id or asunto or str(excel)
    if not cfg["whatsapp"].get("confirmar", False):
        _enviar_con_avance(cfg, [(variantes[v]["texto"], variantes[v]["corto"], variantes[v]["imagenes"], d)
                                 for v, d in grupos.items()], f"envio:{clave_proc(clave_msg, tipo)}")
        if registrar:
            registrar_envio(msg_id, tipo)
        return

    enviar_prueba(cfg, {v: variantes[v] for v in variantes}, grupos,
                  {"msg_id": clave_msg, "asunto": asunto, "registrar": registrar, "tipo": tipo,
                   "corte": f"{corte.corte:%Y-%m-%d %H:%M}"})
    if interactivo(args):
        preguntar_confirmacion(cfg)
    else:
        print("Queda pendiente de confirmación: CorteOportunidades.exe --confirmar  (o --descartar)")
        if args.sin_pausa and not args.sin_espera:   # tarea programada: espera y envía solo
            esperar_y_auto_confirmar(cfg)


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
        elif args.interfaz or len(sys.argv) == 1:      # doble clic sin opciones → interfaz
            import interfaz
            interfaz.abrir(args.config)
            args.sin_pausa = True                       # la interfaz ya se cerró: no pedir Enter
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
