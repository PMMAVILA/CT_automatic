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

__version__ = "1.2.0"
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
        if sup := graficos.imagen_supervisores(corte, salida / "corte_supervisores.png"):
            imagenes.append(sup)
        if eq := graficos.imagen_equipos(corte, salida / "corte_equipos.png", top):
            imagenes.append(eq)
    (salida / "corte.txt").write_text(texto, encoding="utf-8")
    detalle = op.detalle_equipos(corte)
    if not detalle.empty:   # utf-8-sig y ';' para que Excel en español lo abra bien
        detalle.to_csv(salida / "asesores_por_supervisor.csv", index=False, sep=";",
                       decimal=",", encoding="utf-8-sig")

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
