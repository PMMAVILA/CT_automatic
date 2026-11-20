"""Interfaz local del Corte de Oportunidades (se abre en el navegador).

Un servidor HTTP mínimo (solo biblioteca estándar) escucha en 127.0.0.1 en un
puerto libre y abre la página en el navegador predeterminado. No se publica en
la red: solo esta PC puede abrirla, y cada petición a la API debe traer el token
de la sesión en la cabecera X-Token (así otra página web no puede usarla).

Las acciones llaman a reporte.main() con las mismas opciones que la consola, de a
una por vez, y su salida se muestra en la página y queda en log.txt.
"""
from __future__ import annotations

import contextlib
import json
import os
import re
import secrets
import subprocess
import sys
import threading
import time
import traceback
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import yaml

import reporte

INACTIVIDAD_MAX = 180          # segundos sin noticias de la página → el programa se cierra
_PNG = re.compile(r"^[\w.-]+\.png$")
ORDEN_IMAGENES = ["corte_resumen.png", "corte_ranking.png", "corte_supervisores.png", "corte_equipos.png"]


def _ordenar(nombres) -> list[str]:
    return sorted(nombres, key=lambda n: (ORDEN_IMAGENES.index(n) if n in ORDEN_IMAGENES else 99, n))


# ------------------------------------------------------------- trabajo en curso
class Trabajo:
    """La acción en ejecución (solo una a la vez) y su salida."""

    def __init__(self):
        self.lock = threading.Lock()
        self.accion = ""
        self.lineas: list[str] = []
        self.en_curso = False
        self.ok: bool | None = None
        self.inicio = self.fin = None

    def estado(self, desde: int = 0) -> dict:
        with self.lock:
            return {"accion": self.accion, "en_curso": self.en_curso, "ok": self.ok,
                    "lineas": self.lineas[desde:], "total": len(self.lineas),
                    "inicio": self.inicio, "fin": self.fin}

    def agregar(self, texto: str) -> None:
        with self.lock:
            partes = texto.split("\n")
            if self.lineas and not self._cerrada:
                self.lineas[-1] += partes.pop(0)
            self.lineas += partes
            self._cerrada = texto.endswith("\n")
            if self._cerrada and self.lineas and self.lineas[-1] == "":
                self.lineas.pop()

    _cerrada = True


class _Captura:
    """stdout durante una acción: a la página y a la salida anterior (consola + log.txt)."""

    def __init__(self, trabajo: Trabajo, anterior):
        self.trabajo, self.anterior = trabajo, anterior

    def write(self, texto: str) -> int:
        self.trabajo.agregar(texto)
        try:
            self.anterior.write(texto)
        except Exception:
            pass
        return len(texto)

    def flush(self):
        try:
            self.anterior.flush()
        except Exception:
            pass


# Acción de la página → opciones de reporte.main()
ACCIONES = {
    "generar":   ["--prueba"],          # arma el corte sin enviar nada
    "ejecutar":  [],                    # flujo normal (con confirmar: true → envío de prueba)
    "confirmar": ["--confirmar"],
    "descartar": ["--descartar"],
    "reenviar":  ["--reenviar"],
}
OTRAS = ("autoprueba", "programar", "desprogramar", "vincular")


class App:
    def __init__(self, ruta_config: Path):
        self.ruta_config = Path(ruta_config)
        self.token = secrets.token_urlsafe(24)
        self.trabajo = Trabajo()
        self.ultimo_contacto = time.time()
        self.servidor: ThreadingHTTPServer | None = None
        self.cerrar = threading.Event()

    # ------------------------------------------------------------ config
    def config(self) -> dict:
        try:
            return reporte.cargar_config(self.ruta_config)
        except SystemExit:                       # primera vez: se creó desde la plantilla
            if self.ruta_config.exists():
                return reporte.cargar_config(self.ruta_config)
            raise

    def salida(self, cfg: dict) -> Path:
        return reporte.ruta_local(cfg.get("reporte", {}).get("carpeta_salida", "salida"))

    def _credencial(self, clave: str) -> bool:
        reporte.cargar_credenciales(reporte.BASE / "credenciales.env")
        return bool(os.environ.get(clave))

    def estado(self) -> dict:
        cfg = self.config()
        c, w, e = cfg.get("correo", {}), cfg.get("whatsapp", {}), cfg.get("excel", {})
        salida = self.salida(cfg)
        corte_txt = salida / "corte.txt"
        pend = reporte.leer_pendiente()
        personal = reporte.ruta_local(e.get("personal_archivo"))
        metodo = str(w.get("metodo", "web")).lower()
        prog = cfg.get("programacion") or {}
        tipo_txt = salida / "tipo.txt"
        vinculado = None
        if metodo != "api":
            import whatsapp_web
            vinculado = whatsapp_web.WhatsAppWeb(cfg, reporte.BASE).vinculado()
        ww = cfg.get("whatsapp_web") or {}
        return {
            "version": reporte.__version__,
            "carpeta": str(reporte.BASE),
            "config": {
                "origen": c.get("origen", "imap"),
                "thunderbird_carpeta": c.get("thunderbird_carpeta", ""),
                "thunderbird_auto": reporte._es_auto(c.get("thunderbird_carpeta")),
                "servidor_imap": c.get("servidor_imap", ""), "usuario": c.get("usuario", ""),
                "personal_archivo": e.get("personal_archivo", ""),
                "personal_existe": bool(personal and personal.exists()),
                "phone_number_id": str(w.get("phone_number_id", "")),
                "numero_prueba": str(w.get("numero_prueba", "") or ""),
                "destinatarios": [_destinatario(x) for x in w.get("destinatarios", []) or []],
                "campanas": list(e.get("campanas") or {}),
                "confirmar": bool(w.get("confirmar", False)),
                "auto_confirmar_min": reporte.minutos_auto(cfg),
                "modo": w.get("modo", "texto"),
                "metodo": "api" if metodo == "api" else "web",
                "vinculado": vinculado,
                "visible": bool(ww.get("visible", True)),
                "segundo_plano": bool(ww.get("segundo_plano", True)),
                "token": self._credencial("WHATSAPP_TOKEN"),
                "password": self._credencial("CORREO_PASSWORD"),
            },
            "pendiente": pend and {**{k: pend.get(k) for k in ("asunto", "corte", "creado")},
                                   "tipo": pend.get("tipo", "acumulado"),
                                   "vence": (lambda v: f"{v:%Y-%m-%d %H:%M:%S}" if v else None)(
                                       reporte.vence_pendiente(cfg, pend)),
                                   "grupos": pend.get("grupos") or {},
                                   "variantes": [{"nombre": n, "texto": v["texto"],
                                                  "imagenes": [f"pendiente/{x}" for x in v["imagenes"]]}
                                                 for n, v in reporte._variantes_pendiente(pend).items()]},
            "ultimo": {
                "texto": corte_txt.read_text(encoding="utf-8") if corte_txt.exists() else None,
                "fecha": (f"{datetime.fromtimestamp(corte_txt.stat().st_mtime):%d/%m/%Y %H:%M}"
                          if corte_txt.exists() else None),
                "variantes": self._variantes_salida(salida, list(e.get("campanas") or {})),
                "csv": (salida / "asesores_por_supervisor.csv").exists() if salida.exists() else False,
                "tipo": tipo_txt.read_text(encoding="utf-8").strip() if tipo_txt.exists() else "acumulado",
            },
            "enviados": len(reporte.leer_estado()),
            "programacion": {"activa": bool(prog.get("activa")), "acumulado": str(prog.get("acumulado") or "08:00"),
                             "dia_desde": str(prog.get("dia_desde") or "09:00"),
                             "dia_hasta": str(prog.get("dia_hasta") or "22:00"),
                             "ahora": reporte.decidir_tipo(cfg) if prog.get("activa") else "acumulado",
                             "ultimo_acumulado": reporte.leer_envios().get("acumulado")},
            "tarea": self.tarea_programada(),
            "trabajo": self.trabajo.estado(len(self.trabajo.lineas)),
        }

    @staticmethod
    def _variantes_salida(salida: Path, campanas: list[str]) -> list[dict]:
        """Versiones del último corte generado: todas las campañas (salida/) y una por campaña."""
        res = []
        for nombre, carpeta in [(reporte.TODAS, salida)] + [(c, salida / reporte.carpeta_variante(c)) for c in campanas]:
            txt = carpeta / "corte.txt"
            if not txt.exists():
                continue
            rel = "" if carpeta == salida else carpeta.name + "/"
            res.append({"nombre": nombre, "texto": txt.read_text(encoding="utf-8"),
                        "imagenes": [f"salida/{rel}{n}" for n in _ordenar(x.name for x in carpeta.glob("corte_*.png"))]})
        return res

    def guardar_config(self, datos: dict) -> None:
        """Guarda los campos de la página en config.yaml y las claves en credenciales.env."""
        cfg = self.config()
        c, w, e = cfg.setdefault("correo", {}), cfg.setdefault("whatsapp", {}), cfg.setdefault("excel", {})
        texto = lambda k: str(datos.get(k, "")).strip()
        if "origen" in datos:
            c["origen"] = "imap" if datos["origen"] == "imap" else "thunderbird"
        if "thunderbird_carpeta" in datos:
            c["thunderbird_carpeta"] = texto("thunderbird_carpeta").replace("\\", "/") or "auto"
        for k in ("servidor_imap", "usuario"):
            if k in datos:
                c[k] = texto(k)
        if "personal_archivo" in datos:
            e["personal_archivo"] = texto("personal_archivo").replace("\\", "/")
        from whatsapp_web import limpiar_destino     # número → solo dígitos; nombre de grupo → tal cual
        if "phone_number_id" in datos:
            w["phone_number_id"] = texto("phone_number_id")
        if "numero_prueba" in datos:
            w["numero_prueba"] = limpiar_destino(texto("numero_prueba"))
        if "destinatarios" in datos:
            nums = datos["destinatarios"]
            nums = nums if isinstance(nums, list) else str(nums).splitlines()
            lista = []
            for n in nums:
                d = _destinatario(n)
                destino = limpiar_destino(d["destino"])
                if not destino:
                    continue
                campana = d["campana"] if d["campana"] in (e.get("campanas") or {}) else reporte.TODAS
                lista.append(destino if campana == reporte.TODAS else {"destino": destino, "campana": campana})
            w["destinatarios"] = lista
        if "metodo" in datos:
            w["metodo"] = "api" if datos["metodo"] == "api" else "web"
        if "visible" in datos:
            cfg.setdefault("whatsapp_web", {})["visible"] = bool(datos["visible"])
        if "segundo_plano" in datos:
            cfg.setdefault("whatsapp_web", {})["segundo_plano"] = bool(datos["segundo_plano"])
        if "auto_confirmar_min" in datos:
            try:
                w["auto_confirmar_min"] = max(0, min(240, int(float(datos["auto_confirmar_min"] or 0))))
            except (TypeError, ValueError):
                pass
        if "confirmar" in datos:
            w["confirmar"] = bool(datos["confirmar"])
        if isinstance(datos.get("programacion"), dict):
            pg = datos["programacion"]
            hora = lambda v, d: v if re.fullmatch(r"\d{1,2}:\d{2}", str(v or "")) else d
            cfg["programacion"] = {"activa": bool(pg.get("activa")),
                                   "acumulado": hora(pg.get("acumulado"), "08:00").zfill(5),
                                   "dia_desde": hora(pg.get("dia_desde"), "09:00").zfill(5),
                                   "dia_hasta": hora(pg.get("dia_hasta"), "22:00").zfill(5)}
        if "modo" in datos:
            w["modo"] = "plantilla" if datos["modo"] == "plantilla" else "texto"

        cabecera = ("# Configuración del Corte de Oportunidades (editada desde la interfaz).\n"
                    "# La explicación de cada campo está en config.ejemplo.yaml.\n"
                    "# Las contraseñas y tokens NO van aquí: van en credenciales.env.\n\n")
        self.ruta_config.write_text(cabecera + yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False),
                                    encoding="utf-8")
        for clave, campo in (("WHATSAPP_TOKEN", "token"), ("CORREO_PASSWORD", "password")):
            if texto(campo):
                guardar_credencial(reporte.BASE / "credenciales.env", clave, texto(campo))
                os.environ[clave] = texto(campo)

    # ------------------------------------------------------------ confirmación automática
    def revisar_auto_confirmar(self) -> bool:
        """Si la prueba pendiente pasó auto_confirmar_min sin respuesta, la confirma (como el botón).
        El candado de reporte.confirmar_pendiente evita duplicar si la tarea programada también lo hace."""
        try:
            vence = reporte.vence_pendiente(self.config())
        except Exception:
            return False
        if not vence or datetime.now() < vence or self.trabajo.en_curso:
            return False
        if not reporte.permitir_intento_auto():          # ya falló varias veces: esperar al usuario
            return False
        ok, _ = self.lanzar("confirmar")
        if ok:
            print("Pasó el tiempo sin confirmación: se envía el corte automáticamente.", flush=True)
        return ok

    # ------------------------------------------------------------ tarea programada
    def tarea_programada(self) -> bool | None:
        if os.name != "nt":
            return None
        try:
            r = subprocess.run(["schtasks", "/Query", "/TN", reporte.NOMBRE_TAREA],
                               capture_output=True, creationflags=0x08000000)  # sin ventana
            return r.returncode == 0
        except OSError:
            return None

    # ------------------------------------------------------------ acciones
    def lanzar(self, accion: str, extra: dict | None = None) -> tuple[bool, str]:
        if accion not in (*ACCIONES, *OTRAS):
            return False, "Acción desconocida"
        t = self.trabajo
        with t.lock:
            if t.en_curso:
                return False, f"Ya hay una acción en curso ({t.accion})."
            t.accion, t.lineas, t.en_curso, t.ok = accion, [], True, None
            t.inicio, t.fin, t._cerrada = f"{datetime.now():%H:%M:%S}", None, True
        threading.Thread(target=self._correr, args=(accion, extra or {}), daemon=True).start()
        return True, "ok"

    def _correr(self, accion: str, extra: dict) -> None:
        t = self.trabajo
        ok = True
        guardado = (reporte.ESTADO, reporte.PENDIENTE, reporte.ENVIOS)     # la autoprueba los cambia
        try:
            with contextlib.redirect_stdout(_Captura(t, sys.stdout)), \
                    contextlib.redirect_stderr(_Captura(t, sys.stderr)):
                print(f"===== {datetime.now():%Y-%m-%d %H:%M:%S} · {accion} (interfaz) =====")
                try:
                    if accion == "autoprueba":
                        import prueba_simulada
                        prueba_simulada.main()
                    elif accion == "programar":
                        reporte.programar(int(extra.get("minutos") or 30))
                    elif accion == "desprogramar":
                        reporte.desprogramar()
                    elif accion == "vincular":
                        import whatsapp_web
                        whatsapp_web.WhatsAppWeb(self.config(), reporte.BASE).vincular()
                    else:
                        # --sin-pausa: nunca preguntar por consola; la página tiene sus botones
                        tipo = extra.get("tipo")
                        extra_tipo = ["--tipo", tipo] if tipo in ("acumulado", "dia", "auto") and \
                            accion in ("generar", "ejecutar", "reenviar") else []
                        # --sin-espera: la confirmación automática la lleva la interfaz (revisar_auto_confirmar)
                        reporte.main(["--config", str(self.ruta_config), "--sin-pausa", "--sin-espera",
                                      *ACCIONES[accion], *extra_tipo])
                except SystemExit as e:
                    if e.code not in (None, 0):
                        print(e.code if isinstance(e.code, str) else f"Terminó con código {e.code}")
                        ok = False
                except Exception:
                    traceback.print_exc()
                    ok = False
        finally:
            reporte.ESTADO, reporte.PENDIENTE, reporte.ENVIOS = guardado
            with t.lock:
                t.en_curso, t.ok, t.fin = False, ok, f"{datetime.now():%H:%M:%S}"


def _destinatario(x) -> dict:
    """'51987…' o {destino, campana} → {destino, campana} (campana 'Todas' si no tiene)."""
    if isinstance(x, dict):
        return {"destino": str(x.get("destino") or x.get("numero") or "").strip(),
                "campana": str(x.get("campana") or reporte.TODAS).strip() or reporte.TODAS}
    return {"destino": str(x).strip(), "campana": reporte.TODAS}


def guardar_credencial(ruta: Path, clave: str, valor: str) -> None:
    """Agrega o reemplaza CLAVE=valor en credenciales.env, conservando lo demás."""
    lineas = ruta.read_text(encoding="utf-8-sig").splitlines() if ruta.exists() else []
    nueva, puesta = f"{clave}={valor}", False
    for i, linea in enumerate(lineas):
        if re.match(rf"\s*{clave}\s*=", linea):
            lineas[i], puesta = nueva, True
    if not puesta:
        lineas.append(nueva)
    ruta.write_text("\n".join(lineas) + "\n", encoding="utf-8")


# ------------------------------------------------------------------ servidor
def _manejador(app: App):
    class Manejador(BaseHTTPRequestHandler):
        def log_message(self, *a):          # sin ruido en la consola
            pass

        # -------------------------------------------------- respuestas
        def _enviar(self, codigo: int, cuerpo: bytes, tipo: str, extra: dict | None = None):
            self.send_response(codigo)
            self.send_header("Content-Type", tipo)
            self.send_header("Content-Length", str(len(cuerpo)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            for k, v in (extra or {}).items():
                self.send_header(k, v)
            self.end_headers()
            self.wfile.write(cuerpo)

        def _json(self, datos, codigo: int = 200):
            self._enviar(codigo, json.dumps(datos, ensure_ascii=False, default=str).encode(),
                         "application/json; charset=utf-8")

        def _autorizado(self, query: dict) -> bool:
            token = self.headers.get("X-Token") or (query.get("t") or [""])[0]
            return secrets.compare_digest(token, app.token)

        def _cuerpo(self) -> dict:
            n = int(self.headers.get("Content-Length") or 0)
            try:
                return json.loads(self.rfile.read(n) or b"{}") if n else {}
            except ValueError:
                return {}

        # -------------------------------------------------- rutas
        def do_GET(self):
            u = urlparse(self.path)
            q = parse_qs(u.query)
            if u.path == "/":
                if not self._autorizado(q):
                    return self._enviar(403, "Abre el programa de nuevo para entrar.".encode(),
                                        "text/plain; charset=utf-8")
                html = (reporte.RECURSOS / "interfaz.html").read_text(encoding="utf-8")
                html = html.replace("__TOKEN__", app.token)
                return self._enviar(200, html.encode(), "text/html; charset=utf-8",
                                    {"Content-Security-Policy": "default-src 'self'; img-src 'self' data:; "
                                     "style-src 'self' 'unsafe-inline'; script-src 'self' 'unsafe-inline'"})
            if not self._autorizado(q):
                return self._json({"error": "no autorizado"}, 403)
            app.ultimo_contacto = time.time()
            if u.path == "/api/estado":
                try:
                    return self._json(app.estado())
                except Exception as e:  # config.yaml mal escrito, etc.
                    return self._json({"error": f"{type(e).__name__}: {e}"}, 500)
            if u.path == "/api/trabajo":
                return self._json(app.trabajo.estado(int((q.get("desde") or ["0"])[0])))
            if u.path == "/api/thunderbird":
                return self._json([{"ruta": p.as_posix(), "mb": round(p.stat().st_size / 2**20, 1)}
                                   for p in reporte.buscar_carpetas_thunderbird()])
            if u.path == "/api/log":
                ruta = reporte.BASE / "log.txt"
                lineas = ruta.read_text(encoding="utf-8", errors="replace").splitlines()[-400:] if ruta.exists() else []
                return self._json({"lineas": lineas})
            if u.path == "/api/latido":
                return self._json({"ok": True})
            m = re.fullmatch(r"/img/(salida|pendiente)/(?:([a-z0-9-]+)/)?([^/]+)", u.path)
            if m and _PNG.match(m[3]):
                carpeta = app.salida(app.config()) if m[1] == "salida" else reporte.PENDIENTE
                ruta = (carpeta / m[2] if m[2] else carpeta) / m[3]
                if ruta.is_file():
                    return self._enviar(200, ruta.read_bytes(), "image/png")
            if u.path == "/api/asesores":                 # listado completo por supervisor
                ruta = app.salida(app.config()) / "asesores_por_supervisor.csv"
                filas = []
                if ruta.is_file():
                    import csv
                    with ruta.open(encoding="utf-8-sig", newline="") as f:
                        for fila in csv.DictReader(f, delimiter=";"):
                            filas.append(fila)
                tipo_txt = app.salida(app.config()) / "tipo.txt"
                return self._json({"filas": filas, "tipo": tipo_txt.read_text(encoding="utf-8").strip()
                                   if tipo_txt.exists() else "acumulado"})
            if u.path == "/csv":
                ruta = app.salida(app.config()) / "asesores_por_supervisor.csv"
                if ruta.is_file():
                    return self._enviar(200, ruta.read_bytes(), "text/csv; charset=utf-8",
                                        {"Content-Disposition": 'attachment; filename="asesores_por_supervisor.csv"'})
            return self._json({"error": "no existe"}, 404)

        def do_POST(self):
            u = urlparse(self.path)
            if not self._autorizado(parse_qs(u.query)):
                return self._json({"error": "no autorizado"}, 403)
            app.ultimo_contacto = time.time()
            datos = self._cuerpo()
            if u.path == "/api/accion":
                ok, msg = app.lanzar(str(datos.get("accion", "")), datos)
                return self._json({"ok": ok, "mensaje": msg}, 200 if ok else 409)
            if u.path == "/api/config":
                try:
                    app.guardar_config(datos)
                    return self._json({"ok": True})
                except Exception as e:
                    return self._json({"ok": False, "mensaje": str(e)}, 400)
            if u.path == "/api/abrir-carpeta":
                if os.name == "nt":
                    os.startfile(reporte.BASE)          # noqa: S606 (carpeta del programa)
                return self._json({"ok": os.name == "nt"})
            if u.path == "/api/salir":
                self._json({"ok": True})
                app.cerrar.set()
                return None
            return self._json({"error": "no existe"}, 404)

    return Manejador


def iniciar(ruta_config: Path, puerto: int = 0) -> tuple[App, ThreadingHTTPServer, str]:
    """Arranca el servidor en segundo plano y devuelve (app, servidor, url)."""
    app = App(ruta_config)
    servidor = ThreadingHTTPServer(("127.0.0.1", puerto), _manejador(app))
    servidor.daemon_threads = True
    app.servidor = servidor
    threading.Thread(target=servidor.serve_forever, daemon=True).start()
    url = f"http://127.0.0.1:{servidor.server_address[1]}/?t={app.token}"
    return app, servidor, url


def _minimizar_consola() -> None:
    if os.name == "nt":
        try:
            import ctypes
            ventana = ctypes.windll.kernel32.GetConsoleWindow()
            if ventana:
                ctypes.windll.user32.ShowWindow(ventana, 6)     # SW_MINIMIZE
        except Exception:
            pass


def abrir(ruta_config: Path) -> None:
    """Abre la interfaz y espera hasta que se cierre (botón Salir o la página deja de responder)."""
    app, servidor, url = iniciar(ruta_config)
    print("Interfaz abierta en el navegador. Si no se abrió sola, copia esta dirección:\n"
          f"  {url}\nNo cierres esta ventana mientras uses el programa.", flush=True)
    webbrowser.open(url)
    _minimizar_consola()
    try:
        ultima_revision = 0.0
        while not app.cerrar.wait(1):
            if time.time() - ultima_revision > 15:          # confirmación automática de la prueba
                ultima_revision = time.time()
                app.revisar_auto_confirmar()
            if time.time() - app.ultimo_contacto > INACTIVIDAD_MAX and not app.trabajo.en_curso:
                print("La página se cerró: se cierra el programa.")
                break
    except KeyboardInterrupt:
        pass
    finally:
        servidor.shutdown()
        servidor.server_close()
