"""Envío por WhatsApp Web automatizado (tipo RPA), sin cuenta Business ni token.

Abre WhatsApp Web en Microsoft Edge (viene con Windows) con un perfil propio
guardado junto al programa (carpeta whatsapp_sesion/), así el código QR se
escanea una sola vez. Para cada destinatario abre el chat (por número o por el
nombre del chat/grupo), pega el texto, adjunta las imágenes y espera a que
salgan (sin el relojito de "pendiente").

WhatsApp Web cambia su página sin aviso: si un día deja de encontrar algo, los
selectores se pueden ajustar en config.yaml (whatsapp_web.selectores) sin
recompilar. Cada fallo deja una captura en whatsapp_error.png.
"""
from __future__ import annotations

import base64
import re
import time
from datetime import datetime
from pathlib import Path

URL = "https://web.whatsapp.com"
# Agente de usuario normal: WhatsApp Web rechaza el de los navegadores "headless".
AGENTE = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
          "Chrome/131.0.0.0 Safari/537.36 Edg/131.0.0.0")

SELECTORES = {
    # sesión iniciada (lista de chats) / pantalla del código QR
    "listo": '#pane-side, [aria-label="Lista de chats"], [aria-label="Chat list"], [data-testid="chat-list"]',
    "qr": 'canvas[aria-label*="QR" i], div[data-ref] canvas, [data-testid="qrcode"]',
    # buscador de chats (para destinatarios por nombre)
    "buscar": ('div[contenteditable="true"][data-tab="3"], input[aria-label*="Buscar" i], '
               'input[aria-label*="Search" i], div[contenteditable="true"][aria-label*="Buscar" i], '
               'div[contenteditable="true"][aria-label*="Search" i]'),
    # caja para escribir del chat abierto
    "mensaje": '#main footer div[contenteditable="true"], footer div[contenteditable="true"][data-tab="10"]',
    # botón de adjuntar y el input de fotos que aparece al pulsarlo
    "adjuntar": ('#main [aria-label="Adjuntar"], #main [title="Adjuntar"], #main [aria-label="Attach"], '
                 '#main [title="Attach"], #main span[data-icon="plus-rounded"], #main span[data-icon="plus"], '
                 '#main span[data-icon="attach-menu-plus"], #main span[data-icon="clip"]'),
    "input_imagen": 'input[type="file"][accept*="image"]',
    # vista previa de las imágenes antes de enviarlas (su caja de comentario)
    "vista_previa": ('div[role="dialog"] div[contenteditable="true"], '
                     'div[contenteditable="true"][aria-label*="comentario" i], '
                     'div[contenteditable="true"][aria-label*="caption" i]'),
    # mensaje todavía enviándose (relojito)
    "pendiente": '#main span[data-icon="msg-time"], #main span[data-icon="msg-time-light"]',
    # aviso de "número no válido" al abrir /send?phone=
    "aviso": 'div[role="dialog"], [data-animate-modal-popup="true"]',
}


class ErrorWhatsAppWeb(RuntimeError):
    pass


def es_numero(destino: str) -> bool:
    """'51 987-654-321' o '+51987654321' es un número; 'Supervisores MDY' es un chat/grupo."""
    return bool(re.fullmatch(r"[\d\s+()\-]{6,}", str(destino).strip()))


def limpiar_destino(destino) -> str:
    d = str(destino).strip()
    return re.sub(r"\D", "", d) if es_numero(d) else d


class WhatsAppWeb:
    def __init__(self, cfg: dict, base: Path):
        w = cfg.get("whatsapp_web") or {}
        self.cfg_w = cfg.get("whatsapp", {})
        self.url = str(w.get("url") or URL).rstrip("/")
        self.perfil = Path(w.get("carpeta_sesion") or "whatsapp_sesion")
        if not self.perfil.is_absolute():
            self.perfil = base / self.perfil
        self.navegador = str(w.get("navegador") or "msedge")
        self.visible = bool(w.get("visible", True))
        self.espera_qr = int(w.get("espera_qr_seg", 180))
        self.sel = {**SELECTORES, **(w.get("selectores") or {})}
        self.captura = base / "whatsapp_error.png"
        self.marca = self.perfil / "vinculado.txt"

    # --------------------------------------------------------------- navegador
    def _abrir(self, p, visible: bool):
        opciones = dict(user_data_dir=str(self.perfil), headless=not visible, locale="es-ES",
                        viewport={"width": 1280, "height": 860}, args=["--disable-notifications", "--no-first-run", "--no-default-browser-check"])
        if not visible:
            opciones["user_agent"] = AGENTE
        self.perfil.mkdir(parents=True, exist_ok=True)
        intentos = ([{"executable_path": self.navegador}] if Path(self.navegador).exists()
                    else [{"channel": self.navegador}] + ([{"channel": "chrome"}] if self.navegador == "msedge" else []))
        ultimo = None
        for extra in intentos:
            try:
                return p.chromium.launch_persistent_context(**opciones, **extra)
            except Exception as e:      # canal no instalado, perfil en uso, etc.
                ultimo = e
                if "user data directory is already in use" in str(e).lower() or "ProcessSingleton" in str(e):
                    raise ErrorWhatsAppWeb("La sesión de WhatsApp Web ya está abierta en otra ventana del "
                                           "programa. Ciérrala y vuelve a intentar.") from e
        raise ErrorWhatsAppWeb(f"No pude abrir el navegador ({self.navegador}). ¿Está instalado Microsoft "
                               f"Edge o Google Chrome?\n  Detalle: {str(ultimo).splitlines()[0]}") from ultimo

    def _pagina(self, contexto):
        pagina = contexto.pages[0] if contexto.pages else contexto.new_page()
        pagina.set_default_timeout(30_000)
        return pagina

    def _estado(self, pagina) -> str:
        """'listo' (lista de chats), 'qr' (pide vincular), 'cerrada' o 'cargando'.
        Nunca lanza: WhatsApp Web se recarga sola y en ese momento no hay página que consultar."""
        try:
            if pagina.is_closed():
                return "cerrada"
            if pagina.locator(self.sel["listo"]).count() and not pagina.locator(self.sel["qr"]).count():
                return "listo"
            if pagina.locator(self.sel["qr"]).count():
                return "qr"
        except Exception as e:                       # navegación en curso, contexto destruido, etc.
            if "closed" in str(e).lower():
                return "cerrada"
        return "cargando"

    def _esperar_sesion(self, pagina, visible: bool, espera_qr: int) -> None:
        """Abre WhatsApp Web y espera la lista de chats; si pide QR, espera a que lo escaneen.
        Se consulta el estado cada segundo (no un solo wait_for_selector) para aguantar las
        recargas que WhatsApp Web hace sola, sobre todo la primera vez."""
        pagina.goto(self.url, wait_until="domcontentloaded", timeout=60_000)
        limite_carga = time.time() + 90
        anterior, listo_seguidos, avisado = None, 0, False
        limite_qr = None
        while True:
            estado = self._estado(pagina)
            if estado != anterior:
                print(f"  WhatsApp Web: {estado}", flush=True)
                anterior = estado
            if estado == "cerrada":
                raise ErrorWhatsAppWeb("Se cerró la ventana de WhatsApp Web antes de terminar.")
            if estado == "listo":
                listo_seguidos += 1
                if listo_seguidos >= 2:            # dos lecturas seguidas: ya cargó de verdad
                    return
            else:
                listo_seguidos = 0
            if estado == "qr":
                if not visible:
                    raise ErrorWhatsAppWeb("WhatsApp Web no está vinculado en esta PC. Abre la interfaz y pulsa "
                                           "'Vincular WhatsApp' (o pon whatsapp_web.visible: true).")
                if not avisado:
                    plazo = f"{espera_qr // 60} minutos" if espera_qr >= 120 else f"{espera_qr} segundos"
                    print("Escanea el código QR con tu celular: WhatsApp > Dispositivos vinculados > "
                          f"Vincular un dispositivo. Tienes {plazo}.", flush=True)
                    avisado, limite_qr = True, time.time() + espera_qr
            if limite_qr and time.time() > limite_qr:
                raise ErrorWhatsAppWeb("No se escaneó el código QR a tiempo. Vuelve a pulsar 'Vincular WhatsApp'.")
            if not limite_qr and time.time() > limite_carga:
                raise ErrorWhatsAppWeb("WhatsApp Web no terminó de cargar en 90 s (¿hay internet?).")
            time.sleep(1)

    def _marcar_vinculado(self) -> None:
        self.marca.write_text(f"{datetime.now():%Y-%m-%d %H:%M:%S}\n", encoding="utf-8")

    def vinculado(self) -> str | None:
        """Fecha de la última sesión correcta, o None si nunca se vinculó."""
        try:
            return self.marca.read_text(encoding="utf-8").strip()
        except OSError:
            return None

    # --------------------------------------------------------------- acciones
    def vincular(self) -> None:
        """Abre WhatsApp Web visible para escanear el QR (o comprobar que ya está vinculado)."""
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            contexto = self._abrir(p, visible=True)
            try:
                pagina = self._pagina(contexto)
                self._esperar_sesion(pagina, True, self.espera_qr)
                self._marcar_vinculado()
                print("WhatsApp Web vinculado. Ya puedes enviar los cortes.")
                time.sleep(5)     # deja terminar la sincronización inicial
            except Exception as e:
                self._capturar(contexto)
                print(f"Error al vincular: {type(e).__name__}: {str(e).splitlines()[0] if str(e) else ''}",
                      flush=True)
                raise
            finally:
                contexto.close()

    def _capturar(self, contexto) -> None:
        try:
            if contexto.pages:
                contexto.pages[0].screenshot(path=str(self.captura))
                print(f"Captura de la pantalla en {self.captura}")
        except Exception:
            pass

    def _abrir_chat(self, pagina, destino: str) -> None:
        caja = self.sel["mensaje"]
        if es_numero(destino):
            pagina.goto(f"{self.url}/send?phone={limpiar_destino(destino)}", wait_until="domcontentloaded",
                        timeout=60_000)
            pagina.wait_for_selector(f"{caja}, {self.sel['aviso']}", timeout=90_000)
            if not pagina.locator(caja).count():
                aviso = pagina.locator(self.sel["aviso"]).first.inner_text(timeout=5_000)
                raise ErrorWhatsAppWeb(' '.join(aviso.split())[:160])
        else:
            buscar = pagina.locator(self.sel["buscar"]).first
            buscar.click()
            pagina.keyboard.press("Control+A")
            pagina.keyboard.press("Delete")
            pagina.keyboard.type(destino, delay=20)
            resultado = pagina.locator(f'#pane-side span[title="{destino}"], span[title="{destino}"]').first
            try:
                resultado.wait_for(timeout=15_000)
            except Exception as e:
                raise ErrorWhatsAppWeb(f"No encontré el chat o grupo '{destino}' (debe llamarse exactamente "
                                       "así en tu WhatsApp).") from e
            resultado.click()
            pagina.wait_for_selector(caja, timeout=30_000)

    def _pegar(self, pagina, selector: str, texto: str = "", archivos: list[Path] | None = None) -> None:
        """Pega texto o imágenes con un evento 'paste' (respeta saltos de línea y emojis)."""
        datos = [{"nombre": a.name, "b64": base64.b64encode(a.read_bytes()).decode()} for a in archivos or []]
        pagina.locator(selector).first.click()
        pagina.evaluate("""([sel, texto, datos]) => {
            const el = document.querySelector(sel);
            const dt = new DataTransfer();
            if (texto) dt.setData("text/plain", texto);
            for (const d of datos) {
                const bin = Uint8Array.from(atob(d.b64), c => c.charCodeAt(0));
                dt.items.add(new File([bin], d.nombre, { type: "image/png" }));
            }
            el.focus();
            el.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
        }""", [selector, texto, datos])

    def _enviar_texto(self, pagina, texto: str) -> None:
        caja = self.sel["mensaje"]
        self._pegar(pagina, caja, texto=texto)
        time.sleep(0.4)
        if not pagina.locator(caja).first.inner_text().strip():      # no aceptó el pegado: tecleo
            pagina.locator(caja).first.click()
            for i, linea in enumerate(texto.split("\n")):
                if i:
                    pagina.keyboard.press("Shift+Enter")
                if linea:
                    pagina.keyboard.insert_text(linea)
        pagina.keyboard.press("Enter")

    def _enviar_imagenes(self, pagina, imagenes: list[Path]) -> None:
        if not imagenes:
            return
        try:                                   # 1) botón Adjuntar → Fotos y videos
            pagina.locator(self.sel["adjuntar"]).first.click(timeout=8_000)
            pagina.locator(self.sel["input_imagen"]).first.set_input_files([str(p) for p in imagenes],
                                                                         timeout=8_000)
        except Exception:                      # 2) pegarlas en la caja del mensaje
            pagina.keyboard.press("Escape")
            self._pegar(pagina, self.sel["mensaje"], archivos=imagenes)
        vista = pagina.locator(self.sel["vista_previa"]).first
        vista.wait_for(timeout=30_000)
        time.sleep(1.0)                        # que terminen de cargar las miniaturas
        vista.click()
        pagina.keyboard.press("Enter")
        vista.wait_for(state="detached", timeout=60_000)

    def _esperar_envio(self, pagina, limite: int = 120) -> None:
        fin = time.time() + limite
        time.sleep(1.0)
        while pagina.locator(self.sel["pendiente"]).count():
            if time.time() > fin:
                raise ErrorWhatsAppWeb("Los mensajes siguen pendientes (¿sin internet en el celular?).")
            time.sleep(0.5)

    def enviar(self, texto: str, corto: str, imagenes: list[Path], numeros: list[str] | None = None) -> None:
        """Envía el texto y las imágenes a cada destino (número o nombre de chat/grupo)."""
        from playwright.sync_api import sync_playwright
        destinos = [limpiar_destino(d) for d in (self.cfg_w.get("destinatarios", []) if numeros is None else numeros)]
        destinos = [d for d in destinos if d]
        if not destinos:
            raise ErrorWhatsAppWeb("No hay destinatarios configurados.")
        enviados, fallas = [], []
        with sync_playwright() as p:
            contexto = self._abrir(p, self.visible)
            try:
                pagina = self._pagina(contexto)
                self._esperar_sesion(pagina, self.visible, self.espera_qr)
                self._marcar_vinculado()
                for destino in destinos:
                    try:
                        self._abrir_chat(pagina, destino)
                        self._enviar_texto(pagina, texto)
                        self._esperar_envio(pagina)
                        self._enviar_imagenes(pagina, imagenes)
                        self._esperar_envio(pagina)
                        enviados.append(destino)
                        print(f"Enviado a {destino}")
                    except Exception as e:
                        self._capturar(contexto)
                        fallas.append(f"{destino}: {str(e).splitlines()[0]}")
                        print(f"No se pudo enviar a {destino}: {str(e).splitlines()[0]}")
                time.sleep(2)                  # margen para que WhatsApp termine de sincronizar
            finally:
                contexto.close()
        if fallas:
            raise ErrorWhatsAppWeb(f"Enviado a {len(enviados)} de {len(destinos)}. Fallaron:\n  "
                                   + "\n  ".join(fallas))
