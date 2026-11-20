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
import hashlib
import os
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
    # opción "Fotos y videos" del menú Adjuntar (por su texto; en varios idiomas)
    "opcion_fotos": r"fotos y v[ií]deos|photos (&|and|y) videos|fotos e v[ií]deos|^fotos$|^photos$|galer[ií]a|gallery",
    # íconos de la opción "Fotos y videos" (por si el texto no se puede leer o cambia)
    "icono_fotos": r"image|photo|media|gallery|galeria",
    "icono_no_fotos": r"sticker|document|camera|camara|contact|poll|event|audio|ptt",
    # vista previa de las imágenes antes de enviarlas (su caja de comentario)
    "vista_previa": ('div[role="dialog"] div[contenteditable="true"], '
                     'div[contenteditable="true"][aria-label*="comentario" i], '
                     'div[contenteditable="true"][aria-label*="caption" i]'),
    # mensaje todavía enviándose (relojito)
    "pendiente": '#main span[data-icon="msg-time"], #main span[data-icon="msg-time-light"]',
    # mensajes que enviaste (burbujas a la derecha) y señales de que una imagen todavía se sube
    "saliente": "#main .message-out",
    "subiendo": ('[data-icon*="cancel"], [role="progressbar"], [data-icon*="upload"], '
                 '[data-icon="msg-time"], [data-icon="msg-time-light"]'),
    # aviso de "número no válido" al abrir /send?phone=
    "aviso": 'div[role="dialog"], [data-animate-modal-popup="true"]',
    # botón Enviar (avión): el del chat está en el footer; el de la vista previa de imágenes, fuera
    "enviar": ('[data-icon*="send"], button[aria-label^="Enviar"], [role="button"][aria-label^="Enviar"], '
               'button[aria-label^="Send"], [role="button"][aria-label^="Send"]'),
}


class ErrorWhatsAppWeb(RuntimeError):
    pass


# Carteles de "cargando" que WhatsApp muestra al abrir un chat por número (no son errores)
CARGANDO = r"iniciando chat|starting chat|cargando|loading|conectando|connecting|abriendo|opening"


# Marca en el título de la ventana de Edge del programa, para encontrarla en Windows sin tocar
# las otras ventanas de Edge del usuario.
MARCA = "[CorteOportunidades]"
_JS_MARCA = """(() => {
  const M = %s;
  const poner = () => { if (!document.title.startsWith(M)) document.title = M + " " + document.title; };
  const vigilar = () => { poner(); new MutationObserver(poner).observe(document.head || document.documentElement,
                                                  { subtree: true, childList: true, characterData: true }); };
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", vigilar); else vigilar();
})();""" % repr(MARCA)


def _fuera_de_pantalla() -> int:
    """Coordenada X a la derecha de TODOS los monitores (la ventana queda abierta pero no se ve)."""
    if os.name == "nt":
        try:
            import ctypes
            m = ctypes.windll.user32.GetSystemMetrics
            return int(m(76) + m(78) + 200)           # SM_XVIRTUALSCREEN + SM_CXVIRTUALSCREEN
        except Exception:
            pass
    return 4000


def ventana_al_frente(fragmento: str = MARCA) -> int:
    """Windows: restaura, maximiza y pone al frente las ventanas cuyo título contiene 'fragmento'.
    Devuelve cuántas encontró (0 en otros sistemas)."""
    if os.name != "nt":
        return 0
    import ctypes
    from ctypes import wintypes
    user32 = ctypes.windll.user32
    encontradas = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def revisar(hwnd, _):
        largo = user32.GetWindowTextLengthW(hwnd)
        if largo and user32.IsWindowVisible(hwnd):
            texto = ctypes.create_unicode_buffer(largo + 1)
            user32.GetWindowTextW(hwnd, texto, largo + 1)
            if fragmento in texto.value:
                encontradas.append(hwnd)
        return True

    user32.EnumWindows(revisar, 0)
    for hwnd in encontradas:
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, 9)                # SW_RESTORE
        user32.ShowWindow(hwnd, 3)                    # SW_MAXIMIZE
        user32.keybd_event(0x12, 0, 0, 0)             # Alt: Windows deja cambiar la ventana activa
        user32.keybd_event(0x12, 0, 2, 0)
        user32.SetForegroundWindow(hwnd)
        user32.BringWindowToTop(hwnd)
    return len(encontradas)


def clave_lote(texto: str) -> str:
    """Identificador estable de una versión del corte (para no repetir envíos al reintentar)."""
    return hashlib.sha1(texto.encode("utf-8")).hexdigest()[:10]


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
        # segundo plano: ventana de Edge fuera de la pantalla y sin quitarte el foco (tú sigues trabajando)
        self.segundo_plano = bool(w.get("segundo_plano", True))
        self._en_fondo = False
        self.espera_qr = int(w.get("espera_qr_seg", 180))
        self.sel = {**SELECTORES, **(w.get("selectores") or {})}
        self.captura = base / "whatsapp_error.png"
        self.marca = self.perfil / "vinculado.txt"

    # --------------------------------------------------------------- navegador
    def _abrir(self, p, visible: bool):
        opciones = dict(user_data_dir=str(self.perfil), headless=not visible, locale="es-ES",
                        viewport={"width": 1280, "height": 860}, args=["--disable-notifications", "--no-first-run", "--no-default-browser-check",
                              "--start-maximized", "--disable-background-timer-throttling",
                              "--disable-renderer-backgrounding", "--disable-backgrounding-occluded-windows",
                              # que Edge no "duerma" la página cuando otra ventana la tapa
                              "--disable-features=CalculateNativeWinOcclusion"])
        if not visible:
            opciones["user_agent"] = AGENTE
        else:
            # Con ventana: la página usa el tamaño REAL de la ventana. Con un tamaño fijo (1280x860)
            # en pantallas más bajas la parte de abajo de WhatsApp (caja de comentario y botón Enviar
            # de la vista previa de imágenes) quedaba fuera de la pantalla y nunca se pulsaba.
            opciones.pop("viewport", None)
            opciones["no_viewport"] = True
        if visible and self.segundo_plano and not getattr(self, "_forzar_frente", False):
            x = _fuera_de_pantalla()
            opciones["args"] = [a for a in opciones["args"] if a != "--start-maximized"] + [
                f"--window-position={x},0", "--window-size=1366,900"]
            self._en_fondo = True
        else:
            self._en_fondo = False
        if os.name == "nt":
            # Sin esto Playwright agrega --no-sandbox y Edge muestra una franja de aviso que además
            # le quita alto a la página. En Windows el sandbox funciona sin permisos especiales.
            opciones["chromium_sandbox"] = True
        self.perfil.mkdir(parents=True, exist_ok=True)
        intentos = ([{"executable_path": self.navegador}] if Path(self.navegador).exists()
                    else [{"channel": self.navegador}] + ([{"channel": "chrome"}] if self.navegador == "msedge" else []))
        ultimo = None
        for extra in intentos:
            try:
                contexto = p.chromium.launch_persistent_context(**opciones, **extra)
                contexto.add_init_script(_JS_MARCA)
                self._visible_actual = visible
                return contexto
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
        self._activar(pagina)
        return pagina

    def _activar(self, pagina) -> None:
        """Edge puede abrir minimizado (hereda el estado de la consola). Minimizado, la página
        'duerme': WhatsApp Web no dibuja la vista previa ni procesa el Enter. Se restaura la
        ventana, se trae al frente y se emula el foco (funciona aunque otra ventana tape a Edge)."""
        try:
            self._cdp = pagina.context.new_cdp_session(pagina)
            try:
                ventana = self._cdp.send("Browser.getWindowForTarget")["windowId"]
                self._cdp.send("Browser.setWindowBounds", {"windowId": ventana, "bounds": {"windowState": "normal"}})
                if self._en_fondo:                    # abierta (no minimizada) pero fuera de la pantalla
                    self._cdp.send("Browser.setWindowBounds", {"windowId": ventana, "bounds": {
                        "left": _fuera_de_pantalla(), "top": 0, "width": 1366, "height": 900}})
                else:
                    self._cdp.send("Browser.setWindowBounds", {"windowId": ventana, "bounds": {"windowState": "maximized"}})
            except Exception:
                pass                                  # sin ventana (modo oculto)
            for metodo, params in (("Emulation.setFocusEmulationEnabled", {"enabled": True}),
                                   ("Page.setWebLifecycleState", {"state": "active"})):
                try:
                    self._cdp.send(metodo, params)
                except Exception:
                    pass
        except Exception:
            pass
        if self._en_fondo:
            if not getattr(self, "_avisado_ventana", False):
                print("  Enviando en segundo plano (la ventana de Edge queda fuera de la pantalla; "
                      "puedes seguir trabajando).", flush=True)
                self._avisado_ventana = True
            return
        try:
            pagina.bring_to_front()
        except Exception:
            pass
        if os.name == "nt" and getattr(self, "_visible_actual", True):
            self._js(pagina, "m => { if (!document.title.startsWith(m)) document.title = m + ' ' + document.title; }",
                     MARCA)
            time.sleep(0.3)                             # que Windows vea el título nuevo
            n = ventana_al_frente(MARCA)
            if not getattr(self, "_avisado_ventana", False):
                print("  Ventana de Edge traída al frente." if n else
                      "  Aviso: no encontré la ventana de Edge para traerla al frente.", flush=True)
                self._avisado_ventana = True

    def _mostrar(self, pagina) -> None:
        """Sale del segundo plano: trae la ventana a la pantalla, al frente y maximizada."""
        self._en_fondo = False
        self._avisado_ventana = False
        self._activar(pagina)

    # Helpers que trabajan con JavaScript simple dentro de la página, SIN los chequeos de
    # visibilidad de Playwright (locator.click/wait_for usan element.checkVisibility, que no existe
    # en Edge/Chrome anteriores a la versión 105 y es común en PCs corporativas sin actualizar).
    @staticmethod
    def _js(pagina, codigo: str, arg=None, defecto=None):
        try:
            return pagina.evaluate(codigo, arg)
        except Exception as e:                       # página navegando/recargándose
            if "closed" in str(e).lower() and pagina.is_closed():
                raise ErrorWhatsAppWeb("Se cerró la ventana de WhatsApp Web antes de terminar.") from e
            return defecto

    def _hay(self, pagina, sel: str) -> bool:
        return bool(self._js(pagina, "s => document.querySelectorAll(s).length", sel, 0))

    def _esperar(self, pagina, sel: str, segundos: float, desaparecer: bool = False) -> bool:
        fin = time.time() + segundos
        while time.time() < fin:
            if self._hay(pagina, sel) != desaparecer:
                return True
            time.sleep(0.3)
        return False

    def _clic(self, pagina, sel: str) -> bool:
        """Clic 'humano' (mousedown, mouseup, click) sobre el primer elemento que coincide."""
        return bool(self._js(pagina, """s => {
            const e = document.querySelector(s);
            if (!e) return false;
            if (e.scrollIntoView) e.scrollIntoView({ block: "center" });
            if (e.focus) e.focus();
            const op = { bubbles: true, cancelable: true, view: window, button: 0 };
            if (window.PointerEvent) e.dispatchEvent(new PointerEvent("pointerdown", op));
            e.dispatchEvent(new MouseEvent("mousedown", op));
            if (window.PointerEvent) e.dispatchEvent(new PointerEvent("pointerup", op));
            e.dispatchEvent(new MouseEvent("mouseup", op));
            e.dispatchEvent(new MouseEvent("click", op));
            return true;
        }""", sel, False))

    def _boton_enviar_vista(self, pagina, clic: bool = False) -> bool:
        """¿Hay un botón Enviar FUERA del footer del chat (= vista previa de imágenes)? Con clic=True lo pulsa."""
        return bool(self._js(pagina, """([sel, clic]) => {
            const e = [...document.querySelectorAll(sel)].find(x => !x.closest("#main footer"));
            if (!e) return false;
            if (clic) {
                const b = e.closest('button, [role="button"]') || e;
                const op = { bubbles: true, cancelable: true, view: window, button: 0 };
                for (const t of ["pointerdown", "mousedown", "pointerup", "mouseup", "click"])
                    b.dispatchEvent(t.startsWith("pointer") && window.PointerEvent ? new PointerEvent(t, op) : new MouseEvent(t, op));
            }
            return true;
        }""", [self.sel["enviar"], clic], False))

    def _clic_real_enviar(self, pagina, en_footer: bool) -> bool:
        """Clic REAL del mouse (evento del sistema, no simulado por JavaScript) en el botón Enviar:
        el del chat (en_footer=True) o el de la vista previa de imágenes. WhatsApp ignora a veces
        los clics simulados. No usa los chequeos de visibilidad de Playwright (Edge viejo)."""
        punto = self._js(pagina, """([sel, enFooter]) => {
            const cand = [...document.querySelectorAll(sel)]
                .map(x => x.closest('button, [role="button"]') || x)
                .filter(x => !!x.closest("#main footer") === enFooter)
                .map(x => [x, x.getBoundingClientRect()])
                .filter(([, r]) => r.width > 0 && r.height > 0);    // aunque esté fuera de pantalla: se trae a la vista
            if (!cand.length) return null;
            const [el] = cand[cand.length - 1];
            if (el.scrollIntoView) el.scrollIntoView({ block: "center", inline: "center" });
            const r = el.getBoundingClientRect();
            return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
        }""", [self.sel["enviar"], en_footer], None)
        if not punto:
            return False
        try:
            pagina.mouse.click(punto["x"], punto["y"])
            return True
        except Exception:
            return False

    # Opciones visibles del menú Adjuntar: [elemento, texto, íconos]. La de fotos se reconoce por su
    # texto ("Fotos y videos") o por su ícono (image/photo/media), nunca la de stickers/documentos.
    _JS_OPCION_FOTOS = """([patron, icono, noIcono, accion]) => {
        const re = new RegExp(patron, "i"), ri = new RegExp(icono, "i"), rn = new RegExp(noIcono, "i");
        const vis = e => { const r = e.getBoundingClientRect(); return r.width > 0 && r.height > 0 &&
                           r.top < innerHeight && r.left < innerWidth && r.bottom > 0 && r.right > 0; };
        const items = [...document.querySelectorAll('li, [role="button"], [role="menuitem"], [role="option"]')]
            .filter(e => !e.closest("#side") && !e.closest("#main footer") && vis(e))
            .map(e => { const t = (e.innerText || e.getAttribute("aria-label") || "").trim().replace(/\\s+/g, " ");
                        const ic = [...e.querySelectorAll("[data-icon]")].map(x => x.getAttribute("data-icon"))
                                   .concat(e.getAttribute("data-icon") ? [e.getAttribute("data-icon")] : []);
                        return [e, t, ic]; })
            .filter(([, t]) => t.length < 40);
        if (accion === "listar") return items.slice(0, 20).map(([, t, ic]) => `${t || "(sin texto)"} [${ic.join(",")}]`).join(" | ");
        let elegido = items.find(([, t]) => re.test(t));
        if (!elegido) elegido = items.find(([, t, ic]) => ic.some(x => ri.test(x)) && !ic.some(x => rn.test(x))
                                                          && !/sticker|document|c[aá]mara|camera/i.test(t));
        if (!elegido) return null;
        const r = elegido[0].getBoundingClientRect();
        return { x: r.left + Math.min(r.width / 2, 40), y: r.top + r.height / 2 };
    }"""

    def _opcion_fotos(self, pagina, accion: str = "buscar"):
        return self._js(pagina, self._JS_OPCION_FOTOS, [self.sel["opcion_fotos"], self.sel["icono_fotos"],
                                                       self.sel["icono_no_fotos"], accion], None)

    def _clic_real_texto(self, pagina, patron: str) -> bool:
        """Clic REAL del mouse en el elemento visible cuyo texto coincide con 'patron' (regex, sin
        mayúsculas). Se usa para la opción "Fotos y videos" del menú Adjuntar."""
        punto = self._js(pagina, """(patron) => {
            const re = new RegExp(patron, "i");
            const todos = [...document.querySelectorAll('li, [role="button"], [role="menuitem"], [role="option"], button, span, div')];
            const cand = todos.filter(e => {
                const t = (e.innerText || "").trim();
                return t && t.length < 40 && re.test(t);
            }).map(e => e.closest('li, [role="button"], [role="menuitem"], [role="option"], button') || e)
              .map(e => [e, e.getBoundingClientRect()])
              .filter(([, r]) => r.width > 0 && r.height > 0 && r.top < innerHeight && r.left < innerWidth);
            if (!cand.length) return null;
            const [, r] = cand[cand.length - 1];
            return { x: r.left + Math.min(r.width / 2, 40), y: r.top + r.height / 2 };
        }""", patron, None)
        if not punto:
            return False
        try:
            pagina.mouse.click(punto["x"], punto["y"])
            return True
        except Exception:
            return False

    def _adjuntar_fotos(self, pagina, imagenes: list[Path]) -> str:
        """Adjunta las imágenes como FOTOS (nunca como sticker). Devuelve cómo lo logró o ''.
        En WhatsApp Web el input de "Fotos y videos" no existe hasta pulsar esa opción del menú, y
        al pulsarla se abre el diálogo de archivos de Windows: se intercepta (Playwright) y se le
        dan las imágenes sin que aparezca."""
        abrir_menu = lambda: (self._clic_real_enviar_selector(pagina, self.sel["adjuntar"])
                              or self._clic(pagina, self.sel["adjuntar"]))
        if not abrir_menu():
            return ""
        # el menú tarda en aparecer (sobre todo tras recargar el chat): se espera hasta 6 s la opción
        # "Fotos y videos" (o un input de fotos) y, si a los 3 s no está, se vuelve a pulsar Adjuntar
        hay_opcion = lambda: bool(self._opcion_fotos(pagina)) or bool(self._js(pagina, """() =>
            [...document.querySelectorAll('input[type="file"]')].some(x => /video/i.test(x.accept || ""))""", None, False))
        if not self._esperar_que(hay_opcion, 3):
            pagina.keyboard.press("Escape")
            time.sleep(0.4)
            abrir_menu()
            self._esperar_que(hay_opcion, 3)
        time.sleep(0.3)
        # a) ya hay un input de fotos y videos en la página
        if self._poner_archivos(pagina, self.sel["input_imagen"], imagenes):
            return "input de Fotos y videos"
        # b) pulsar "Fotos y videos" y entregar las imágenes al diálogo de archivos
        try:
            with pagina.expect_file_chooser(timeout=8_000) as elegido:
                if not self._clic_en(pagina, self._opcion_fotos(pagina)):
                    menu = self._opcion_fotos(pagina, "listar") or "el menú no está abierto"
                    print(f"  Diagnóstico del menú Adjuntar: {menu}", flush=True)
                    raise ErrorWhatsAppWeb("no encontré la opción Fotos y videos")
            elegido.value.set_files([str(x) for x in imagenes])
            return "opción Fotos y videos"
        except Exception as e:
            print(f"  No pude usar la opción Fotos y videos: {str(e).splitlines()[0]}", flush=True)
            return ""

    def _soltar_archivos(self, pagina, imagenes: list[Path]) -> bool:
        """Arrastra y suelta las imágenes sobre el chat como lo haría una persona desde una carpeta
        (evento real del navegador por CDP Input.dispatchDragEvent, no simulado). WhatsApp las
        recibe como FOTOS y abre la vista previa. No depende del menú Adjuntar."""
        punto = self._js(pagina, """() => { const m = document.querySelector("#main") || document.body;
            const r = m.getBoundingClientRect();
            return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; }""", None, None)
        if not punto:
            return False
        datos = {"items": [], "files": [str(Path(x).resolve()) for x in imagenes], "dragOperationsMask": 1}
        try:
            cdp = pagina.context.new_cdp_session(pagina)
            x, y = punto["x"], punto["y"]
            # como una persona: entra, se mueve un poco (WhatsApp dibuja el recuadro "suelta aquí")
            # y recién después suelta
            cdp.send("Input.dispatchDragEvent", {"type": "dragEnter", "x": x - 40, "y": y - 40, "data": datos})
            for k in range(6):
                time.sleep(0.15)
                cdp.send("Input.dispatchDragEvent", {"type": "dragOver", "x": x - 40 + k * 8, "y": y - 40 + k * 8,
                                                     "data": datos})
            time.sleep(0.5)
            cdp.send("Input.dispatchDragEvent", {"type": "dragOver", "x": x, "y": y, "data": datos})
            time.sleep(0.3)
            cdp.send("Input.dispatchDragEvent", {"type": "drop", "x": x, "y": y, "data": datos})
            return True
        except Exception as e:
            print(f"  No se pudo arrastrar y soltar: {str(e).splitlines()[0]}", flush=True)
            return False

    def _clic_real_enviar_selector(self, pagina, selector: str) -> bool:
        """Clic real del mouse en el último elemento visible que coincide con el selector CSS."""
        punto = self._js(pagina, """(sel) => {
            const cand = [...document.querySelectorAll(sel)]
                .map(x => x.closest('button, [role="button"]') || x)
                .map(x => [x, x.getBoundingClientRect()])
                .filter(([, r]) => r.width > 0 && r.height > 0 && r.top < innerHeight && r.left < innerWidth);
            if (!cand.length) return null;
            const [, r] = cand[cand.length - 1];
            return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
        }""", selector, None)
        if not punto:
            return False
        try:
            pagina.mouse.click(punto["x"], punto["y"])
            return True
        except Exception:
            return False

    _JS_BOTON_VISTA = """(sel) => {
        const vis = e => { const r = e.getBoundingClientRect(); return r.width > 0 && r.height > 0 &&
            r.bottom > 0 && r.right > 0 && r.top < innerHeight && r.left < innerWidth; };
        const cand = [...document.querySelectorAll(sel)]
            .map(x => x.closest('button, [role="button"]') || x)
            .filter(x => !x.closest("#main footer") && !x.closest("#side") && vis(x));
        if (!cand.length) return null;
        // el de la vista previa está abajo a la derecha (en tu foto: el círculo verde con el número)
        cand.sort((a, b) => { const ra = a.getBoundingClientRect(), rb = b.getBoundingClientRect();
                              return (rb.right + rb.bottom) - (ra.right + ra.bottom); });
        for (const el of cand) {
            const r = el.getBoundingClientRect(), x = r.left + r.width / 2, y = r.top + r.height / 2;
            const hit = document.elementFromPoint(x, y);
            if (hit && (el === hit || el.contains(hit) || hit.contains(el))) return { x, y };   // nada lo tapa
        }
        const r = cand[0].getBoundingClientRect();
        return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
    }"""

    _JS_COMENTARIO = """() => {
        // caja "Escribe un mensaje" / "Añade un comentario" de la vista previa (no la del chat ni el buscador)
        const c = [...document.querySelectorAll('div[contenteditable="true"]')]
            .filter(e => !e.closest("#main footer") && !e.closest("#side"))
            .map(e => [e, e.getBoundingClientRect()]).filter(([, r]) => r.width > 0 && r.height > 0);
        if (!c.length) return null;
        const [, r] = c[c.length - 1];
        return { x: r.left + Math.min(r.width / 2, 120), y: r.top + r.height / 2 };
    }"""

    def _clic_en(self, pagina, punto) -> bool:
        if not punto:
            return False
        try:
            pagina.mouse.click(punto["x"], punto["y"])
            return True
        except Exception:
            return False

    def _diagnostico_vista(self, pagina) -> str:
        return self._js(pagina, """(sel) => {
            const d = e => { const r = e.getBoundingClientRect();
                return `${e.tagName.toLowerCase()}[icon=${e.getAttribute("data-icon") || (e.querySelector("[data-icon]") || {getAttribute(){return ""}}).getAttribute("data-icon")}`
                     + ` label=${e.getAttribute("aria-label") || ""} role=${e.getAttribute("role") || ""}]`
                     + ` @${Math.round(r.left)},${Math.round(r.top)} ${Math.round(r.width)}x${Math.round(r.height)}`; };
            const envio = [...document.querySelectorAll(sel)].filter(e => !e.closest("#main footer")).slice(-6).map(d);
            const esquina = [];
            for (const [fx, fy] of [[60, 60], [90, 90], [40, 120], [120, 40]]) {
                const e = document.elementFromPoint(innerWidth - fx, innerHeight - fy);
                if (e) esquina.push(d(e.closest('button, [role="button"]') || e));
            }
            const iconos = [...new Set([...document.querySelectorAll("[data-icon]")].map(e => e.getAttribute("data-icon")))].slice(0, 60);
            return `ventana ${innerWidth}x${innerHeight}; botones Enviar: ${envio.join(" | ") || "ninguno"}; `
                 + `esquina inferior derecha: ${esquina.join(" | ")}; íconos en la página: ${iconos.join(", ")}`;
        }""", self.sel["enviar"], "")

    def _hay_vista(self, pagina) -> bool:
        return (self._hay(pagina, self.sel["vista_previa"]) or self._boton_enviar_vista(pagina)
                or bool(self._js(pagina, self._JS_COMENTARIO, None, None)))

    def _esperar_que(self, condicion, segundos: float) -> bool:
        fin = time.time() + segundos
        while time.time() < fin:
            if condicion():
                return True
            time.sleep(0.3)
        return False

    def _enfocar(self, pagina, sel: str) -> bool:
        return bool(self._js(pagina, "s => { const e = document.querySelector(s); if (!e) return false; "
                                     "e.focus(); return true; }", sel, False))

    def _texto(self, pagina, sel: str) -> str:
        return self._js(pagina, "s => { const e = document.querySelector(s); return e ? e.innerText : ''; }",
                        sel, "") or ""

    def _version_navegador(self, pagina) -> None:
        """Versión REAL del navegador (por CDP; el agente de usuario puede estar cambiado)."""
        producto = ""
        try:
            producto = pagina.context.new_cdp_session(pagina).send("Browser.getVersion").get("product", "")
        except Exception:
            producto = self._js(pagina, "() => navigator.userAgent", None, "") or ""
        m = re.search(r"(?:Chrome|Edg)/(\d+)", producto)
        if not m:
            return
        nombre = {"msedge": "Edge", "chrome": "Chrome"}.get(self.navegador, "navegador")
        print(f"  Versión del navegador: {nombre} {m[1]}", flush=True)
        if int(m[1]) < 110:
            print(f"  Aviso: tu {nombre} ({m[1]}) es antiguo. Funciona, pero conviene actualizarlo "
                  "(en Edge: edge://settings/help).", flush=True)

    def _estado(self, pagina) -> str:
        """'listo' (lista de chats), 'qr' (pide vincular), 'cerrada' o 'cargando'.
        Nunca lanza: WhatsApp Web se recarga sola y en ese momento no hay página que consultar."""
        try:
            if pagina.is_closed():
                return "cerrada"
            if self._hay(pagina, self.sel["listo"]) and not self._hay(pagina, self.sel["qr"]):
                return "listo"
            if self._hay(pagina, self.sel["qr"]):
                return "qr"
        except ErrorWhatsAppWeb:
            return "cerrada"
        return "cargando"

    def _url_chat(self, destino: str) -> str:
        return f"{self.url}/send?phone={limpiar_destino(destino)}"

    def _esperar_sesion(self, pagina, visible: bool, espera_qr: int, url: str | None = None) -> None:
        """Abre WhatsApp Web y espera la lista de chats; si pide QR, espera a que lo escaneen.
        Se consulta el estado cada segundo (no un solo wait_for_selector) para aguantar las
        recargas que WhatsApp Web hace sola, sobre todo la primera vez."""
        pagina.goto(url or self.url, wait_until="domcontentloaded", timeout=60_000)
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
            self._forzar_frente = True                # para el QR hay que ver la ventana
            try:
                contexto = self._abrir(p, visible=True)
            finally:
                self._forzar_frente = False
            try:
                pagina = self._pagina(contexto)
                pagina.goto("about:blank")
                self._version_navegador(pagina)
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

    def _abrir_chat(self, pagina, destino: str, ya_cargado: bool = False) -> None:
        """Abre el chat. Por número se navega a /send?phone= (la única forma segura de abrir un chat
        con alguien que no está en tus contactos: el buscador también encuentra mensajes y grupos
        que contienen el número). Con ya_cargado=True la página ya está en esa dirección (fue la
        primera carga, que además comprobó la sesión), así no se recarga dos veces."""
        caja = self.sel["mensaje"]
        if es_numero(destino):
            if not ya_cargado:
                pagina.goto(self._url_chat(destino), wait_until="domcontentloaded", timeout=60_000)
                self._activar(pagina)
                recargado = True
            else:
                recargado = ya_cargado
            # Mientras abre el chat, WhatsApp muestra un cartel "Iniciando chat… Cancelar": NO es un
            # error. Solo cuenta como error un aviso distinto que siga ahí 3 s (p. ej. número no válido).
            fin, aviso_desde = time.time() + 90, None
            while time.time() < fin:
                if self._hay(pagina, caja):
                    if recargado:
                        # recién cargada, WhatsApp sigue armando la página (el menú Adjuntar sale
                        # incompleto): se deja asentar antes de usarla
                        time.sleep(3.0)
                    return
                aviso = " ".join(self._texto(pagina, self.sel["aviso"]).split())
                if aviso and not re.search(CARGANDO, aviso, re.IGNORECASE):
                    aviso_desde = aviso_desde or time.time()
                    if time.time() - aviso_desde >= 3:
                        raise ErrorWhatsAppWeb(aviso[:160])
                else:
                    aviso_desde = None
                time.sleep(0.4)
            raise ErrorWhatsAppWeb("No se abrió el chat en 90 s (WhatsApp Web no terminó de cargar).")
        else:
            if not self._esperar(pagina, self.sel["buscar"], 30):
                raise ErrorWhatsAppWeb("No encontré el buscador de chats de WhatsApp Web.")
            self._clic(pagina, self.sel["buscar"])
            self._enfocar(pagina, self.sel["buscar"])
            pagina.keyboard.press("Control+A")
            pagina.keyboard.press("Delete")
            pagina.keyboard.type(destino, delay=20)
            titulo = destino.replace("\\", "\\\\").replace('"', '\\"')
            resultado = f'#pane-side span[title="{titulo}"], span[title="{titulo}"]'
            if not self._esperar(pagina, resultado, 15):
                raise ErrorWhatsAppWeb(f"No encontré el chat o grupo '{destino}' (debe llamarse exactamente "
                                       "así en tu WhatsApp).")
            self._clic(pagina, resultado)
            if not self._esperar(pagina, caja, 30):
                raise ErrorWhatsAppWeb(f"Se encontró '{destino}' pero no se abrió el chat.")

    def _pegar(self, pagina, selector: str, texto: str = "", archivos: list[Path] | None = None) -> None:
        """Pega texto o imágenes con un evento 'paste' (respeta saltos de línea y emojis)."""
        datos = [{"nombre": a.name, "b64": base64.b64encode(a.read_bytes()).decode()} for a in archivos or []]
        self._js(pagina, """([sel, texto, datos]) => {
            const el = document.querySelector(sel);
            if (!el) return false;
            const dt = new DataTransfer();
            if (texto) dt.setData("text/plain", texto);
            for (const d of datos) {
                const bin = Uint8Array.from(atob(d.b64), c => c.charCodeAt(0));
                dt.items.add(new File([bin], d.nombre, { type: "image/png" }));
            }
            el.focus();
            el.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
            return true;
        }""", [selector, texto, datos])

    def _poner_archivos(self, pagina, selector: str, archivos: list[Path]) -> bool:
        """Carga las imágenes en el <input type=file> de 'Fotos y videos' (sin el diálogo de Windows).
        OJO: el menú Adjuntar tiene varios inputs que aceptan imágenes; el de "Nuevo sticker" también.
        Se usa solo el que acepta además video (= Fotos y videos) y nunca uno ligado a stickers;
        si no hay ninguno así, devuelve False y las imágenes se pegan (llegan como fotos normales)."""
        datos = [{"nombre": a.name, "b64": base64.b64encode(a.read_bytes()).decode()} for a in archivos]
        return bool(self._js(pagina, """([sel, datos]) => {
            const esSticker = x => {
                for (let e = x, i = 0; e && i < 5; e = e.parentElement, i++) {
                    const t = ((e.getAttribute && (e.getAttribute("aria-label") || e.getAttribute("title"))) || "")
                              + " " + (i ? (e.innerText || "").slice(0, 80) : "");
                    if (/sticker|calcoman|pegatina|figurinha/i.test(t)) return true;
                }
                return false;
            };
            const fotos = [...document.querySelectorAll(sel)]
                .filter(x => /video/i.test(x.accept || "") && !esSticker(x));
            const inp = fotos[fotos.length - 1];          // el del menú recién abierto
            if (!inp) return false;
            const dt = new DataTransfer();
            for (const d of datos) {
                const bin = Uint8Array.from(atob(d.b64), c => c.charCodeAt(0));
                dt.items.add(new File([bin], d.nombre, { type: "image/png" }));
            }
            inp.files = dt.files;
            inp.dispatchEvent(new Event("change", { bubbles: true }));
            return true;
        }""", [selector, datos], False))

    def _enviar_texto(self, pagina, texto: str) -> None:
        caja = self.sel["mensaje"]
        self._clic(pagina, caja)
        self._pegar(pagina, caja, texto=texto)
        time.sleep(0.4)
        if not self._texto(pagina, caja).strip():      # no aceptó el pegado: tecleo
            self._enfocar(pagina, caja)
            for i, linea in enumerate(texto.split("\n")):
                if i:
                    pagina.keyboard.press("Shift+Enter")
                if linea:
                    pagina.keyboard.insert_text(linea)
        self._enfocar(pagina, caja)
        pagina.keyboard.press("Enter")
        vacia = lambda: not self._texto(pagina, caja).strip()
        if not self._esperar_que(vacia, 3):            # el Enter no lo envió: botón Enviar del chat
            if not self._clic_real_enviar(pagina, en_footer=True):
                self._clic(pagina, ", ".join(f"#main footer {x.strip()}" for x in self.sel["enviar"].split(",")))
            if not self._esperar_que(vacia, 8):
                raise ErrorWhatsAppWeb("El texto quedó escrito pero WhatsApp no lo envió.")

    def _enviar_imagenes(self, pagina, imagenes: list[Path]) -> None:
        if not imagenes:
            return
        vista = self.sel["vista_previa"]
        # 1) Adjuntar → Fotos y videos (como FOTOS, nunca sticker); 2) si no, pegarlas en la caja
        hay_vista = lambda: self._hay_vista(pagina)
        como = self._adjuntar_fotos(pagina, imagenes)
        puestas = bool(como) and self._esperar_que(hay_vista, 20)
        if puestas:
            print(f"  Imágenes adjuntadas por la {como}.", flush=True)
        else:
            inputs = self._js(pagina, "() => [...document.querySelectorAll('input[type=file]')]"
                                      ".map(x => x.accept || '*').join(' | ')", None, "") or "ninguno"
            print(f"  Adjuntar no abrió la vista previa ({como or 'sin opción Fotos y videos'}; "
                  f"inputs de archivo: {inputs}). Pruebo arrastrando las imágenes al chat.", flush=True)
            pagina.keyboard.press("Escape")
            time.sleep(0.4)
            if self._soltar_archivos(pagina, imagenes) and self._esperar_que(hay_vista, 15):
                print("  Imágenes adjuntadas arrastrándolas al chat.", flush=True)
            else:
                print("  Arrastrar no abrió la vista previa; pruebo pegándolas.", flush=True)
                self._activar(pagina)
                self._pegar(pagina, self.sel["mensaje"], archivos=imagenes)
                if not self._esperar_que(hay_vista, 20):
                    raise ErrorWhatsAppWeb("No apareció la vista previa de las imágenes.")
        time.sleep(1.5)                                # que terminen de cargar las miniaturas
        # WhatsApp tarda en preparar varias imágenes y mientras tanto ignora Enviar: se reintenta.
        # Cada intento: 1) clic REAL en el botón Enviar de la vista previa (el de abajo a la derecha);
        # 2) clic real en "Escribe un mensaje" + Enter. Al final, clic simulado y una espera larga.
        cerrada = lambda: not hay_vista()
        enviado = False
        for intento in range(1, 6):
            if self._clic_en(pagina, self._js(pagina, self._JS_BOTON_VISTA, self.sel["enviar"], None)) \
                    and self._esperar_que(cerrada, 4):
                enviado = True
                break
            if self._clic_en(pagina, self._js(pagina, self._JS_COMENTARIO, None, None)):
                pagina.keyboard.press("Enter")
                if self._esperar_que(cerrada, 3):
                    enviado = True
                    break
            print(f"  La vista previa sigue abierta (intento {intento} de 5); reintento…", flush=True)
            time.sleep(1.0)
        if not enviado:
            self._boton_enviar_vista(pagina, clic=True)
        if not self._esperar_que(cerrada, 40):
            print(f"  Diagnóstico: {self._diagnostico_vista(pagina)}", flush=True)
            raise ErrorWhatsAppWeb("Las imágenes quedaron en la vista previa sin enviarse.")

    def _relojes(self, pagina) -> int:
        """Cantidad de mensajes con el relojito de 'pendiente' en el chat abierto."""
        return int(self._js(pagina, "s => document.querySelectorAll(s).length", self.sel["pendiente"], 0) or 0)

    def _salientes(self, pagina) -> int:
        return int(self._js(pagina, "s => document.querySelectorAll(s).length", self.sel["saliente"], 0) or 0)

    _JS_ENTREGA = """([saliente, antes, subiendo]) => {
        const nuevos = [...document.querySelectorAll(saliente)].slice(antes);
        if (!nuevos.length) return "nada";
        if (nuevos.some(m => m.querySelector(subiendo))) return "subiendo";
        return nuevos.every(m => m.querySelector('[data-icon*="check"]')) ? "entregado" : "sin_marca";
    }"""

    def _esperar_entrega(self, pagina, salientes_antes: int, relojes_antes: int, imagenes: bool = False) -> None:
        """Espera a que el mensaje recién enviado SALGA DE VERDAD antes de recargar la página o cerrar
        Edge: si se navega mientras las imágenes se suben, la subida se corta y nunca llegan.
        1) que aparezca la burbuja nueva en el chat; 2) que termine de subir (sin círculo de carga
        ni relojito) y tenga su ✓ (o lleve 6 s sin nada pendiente)."""
        tipo = "las imágenes" if imagenes else "el texto"
        if not self._esperar_que(lambda: self._salientes(pagina) > salientes_antes, 30):
            # no se reconoce la burbuja (WhatsApp cambió su página): esperar de más por seguridad
            print(f"  Aviso: no veo {tipo} en el chat; espero {20 if imagenes else 4} s por seguridad.", flush=True)
            time.sleep(20 if imagenes else 4)
            self._esperar_envio(pagina, relojes_antes)
            return
        limite = 300 if imagenes else 90
        fin, libre_desde, avisado = time.time() + limite, None, False
        while time.time() < fin:
            estado = self._js(pagina, self._JS_ENTREGA, [self.sel["saliente"], salientes_antes, self.sel["subiendo"]], "")
            if estado == "subiendo" or self._relojes(pagina) > relojes_antes:
                libre_desde = None
                if imagenes and not avisado and time.time() > fin - limite + 15:
                    print("  Las imágenes se siguen subiendo; espero a que terminen…", flush=True)
                    avisado = True
            elif estado == "entregado":
                time.sleep(1.0)
                return
            else:
                libre_desde = libre_desde or time.time()
                if time.time() - libre_desde >= 6:
                    return
            time.sleep(0.5)
        print(f"  Aviso: después de {limite} s {tipo} sigue(n) subiendo (¿internet lento o el celular sin "
              "conexión?). Sigo con el siguiente.", flush=True)

    def _esperar_envio(self, pagina, antes: int = 0, limite: int = 90) -> None:
        """Espera a que salgan los mensajes RECIÉN enviados: puede haber mensajes viejos del chat
        trabados con el relojito para siempre, así que se compara con los que había 'antes'.
        Si tarda demasiado solo avisa: WhatsApp los manda igual cuando vuelve la conexión."""
        time.sleep(1.0)
        if not self._esperar_que(lambda: self._relojes(pagina) <= antes, limite):
            print(f"  Aviso: después de {limite} s WhatsApp todavía muestra el mensaje como pendiente "
                  "(¿el celular sin internet?). Sigo con el siguiente.", flush=True)

    def enviar(self, texto: str, corto: str, imagenes: list[Path], numeros: list[str] | None = None) -> None:
        """Envía el texto y las imágenes a cada destino (número o nombre de chat/grupo)."""
        destinos = self.cfg_w.get("destinatarios", []) if numeros is None else numeros
        destinos = [d if isinstance(d, str) else str(d.get("destino", "")) for d in destinos]
        self.enviar_lotes([(texto, corto, imagenes, destinos)])

    def enviar_lotes(self, lotes, omitir: set[str] | None = None, progreso=None) -> None:
        """lotes = [(texto, corto, imagenes, destinos), ...]: cada grupo de destinos recibe su
        versión del corte (p. ej. todas las campañas o solo una), en una sola sesión de WhatsApp Web.
        omitir: partes ya enviadas ('<lote>|<destino>|texto' / '|imagenes') que no se repiten;
        progreso(parte) se llama apenas sale cada parte (así un reintento no duplica mensajes)."""
        from playwright.sync_api import sync_playwright
        omitir = omitir or set()
        trabajos = [(texto, imagenes, limpiar_destino(d)) for texto, _corto, imagenes, destinos in lotes
                    for d in destinos if limpiar_destino(d)]
        if not trabajos:
            raise ErrorWhatsAppWeb("No hay destinatarios configurados.")
        hecho = lambda texto, destino, parte: f"{clave_lote(texto)}|{destino}|{parte}" in omitir
        pendientes = [t for t in trabajos if not (hecho(t[0], t[2], "texto") and (not t[1] or hecho(t[0], t[2], "imagenes")))]
        for texto, imagenes, destino in trabajos:
            if (texto, imagenes, destino) not in pendientes:
                print(f"  {destino}: ya se le había enviado; no se repite.", flush=True)
        trabajos = pendientes
        if not trabajos:
            print("Todo ya estaba enviado.")
            return
        def marcar(texto, destino, parte):
            clave = f"{clave_lote(texto)}|{destino}|{parte}"
            omitir.add(clave)                       # un reintento no lo repite
            if progreso:
                progreso(clave)
        enviados, fallas = [], []
        with sync_playwright() as p:
            contexto = self._abrir(p, self.visible)
            try:
                pagina = self._pagina(contexto)
                self._version_navegador(pagina)
                # Si el primer destino es un número, se entra directo a su chat (una sola carga)
                primero = trabajos[0][2]
                url_inicial = self._url_chat(primero) if es_numero(primero) else None
                self._esperar_sesion(pagina, self.visible, self.espera_qr, url_inicial)
                self._marcar_vinculado()
                for i, (texto, imagenes, destino) in enumerate(trabajos):
                    for intento in (1, 2):
                        try:
                            t0 = time.time()
                            paso = lambda m: print(f"  {destino}: {m} ({time.time() - t0:.0f} s)", flush=True)
                            self._abrir_chat(pagina, destino,
                                             ya_cargado=(i == 0 and url_inicial is not None and intento == 1))
                            antes = self._relojes(pagina)
                            paso("chat abierto" + (f", {antes} mensaje(s) viejos pendientes" if antes else ""))
                            if hecho(texto, destino, "texto"):
                                paso("el texto ya se había enviado; no se repite")
                            else:
                                salientes = self._salientes(pagina)
                                self._enviar_texto(pagina, texto)
                                marcar(texto, destino, "texto")
                                self._esperar_entrega(pagina, salientes, antes)
                                paso("texto enviado")
                            if imagenes:
                                salientes = self._salientes(pagina)
                                self._enviar_imagenes(pagina, imagenes)
                                # NO pasar al siguiente (recargar la página o cerrar Edge) hasta
                                # que las imágenes terminen de subir
                                self._esperar_entrega(pagina, salientes, antes, imagenes=True)
                                marcar(texto, destino, "imagenes")
                                paso(f"{len(imagenes)} imagen(es) enviadas")
                            enviados.append(destino)
                            print(f"Enviado a {destino}")
                            break
                        except Exception as e:
                            self._capturar(contexto)
                            definitivo = re.search(r"no es v[aá]lido|no encontr[eé] el chat|invalid|no est[aá] en whatsapp",
                                                   str(e), re.IGNORECASE)
                            if intento == 1 and self._en_fondo and not definitivo:
                                print(f"  {destino}: en segundo plano no se pudo ({str(e).splitlines()[0]}); "
                                      "traigo la ventana al frente y lo reintento (sin repetir lo ya enviado).",
                                      flush=True)
                                self._mostrar(pagina)
                                continue
                            fallas.append(f"{destino}: {str(e).splitlines()[0]}")
                            print(f"No se pudo enviar a {destino}: {str(e).splitlines()[0]}")
                time.sleep(2)                  # margen para que WhatsApp termine de sincronizar
            finally:
                contexto.close()
        if fallas:
            raise ErrorWhatsAppWeb(f"Enviado a {len(enviados)} de {len(trabajos)}. Fallaron:\n  "
                                   + "\n  ".join(fallas))
