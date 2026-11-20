"""Prueba de punta a punta con datos INVENTADOS (no usa información real).

Genera un Excel con el mismo formato de OPORTUNIDADES_FC_PREMIUM_MDY y una
planilla de personal falsa, simula el buzón IMAP y la API de WhatsApp, y
ejecuta reporte.py dos veces (octubre y noviembre) para validar el historial.

    python prueba_simulada.py
"""
from __future__ import annotations

import email.encoders
import os
import random
import shutil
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
        "POSICION": ["Asesor Full Claro Black MDY"] * 5 + ["Asesor Clientes Premium MDY"] * 3,
        # el último asesor queda sin supervisor a propósito
        "SUPERVISOR": ["SUPERVISOR,UNO DEMO"] * 3 + ["SUPERVISOR,DOS DEMO  "] * 2
                      + ["SUPERVISORA TRES DEMO"] * 2 + [None]})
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


def verificar_supervisores() -> None:
    """Orden y totales del ranking por supervisor, con un caso armado a mano."""
    df = pd.DataFrame({
        "asesor": ["A", "A", "B", "B", "C", "C", "C", "D"],
        "oportunidad": [op.CUMPLIDA, op.DESPERDICIADA, op.CUMPLIDA, op.CUMPLIDA,
                        op.CUMPLIDA, op.DESPERDICIADA, op.DESPERDICIADA, op.CUMPLIDA],
        "campana": ["X"] * 4 + ["Y"] * 3 + ["X"],
        "supervisor": ["S1", "S1", "S2", "S2", "S3", "S3", "S3", op.SIN_SUPERVISOR]})
    s = op.ranking_supervisores(df)
    assert list(s["supervisor"]) == ["S2", "S1", "S3", op.SIN_SUPERVISOR], list(s["supervisor"])
    assert list(s["pct"].round(3)) == [1.0, 0.5, 0.333, 1.0]
    assert s.set_index("supervisor").loc["S3", "campana"] == "Y"
    assert s["cumplidas"].sum() == (df["oportunidad"] == op.CUMPLIDA).sum()

    # Ranking de asesores dentro de cada supervisor
    df["agente"] = df["asesor"]
    df["clase"] = df["subclase"] = "MOTIVO"
    df["dia_registro"] = df["fecha_hora"] = pd.Timestamp(2026, 11, 2, 9)
    c = op.calcular(df, pd.Timestamp(2026, 11, 2, 10).to_pydatetime(), ["X", "Y"])
    e = op.equipo(c, "S3")
    assert list(e["agente"]) == ["C"] and int(e["desperdiciadas"].iloc[0]) == 2
    assert c.equipos["cumplidas"].sum() == s["cumplidas"].sum(), "equipos no cuadra con supervisores"
    mejores, peores = op.mejores_y_peores(c.equipos.drop(columns="supervisor"), 2)
    assert list(mejores["agente"]) == ["B", "D"] and list(peores["agente"]) == ["C", "A"]


def verificar_campanas(tmp: Path) -> None:
    """Destinatarios con campaña: cada uno recibe su versión (todas o una sola campaña)."""
    excel = generar(tmp, 2026, 11, 18, 14)
    cfg = yaml.safe_load((tmp / "config.yaml").read_text(encoding="utf-8"))
    TODAS_N, PREM_N, PRUEBA = "51900000010", "51900000011", "51900000001"
    cfg["whatsapp"].update(metodo="api", confirmar=True, numero_prueba=PRUEBA,
                           destinatarios=[TODAS_N, {"destino": PREM_N, "campana": "Clientes Premium"}])
    config = tmp / "config_campanas.yaml"
    config.write_text(yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False), encoding="utf-8")
    enviados: list[dict] = []

    def post(url, **kw):
        if "json" in kw:
            enviados.append(kw["json"])
        r = mock.Mock(ok=True)
        r.json.return_value = {"id": "M"}
        return r

    base = ["--config", str(config), "--archivo", str(excel), "--sin-pausa"]
    with mock.patch("requests.post", post), mock.patch.dict("os.environ", {"WHATSAPP_TOKEN": "x"}), \
            mock.patch.object(reporte, "interactivo", lambda a: False):
        reporte.main(base)                                     # prueba: una versión por grupo
        textos = [m["text"]["body"] for m in enviados if m["type"] == "text"]
        assert {m["to"] for m in enviados} == {PRUEBA} and len(textos) == 2, textos
        assert "· todas las campañas)" in textos[0] and "· solo Clientes Premium)" in textos[1], textos[0][:90]
        assert sum(m["type"] == "image" for m in enviados) == 8
        pend = reporte.leer_pendiente()
        assert pend["grupos"] == {"Todas": [TODAS_N], "Clientes Premium": [PREM_N]}, pend["grupos"]

        enviados.clear()
        reporte.main(["--config", str(config), "--confirmar"])
        por = {}
        for m in enviados:
            por.setdefault(m["to"], []).append(m)
        assert set(por) == {TODAS_N, PREM_N}
        t_todas = next(m["text"]["body"] for m in por[TODAS_N] if m["type"] == "text")
        t_prem = next(m["text"]["body"] for m in por[PREM_N] if m["type"] == "text")
        assert "Full Claro Black" in t_todas and "Clientes Premium" in t_todas and "*Total*" in t_todas
        assert "— Clientes Premium — Corte" in t_prem, t_prem[:80]
        assert "Full Claro Black" not in t_prem and "*Total*" not in t_prem, "la versión Premium trae otra campaña"
        assert "ENVÍO DE PRUEBA" not in t_prem
        assert all(sum(x["type"] == "image" for x in v) == 4 for v in por.values())
        assert reporte.leer_pendiente() is None

        # Campaña inexistente → error claro
        cfg["whatsapp"]["destinatarios"] = [{"destino": "51900000012", "campana": "Campaña X"}]
        config.write_text(yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False), encoding="utf-8")
        try:
            reporte.main(base)
            raise AssertionError("debió rechazar una campaña que no existe")
        except SystemExit as e:
            assert "Campaña X" in str(e.code), e.code

    sal = Path(cfg["reporte"]["carpeta_salida"])
    for camp in ("clientes-premium", "full-claro-black"):
        assert (sal / camp / "corte.txt").exists() and len(list((sal / camp).glob("corte_*.png"))) == 4, camp
    assert "Total" not in (sal / "clientes-premium" / "corte.txt").read_text(encoding="utf-8").split("Top")[0]


def verificar_auto_confirmar(tmp: Path) -> None:
    """Si la prueba no se confirma ni descarta en auto_confirmar_min, se envía sola, una sola vez."""
    import json as _json
    import threading
    import time
    from datetime import datetime as dt, timedelta

    excel = generar(tmp, 2026, 11, 18, 14)
    cfg = yaml.safe_load((tmp / "config.yaml").read_text(encoding="utf-8"))
    PRUEBA, DEST = "51900000001", "51900000077"
    cfg["whatsapp"].update(metodo="api", confirmar=True, numero_prueba=PRUEBA, destinatarios=[DEST],
                           auto_confirmar_min=0.03)                     # ~2 segundos
    config = tmp / "config_auto.yaml"
    guardar = lambda: config.write_text(yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False), encoding="utf-8")
    guardar()
    enviados: list[dict] = []
    lock = threading.Lock()

    def post(url, **kw):
        if "json" in kw:
            with lock:
                enviados.append(kw["json"])
        r = mock.Mock(ok=True)
        r.json.return_value = {"id": "M"}
        return r

    textos_a = lambda n: [m for m in enviados if m["to"] == n and m["type"] == "text"]
    base = ["--config", str(config), "--archivo", str(excel)]
    with mock.patch("requests.post", post), mock.patch.dict("os.environ", {"WHATSAPP_TOKEN": "x"}), \
            mock.patch.object(reporte, "interactivo", lambda a: False):
        # 1) tarea programada: prueba → nadie responde → se envía sola
        t0 = time.time()
        reporte.main(base + ["--sin-pausa"])
        assert len(textos_a(PRUEBA)) == 1 and len(textos_a(DEST)) == 1, enviados
        assert 1.5 < time.time() - t0 < 30 and reporte.leer_pendiente() is None

        # 2) se confirma antes de que venza (como con el botón o CONFIRMAR_ENVIO.bat): no se repite
        enviados.clear()
        cfg["whatsapp"]["auto_confirmar_min"] = 0.08                     # ~5 segundos
        guardar()
        hilo = threading.Thread(target=reporte.main, args=(base + ["--sin-pausa"],))
        hilo.start()
        for _ in range(100):
            if reporte.leer_pendiente():
                break
            time.sleep(0.1)
        time.sleep(0.5)
        reporte.main(["--config", str(config), "--confirmar"])
        hilo.join(30)
        assert not hilo.is_alive() and len(textos_a(DEST)) == 1, f"se envió de más: {enviados}"

        # 3) candado: si otro proceso ya está confirmando, no se envía dos veces
        enviados.clear()
        cfg["whatsapp"]["auto_confirmar_min"] = 0
        guardar()
        reporte.main(base + ["--sin-pausa"])
        (reporte.PENDIENTE / "confirmando.lock").write_text("otro")
        assert reporte.confirmar_pendiente(cfg) is False and not textos_a(DEST)
        (reporte.PENDIENTE / "confirmando.lock").unlink()

        # 4) una prueba vieja sin respuesta se envía al arrancar la siguiente ejecución
        cfg["whatsapp"]["auto_confirmar_min"] = 5
        guardar()
        datos = _json.loads((reporte.PENDIENTE / "pendiente.json").read_text(encoding="utf-8"))
        datos["creado"] = f"{dt.now() - timedelta(minutes=6):%Y-%m-%d %H:%M:%S}"
        (reporte.PENDIENTE / "pendiente.json").write_text(_json.dumps(datos), encoding="utf-8")
        reporte.main(base + ["--sin-pausa", "--sin-espera"])
        assert len(textos_a(DEST)) == 1 and len(textos_a(PRUEBA)) == 2, enviados   # viejo enviado + nueva prueba

        # 5) con la interfaz abierta: al vencer, la interfaz lo confirma sola
        import interfaz
        enviados.clear()
        datos = _json.loads((reporte.PENDIENTE / "pendiente.json").read_text(encoding="utf-8"))
        datos["creado"] = f"{dt.now() - timedelta(minutes=6):%Y-%m-%d %H:%M:%S}"
        (reporte.PENDIENTE / "pendiente.json").write_text(_json.dumps(datos), encoding="utf-8")
        app = interfaz.App(config)
        estado = app.estado()
        assert estado["pendiente"]["vence"] and estado["config"]["auto_confirmar_min"] == 5
        assert app.revisar_auto_confirmar()
        for _ in range(200):
            if not app.trabajo.en_curso:
                break
            time.sleep(0.1)
        assert app.trabajo.ok and len(textos_a(DEST)) == 1 and reporte.leer_pendiente() is None
        assert not app.revisar_auto_confirmar(), "no hay nada pendiente: no debe hacer nada"

        # 6) si el envío automático falla, no se reintenta sin fin (máximo 3 veces)
        reporte.main(base + ["--sin-pausa", "--sin-espera"])
        assert [reporte.permitir_intento_auto() for _ in range(4)] == [True, True, True, False]
        reporte.descartar_pendiente()


def verificar_tipos_y_programacion(tmp: Path) -> None:
    """Acumulado del mes vs avance del día, la programación horaria y el listado completo de asesores."""
    from datetime import datetime as dt

    # programación: 08:00 acumulado (1 vez por día); 09:00–22:00 avance del día; fuera → nada
    reporte.ENVIOS.unlink(missing_ok=True)
    cfg = {"programacion": {"activa": True, "acumulado": "08:00", "dia_desde": "09:00", "dia_hasta": "22:00"}}
    hoy = dt.now().replace(second=0, microsecond=0)
    a = lambda h, m=0: reporte.decidir_tipo(cfg, hoy.replace(hour=h, minute=m))
    assert a(7, 30) is None and a(8, 5) == "acumulado" and a(10) == "acumulado"   # aún no salió hoy
    reporte.registrar_envio("<x@x>", "acumulado")
    assert a(8, 5) is None and a(10) == "dia" and a(22, 30) is None
    assert reporte.decidir_tipo({}) == "acumulado", "sin programación: siempre el acumulado (como antes)"
    # un correo enviado como avance del día puede enviarse después como acumulado (y viceversa)
    proc = {reporte.clave_proc("<m@x>", "dia")}
    assert reporte.ya_procesado("<m@x>", "dia", proc) and not reporte.ya_procesado("<m@x>", "acumulado", proc)
    assert reporte.ya_procesado("<viejo@x>", "acumulado", {"<viejo@x>"})      # registros anteriores
    reporte.ENVIOS.unlink(missing_ok=True)

    # avance del día + equipos completos (una imagen por supervisor, con TODOS sus asesores)
    excel = generar(tmp, 2026, 11, 18, 14)
    conf = yaml.safe_load((tmp / "config.yaml").read_text(encoding="utf-8"))
    conf["reporte"]["equipos"] = "completo"
    config = tmp / "config_tipos.yaml"
    config.write_text(yaml.safe_dump(conf, allow_unicode=True, sort_keys=False), encoding="utf-8")
    sal = Path(conf["reporte"]["carpeta_salida"])
    reporte.main(["--config", str(config), "--archivo", str(excel), "--prueba", "--tipo", "dia", "--sin-pausa"])
    texto = (sal / "corte.txt").read_text(encoding="utf-8")
    assert texto.startswith("📊 *AVANCE DEL DÍA — 18/11 hasta las 14:00*"), texto[:60]
    assert "vs ayer a esta hora" in texto and "Acumulado" not in texto and "Top 5 cumplidas de hoy" in texto
    assert "aprov." in texto and "desp." in texto and "total" in texto
    assert (sal / "tipo.txt").read_text() == "dia"
    equipos = sorted(sal.glob("corte_equipo_*.png"))
    assert len(equipos) == 4 and not (sal / "corte_equipos.png").exists(), [e.name for e in equipos]

    reporte.main(["--config", str(config), "--archivo", str(excel), "--prueba", "--tipo", "acumulado", "--sin-pausa"])
    texto = (sal / "corte.txt").read_text(encoding="utf-8")
    assert texto.startswith("📊 *OPORTUNIDADES MDY — Corte 18/11 14:00*") and "*Acumulado noviembre*" in texto
    assert len(texto) <= 4096, f"el texto supera el límite de WhatsApp: {len(texto)}"
    csv = pd.read_csv(sal / "asesores_por_supervisor.csv", sep=";", decimal=",")
    for _, g in csv.groupby("supervisor", sort=False):
        pcts = g["pct_aprovechamiento"].fillna(-1).tolist()
        assert pcts == sorted(pcts, reverse=True), f"el equipo no está ordenado por %: {pcts}"
    assert {"cumplidas", "desperdiciadas", "total", "pct_aprovechamiento"} <= set(csv.columns)


def verificar_lectura_thunderbird(tmp: Path, correo: bytes) -> None:
    """Bandeja mbox grande: se lee desde el final, igual resultado que el lector estándar."""
    import mailbox
    import time

    ruta = tmp / "INBOX_grande"
    mb = mailbox.mbox(ruta)
    relleno = "Hola,\nFrom esta linea empieza con From y Thunderbird la escapa.\n" + "x" * 900
    for i in range(3000):
        m = mailbox.mboxMessage(f"Subject: Otro correo {i}\nMessage-ID: <r{i}@x>\n\n{relleno}")
        mb.add(m)
        if i == 1500:                                # un corte viejo a la mitad
            viejo = mailbox.mboxMessage(correo)
            viejo.replace_header("Message-ID", "<viejo@x>")
            mb.add(viejo)
    nuevo = mailbox.mboxMessage(correo)
    nuevo.replace_header("Message-ID", "<nuevo@x>")
    mb.add(nuevo)
    borrado = mailbox.mboxMessage(correo)            # más reciente pero borrado en Thunderbird
    borrado.replace_header("Message-ID", "<borrado2@x>")
    borrado["X-Mozilla-Status"] = "0009"
    mb.add(borrado)
    for i in range(50):                              # correos posteriores que no son cortes
        mb.add(mailbox.mboxMessage(f"Subject: =?utf-8?q?Reuni=C3=B3n_{i}?=\n\n{relleno}"))
    mb.flush()
    mb.close()

    c = {"thunderbird_carpeta": str(ruta), "asunto": "OPORTUNIDADES DE MIGRACION - FULL CLARO / PREMIUM - MDY"}
    t = time.time()
    primero = next(reporte._mensajes_thunderbird(c))
    assert primero["Message-ID"] == "<nuevo@x>", primero["Message-ID"]
    assert time.time() - t < 2, "debió encontrarlo sin leer toda la bandeja"

    # Con bloques chicos (muchos cortes entre bloques) el recorrido completo coincide con mailbox
    original = reporte._BLOQUE_MBOX
    reporte._BLOQUE_MBOX = 4096
    try:
        ids = [m["Message-ID"] for m in reporte._mensajes_thunderbird(c)]
        crudos = [reporte._encabezados(x)[0]["Message-ID"] for x in reporte._mbox_al_reves(ruta)]
    finally:
        reporte._BLOQUE_MBOX = original
    assert ids == ["<nuevo@x>", "<viejo@x>"], ids
    esperado = [m["Message-ID"] for m in mailbox.mbox(ruta)][::-1]
    assert crudos == esperado, "el recorrido al revés no coincide con el lector estándar"
    adjunto = reporte._guardar_adjunto(primero, tmp, (".xlsx",))
    assert adjunto and adjunto.stat().st_size > 1000, "no se pudo extraer el Excel del correo"


def verificar_deteccion_thunderbird(tmp: Path, correo: bytes) -> None:
    """Busca las bandejas en un perfil de Thunderbird falso y elige/guarda la correcta."""
    raiz = tmp / "appdata" / "Thunderbird"
    perfil = raiz / "Profiles" / "abcd1234.default-release"
    externa = tmp / "otra_ubicacion" / "cuenta2"        # 'Directorio local' cambiado (prefs.js)
    for carpeta in [perfil / "ImapMail" / "mail.tuempresa.com" / "INBOX",
                    perfil / "ImapMail" / "mail.tuempresa.com" / "INBOX.sbd" / "Oportunidades",
                    perfil / "Mail" / "Local Folders" / "Trash", externa / "INBOX"]:
        carpeta.parent.mkdir(parents=True, exist_ok=True)
        carpeta.write_bytes(b"From - Thu Nov 19 10:00:00 2026\n" + correo)
        carpeta.with_name(carpeta.name + ".msf").write_text("indice")
    (raiz / "profiles.ini").write_text("[Profile0]\nName=default\nIsRelative=1\n"
                                       "Path=Profiles/abcd1234.default-release\n")
    ruta_js = str(externa).replace("\\", "\\\\")
    (perfil / "prefs.js").write_text(f'user_pref("mail.server.server2.directory", "{ruta_js}");\n')

    encontradas = reporte.buscar_carpetas_thunderbird(raiz)
    nombres = [p.relative_to(tmp).as_posix() for p in encontradas]
    assert nombres[0].endswith("INBOX.sbd/Oportunidades"), nombres      # primero la de Oportunidades
    assert len(encontradas) == 3 and not any(n.endswith("Trash") for n in nombres), nombres
    assert any(n.startswith("otra_ubicacion/") for n in nombres), "no leyó prefs.js"

    config = tmp / "config_tb.yaml"
    config.write_text('correo:\n  # comentario que debe quedar\n  thunderbird_carpeta: "C:/Users/TU_USUARIO/'
                      'AppData/Roaming/Thunderbird/Profiles/xxxx.default-release/ImapMail/x/INBOX"\n')
    c = {"thunderbird_carpeta": "C:/Users/TU_USUARIO/AppData/Roaming/Thunderbird/Profiles/xxxx.default-release/x"}
    with mock.patch.dict("os.environ", {"APPDATA": str(tmp / "appdata")}):
        try:                                           # varias y sin consola → explica y sale
            reporte.resolver_carpeta_thunderbird(c, config, interactivo_=False)
            raise AssertionError("debió pedir que elija la bandeja")
        except SystemExit:
            pass
        with mock.patch("builtins.input", lambda *_: "1"):
            elegida = reporte.resolver_carpeta_thunderbird(c, config, interactivo_=True)
        assert elegida == encontradas[0]
        texto = config.read_text()
        assert elegida.as_posix() in texto and "comentario que debe quedar" in texto, texto
        # Ya guardada: se usa sin preguntar
        assert reporte.resolver_carpeta_thunderbird(yaml.safe_load(texto)["correo"], config, False) == elegida
        # Con una sola bandeja y 'auto', la usa directo
        shutil.rmtree(perfil / "ImapMail")              # queda solo la de prefs.js (y Trash, que no cuenta)
        sola = reporte.resolver_carpeta_thunderbird({"thunderbird_carpeta": "auto"}, config, False)
        assert sola == externa / "INBOX", sola


def verificar_interfaz(tmp: Path) -> None:
    """La interfaz local: token obligatorio, estado, guardar configuración y una acción."""
    import json as _json
    import time
    import urllib.error
    import urllib.request

    import interfaz

    config = tmp / "config_ui.yaml"
    shutil.copy(tmp / "config.yaml", config)
    app, servidor, url = interfaz.iniciar(config)
    base = url.split("/?")[0]

    def pedir(ruta, datos=None, token=True):
        req = urllib.request.Request(base + ruta, method="POST" if datos is not None else "GET",
                                     data=None if datos is None else _json.dumps(datos).encode(),
                                     headers={"X-Token": app.token} if token else {})
        try:
            with urllib.request.urlopen(req, timeout=10) as r:
                return r.status, r.read()
        except urllib.error.HTTPError as e:
            return e.code, e.read()

    try:
        assert pedir("/api/estado", token=False)[0] == 403, "la API no debe responder sin token"
        assert pedir("/", token=False)[0] == 403
        codigo, html = pedir("/?t=" + app.token, token=False)
        assert codigo == 200 and app.token.encode() in html and b"__TOKEN__" not in html
        assert pedir("/img/salida/..%2Fconfig.yaml")[0] == 404, "no debe servir archivos fuera de las imágenes"

        e = _json.loads(pedir("/api/estado")[1])
        variantes = {v["nombre"]: v for v in e["ultimo"]["variantes"]}
        assert e["ultimo"]["texto"] and set(variantes) == {"Todas", "Full Claro Black", "Clientes Premium"}
        assert variantes["Todas"]["imagenes"][0] == "salida/corte_resumen.png", variantes["Todas"]["imagenes"]
        assert variantes["Clientes Premium"]["imagenes"][0] == "salida/clientes-premium/corte_resumen.png"
        assert pedir("/img/salida/corte_resumen.png")[1][:4] == b"\x89PNG"
        assert pedir("/img/salida/clientes-premium/corte_resumen.png")[1][:4] == b"\x89PNG"
        assert pedir("/img/salida/..%2F..%2Fx/corte_resumen.png")[0] == 404
        ases = _json.loads(pedir("/api/asesores")[1])
        assert ases["filas"] and {"supervisor", "asesor", "cumplidas", "desperdiciadas", "total",
                                  "pct_aprovechamiento"} <= set(ases["filas"][0]), ases
        assert pedir("/api/asesores", token=False)[0] == 403

        # Guardar configuración: números limpiados y el token va a credenciales.env, no a config
        cred = reporte.BASE / "credenciales.env"
        respaldo = cred.read_bytes() if cred.exists() else None
        try:
            datos = {"numero_prueba": "+51 900 000 009",
                     "destinatarios": ["51 911", "", {"destino": "+51922", "campana": "Clientes Premium"},
                                       {"destino": "Grupo X", "campana": "Campaña inventada"}],
                     "confirmar": True, "thunderbird_carpeta": "C:\\Users\\x\\INBOX", "token": "tok-de-prueba"}
            assert pedir("/api/config", datos)[0] == 200
            guardado = yaml.safe_load(config.read_text(encoding="utf-8"))
            assert guardado["whatsapp"]["numero_prueba"] == "51900000009"
            assert guardado["whatsapp"]["destinatarios"] == [
                "51911", {"destino": "51922", "campana": "Clientes Premium"}, "Grupo X"], guardado["whatsapp"]
            assert guardado["correo"]["thunderbird_carpeta"] == "C:/Users/x/INBOX"
            assert "tok-de-prueba" not in config.read_text(encoding="utf-8")
            prog = {"activa": True, "acumulado": "7:45", "dia_desde": "09:00", "dia_hasta": "malo"}
            assert pedir("/api/config", {"programacion": prog})[0] == 200
            guardado = yaml.safe_load(config.read_text(encoding="utf-8"))
            assert guardado["programacion"] == {"activa": True, "acumulado": "07:45", "dia_desde": "09:00",
                                                "dia_hasta": "22:00"}, guardado["programacion"]
            e2 = _json.loads(pedir("/api/estado")[1])
            assert e2["programacion"]["activa"] and e2["programacion"]["acumulado"] == "07:45"
            assert "WHATSAPP_TOKEN=tok-de-prueba" in cred.read_text(encoding="utf-8")
        finally:
            os.environ.pop("WHATSAPP_TOKEN", None)
            if respaldo is None:
                cred.unlink(missing_ok=True)
            else:
                cred.write_bytes(respaldo)

        # Una acción a la vez, con su salida
        assert pedir("/api/accion", {"accion": "borrar_todo"})[0] == 409
        assert pedir("/api/accion", {"accion": "descartar"})[0] == 200
        for _ in range(100):
            t = _json.loads(pedir("/api/trabajo")[1])
            if not t["en_curso"]:
                break
            time.sleep(0.1)
        assert t["ok"] and any("pendiente" in l for l in t["lineas"]), t
    finally:
        servidor.shutdown()
        servidor.server_close()


# Copia mínima de WhatsApp Web (misma estructura que usan los selectores de whatsapp_web.py)
WHATSAPP_FALSO = r"""<!doctype html><html><head><meta charset="utf-8"><title>WhatsApp</title></head><body>
<div id="app"></div>
<script>
delete Element.prototype.checkVisibility;        // como un Edge/Chrome anterior a la versión 105
const CHATS = ["Supervisores MDY", "Familia"];
const registrar = d => fetch("/registro", {method: "POST", body: JSON.stringify(d)});
function render() {
  const app = document.getElementById("app");
  if (!localStorage.vinculado) {               // pide QR y "lo escanean" a los 1.5 s
    app.innerHTML = '<canvas aria-label="Scan this QR code to link a device!"></canvas>';
    // la primera vez se recarga sola con el QR en pantalla (como WhatsApp Web real)
    if (!sessionStorage.recargado) { sessionStorage.recargado = "1"; setTimeout(() => location.reload(), 600); return; }
    setTimeout(() => { localStorage.vinculado = "1"; render(); }, 1500); return;
  }
  app.innerHTML = `<div id="side"><div contenteditable="true" data-tab="3" id="buscar"></div>
    <div id="pane-side" style="min-height:200px"></div></div><div id="principal"></div>`;
  const buscar = document.getElementById("buscar");
  buscar.addEventListener("input", () => {
    const q = buscar.innerText.trim().toLowerCase();
    document.getElementById("pane-side").innerHTML = CHATS.filter(c => q && c.toLowerCase().includes(q))
      .map(c => `<div><span title="${c}">${c}</span></div>`).join("");
    document.querySelectorAll("#pane-side span[title]").forEach(s => s.onclick = () => abrir(s.title));
  });
  const phone = new URLSearchParams(location.search).get("phone");
  if (location.pathname.startsWith("/send") && phone) {
    if (phone.startsWith("000")) document.getElementById("principal").innerHTML =
      '<div role="dialog">El número de teléfono compartido a través de la dirección URL no es válido.</div>';
    else {                                     // cartel "Iniciando chat… Cancelar" durante 2 s (como el real)
      document.getElementById("principal").innerHTML = '<div role="dialog">Iniciando chat <button>Cancelar</button></div>';
      setTimeout(() => abrir(phone), 2000);
    }
  }
}
function abrir(chat) {
  const p = document.getElementById("principal");
  p.innerHTML = `<div id="main"><div id="msgs"></div><footer><span data-icon="plus-rounded" aria-label="Adjuntar" style="display:inline-block;width:30px;height:30px"></span>
    <div contenteditable="true" data-tab="10" id="caja" style="min-height:20px"></div><button aria-label="Enviar" id="enviar-texto" style="width:40px;height:40px"><span data-icon="send"></span></button></footer></div>`;
  // en los grupos hay un mensaje viejo trabado con el relojito para siempre (como en el WhatsApp real)
  if (CHATS.includes(chat)) { const v = document.createElement("span"); v.setAttribute("data-icon", "msg-time");
    document.getElementById("msgs").appendChild(v); }
  const enviarTexto = () => { registrar({chat, tipo: "texto", texto: caja.innerText}); caja.innerText = ""; burbuja(300, 400); };
  // como WhatsApp: el botón Enviar ignora los clics simulados por JavaScript (isTrusted = false)
  document.getElementById("enviar-texto").onclick = e => { if (e.isTrusted) enviarTexto(); };
  const caja = document.getElementById("caja");
  caja.addEventListener("paste", e => {
    e.preventDefault();
    const files = [...e.clipboardData.files];
    if (files.length) { if (e.isTrusted) vista(chat, files.length); return; }   // pegado simulado de imágenes: ignorado
    caja.innerText = e.clipboardData.getData("text/plain");
  });
  caja.addEventListener("keydown", e => {
    // en los grupos el Enter no envía (como cuando WhatsApp ignora la tecla): hay que usar el botón
    if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); if (!CHATS.includes(chat)) enviarTexto(); }
  });
  // arrastrar y soltar archivos sobre el chat abre la vista previa (solo un arrastre real)
  const main = document.getElementById("main");
  main.style.minHeight = "300px";
  main.addEventListener("dragover", e => e.preventDefault());
  main.addEventListener("drop", e => {
    e.preventDefault();
    if (e.isTrusted && e.dataTransfer.files.length) vista(chat, e.dataTransfer.files.length);
  });
  document.querySelector('[aria-label="Adjuntar"]').onclick = () => setTimeout(() => {   // menú lento (1.2 s)
    // menú como el real: el input de "Nuevo sticker" (image/*) ya está en la página, pero el de
    // "Fotos y videos" NO existe hasta pulsar esa opción, que abre el diálogo de archivos.
    // En el chat 51944444444 el menú NO trae "Fotos y videos" (obliga a arrastrar y soltar).
    const menu = document.createElement("ul");
    const conFotos = chat !== "51944444444";
    // en el chat 51955555555 la opción no dice "Fotos y videos": solo se reconoce por su ícono
    const etiqueta = chat === "51955555555" ? "Imágenes" : "Fotos y videos";
    menu.innerHTML = `<li role="button" style="padding:8px;width:160px"><span data-icon="document-refreshed"></span><span>Documento</span></li>`
      + (conFotos ? `<li role="button" id="op-fotos" style="padding:8px;width:160px"><span data-icon="media-refreshed"></span><span>${etiqueta}</span></li>` : "")
      + `<li role="button" style="padding:8px;width:160px"><span>Nuevo sticker</span><input type="file" accept="image/*" style="display:none"></li>`;
    document.body.appendChild(menu);
    const sticker = menu.querySelector("input");
    sticker.onchange = () => { registrar({chat, tipo: "sticker", n: sticker.files.length}); menu.remove(); burbuja(300, 400); };
    if (conFotos) menu.querySelector("#op-fotos").addEventListener("click", e => {
      if (!e.isTrusted) return;                // como el real: solo un clic de verdad abre el diálogo
      const fotos = document.createElement("input"); fotos.type = "file"; fotos.multiple = true;
      fotos.accept = "image/*,video/mp4,video/3gpp"; fotos.style.display = "none";
      fotos.onchange = () => { vista(chat, fotos.files.length); menu.remove(); fotos.remove(); };
      document.body.appendChild(fotos); fotos.click();
    });
  }, 1200);
}
function vista(chat, n) {                     // vista previa como la real (foto del usuario)
  // pantalla completa; ícono "send" de señuelo arriba; caja "Escribe un mensaje"; botón Enviar redondo
  // abajo a la derecha SIN aria-label; durante 2.5 s (preparando imágenes) ignora clics y Enter
  const d = document.createElement("div"); d.className = "vista-medios";
  d.style.cssText = "position:fixed;inset:0;background:#eef";
  d.innerHTML = `<span data-icon="send-dim" style="position:absolute;left:10px;top:10px;width:20px;height:20px"></span>
    <div contenteditable="true" aria-label="Escribe un mensaje" style="position:absolute;left:40px;right:120px;bottom:90px;height:40px;background:#fff"></div>
    <div role="button" style="position:absolute;right:30px;bottom:30px;width:56px;height:56px;border-radius:50%;background:#0a0">
      <span data-icon="wds-ic-send-filled" style="display:block;width:24px;height:24px;margin:16px"></span></div>`;
  document.body.appendChild(d);
  const desde = Date.now(), listo = () => Date.now() - desde > 2500;
  // como el real: la burbuja tarda en aparecer y las imágenes se SUBEN unos segundos (círculo de
  // carga); recién al terminar llegan. Si la página se recarga o se cierra antes, se pierden.
  const enviar = () => { d.remove(); burbuja(1500, 4000, () => registrar({chat, tipo: "imagenes", n})); };
  d.querySelector('[role="button"]').addEventListener("click", e => {
    if (!e.isTrusted || !listo()) return;      // ignora clics simulados y los de antes de terminar de preparar
    enviar();
  });
  d.querySelector("[contenteditable]").addEventListener("keydown", e => {
    if (e.key === "Enter" && e.isTrusted && listo()) { e.preventDefault(); enviar(); }
  });
}
function burbuja(aparece, sube, alLlegar) {      // mensaje enviado: aparece, se sube (relojito/carga) y llega (✓✓)
  setTimeout(() => {
    const m = document.createElement("div"); m.className = "message-out";
    m.innerHTML = '<span data-icon="media-cancel"></span><span data-icon="msg-time"></span>';
    document.getElementById("msgs").appendChild(m);
    setTimeout(() => { m.innerHTML = '<span data-icon="msg-dblcheck"></span>'; if (alLlegar) alLlegar(); }, sube);
  }, aparece);
}
render();
</script></body></html>"""


def verificar_sin_chequeos_de_visibilidad() -> None:
    """whatsapp_web.py no debe usar acciones de Playwright con chequeo de visibilidad
    (locator.click, wait_for, wait_for_selector...): dependen de element.checkVisibility, que no
    existe en Edge/Chrome < 105, comunes en PCs corporativas. Se usan los helpers _hay/_clic/_esperar."""
    import ast

    import whatsapp_web
    prohibidos = {"locator", "wait_for_selector", "wait_for", "click", "fill", "hover", "check",
                  "inner_text", "text_content", "set_input_files", "is_visible", "query_selector"}
    fuente = Path(whatsapp_web.__file__)
    if not fuente.exists():                     # dentro del .exe no está el código fuente
        return
    arbol = ast.parse(fuente.read_text(encoding="utf-8"))
    es_mouse = lambda f: isinstance(f.value, ast.Attribute) and f.value.attr == "mouse"   # clic por coordenadas: OK
    usados = sorted({f"{n.func.attr} (línea {n.lineno})" for n in ast.walk(arbol)
                     if isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)
                     and n.func.attr in prohibidos and not es_mouse(n.func)})
    assert not usados, f"whatsapp_web.py usa acciones de Playwright no compatibles con Edge viejo: {usados}"


def verificar_whatsapp_web(tmp: Path) -> None:
    """Automatización de WhatsApp Web contra la copia falsa (sin internet ni WhatsApp real)."""
    import json as _json
    import threading
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

    import whatsapp_web

    registro: list[dict] = []
    cargas: list[str] = []                          # cada carga completa de WhatsApp Web

    class Falso(BaseHTTPRequestHandler):
        def log_message(self, *a): pass
        def do_GET(self):
            if not self.path.startswith("/favicon"):
                cargas.append(self.path)
            cuerpo = WHATSAPP_FALSO.encode()
            self.send_response(200); self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(cuerpo))); self.end_headers(); self.wfile.write(cuerpo)
        def do_POST(self):
            registro.append(_json.loads(self.rfile.read(int(self.headers["Content-Length"]))))
            self.send_response(204); self.end_headers()

    if sys.platform.startswith("linux") and not os.environ.get("DISPLAY"):
        print("Aviso: no se probó WhatsApp Web (Linux sin pantalla; usa xvfb-run python prueba_simulada.py)")
        return
    servidor = ThreadingHTTPServer(("127.0.0.1", 0), Falso)
    threading.Thread(target=servidor.serve_forever, daemon=True).start()
    chromium = Path("/opt/pw-browsers/chromium")
    cfg = {"whatsapp": {"destinatarios": ["+51 911 111 111", "Supervisores MDY"]},
           "whatsapp_web": {"url": f"http://127.0.0.1:{servidor.server_address[1]}", "visible": False,
                            "navegador": str(chromium) if chromium.exists() else "msedge",
                            "carpeta_sesion": str(tmp / "wa_sesion"), "espera_qr_seg": 30}}
    texto = "📊 *OPORTUNIDADES MDY*\n\nlínea 2 con ñ y emojis ✅\núltima línea"
    imagenes = sorted((tmp / "salida").glob("corte_*.png"))
    try:
        wa = whatsapp_web.WhatsAppWeb(cfg, tmp)
        try:
            wa.enviar(texto, "", imagenes)          # oculto y sin vincular → error claro
            raise AssertionError("debió pedir vincular WhatsApp Web")
        except whatsapp_web.ErrorWhatsAppWeb as e:
            if "No pude abrir el navegador" in str(e):
                print(f"Aviso: no se probó WhatsApp Web en esta PC ({e})")
                return
            assert "no está vinculado" in str(e), e
        wa.vincular()                               # muestra el QR y lo "escanean"
        assert wa.vinculado(), "no quedó marcado como vinculado"

        cargas.clear()
        wa.enviar(texto, "", imagenes)
        # número primero → se entra directo a su chat; el grupo se abre con el buscador, sin recargar
        assert cargas == ["/send?phone=51911111111"], f"cargó WhatsApp Web de más: {cargas}"
        por_chat = {}
        for r in registro:
            por_chat.setdefault(r["chat"], []).append(r)
        assert set(por_chat) == {"51911111111", "Supervisores MDY"}, registro
        for chat, msgs in por_chat.items():
            assert msgs[0] == {"chat": chat, "tipo": "texto", "texto": texto}, msgs[0]
            assert msgs[1] == {"chat": chat, "tipo": "imagenes", "n": len(imagenes)}, msgs[1]

        registro.clear()                            # un destino falla: los demás igual se envían
        try:
            wa.enviar(texto, "", imagenes, ["00012345", "Supervisores MDY", "Grupo que no existe"])
            raise AssertionError("debió avisar de los destinos que fallaron")
        except whatsapp_web.ErrorWhatsAppWeb as e:
            assert "Enviado a 1 de 3" in str(e) and "no es válido" in str(e) and "Grupo que no existe" in str(e), e
        assert [r["chat"] for r in registro] == ["Supervisores MDY"] * 2, registro

        # Segundo plano: ventana visible pero FUERA de la pantalla y sin traerla al frente; envía igual
        registro.clear()
        cfg_fondo = {**cfg, "whatsapp_web": {**cfg["whatsapp_web"], "visible": True, "segundo_plano": True}}
        wf = whatsapp_web.WhatsAppWeb(cfg_fondo, tmp)
        wf.enviar(texto, "", imagenes, ["51933333333"])
        assert wf._en_fondo, "debió enviar en segundo plano"
        assert [r["tipo"] for r in registro] == ["texto", "imagenes"], registro

        # La opción no dice "Fotos y videos" (solo su ícono la identifica): igual se encuentra
        registro.clear()
        wa.enviar(texto, "", imagenes, ["51955555555"])
        assert [r["tipo"] for r in registro] == ["texto", "imagenes"], f"no reconoció la opción por el ícono: {registro}"

        # Sin la opción "Fotos y videos" en el menú: las imágenes se arrastran y sueltan sobre el chat
        registro.clear()
        wa.enviar(texto, "", imagenes, ["51944444444"])
        assert [r["tipo"] for r in registro] == ["texto", "imagenes"], f"no envió las imágenes arrastrándolas: {registro}"

        # Reintento: lo que ya salió no se repite (el error de ayer: mismo corte 2 veces al mismo número)
        registro.clear()
        hechos: set[str] = set()
        try:
            wa.enviar_lotes([(texto, "", imagenes, ["51922222222", "Grupo que no existe"])],
                            omitir=set(), progreso=hechos.add)
        except whatsapp_web.ErrorWhatsAppWeb:
            pass
        assert len([r for r in registro if r["chat"] == "51922222222"]) == 2 and len(hechos) == 2, hechos
        registro.clear()
        wa.enviar_lotes([(texto, "", imagenes, ["51922222222", "Supervisores MDY"])], omitir=hechos,
                        progreso=hechos.add)
        assert [r["chat"] for r in registro] == ["Supervisores MDY"] * 2, f"repitió envíos: {registro}"
        # La ventana de Edge del programa lleva la marca en el título y, en Windows, se encuentra
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            ctx = wa._abrir(p, True)
            try:
                pg = ctx.pages[0] if ctx.pages else ctx.new_page()
                pg.goto(cfg["whatsapp_web"]["url"])
                pg.wait_for_timeout(800)
                assert pg.title().startswith(whatsapp_web.MARCA), pg.title()
                if os.name == "nt":
                    assert whatsapp_web.ventana_al_frente() >= 1, "no encontró la ventana de Edge en Windows"
            finally:
                ctx.close()
        assert whatsapp_web.limpiar_destino(" +51 (987) 654-321 ") == "51987654321"
        assert whatsapp_web.limpiar_destino("Supervisores MDY") == "Supervisores MDY"
    finally:
        servidor.shutdown()


def main() -> None:
    tmp = Path(tempfile.mkdtemp(prefix="corte_"))
    cfg = yaml.safe_load((reporte.RECURSOS / "config.ejemplo.yaml").read_text(encoding="utf-8"))
    cfg["correo"]["origen"] = "imap"
    cfg["excel"]["personal_archivo"] = str(tmp / "personal.xlsx")
    cfg["reporte"].update(carpeta_salida=str(tmp / "salida"), historial=str(tmp / "historial.csv"))
    cfg["whatsapp"]["confirmar"] = False          # envío directo; la confirmación se prueba aparte
    cfg["whatsapp"]["metodo"] = "api"             # Cloud API simulada; WhatsApp Web se prueba aparte
    cfg["reporte"]["equipos"] = "top"             # 4 imágenes por envío (el modo completo se prueba aparte)
    cfg["whatsapp"]["auto_confirmar_min"] = 0     # sin envío automático (se prueba aparte)
    (tmp / "config.yaml").write_text(yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False), encoding="utf-8")
    reporte.ESTADO = tmp / "procesados.json"
    reporte.PENDIENTE = tmp / "pendiente"
    reporte.ENVIOS = tmp / "envios.json"

    buzon: list[bytes] = []
    llamadas: list[str] = []
    mensajes: list[dict] = []                 # cuerpo de cada POST a /messages

    class IMAPFalso:
        def __init__(self, *a): self.literal = None
        def login(self, *a): pass
        def select(self, *a, **k): return "OK", [b""]
        def search(self, *a): return "OK", [" ".join(str(i + 1) for i in range(len(buzon))).encode()]
        def fetch(self, n, q): return "OK", [(n, buzon[int(n) - 1])]
        def logout(self): pass

    def post_falso(url, **kw):
        llamadas.append(url.rsplit("/", 1)[-1] + ":" + str(kw.get("json", {}).get("type", "media")))
        if "json" in kw:
            mensajes.append(kw["json"])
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
    assert llamadas.count("messages:image") == 12 and llamadas.count("messages:text") == 3
    assert "Ranking por supervisor" in texto and "Supervisor, Dos Demo (Full Claro Black)" in texto, \
        "no armó el ranking por supervisor"
    lineas_sup = texto.split("Ranking por supervisor")[1].split("\n\n")[0].splitlines()[1:]
    assert lineas_sup[-1].startswith("• Sin supervisor"), "Sin supervisor debe ir al final y sin número"
    assert (tmp / "salida" / "corte_supervisores.png").exists()
    assert (tmp / "salida" / "corte_equipos.png").exists()
    eq = pd.read_csv(tmp / "salida" / "asesores_por_supervisor.csv", sep=";", decimal=",")
    assert len(eq) == len(NOMBRES) and eq["asesor"].is_unique, "cada asesor debe salir una vez"
    assert list(eq["supervisor"].drop_duplicates())[-1] == op.SIN_SUPERVISOR
    assert (eq.groupby("supervisor")["puesto"].min() == 1).all()
    assert "customer_id" not in eq.columns
    verificar_supervisores()
    verificar_campanas(tmp)
    verificar_tipos_y_programacion(tmp)
    verificar_auto_confirmar(tmp)
    verificar_lectura_thunderbird(tmp, buzon[1])
    verificar_deteccion_thunderbird(tmp, buzon[1])
    verificar_interfaz(tmp)
    verificar_sin_chequeos_de_visibilidad()
    verificar_whatsapp_web(tmp)

    # Envío de prueba → confirmación (whatsapp.confirmar: true)
    PRUEBA, DEST = "51900000001", ["51900000002", "51900000003"]
    cfg["whatsapp"].update(confirmar=True, numero_prueba=PRUEBA, destinatarios=DEST)
    cfg["correo"]["origen"] = "imap"
    (tmp / "config.yaml").write_text(yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False), encoding="utf-8")
    reporte.ESTADO.unlink()
    argv = ["reporte.py", "--config", str(tmp / "config.yaml")]
    destinos = lambda: [m["to"] for m in mensajes]
    with mock.patch("imaplib.IMAP4_SSL", IMAPFalso), mock.patch("requests.post", post_falso), \
            mock.patch.dict("os.environ", env), mock.patch.object(reporte, "interactivo", lambda a: False):
        mensajes.clear()
        with mock.patch.object(sys, "argv", argv):
            reporte.main()                                  # 1) solo al número de prueba
        assert set(destinos()) == {PRUEBA}, f"la prueba llegó a otros números: {set(destinos())}"
        assert "ENVÍO DE PRUEBA" in mensajes[0]["text"]["body"]
        assert sum(m["type"] == "image" for m in mensajes) == 4
        assert reporte.leer_pendiente()["msg_id"] == "<nov@x>"
        assert not reporte.ESTADO.exists(), "no debe marcarse enviado antes de confirmar"

        mensajes.clear()
        with mock.patch.object(sys, "argv", argv):
            reporte.main()                                  # 2) tarea programada otra vez
        assert not mensajes, "repitió la prueba de un corte pendiente"

        with mock.patch.object(sys, "argv", argv + ["--confirmar"]):
            reporte.main()                                  # 3) confirmación
        assert sorted(set(destinos())) == DEST and destinos().count(PRUEBA) == 0
        assert "ENVÍO DE PRUEBA" not in mensajes[0]["text"]["body"]
        assert sum(m["type"] == "image" for m in mensajes) == 4 * len(DEST)
        assert "<nov@x>" in reporte.ESTADO.read_text() and reporte.leer_pendiente() is None

        mensajes.clear()
        with mock.patch.object(sys, "argv", argv):
            reporte.main()                                  # 4) ya enviado: nada
        with mock.patch.object(sys, "argv", argv + ["--confirmar"]):
            reporte.main()                                  #    y no hay nada que confirmar
        assert not mensajes

        # Corte nuevo con alguien en la consola: responde S → prueba y envío en la misma ejecución
        buzon.append(correo_con(generar(tmp, 2026, 11, 18, 16), "<nov16@x>"))
        with mock.patch.object(reporte, "interactivo", lambda a: True), \
                mock.patch("builtins.input", lambda *_: "s"), mock.patch.object(sys, "argv", argv):
            reporte.main()
        assert set(destinos()[:5]) == {PRUEBA} and sorted(set(destinos()[5:])) == DEST, destinos()
        assert "<nov16@x>" in reporte.ESTADO.read_text()

        # Corte nuevo que se descarta: no llega a los destinatarios y no se vuelve a probar
        mensajes.clear()
        buzon.append(correo_con(generar(tmp, 2026, 11, 18, 17), "<nov17@x>"))
        with mock.patch.object(sys, "argv", argv):
            reporte.main()
        with mock.patch.object(sys, "argv", argv + ["--descartar"]):
            reporte.main()
        with mock.patch.object(sys, "argv", argv):
            reporte.main()
        assert set(destinos()) == {PRUEBA} and len([m for m in mensajes if m["type"] == "text"]) == 1
        assert "<nov17@x>" in reporte.ESTADO.read_text() and reporte.leer_pendiente() is None
    hist = pd.read_csv(tmp / "historial.csv")
    assert "customer_id" not in hist.columns, "el historial no debe guardar datos del cliente"
    print(f"\nOK — prueba simulada superada. Archivos generados en {tmp}")


if __name__ == "__main__":
    # La consola de Windows (cp1252) no puede imprimir los emojis del corte
    for flujo in (sys.stdout, sys.stderr):
        if hasattr(flujo, "reconfigure"):
            flujo.reconfigure(encoding="utf-8", errors="replace")
    main()
