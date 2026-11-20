# Corte automático de Oportunidades MDY → WhatsApp

Idioma del proyecto: **español**, en código, comentarios, mensajes al usuario y commits.

## 1. Qué hace

Un ejecutable portable para Windows (`CorteOportunidades.exe`) que, en la PC del analista:

1. Busca el correo más reciente con asunto
   `OPORTUNIDADES DE MIGRACION - FULL CLARO / PREMIUM - MDY - AAAAMMDD Corte HH`,
   leyéndolo de **Thunderbird** (buzón local mbox/maildir) o por **IMAP**.
   Con `thunderbird_carpeta: auto` (o la ruta de ejemplo, o una que no existe) busca la bandeja
   con `buscar_carpetas_thunderbird()`: perfiles de profiles.ini y `Profiles/`, cuentas de
   `ImapMail/`, `Mail/` y de `mail.server.serverN.directory` en prefs.js; solo archivos con su `.msf`
   llamados INBOX o que contengan "oportunidad" (estas primero). Una sola → la usa; varias → en
   consola pregunta y guarda la elegida en config.yaml (sin perder comentarios); en tarea programada
   lista las opciones y sale.
   Lectura del mbox **de atrás hacia adelante** (`_mbox_al_reves()`, bloques de 8 MB) mirando solo
   encabezados: Thunderbird agrega al final, así que el corte más reciente sale en milisegundos aunque
   la bandeja pese GB. No volver a `mailbox.mbox` (parsea todo el archivo).
2. Extrae el adjunto `OPORTUNIDADES_FC_PREMIUM_MDY_AAAAMMDD_HH.xlsx`.
3. Reproduce los indicadores del dashboard de Excel del área (`Dashboard_OPORTUNIDADES_FC_PREMIUM_MDY_<MES>.xlsx`).
4. Arma el corte (texto con formato de WhatsApp y 4 imágenes PNG: resumen, ranking, supervisores y asesores por supervisor) y lo envía por la
   **WhatsApp Web automatizado** (`whatsapp.metodo: web`, por defecto: tu propio WhatsApp en
   Edge, tipo RPA) o por la **WhatsApp Business Cloud API** de Meta (`metodo: api`).
5. Con `whatsapp.confirmar: true`, envía primero una **prueba** a `whatsapp.numero_prueba` y solo
   lo envía a los destinatarios cuando se **confirma**.
6. Recuerda qué correos ya envió para no repetir, y acumula un historial para comparar contra el mes anterior.

Se ejecuta con doble clic, por consola o desde una tarea programada de Windows (`--programar 30`).

## 2. Estructura

```
(raíz del repositorio)
├── CLAUDE.md            # esta guía (sin el anexo de código)
├── reporte.py           # CLI y flujo: correo (Thunderbird/IMAP/.eml) → corte → WhatsApp; entrada del .exe
├── oportunidades.py     # lógica de negocio: lectura, cruce con personal, KPIs, rankings, motivos, texto
├── whatsapp_web.py      # envío por WhatsApp Web automatizado (Playwright + Edge de Windows)
├── graficos.py          # imágenes PNG (matplotlib, backend Agg)
├── interfaz.py          # interfaz local (servidor HTTP en 127.0.0.1 + token); llama a reporte.main()
├── interfaz.html        # la página de la interfaz (va dentro del .exe)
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
  (`Asesor Full Claro Black MDY`, `Asesor Clientes Premium MDY`, supervisores, etc.) y
  `SUPERVISOR` (nombre del supervisor del asesor; opcional, igual que la columna SUPERVISOR de DATA).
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
- **Ranking por supervisor**: cumplidas, desperdiciadas y % del mes agrupando por el `SUPERVISOR`
  de CRUCE (igual que agrupar DATA por SUPERVISOR). Orden: `%` desc y luego `cumplidas` desc.
  La campaña mostrada es la de la mayoría de sus registros. Los asesores sin supervisor van al
  final como "Sin supervisor", sin número. Texto + imagen `corte_supervisores.png`
  (barras con el color de la campaña y línea de referencia en el % total).
- **Asesores por supervisor**: dentro de cada supervisor (en el orden del ranking de supervisores),
  Top cumplidas y Top desperdicio con las mismas reglas que el ranking por campaña
  (`mejores_y_peores()`). Va solo como imagen `corte_equipos.png` (en el texto no cabe por el
  límite de 4096 caracteres). El equipo completo queda en `salida/asesores_por_supervisor.csv`
  (`;` y coma decimal, para Excel en español); no se envía. Un asesor con dos códigos en
  campañas distintas aparece en el equipo de cada supervisor: es correcto.
- **Versiones por campaña**: además del corte con todas las campañas (`salida/`), siempre se arma uno
  por campaña (`salida/<campaña>/`, `reporte.carpeta_variante()`) con `op.calcular(..., solo=campaña)`:
  mismos cálculos filtrados, sin fila "Total" (`Corte.filas_kpi`), título con la campaña y su color
  fijo (`graficos.color_campana()`, según el orden de `excel.campanas`). Cada destinatario es un texto
  (recibe "Todas") o `{destino, campana}`; `destinos_por_variante()` los agrupa y valida la campaña.
  Prueba: una versión por grupo al número de prueba. Pendiente guarda `variantes` y `grupos`
  (a quién va cada versión) y confirmar envía eso. Los clientes tienen `enviar_lotes()`
  (WhatsApp Web: una sola sesión de Edge para todos los lotes).
- **Tipos de corte** (`--tipo acumulado|dia|auto`, `reporte.TIPOS`): *acumulado* = mes hasta la hora del
  corte vs. mes anterior (lo de siempre); *dia* = avance del día (`op.calcular(..., periodo="dia")`):
  KPIs, rankings, supervisores, equipos y motivos solo con registros de hoy, comparados con ayer a la
  misma hora; gráficos por hora. `auto` → `decidir_tipo()` según `programacion` (activa, `acumulado`
  HH:MM = 1 vez por día desde esa hora, `dia_desde`–`dia_hasta` = avance del día; fuera → no se
  envía). Último acumulado enviado en `envios.json`. Un correo se registra como enviado **por tipo**
  (`clave_proc()` = `msg_id#tipo`; registros viejos sin `#` cuentan como acumulado): el mismo corte
  puede ir de mañana como acumulado aunque ya haya ido como avance del día.
- **No repetir envíos al reintentar**: `_enviar_con_avance()` guarda en `envios.json` → `parciales` qué
  parte (texto / imágenes) ya salió a cada destino (`whatsapp_web.clave_lote()` + destino + parte);
  `enviar_lotes(lotes, omitir, progreso)` salta lo hecho. Se usa en prueba, confirmación y envío directo.
- **Mostrar siempre aprovechadas, desperdiciadas, total y %** (texto, ranking, supervisores, equipos).
- **Asesores por supervisor, listado completo** (`reporte.equipos: completo`, por defecto): una imagen por
  supervisor (`graficos.imagenes_equipos_completos()`, `corte_equipo_NN_<nombre>.png`) con TODOS sus
  asesores ordenados por % (`op.equipo_completo()`); `top` = la imagen anterior con el top; `no` = sin
  imagen. Además la pestaña **Asesores** de la interfaz (`/api/asesores`, desde el CSV).
  `armar_variante()` borra los `corte_*.png` viejos antes de generar.
- **Motivos de desperdicio**: conteo de `clase` sobre las desperdiciadas del mes (también `subclase`).
- **Nombres** (asesores y supervisores) se muestran con `nombre_legible()` (`APELLIDO,NOMBRE` → `Apellido, Nombre`, en Title Case).
- **No repetir envíos**: el `Message-ID` del correo enviado se guarda en `procesados.json`. Si el
  correo más reciente ya fue enviado, no se hace nada (aunque existan correos más viejos sin enviar).
- **Prueba y confirmación** (`whatsapp.confirmar: true`; si falta la clave, envío directo):
  1. Corte nuevo → se copia a `pendiente/` (texto, resumen corto e imágenes) y se envía **solo** a
     `numero_prueba`, con el aviso "🧪 ENVÍO DE PRUEBA" delante del texto. Aún no va a `procesados.json`.
  2. Confirmar envía a `destinatarios` **lo guardado en `pendiente/`** (no se recalcula) y recién
     entonces registra el `Message-ID`. Formas: responder `S` en la consola (solo si `interactivo()`:
     doble clic/cmd, nunca la tarea programada), `--confirmar` o `CONFIRMAR_ENVIO.bat`.
  3. `--descartar` / `DESCARTAR_ENVIO.bat` / responder `D`: no envía y lo marca procesado.
  - Mientras está pendiente, las ejecuciones programadas no repiten la prueba. Si llega un corte
    más nuevo, reemplaza al pendiente (con aviso) y se prueba el nuevo.
  - `--reenviar` borra también `pendiente/`. Con `--eml`/`--archivo` no se marca nada como procesado.
  4. **Confirmación automática** (`whatsapp.auto_confirmar_min`, 5 por defecto; 0 = nunca): si en ese
     tiempo nadie confirma ni descarta, se envía solo. Tarea programada (`--sin-pausa`): tras la prueba
     `esperar_y_auto_confirmar()` espera y termina si otro lo confirmó/descartó/reemplazó. Interfaz:
     pasa `--sin-espera` y `App.revisar_auto_confirmar()` revisa cada 15 s. Al arrancar cualquier
     ejecución, una prueba vencida se envía (`auto_confirmar_si_vencio()`). Nunca dos veces: candado
     `pendiente/confirmando.lock` (O_EXCL) en `confirmar_pendiente()`.

> Error conocido del dashboard de Excel (no de este programa): las hojas MOTIVOS DESPERDICIO,
> TENDENCIA MENSUAL y "vs. mes anterior" usan rangos `DATA!$x$2:$x$714`, pero DATA ya tiene
> más filas. Por eso esas cifras difieren de las nuestras. La corrección es usar `$4925`.
>
> Otro error conocido del dashboard: las hojas RANKING (y el Top 5 de DASHBOARD) solo consideran
> los asesores de una lista fija de nombres (`LISTAS!A40:A135`). Los asesores que no están en esa
> lista (p. ej. ingresos nuevos) no aparecen, aunque tengan registros en DATA. Agrupar DATA por
> `AGENTE` da exactamente nuestro ranking; la diferencia es del dashboard, no de este programa.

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
python reporte.py                          # abre la interfaz en el navegador (= doble clic)
python reporte.py --consola                # flujo completo sin interfaz
python reporte.py --eml correo.eml --prueba
python reporte.py --archivo OPORTUNIDADES_..._14.xlsx --prueba
python reporte.py --prueba                 # busca el correo real (según config.yaml), no envía
pip install pyinstaller && python build_exe.py   # genera dist/CorteOportunidades/ y el .zip
```

Opciones del CLI: `--config`, `--archivo`, `--eml`, `--prueba`, `--reenviar`, `--confirmar`,
`--descartar`, `--programar MIN`, `--desprogramar`, `--autoprueba`, `--sin-pausa`, `--interfaz`,
`--consola`, `--version`. **Sin ninguna opción se abre la interfaz**; cualquier opción → consola
(la tarea programada usa `--sin-pausa`).
`--prueba` no envía nada (ni siquiera la prueba de WhatsApp); el envío de prueba es el flujo normal
con `confirmar: true`.

## 6. Requisitos del ejecutable portable (no romper)

- **Un solo `.exe` (PyInstaller `--onefile --console`)** distribuido en una carpeta/zip con:
  `CorteOportunidades.exe`, `config.yaml`, `config.ejemplo.yaml`, `credenciales.env`,
  `LEEME.txt`, `personal/`. Sin instalador, sin Python, **sin permisos de administrador**.
- **Rutas**: todo lo del usuario se lee y se escribe junto al `.exe` → usar siempre `reporte.BASE`
  (`Path(sys.executable).parent` si `sys.frozen`). Los archivos empaquetados se leen de
  `reporte.RECURSOS` (`sys._MEIPASS`). **Nunca** `Path.cwd()` ni `__file__` para datos del
  usuario: la tarea programada no arranca en la carpeta del programa.
- **Primera ejecución**: si falta `config.yaml`, se crea desde la plantilla y se explica qué hacer.
- **Doble clic → interfaz** (`interfaz.py` + `interfaz.html`, solo biblioteca estándar; **no** tkinter
  ni Qt): servidor en `127.0.0.1` y puerto libre, abre el navegador, minimiza la consola. Toda
  petición a la API lleva el token de la sesión (`X-Token`); sin él → 403. Las acciones llaman a
  `reporte.main([... "--sin-pausa"])` de a una, con la salida en la página y en `log.txt`; nunca
  preguntan por consola. Se cierra con "Cerrar" o a los 3 min sin latidos de la página.
  Config desde la interfaz: reescribe `config.yaml` con `yaml.safe_dump` (se pierden los
  comentarios, quedan en `config.ejemplo.yaml`); token y contraseña van a `credenciales.env` y
  nunca se devuelven a la página. Tras tocar la página, revisa con Playwright que no haya errores.
- **Consola**: al terminar espera Enter para que se lea el resultado; `--sin-pausa` lo evita
  (lo usa la tarea programada). Todo lo que se imprime también va a `log.txt`.
- **Errores**: nunca dejar que el `.exe` se cierre con un traceback sin registrarlo;
  `ejecutar()` captura todo, lo escribe en `log.txt` y devuelve código 1.
- **Credenciales**: `credenciales.env` (CLAVE=valor) junto al `.exe` o variables de entorno.
  Nunca dentro de `config.yaml` ni en el código.
- **Tarea programada**: `schtasks /Create /SC MINUTE` para el usuario actual (sin admin).
- **Tamaño**: ~110 MB (Playwright trae su `driver` con node; el navegador NO va dentro: se usa
  el Edge de Windows con `channel="msedge"`, o Chrome). Si agregas dependencias, revisa `EXCLUIR` en `build_exe.py`; no metas Qt,
  tkinter ni scipy. El backend de matplotlib debe seguir siendo `Agg`.
- **Compilación**: PyInstaller no compila de forma cruzada. El `.exe` de Windows lo genera
  `.github/workflows/build.yml` (Artifacts; con etiqueta `vX.Y.Z` → Releases).
  El workflow ejecuta la autoprueba del `.exe` con un PATH **sin Python**: si falla, no se publica.
- Al cambiar la versión, actualiza `__version__` en `reporte.py`.

## 7. Privacidad y seguridad (reglas duras)

Los datos tienen nombres de asesores, DNI, IDs y teléfonos de clientes.

- **Nunca** commitear Excel, `.eml`, `config.yaml`, `credenciales.env`, `historial.csv`,
  `procesados.json`, `pendiente/`, `whatsapp_sesion/` (¡la sesión de WhatsApp!), `whatsapp_error.png`,
  `log.txt`, `salida/` ni `personal/` (ya están en `.gitignore`).
- **Nunca** poner nombres, códigos de asesor, correos, servidores o cifras reales en código,
  comentarios, docstrings, pruebas o commits. En ejemplos usa datos inventados
  (`MARIA,JOSE PEREZGOMEZ`, `E9000`, `mail.tuempresa.com`).
- `historial.csv` guarda solo `COLS_HISTORIAL` (sin `customer_id`, `linea` ni `customer_movil`).
  `prueba_simulada.py` verifica esto.
- Antes de cada commit: `git diff --cached | grep -iE "E30[0-9]{5}|@|claro|mdy.*\.com"` no debe
  mostrar datos reales.

## 8. WhatsApp

### WhatsApp Web automatizado (`metodo: web`, por defecto) — `whatsapp_web.py`
- Playwright con `launch_persistent_context` sobre un perfil propio (`whatsapp_sesion/` junto al
  `.exe`): el QR se escanea una vez ("Vincular WhatsApp" en la interfaz → `WhatsAppWeb.vincular()`).
  Tras cada sesión correcta se escribe `whatsapp_sesion/vinculado.txt` (lo muestra la interfaz).
- Al abrir `/send?phone=` WhatsApp muestra un cartel "Iniciando chat… Cancelar" (`CARGANDO`): no es
  un error; solo lo es un aviso distinto que siga 3 s (p. ej. número no válido).
- **Una carga menos**: si el primer destino es un número se entra directo a su `/send?phone=` y ahí
  mismo se comprueba la sesión (no se carga WhatsApp Web vacío antes). Los números siguientes sí
  recargan (`/send?phone=` es lo único seguro para números fuera de contactos: el buscador también
  encuentra mensajes/grupos con ese número). Los grupos se abren con el buscador, sin recargar.
- Destinos: número (solo dígitos, abre `/send?phone=`) o **nombre exacto de chat/grupo** (buscador).
  `limpiar_destino()` decide cuál es cuál.
- Texto e imágenes se **pegan** con un evento `paste` sintético (respeta saltos de línea y emojis);
  si el texto no entra, se teclea con Shift+Enter. Imágenes: botón Adjuntar → input de fotos, o
  pegadas. Se envía con Enter y se espera a que salgan los mensajes nuevos: se cuentan los relojitos
  `msg-time` que ya había en el chat (mensajes viejos trabados) y se espera a no tener más que esos;
  si tarda >90 s solo se avisa. Cada paso por destino queda en el registro con su tiempo.
- **Compatibilidad con Edge/Chrome viejos (< 105, comunes en PCs corporativas)**: NO usar acciones de
  Playwright con chequeo de visibilidad (`locator.click/wait_for/inner_text`, `wait_for_selector`…):
  usan `element.checkVisibility`, que esos navegadores no tienen. Usar los helpers `_hay`, `_esperar`,
  `_clic`, `_enfocar`, `_texto` (JavaScript simple vía `evaluate`). `prueba_simulada.py` lo verifica.
- **Ventana minimizada / en segundo plano**: Edge puede abrir minimizado (hereda el estado de la consola)
  y entonces la página "duerme" (no dibuja la vista previa, ignora el Enter). `_activar()` restaura y
  maximiza la ventana por CDP (`Browser.setWindowBounds`), la trae al frente y emula el foco
  (`Emulation.setFocusEmulationEnabled`); se llama al abrir y tras cada navegación. Como eso no
  alcanzó en una PC real, en Windows además `ventana_al_frente()` (Win32 por ctypes: ShowWindow
  restaurar/maximizar + SetForegroundWindow con el truco de la tecla Alt) busca la ventana por la
  marca `[CorteOportunidades]` que un init script pone en el título (no toca otras ventanas de
  Edge), y se lanza con `--disable-features=CalculateNativeWinOcclusion` para que la página no
  "duerma" si otra ventana la tapa.
- **Segundo plano** (`whatsapp_web.segundo_plano`, por defecto true): la ventana de Edge se abre
  **fuera de todos los monitores** (`_fuera_de_pantalla()`, `--window-position`) y no se trae al frente
  (no se usa `ventana_al_frente`); sigue "abierta" (no minimizada) y con foco emulado, así que la
  página no duerme y los clics/teclas por CDP funcionan sin tocar el mouse ni el teclado del usuario.
  Si un destino falla así (salvo número inválido o chat inexistente), `_mostrar()` trae la ventana al
  frente y se reintenta una vez sin repetir lo ya enviado. "Vincular WhatsApp" siempre va al frente.
- **Tamaño de página = ventana real** (`no_viewport=True` con ventana visible): con un viewport fijo
  (1280x860) en pantallas más bajas la parte de abajo de la vista previa (comentario y botón Enviar)
  quedaba fuera de la pantalla y la imagen nunca se enviaba. En Windows `chromium_sandbox=True` para
  que Playwright no agregue `--no-sandbox` (Edge mostraba una franja de aviso que además resta alto).
  Si la vista previa no se cierra, el registro muestra el tamaño de la ventana y dónde están los botones.
- **Enviar desde la vista previa de imágenes** (el paso que más falló en la PC real): el botón es un
  círculo abajo a la derecha (con el número de imágenes), sin aria-label fiable. `_JS_BOTON_VISTA`
  toma, entre `SELECTORES["enviar"]` (amplio: `[data-icon*="send"]`, aria-label que empieza con
  Enviar/Send), el visible **más abajo a la derecha** fuera de `#main footer` y `#side`, y verifica con
  `elementFromPoint` que nada lo tape. WhatsApp ignora Enviar mientras prepara varias imágenes: hasta
  5 intentos (clic real en el botón; si no, clic real en "Escribe un mensaje" + Enter). Si falla, el
  registro trae `Diagnóstico:` con los botones, la esquina inferior derecha y los `data-icon` de la
  página. La copia falsa reproduce la foto del usuario (botón sin aria-label, señuelo, 2,5 s ignorando);
  con el código anterior la prueba falla igual que en la PC real.
- **Clic REAL del mouse** en los botones Enviar (`_clic_real_enviar()`: coordenadas por JS +
  `pagina.mouse.click`): WhatsApp ignora los clics simulados (`isTrusted=false`); la copia falsa
  también los ignora. Para imágenes: 1) clic real en Enviar de la vista previa, 2) Enter, 3) clic simulado.
- **Verificar cada envío**: tras el Enter, la caja del chat debe quedar vacía y la vista previa de
  imágenes debe cerrarse; si no, se pulsa el botón Enviar (`SELECTORES["enviar"]`; el de la vista
  previa es el que está fuera de `#main footer`). La copia falsa obliga a usar esos botones.
- **Imágenes como fotos, NO como stickers** (`_adjuntar_fotos()`): en el WhatsApp Web real, al abrir
  Adjuntar el único `<input type=file>` presente es el de "Nuevo sticker" (`image/*`); el de "Fotos y
  videos" NO existe hasta pulsar esa opción, que abre el diálogo de archivos de Windows. Por eso:
  a) si ya hay un input que acepta también **video**, se usa (`_poner_archivos()` nunca usa uno solo de
  imágenes ni ligado a stickers); b) si no, clic REAL en la opción "Fotos y videos"
  (`SELECTORES["opcion_fotos"]`, por texto) dentro de `pagina.expect_file_chooser()` y se le entregan
  las imágenes al diálogo interceptado. El pegado sintético de imágenes NO funciona en el real.
  La copia falsa reproduce todo eso (input de sticker presente, el de fotos solo tras un clic real,
  pegado simulado de imágenes ignorado). El menú tarda en aparecer (sobre todo tras recargar el chat
  de un número): se espera la opción hasta 6 s y se re-pulsa Adjuntar a los 3 s (la copia falsa la
  muestra a los 1,2 s). Si aun así no está: **arrastrar y soltar** las imágenes sobre `#main` con
  `Input.dispatchDragEvent` por CDP (evento real, `isTrusted`; llegan como fotos) y recién después el
  pegado. La copia falsa tiene un chat sin la opción "Fotos y videos" que obliga a arrastrar.
  La opción se reconoce por su texto **o por su ícono** (`data-icon` con image/photo/media, nunca
  sticker/documento: `_JS_OPCION_FOTOS`, `SELECTORES["icono_fotos"]`); si no aparece, el registro trae
  `Diagnóstico del menú Adjuntar:` con el texto e íconos de cada opción visible. La copia falsa tiene un
  chat cuya opción solo se reconoce por el ícono. El arrastre se hace con pausas, como una persona.
- **No recargar ni cerrar antes de que llegue** (`_esperar_entrega()`): tras cada envío se espera a que
  aparezca la burbuja nueva (`SELECTORES["saliente"]`, `.message-out`) y a que termine de subir (sin
  `SELECTORES["subiendo"]`: círculo de carga / relojito) con su ✓, hasta 5 min para imágenes. Recién
  entonces se marca como enviada y se pasa al siguiente destino (que recarga la página) o se cierra Edge:
  si se navega mientras se suben, las imágenes se pierden. Tras recargar un chat se esperan 3 s a que la
  página termine de armarse antes de abrir Adjuntar. La copia falsa sube las imágenes en 4 s y solo
  entonces las registra (con el código anterior la prueba falla igual que en la PC real).
- Confirmación automática fallida: `permitir_intento_auto()` cuenta los intentos en `pendiente.json`
  (máximo 3) para que la interfaz no reintente cada 15 s sin fin.
- Un destino que falla no frena a los demás; al final se lanza `ErrorWhatsAppWeb` con el resumen
  y queda captura en `whatsapp_error.png`.
- Los selectores están en `SELECTORES` y se pueden sobrescribir en `whatsapp_web.selectores`
  (WhatsApp Web cambia su página sin aviso). **No se puede probar contra el WhatsApp real en CI**:
  `prueba_simulada.py` usa una copia falsa (`WHATSAPP_FALSO`) con la misma estructura; si cambias
  un selector, cambia también la copia falsa. En Linux sin pantalla: `xvfb-run python prueba_simulada.py`.
- WhatsApp no permite oficialmente automatizar su app: volumen bajo, a contactos conocidos.

### WhatsApp Business Cloud API (`metodo: api`)

- `POST https://graph.facebook.com/<version>/<phone_number_id>/messages`, y `/media` para subir PNG.
- **Regla de 24 h**: texto e imágenes libres solo llegan si el destinatario escribió en las
  últimas 24 h. Para iniciar la conversación hay que usar una **plantilla aprobada**
  (`whatsapp.modo: plantilla`, una variable `{{1}}` = `resumen_corto()`, máximo 1024 caracteres).
- Texto ≤ 4096 caracteres. No hay envío a grupos.
- El número de prueba también está sujeto a la regla de 24 h: escribe tú primero al número emisor
  (o usa `modo: plantilla`) antes de esperar la prueba.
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

- [ ] Probar WhatsApp Web con la cuenta real y ajustar `SELECTORES` si hace falta.
- [ ] Plantilla de WhatsApp aprobada y probada con la cuenta real (`modo: plantilla`, solo API).
- [x] Horario de envío y tipos de corte (`programacion`: acumulado de mañana, avance del día en horario).
- [ ] Resumen de cierre de mes (último corte del mes) con tendencia mensual desde `historial.csv`.
- [ ] Alertas: avisar si un corte esperado no llegó en X minutos.
- [ ] Firma digital del `.exe` (certificado de firma de código) para evitar el aviso de SmartScreen.
- [x] Interfaz local en el navegador (vista previa, configuración, envío y confirmación).
- [x] Destinatarios por campaña (`{destino, campana}`), con su versión del corte.
