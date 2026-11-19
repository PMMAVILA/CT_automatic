"""Imágenes PNG del corte, pensadas para verse en el celular (WhatsApp)."""
from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter, MaxNLocator

from oportunidades import (MESES, SIN_SUPERVISOR, Corte, equipo, equipo_completo, mejores_y_peores,
                           nombre_legible, pct)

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


def color_campana(c: Corte, nombre: str) -> str:
    """Color fijo de cada campaña (según su orden en la configuración), aunque el corte sea de una sola."""
    orden = c.orden_campanas or c.campanas
    return SERIES[orden.index(nombre) % len(SERIES)] if nombre in orden else TEXTO_3


def _ejes_limpios(ax):
    ax.spines[["top", "right", "left"]].set_visible(False)
    ax.grid(axis="y", color=REJILLA, linewidth=0.8)
    ax.set_axisbelow(True)
    ax.tick_params(length=0)


def _encabezado(fig, c: Corte, subtitulo: str):
    alto = fig.get_figheight()          # posiciones en pulgadas: sirve para cualquier alto
    titulo = "Oportunidades MDY" + (f" · {c.titulo}" if c.titulo else "")
    fig.text(0.05, 1 - 0.24 / alto, titulo, fontsize=17, fontweight="bold", va="top")
    fig.text(0.05, 1 - 0.53 / alto, f"Corte {c.corte:%d/%m/%Y %H:%M} · {subtitulo}",
             fontsize=10, color=TEXTO_2, va="top")


def _periodo_txt(c: Corte) -> str:
    return f"hoy hasta las {c.corte:%H:%M}" if c.periodo == "dia" else f"acumulado de {MESES[c.corte.month - 1]}"


def _tarjeta(fig, x, y, w, h, titulo, k_mes, k_hoy, k_prev, color, dia: bool = False):
    ax = fig.add_axes([x, y, w, h])
    ax.set_axis_off()
    ax.add_patch(plt.Rectangle((0, 0), 1, 1, transform=ax.transAxes, color=TARJETA, zorder=0))
    ax.add_patch(plt.Rectangle((0, 0.93), 1, 0.07, transform=ax.transAxes, color=color, zorder=1))
    ax.text(0.07, 0.82, titulo, fontsize=9.5, fontweight="bold", color=TEXTO, va="top")
    ax.text(0.07, 0.62, pct(k_mes.pct), fontsize=22, fontweight="bold", va="top")
    ax.text(0.07, 0.34, f"{k_mes.cumplidas:,} aprov. · {k_mes.desperdiciadas:,} desp. · {k_mes.total:,} tot.",
            fontsize=7.3, color=TEXTO_2, va="top")
    if dia:
        ax.text(0.07, 0.21, f"Ayer a esta hora: {pct(k_prev.pct)}", fontsize=8, color=TEXTO_2, va="top")
    else:
        ax.text(0.07, 0.21, f"Hoy: {pct(k_hoy.pct)} ({k_hoy.cumplidas}/{k_hoy.cumplidas + k_hoy.desperdiciadas})",
                fontsize=8, color=TEXTO_2, va="top")
    if k_prev.pct is not None and k_mes.pct is not None:   # línea aparte: no cabe junto a "Hoy"
        ax.text(0.07, 0.08, f"vs {'ayer' if dia else 'mes ant.'} {(k_mes.pct - k_prev.pct) * 100:+.1f} pp",
                fontsize=8, color=TEXTO_2, va="top")


def imagen_resumen(c: Corte, ruta: Path) -> Path:
    fig = plt.figure(figsize=(7.2, 9.6), dpi=150)
    _encabezado(fig, c, _periodo_txt(c))
    dia = c.periodo == "dia"

    # Tarjetas de indicadores
    nombres = c.filas_kpi
    colores = [TEXTO_2 if n == "Total" else color_campana(c, n) for n in nombres]
    ancho, sep = (0.90 - 0.02 * (len(nombres) - 1)) / len(nombres), 0.02
    for i, (n, col) in enumerate(zip(nombres, colores)):
        _tarjeta(fig, 0.05 + i * (ancho + sep), 0.77, ancho, 0.145,
                 n, c.mes[n], c.hoy[n], c.mes_anterior[n], col, dia)

    d = c.diario
    eje = "hora" if dia else "dia_registro"           # por hora (avance del día) o por día (mes)
    dias = sorted(d[eje].unique()) if not d.empty else []
    etiquetas = [f"{int(x):02d}h" for x in dias] if dia else [f"{x:%d}" for x in dias]

    # % de aprovechamiento diario por campaña
    ax1 = fig.add_axes([0.08, 0.43, 0.80, 0.27])
    _ejes_limpios(ax1)
    finales = []
    for n in c.campanas:
        col = color_campana(c, n)
        s = d[d["campana"] == n].set_index(eje)["pct"].reindex(dias).astype(float)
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
    ax1.set_title(f"% de aprovechamiento por {'hora' if dia else 'día'}", loc="left", fontsize=11,
                  fontweight="bold", pad=24)

    # Interacciones por día: cumplidas vs desperdiciadas (todas las campañas)
    ax2 = fig.add_axes([0.08, 0.06, 0.80, 0.27])
    _ejes_limpios(ax2)
    tot = d.groupby(eje)[["cumplidas", "desperdiciadas"]].sum().reindex(dias, fill_value=0)
    x = range(len(dias))
    ax2.bar(x, tot["cumplidas"], color=BUENO, width=0.7, label="Aprovechadas",
            edgecolor=SUPERFICIE, linewidth=1)
    ax2.bar(x, tot["desperdiciadas"], bottom=tot["cumplidas"], color=CRITICO, width=0.7,
            label="Desperdiciadas", edgecolor=SUPERFICIE, linewidth=1)
    ax2.set_xticks(list(x), etiquetas, fontsize=7.5)
    ax2.set_xlim(-0.5, len(dias) - 0.5)
    ax2.yaxis.set_major_locator(MaxNLocator(5, integer=True))
    ax2.set_title(f"Oportunidades por {'hora' if dia else 'día'}"
                  + (f" ({c.titulo})" if c.titulo else " (todas las campañas)"), loc="left",
                  fontsize=11, fontweight="bold", pad=24)
    ax2.legend(loc="lower left", bbox_to_anchor=(0, 1.0), ncol=2, frameon=False, fontsize=8,
               handlelength=1, handleheight=1)
    ax2.set_xlabel("Hora del día" if dia else f"Día de {MESES[c.corte.month - 1]}", fontsize=8)

    fig.savefig(ruta)
    plt.close(fig)
    return ruta


def _corta(nombre: str, n: int = 31) -> str:
    return nombre if len(nombre) <= n else nombre[: n - 1] + "…"





def _desplazar(fig, pulgadas: float):
    """Transformación que corre un texto 'pulgadas' en horizontal (para dejar sitio al %)."""
    from matplotlib.transforms import ScaledTranslation
    return ScaledTranslation(pulgadas, 0, fig.dpi_scale_trans)


# Medidas de los bloques de ranking, en pulgadas (iguales en cualquier alto de figura)
CABECERA_BLOQUE = 0.336
FILA_BLOQUE = 0.326


def _bloque_ranking(fig, y0: float, titulo: str, color_titulo: str, r, top: int,
                    detalle: str = "") -> None:
    """Título en y0 (fracción de la figura) y debajo, en dos columnas, el top de
    cumplidas y el de desperdicio de la tabla r (agente, cumplidas, desperdiciadas, pct)."""
    alto = fig.get_figheight()
    cab, fila = CABECERA_BLOQUE / alto, FILA_BLOQUE / alto
    fig.add_artist(plt.Rectangle((0.05, y0 - 0.038 / alto), 0.012, 0.211 / alto, color=color_titulo,
                                 transform=fig.transFigure))
    fig.text(0.07, y0, titulo, fontsize=12, fontweight="bold", va="bottom")
    if detalle:
        fig.text(0.95, y0, detalle, fontsize=8, color=TEXTO_2, va="bottom", ha="right")
    mejores, peores = mejores_y_peores(r, top)
    for j, (sub, tabla, campo, color) in enumerate([
            ("Top aprovechadas", mejores, "cumplidas", BUENO),
            ("Top desperdicio", peores, "desperdiciadas", CRITICO)]):
        x0 = 0.05 + j * 0.47
        fig.text(x0, y0 - cab, f"● {sub}", color=color, fontsize=9, fontweight="bold")
        fig.text(x0 + 0.42, y0 - cab, "aprov · desp · tot · %", color=TEXTO_3, fontsize=6.5, ha="right")
        for k, f in enumerate(tabla.itertuples(), 1):
            yy = y0 - cab - k * fila
            fig.text(x0, yy, f"{k}.", color=TEXTO_3, fontsize=8.5)
            fig.text(x0 + 0.03, yy, _corta(nombre_legible(f.agente), 23), fontsize=7.3)
            fig.text(x0 + 0.42, yy, f"{f.cumplidas} · {f.desperdiciadas} · {f.total} · ", fontsize=7.3,
                     ha="right", color=TEXTO_2, transform=fig.transFigure + _desplazar(fig, -0.52))
            fig.text(x0 + 0.42, yy, pct(f.pct), fontsize=7.8, ha="right", fontweight="bold")


def imagen_ranking(c: Corte, ruta: Path, top: int = 5, top_motivos: int = 7) -> Path:
    # Medidas en pulgadas: un bloque de ranking por campaña (2.4") y debajo los motivos (3.2")
    alto = 1.10 + 2.4 * len(c.campanas) + 3.7
    fig = plt.figure(figsize=(7.2, alto), dpi=150)
    _encabezado(fig, c, f"ranking de asesores y motivos · {_periodo_txt(c)}")

    for i, n in enumerate(c.campanas):
        col = color_campana(c, n)
        _bloque_ranking(fig, 1 - (1.10 + 2.4 * i) / alto, n, col, c.ranking[n], top)

    # Motivos de desperdicio
    m = c.motivos.head(top_motivos).iloc[::-1]
    ax = fig.add_axes([0.42, 0.48 / alto, 0.50, 2.3 / alto])
    ax.barh(range(len(m)), m["cantidad"], color=CRITICO, height=0.65)
    ax.set_yticks(range(len(m)), [_corta(t.title(), 40) for t in m.index], fontsize=7.5)
    for k, (v, p) in enumerate(zip(m["cantidad"], m["pct"])):
        ax.text(v, k, f"  {int(v):,} ({p:.0%})", va="center", fontsize=7.5, color=TEXTO)
    ax.spines[["top", "right", "bottom"]].set_visible(False)
    ax.xaxis.set_visible(False)
    ax.tick_params(length=0)
    ax.margins(x=0.25)
    fig.text(0.05, 3.17 / alto, "Motivos de oportunidades desperdiciadas (clase)",
             fontsize=11, fontweight="bold")

    fig.savefig(ruta)
    plt.close(fig)
    return ruta


def imagen_supervisores(c: Corte, ruta: Path) -> Path | None:
    """% de aprovechamiento del mes por supervisor (barras horizontales, color de
    su campaña) con una línea de referencia en el % total. None si no hay datos."""
    s = c.supervisores
    if s.empty or s["supervisor"].eq(SIN_SUPERVISOR).all():
        return None
    s = s.iloc[::-1].reset_index(drop=True)               # el mejor queda arriba
    colores = {n: color_campana(c, n) for n in c.campanas}
    alto = max(4.8, 2.2 + 0.42 * len(s))
    fig = plt.figure(figsize=(7.2, alto), dpi=150)
    _encabezado(fig, c, f"aprovechamiento por supervisor · {_periodo_txt(c)}")

    arriba, abajo = 1 - 1.30 / alto, 0.35 / alto
    ax = fig.add_axes([0.38, abajo, 0.36, arriba - abajo])
    valores = s["pct"].astype(float).fillna(0)
    total = c.mes["Total"].pct
    tope = max(valores.max(), total or 0)
    ax.barh(range(len(s)), valores, height=0.62,
            color=[colores.get(x, TEXTO_3) if n != SIN_SUPERVISOR else TEXTO_3
                   for n, x in zip(s["supervisor"], s["campana"])])
    etiquetas = [n if n == SIN_SUPERVISOR else _corta(nombre_legible(n), 30) for n in s["supervisor"]]
    ax.set_yticks(range(len(s)), etiquetas, fontsize=8)
    for k, f in enumerate(s.itertuples()):
        base = f.cumplidas + f.desperdiciadas
        ax.text(valores[k] + tope * 0.015, k, pct(f.pct), va="center", fontsize=8.5, fontweight="bold",
                zorder=3, bbox=dict(facecolor=SUPERFICIE, edgecolor="none", pad=1.5))
        ax.text(1.02, k, f"{f.cumplidas:,} / {f.desperdiciadas:,} / {f.total:,} · {f.asesores} as.",
                transform=ax.get_yaxis_transform(), va="center", ha="left", fontsize=7.5, color=TEXTO_2)
    ax.set_xlim(0, tope * 1.22 if tope else 1)
    if total is not None:
        ax.axvline(total, color=TEXTO_2, linewidth=1, linestyle=(0, (3, 3)), zorder=2)
        ax.text(total, len(s) - 0.35, f"Total {pct(total)}", ha="center", va="bottom", zorder=3,
                fontsize=7.5, color=TEXTO_2, bbox=dict(facecolor=SUPERFICIE, edgecolor="none", pad=1.5))
    ax.set_ylim(-0.6, len(s) - 0.1)
    ax.text(1.02, len(s) - 0.35, "aprov. / desp. / total", transform=ax.get_yaxis_transform(),
            ha="left", va="bottom", fontsize=7, color=TEXTO_3)
    ax.spines[["top", "right", "bottom"]].set_visible(False)
    ax.xaxis.set_visible(False)
    ax.tick_params(length=0)

    # Leyenda de campañas (solo las que aparecen)
    x = 0.05
    for n in c.campanas:
        if (s["campana"] == n).any():
            fig.add_artist(plt.Rectangle((x, 1 - 1.02 / alto), 0.018, 0.10 / alto,
                                         color=colores[n], transform=fig.transFigure))
            fig.text(x + 0.026, 1 - 0.97 / alto, n, fontsize=8, color=TEXTO_2, va="center")
            x += 0.05 + 0.0115 * len(n)

    fig.savefig(ruta)
    plt.close(fig)
    return ruta


def imagen_equipos(c: Corte, ruta: Path, top: int = 5) -> Path | None:
    """Ranking de asesores dentro de cada supervisor (top cumplidas y top
    desperdicio), en el orden del ranking de supervisores. None si no hay datos."""
    s = c.supervisores
    if s.empty or s["supervisor"].eq(SIN_SUPERVISOR).all():
        return None
    colores = {n: color_campana(c, n) for n in c.campanas}
    filas = [min(top, len(equipo(c, x))) for x in s["supervisor"]]
    alturas = [CABECERA_BLOQUE + n * FILA_BLOQUE + 0.42 for n in filas]   # pulgadas por bloque
    alto = 1.05 + sum(alturas) + 0.1
    fig = plt.figure(figsize=(7.2, alto), dpi=150)
    _encabezado(fig, c, f"asesores por supervisor · {MESES[c.corte.month - 1]}")

    y = alto - 1.05 - 0.2                                  # pulgadas desde abajo
    for i, (f, h) in enumerate(zip(s.itertuples(), alturas), 1):
        sin = f.supervisor == SIN_SUPERVISOR
        titulo = SIN_SUPERVISOR if sin else f"{i}. {_corta(nombre_legible(f.supervisor), 34)}"
        detalle = f"{f.campana} · {pct(f.pct)} · {f.asesores} as."
        _bloque_ranking(fig, y / alto, titulo, TEXTO_3 if sin else colores.get(f.campana, TEXTO_3),
                        equipo(c, f.supervisor), top, detalle)
        y -= h

    fig.savefig(ruta)
    plt.close(fig)
    return ruta


def imagenes_equipos_completos(c: Corte, carpeta: Path) -> list[Path]:
    """Una imagen por supervisor con TODOS sus asesores: aprovechadas, desperdiciadas, total y
    % de aprovechamiento, de mayor a menor %. En el orden del ranking de supervisores."""
    s = c.supervisores
    if s.empty or s["supervisor"].eq(SIN_SUPERVISOR).all():
        return []
    rutas = []
    fila = 0.27                                            # pulgadas por asesor
    for i, f in enumerate(s.itertuples(), 1):
        e = equipo_completo(c, f.supervisor)
        if e.empty:
            continue
        sin = f.supervisor == SIN_SUPERVISOR
        nombre = SIN_SUPERVISOR if sin else nombre_legible(f.supervisor)
        color = TEXTO_3 if sin else color_campana(c, f.campana)
        alto = 1.95 + 0.42 + len(e) * fila + 0.35
        fig = plt.figure(figsize=(7.2, alto), dpi=150)
        _encabezado(fig, c, f"asesores por supervisor · {_periodo_txt(c)}")
        y = lambda pulg: 1 - pulg / alto                   # pulgadas desde arriba → fracción

        fig.add_artist(plt.Rectangle((0.05, y(1.36)), 0.012, 0.22 / alto, color=color, transform=fig.transFigure))
        fig.text(0.07, y(1.36), (nombre if sin else f"{i}. {_corta(nombre, 40)}"), fontsize=13,
                 fontweight="bold", va="bottom")
        fig.text(0.05, y(1.62), f"{f.campana} · {f.asesores} asesores · equipo: {pct(f.pct)} "
                 f"({f.cumplidas:,} aprov. · {f.desperdiciadas:,} desp. · {f.total:,} total)",
                 fontsize=8.5, color=TEXTO_2, va="top")

        # columnas: # · asesor · aprov · desp · total · % (con barrita)
        cols = [(0.05, "#", "left"), (0.09, "Asesor", "left"), (0.60, "Aprov.", "right"),
                (0.69, "Desp.", "right"), (0.78, "Total", "right"), (0.95, "% aprov.", "right")]
        for x, t, ha in cols:
            fig.text(x, y(2.05), t, fontsize=8, color=TEXTO_3, fontweight="bold", ha=ha, va="bottom")
        fig.add_artist(plt.Line2D([0.05, 0.95], [y(2.10), y(2.10)], color=REJILLA, linewidth=1,
                                  transform=fig.transFigure))
        for k, a in enumerate(e.itertuples()):
            arriba = 2.12 + k * fila
            centro = y(arriba + fila / 2)
            if k % 2 == 0:
                fig.add_artist(plt.Rectangle((0.04, y(arriba + fila)), 0.92, fila / alto, color=TARJETA,
                                             transform=fig.transFigure, zorder=0))
            valor = None if a.pct is None or a.pct != a.pct else float(a.pct)
            fig.text(0.05, centro, f"{k + 1}", fontsize=8, color=TEXTO_3, va="center")
            fig.text(0.09, centro, _corta(nombre_legible(a.agente), 44), fontsize=8, va="center")
            fig.text(0.60, centro, f"{int(a.cumplidas):,}", fontsize=8, ha="right", va="center", color=BUENO)
            fig.text(0.69, centro, f"{int(a.desperdiciadas):,}", fontsize=8, ha="right", va="center", color=CRITICO)
            fig.text(0.78, centro, f"{int(a.total):,}", fontsize=8, ha="right", va="center")
            if valor is not None:                         # barrita proporcional al %
                fig.add_artist(plt.Rectangle((0.80, centro - 0.035 / alto), 0.08 * valor, 0.07 / alto,
                                             color=color, transform=fig.transFigure))
            fig.text(0.95, centro, pct(valor), fontsize=8.5, ha="right", va="center", fontweight="bold")

        ruta = carpeta / f"corte_equipo_{i:02d}_{_archivo(nombre)}.png"
        fig.savefig(ruta)
        plt.close(fig)
        rutas.append(ruta)
    return rutas


def _archivo(nombre: str) -> str:
    import re
    import unicodedata
    plano = unicodedata.normalize("NFKD", nombre).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "-", plano.lower()).strip("-")[:40] or "equipo"
