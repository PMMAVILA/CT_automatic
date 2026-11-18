"""Imágenes PNG del corte, pensadas para verse en el celular (WhatsApp)."""
from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter, MaxNLocator

from oportunidades import MESES, SIN_SUPERVISOR, Corte, equipo, mejores_y_peores, nombre_legible, pct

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


def _tarjeta(fig, x, y, w, h, titulo, k_mes, k_hoy, k_prev, color):
    ax = fig.add_axes([x, y, w, h])
    ax.set_axis_off()
    ax.add_patch(plt.Rectangle((0, 0), 1, 1, transform=ax.transAxes, color=TARJETA, zorder=0))
    ax.add_patch(plt.Rectangle((0, 0.93), 1, 0.07, transform=ax.transAxes, color=color, zorder=1))
    ax.text(0.07, 0.82, titulo, fontsize=9.5, fontweight="bold", color=TEXTO, va="top")
    ax.text(0.07, 0.62, pct(k_mes.pct), fontsize=22, fontweight="bold", va="top")
    ax.text(0.07, 0.34, f"{k_mes.cumplidas:,} cumplidas de {k_mes.cumplidas + k_mes.desperdiciadas:,}",
            fontsize=8, color=TEXTO_2, va="top")
    ax.text(0.07, 0.21, f"Hoy: {pct(k_hoy.pct)} ({k_hoy.cumplidas}/{k_hoy.cumplidas + k_hoy.desperdiciadas})",
            fontsize=8, color=TEXTO_2, va="top")
    if k_prev.pct is not None and k_mes.pct is not None:   # línea aparte: no cabe junto a "Hoy"
        ax.text(0.07, 0.08, f"vs mes ant. {(k_mes.pct - k_prev.pct) * 100:+.1f} pp",
                fontsize=8, color=TEXTO_2, va="top")


def imagen_resumen(c: Corte, ruta: Path) -> Path:
    fig = plt.figure(figsize=(7.2, 9.6), dpi=150)
    _encabezado(fig, c, f"acumulado de {MESES[c.corte.month - 1]}")

    # Tarjetas de indicadores
    nombres = c.filas_kpi
    colores = [TEXTO_2 if n == "Total" else color_campana(c, n) for n in nombres]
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
    for n in c.campanas:
        col = color_campana(c, n)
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
    ax2.set_title("Oportunidades por día" + (f" ({c.titulo})" if c.titulo else " (todas las campañas)"), loc="left",
                  fontsize=11, fontweight="bold", pad=24)
    ax2.legend(loc="lower left", bbox_to_anchor=(0, 1.0), ncol=2, frameon=False, fontsize=8,
               handlelength=1, handleheight=1)
    ax2.set_xlabel(f"Día de {MESES[c.corte.month - 1]}", fontsize=8)

    fig.savefig(ruta)
    plt.close(fig)
    return ruta


def _corta(nombre: str, n: int = 31) -> str:
    return nombre if len(nombre) <= n else nombre[: n - 1] + "…"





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
            ("Top cumplidas", mejores, "cumplidas", BUENO),
            ("Top desperdicio", peores, "desperdiciadas", CRITICO)]):
        x0 = 0.05 + j * 0.47
        fig.text(x0, y0 - cab, f"● {sub}", color=color, fontsize=9, fontweight="bold")
        fig.text(x0 + 0.42, y0 - cab, "cant. · %aprov.", color=TEXTO_3, fontsize=7, ha="right")
        for k, f in enumerate(tabla.itertuples(), 1):
            yy = y0 - cab - k * fila
            fig.text(x0, yy, f"{k}.", color=TEXTO_3, fontsize=8.5)
            fig.text(x0 + 0.03, yy, _corta(nombre_legible(f.agente)), fontsize=7.5)
            fig.text(x0 + 0.42, yy, f"{getattr(f, campo)} · {pct(f.pct)}",
                     fontsize=8, ha="right", fontweight="bold")


def imagen_ranking(c: Corte, ruta: Path, top: int = 5, top_motivos: int = 7) -> Path:
    # Medidas en pulgadas: un bloque de ranking por campaña (2.4") y debajo los motivos (3.2")
    alto = 1.10 + 2.4 * len(c.campanas) + 3.7
    fig = plt.figure(figsize=(7.2, alto), dpi=150)
    _encabezado(fig, c, "ranking de asesores y motivos")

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
    _encabezado(fig, c, f"aprovechamiento por supervisor · {MESES[c.corte.month - 1]}")

    arriba, abajo = 1 - 1.30 / alto, 0.35 / alto
    ax = fig.add_axes([0.40, abajo, 0.44, arriba - abajo])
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
        ax.text(1.0, k, f"{f.cumplidas:,}/{base:,} · {f.asesores} as.", transform=ax.get_yaxis_transform(),
                va="center", ha="left", fontsize=7.5, color=TEXTO_2)
    ax.set_xlim(0, tope * 1.22 if tope else 1)
    if total is not None:
        ax.axvline(total, color=TEXTO_2, linewidth=1, linestyle=(0, (3, 3)), zorder=2)
        ax.text(total, len(s) - 0.35, f"Total {pct(total)}", ha="center", va="bottom", zorder=3,
                fontsize=7.5, color=TEXTO_2, bbox=dict(facecolor=SUPERFICIE, edgecolor="none", pad=1.5))
    ax.set_ylim(-0.6, len(s) - 0.1)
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
