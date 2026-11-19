"""Cálculos del corte de OPORTUNIDADES FC PREMIUM MDY.

Reproduce los indicadores del dashboard de Excel (hojas DASHBOARD, RANKING y
MOTIVOS DESPERDICIO) y el ranking por supervisor a partir de la hoja BASE que llega por correo y de la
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
SIN_SUPERVISOR = "Sin supervisor"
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
    """CODIGO → NOMBRE, POSICION, SUPERVISOR (planilla de personal).
    La columna SUPERVISOR es opcional."""
    if not ruta or not Path(ruta).exists():
        return pd.DataFrame(columns=["NOMBRE", "POSICION", "SUPERVISOR"])
    p = pd.read_excel(ruta, sheet_name=hoja,
                      usecols=lambda c: c in {"CODIGO", "NOMBRE", "POSICION", "SUPERVISOR"})
    if "SUPERVISOR" not in p:
        p["SUPERVISOR"] = pd.NA
    p["CODIGO"] = p["CODIGO"].astype(str).str.strip()
    for col in ("NOMBRE", "SUPERVISOR"):
        p[col] = p[col].astype("string").str.replace(r"\s+", " ", regex=True).str.strip().replace("", pd.NA)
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
    sup = df["asesor"].map(personal["SUPERVISOR"]) if len(personal) else pd.Series(pd.NA, index=df.index)
    df["supervisor"] = sup.astype(object).where(sup.notna(), SIN_SUPERVISOR)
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
    mes: dict[str, Kpi]                 # período del corte (mes, o el día si periodo="dia"), por campaña + "Total"
    hoy: dict[str, Kpi]                 # día del corte hasta la hora del corte
    ayer: dict[str, Kpi]                # ayer hasta la misma hora
    mes_anterior: dict[str, Kpi]        # comparación: mes anterior completo, o ayer a la misma hora (periodo="dia")
    diario: pd.DataFrame                # por día y campaña: cumplidas, desperdiciadas, pct
    ranking: dict[str, pd.DataFrame]    # por campaña: agente, cumplidas, desperdiciadas, total, pct
    motivos: pd.DataFrame               # desperdiciadas por clase
    submotivos: pd.DataFrame            # desperdiciadas por subclase
    supervisores: pd.DataFrame = field(default_factory=pd.DataFrame)
    # ↑ por supervisor: supervisor, campana, asesores, cumplidas, desperdiciadas, total, pct
    equipos: pd.DataFrame = field(default_factory=pd.DataFrame)
    # ↑ por supervisor y asesor: supervisor, agente, cumplidas, desperdiciadas, total, pct
    sin_campana: int = 0
    extra: dict = field(default_factory=dict)
    orden_campanas: list[str] = field(default_factory=list)  # todas las campañas (colores fijos)
    titulo: str = ""                    # nombre de la campaña si el corte es de una sola
    periodo: str = "mes"                # "mes" = acumulado del mes · "dia" = avance del día

    @property
    def filas_kpi(self) -> list[str]:
        """Filas de indicadores: cada campaña + "Total" (o solo la campaña, si es una)."""
        return list(self.campanas) if len(self.campanas) == 1 else [*self.campanas, "Total"]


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
             historial: pd.DataFrame | None = None, solo: str | None = None,
             periodo: str = "mes") -> Corte:
    """Indicadores del corte. Con solo='Clientes Premium' se calcula únicamente esa campaña
    (el resto de la lógica es idéntica; los colores siguen el orden de 'campanas').
    periodo="mes": acumulado del mes (comparado con el mes anterior).
    periodo="dia": avance del día hasta la hora del corte (comparado con ayer a la misma hora);
    rankings, supervisores, equipos y motivos se calculan solo con los registros de hoy."""
    if periodo not in ("mes", "dia"):
        raise ValueError(f"periodo debe ser 'mes' o 'dia', no '{periodo}'.")
    orden = list(campanas)
    if solo:
        if solo not in campanas:
            raise ValueError(f"La campaña '{solo}' no existe (campañas: {', '.join(campanas)}).")
        campanas = [solo]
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

    base, comparativo = (hoy, ayer) if periodo == "dia" else (mes, prev)
    if periodo == "dia":                 # avance por hora del día
        diario = _tabla(hoy.assign(hora=hoy["fecha_hora"].dt.hour), ["hora", "campana"]).reset_index()
    else:
        diario = _tabla(mes, ["dia_registro", "campana"]).reset_index()

    ranking = {}
    for c in campanas:
        r = _tabla(base[base["campana"] == c], "agente").reset_index()
        ranking[c] = r

    supervisores = ranking_supervisores(base)
    equipos = (_tabla(base, ["supervisor", "agente"]).reset_index() if "supervisor" in base
               else pd.DataFrame(columns=["supervisor", "agente", "cumplidas", "desperdiciadas", "total", "pct"]))

    desp = base[base["oportunidad"] == DESPERDICIADA]
    motivos = desp["clase"].value_counts().rename("cantidad").to_frame()
    motivos["pct"] = motivos["cantidad"] / max(len(desp), 1)
    submotivos = desp["subclase"].value_counts().rename("cantidad").to_frame()
    submotivos["pct"] = submotivos["cantidad"] / max(len(desp), 1)

    return Corte(
        corte=corte, campanas=campanas,
        mes=_por_campana(base, campanas), hoy=_por_campana(hoy, campanas),
        ayer=_por_campana(ayer, campanas), mes_anterior=_por_campana(comparativo, campanas),
        diario=diario,
        ranking=ranking, motivos=motivos, submotivos=submotivos, supervisores=supervisores, equipos=equipos,
        sin_campana=0 if solo else int((df["campana"] == "Otra").sum()),
        orden_campanas=orden, titulo=solo or "", periodo=periodo,
    )


def ranking_supervisores(mes: pd.DataFrame) -> pd.DataFrame:
    """% de aprovechamiento del mes por supervisor, de mayor a menor (empate: más
    cumplidas). 'campana' es la de la mayoría de sus registros. Los asesores sin
    supervisor en la planilla van al final como SIN_SUPERVISOR."""
    cols = ["supervisor", "campana", "asesores", "cumplidas", "desperdiciadas", "total", "pct"]
    if mes.empty or "supervisor" not in mes:
        return pd.DataFrame(columns=cols)
    t = _tabla(mes, "supervisor")
    g = mes.groupby("supervisor")
    t["campana"] = g["campana"].agg(lambda s: s.value_counts().index[0])
    t["asesores"] = g["asesor"].nunique()
    t = t.reset_index()
    t["_sin"] = t["supervisor"].eq(SIN_SUPERVISOR)
    t["_pct"] = t["pct"].astype(float).fillna(-1)
    t = t.sort_values(["_sin", "_pct", "cumplidas"], ascending=[True, False, False])
    return t[cols].reset_index(drop=True)


def mejores_y_peores(r: pd.DataFrame, top: int) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Top cumplidas (cumplidas desc, % desc) y top desperdicio (desperdiciadas
    desc, % asc), igual que las hojas RANKING del dashboard."""
    return (r.sort_values(["cumplidas", "pct"], ascending=False).head(top),
            r.sort_values(["desperdiciadas", "pct"], ascending=[False, True]).head(top))


def equipo(c: Corte, supervisor: str) -> pd.DataFrame:
    """Asesores de un supervisor (columnas como en c.ranking)."""
    return c.equipos[c.equipos["supervisor"] == supervisor].drop(columns="supervisor")


def equipo_completo(c: Corte, supervisor: str) -> pd.DataFrame:
    """TODOS los asesores de un supervisor, de mayor a menor % de aprovechamiento (empate: más
    cumplidas). Los que no tienen oportunidades (sin %) van al final."""
    e = equipo(c, supervisor).copy()
    e["_pct"] = e["pct"].astype(float).fillna(-1)
    return e.sort_values(["_pct", "cumplidas"], ascending=False).drop(columns="_pct").reset_index(drop=True)


def detalle_equipos(c: Corte) -> pd.DataFrame:
    """Todos los asesores agrupados por supervisor, en el orden del ranking de
    supervisores y dentro de cada equipo por % de aprovechamiento. Para el CSV y la interfaz."""
    filas = []
    for s in c.supervisores.itertuples():
        e = equipo_completo(c, s.supervisor)
        for puesto, f in enumerate(e.itertuples(), 1):
            filas.append({"supervisor": s.supervisor if s.supervisor == SIN_SUPERVISOR
                          else nombre_legible(s.supervisor),
                          "campana": s.campana, "puesto": puesto, "asesor": nombre_legible(f.agente),
                          "cumplidas": int(f.cumplidas), "desperdiciadas": int(f.desperdiciadas),
                          "total": int(f.total),
                          "pct_aprovechamiento": None if pd.isna(f.pct) else round(float(f.pct) * 100, 1)})
    return pd.DataFrame(filas)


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


def detalle_kpi(cumplidas: int, desperdiciadas: int, total: int | None = None) -> str:
    """'✅ 26 aprov. | ❌ 51 desp. | 77 total' (aprovechadas, desperdiciadas y total)."""
    total = cumplidas + desperdiciadas if total is None else total
    return f"✅ {cumplidas:,} aprov. | ❌ {desperdiciadas:,} desp. | {total:,} total"


def armar_texto(c: Corte, top: int = 5, top_motivos: int = 3) -> str:
    hora = f"{c.corte:%H:%M}"
    titulo = f" — {c.titulo}" if c.titulo else ""
    dia = c.periodo == "dia"
    if dia:
        L = [f"📊 *AVANCE DEL DÍA{titulo} — {c.corte:%d/%m} hasta las {hora}*", ""]
        L.append(f"*Hoy {c.corte:%d/%m} hasta las {hora}*")
    else:
        L = [f"📊 *OPORTUNIDADES MDY{titulo} — Corte {c.corte:%d/%m} {hora}*", ""]
        L.append(f"*Acumulado {MESES[c.corte.month - 1]}* (al {c.corte:%d/%m} {hora})")
    comparado = "vs ayer a esta hora" if dia else "vs mes ant."
    for nombre in c.filas_kpi:
        k, p = c.mes[nombre], c.mes_anterior[nombre]
        vs = delta_pp(k.pct, p.pct)
        L.append(f"• *{nombre}*: *{pct(k.pct)}* — {detalle_kpi(k.cumplidas, k.desperdiciadas, k.total)}"
                 + (f"  ({vs} {comparado}" + (f", ayer {pct(p.pct)}" if dia else "") + ")" if vs else ""))

    if not dia:
        L += ["", f"*Hoy {c.corte:%d/%m} hasta las {hora}*"]
        for nombre in c.filas_kpi:
            k, a = c.hoy[nombre], c.ayer[nombre]
            vs = delta_pp(k.pct, a.pct)
            L.append(f"• {nombre}: *{pct(k.pct)}* — ✅ {k.cumplidas:,} | ❌ {k.desperdiciadas:,} | {k.total:,} total"
                     + (f"  (ayer a esta hora {pct(a.pct)} {vs})" if vs else ""))

    de = " de hoy" if dia else ""
    for nombre in c.campanas:
        r = c.ranking[nombre]
        if r.empty:
            continue
        mejores, peores = mejores_y_peores(r, top)
        fila = lambda i, f: (f"{i}. {nombre_legible(f.agente)} — *{pct(f.pct)}* "
                             f"(✅ {f.cumplidas} | ❌ {f.desperdiciadas} | {f.total} tot.)")
        L += ["", f"🏆 *Top {top} cumplidas{de} — {nombre}*"]
        L += [fila(i, f) for i, f in enumerate(mejores.itertuples(), 1)]
        L += [f"⚠️ *Top {top} desperdicio{de} — {nombre}*"]
        L += [fila(i, f) for i, f in enumerate(peores.itertuples(), 1)]

    s = c.supervisores
    if not s.empty and not s["supervisor"].eq(SIN_SUPERVISOR).all():
        L += ["", f"👥 *Ranking por supervisor (% aprovechamiento {'de hoy' if dia else 'del mes'})*"]
        for i, f in enumerate(s.itertuples(), 1):
            sin = f.supervisor == SIN_SUPERVISOR                       # va último y sin número
            marca, quien = ("•", SIN_SUPERVISOR) if sin else (f"{i}.", nombre_legible(f.supervisor))
            L.append(f"{marca} {quien} ({f.campana}) — *{pct(f.pct)}* "
                     f"(✅ {f.cumplidas:,} | ❌ {f.desperdiciadas:,} | {f.total:,} tot. · {f.asesores} as.)")

    if not c.motivos.empty:
        L += ["", f"🔎 *Principales motivos de desperdicio{de}*"]
        L += [f"{i}. {clase.title()} — {int(f.cantidad):,} ({f.pct:.0%})"
              for i, (clase, f) in enumerate(c.motivos.head(top_motivos).iterrows(), 1)]
    if c.sin_campana:
        L += ["", f"_({c.sin_campana} registros sin campaña reconocida no se incluyen)_"]
    return "\n".join(L)


def resumen_corto(c: Corte) -> str:
    """Una línea para la variable {{1}} de una plantilla de WhatsApp."""
    partes = [f"{n}: {pct(c.mes[n].pct)} ({c.mes[n].cumplidas}/{c.mes[n].cumplidas + c.mes[n].desperdiciadas})"
              for n in c.filas_kpi]
    tipo = "Avance del día" if c.periodo == "dia" else "Corte"
    return f"{tipo} {c.corte:%d/%m %H:%M}{' · ' + c.titulo if c.titulo else ''} · " + " · ".join(partes)
