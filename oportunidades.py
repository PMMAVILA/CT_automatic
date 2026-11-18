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
    mes: dict[str, Kpi]                 # acumulado del mes, por campaña + "Total"
    hoy: dict[str, Kpi]                 # día del corte hasta la hora del corte
    ayer: dict[str, Kpi]                # ayer hasta la misma hora
    mes_anterior: dict[str, Kpi]        # mes anterior completo (del historial)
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
             historial: pd.DataFrame | None = None, solo: str | None = None) -> Corte:
    """Indicadores del corte. Con solo='Clientes Premium' se calcula únicamente esa campaña
    (el resto de la lógica es idéntica; los colores siguen el orden de 'campanas')."""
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

    ranking = {}
    for c in campanas:
        r = _tabla(mes[mes["campana"] == c], "agente").reset_index()
        ranking[c] = r

    supervisores = ranking_supervisores(mes)
    equipos = (_tabla(mes, ["supervisor", "agente"]).reset_index() if "supervisor" in mes
               else pd.DataFrame(columns=["supervisor", "agente", "cumplidas", "desperdiciadas", "total", "pct"]))

    desp = mes[mes["oportunidad"] == DESPERDICIADA]
    motivos = desp["clase"].value_counts().rename("cantidad").to_frame()
    motivos["pct"] = motivos["cantidad"] / max(len(desp), 1)
    submotivos = desp["subclase"].value_counts().rename("cantidad").to_frame()
    submotivos["pct"] = submotivos["cantidad"] / max(len(desp), 1)

    return Corte(
        corte=corte, campanas=campanas,
        mes=_por_campana(mes, campanas), hoy=_por_campana(hoy, campanas),
        ayer=_por_campana(ayer, campanas), mes_anterior=_por_campana(prev, campanas),
        diario=_tabla(mes, ["dia_registro", "campana"]).reset_index(),
        ranking=ranking, motivos=motivos, submotivos=submotivos, supervisores=supervisores, equipos=equipos,
        sin_campana=0 if solo else int((df["campana"] == "Otra").sum()),
        orden_campanas=orden, titulo=solo or "",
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


def detalle_equipos(c: Corte) -> pd.DataFrame:
    """Todos los asesores agrupados por supervisor, en el orden del ranking de
    supervisores y dentro de cada equipo por cumplidas y %. Para el CSV."""
    filas = []
    for s in c.supervisores.itertuples():
        e = equipo(c, s.supervisor).sort_values(["cumplidas", "pct"], ascending=False)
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


def armar_texto(c: Corte, top: int = 5, top_motivos: int = 3) -> str:
    hora = f"{c.corte:%H:%M}"
    titulo = f" — {c.titulo}" if c.titulo else ""
    L = [f"📊 *OPORTUNIDADES MDY{titulo} — Corte {c.corte:%d/%m} {hora}*", ""]

    L.append(f"*Acumulado {MESES[c.corte.month - 1]}* (al {c.corte:%d/%m} {hora})")
    for nombre in c.filas_kpi:
        k, p = c.mes[nombre], c.mes_anterior[nombre]
        vs = delta_pp(k.pct, p.pct)
        L.append(f"• *{nombre}*: {k.total:,} int. | ✅ {k.cumplidas:,} | ❌ {k.desperdiciadas:,}"
                 f" | *{pct(k.pct)}*" + (f"  ({vs} vs mes ant.)" if vs else ""))

    L += ["", f"*Hoy {c.corte:%d/%m} hasta las {hora}*"]
    for nombre in c.filas_kpi:
        k, a = c.hoy[nombre], c.ayer[nombre]
        vs = delta_pp(k.pct, a.pct)
        L.append(f"• {nombre}: {k.total:,} int. | ✅ {k.cumplidas:,} | *{pct(k.pct)}*"
                 + (f"  (ayer a esta hora {pct(a.pct)} {vs})" if vs else ""))

    for nombre in c.campanas:
        r = c.ranking[nombre]
        if r.empty:
            continue
        mejores, peores = mejores_y_peores(r, top)
        L += ["", f"🏆 *Top {top} cumplidas — {nombre}*"]
        L += [f"{i}. {nombre_legible(f.agente)} — {f.cumplidas} ({pct(f.pct)})"
              for i, f in enumerate(mejores.itertuples(), 1)]
        L += [f"⚠️ *Top {top} desperdicio — {nombre}*"]
        L += [f"{i}. {nombre_legible(f.agente)} — {f.desperdiciadas} ({pct(f.pct)})"
              for i, f in enumerate(peores.itertuples(), 1)]

    s = c.supervisores
    if not s.empty and not s["supervisor"].eq(SIN_SUPERVISOR).all():
        L += ["", "👥 *Ranking por supervisor (% aprovechamiento del mes)*"]
        for i, f in enumerate(s.itertuples(), 1):
            base = f.cumplidas + f.desperdiciadas
            sin = f.supervisor == SIN_SUPERVISOR                       # va último y sin número
            marca, quien = ("•", SIN_SUPERVISOR) if sin else (f"{i}.", nombre_legible(f.supervisor))
            L.append(f"{marca} {quien} ({f.campana}) — *{pct(f.pct)}*"
                     f" ({f.cumplidas:,}/{base:,} · {f.asesores} as.)")

    if not c.motivos.empty:
        L += ["", "🔎 *Principales motivos de desperdicio*"]
        L += [f"{i}. {clase.title()} — {int(f.cantidad):,} ({f.pct:.0%})"
              for i, (clase, f) in enumerate(c.motivos.head(top_motivos).iterrows(), 1)]
    if c.sin_campana:
        L += ["", f"_({c.sin_campana} registros sin campaña reconocida no se incluyen)_"]
    return "\n".join(L)


def resumen_corto(c: Corte) -> str:
    """Una línea para la variable {{1}} de una plantilla de WhatsApp."""
    partes = [f"{n}: {pct(c.mes[n].pct)} ({c.mes[n].cumplidas}/{c.mes[n].cumplidas + c.mes[n].desperdiciadas})"
              for n in c.filas_kpi]
    return f"Corte {c.corte:%d/%m %H:%M}{' · ' + c.titulo if c.titulo else ''} · " + " · ".join(partes)
