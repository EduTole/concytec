"""
app.py — Tablero del Producto 5 (OS5): capacidades científicas y tecnológicas
vinculadas a la estructura productiva del Perú.

Ejecutar:   streamlit run app.py
Datos:      carpeta data/ (generada con prep_data.py a partir de los insumos del OS5)

Por defecto muestra exactamente la versión del informe (7 grandes sectores y los
parámetros de main_OS5.do). Las opciones de la barra lateral permiten abrir el
análisis a las 14 actividades del INEI y probar variantes; cualquier cambio respecto
del informe se señala con un aviso.
"""
import io
import zipfile

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
import streamlit as st  # noqa: E402

import os5lib as L  # noqa: E402
import wipo35  # noqa: E402
from catalogos import ASJC, G7, INEI14_CORTO, S14_A_G7  # noqa: E402

st.set_page_config(page_title="OS5 · Capacidades CTI y estructura productiva", layout="wide")

NAR, AZUL, VERDE, GRIS, ESP = "#E87722", "#1F588C", "#1B7837", "#787878", "#BEBEBE"
plt.rcParams.update({"font.size": 9, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.titlesize": 10, "figure.dpi": 110})


# =============================================================================
# Utilidades
# =============================================================================
@st.cache_data(show_spinner=False)
def datos():
    return L.cargar()


def clave(P):
    return tuple(sorted((k, tuple(v) if isinstance(v, (list, tuple)) else v) for k, v in P.items()))


def _P(k):
    return dict(k)


@st.cache_data(show_spinner="Calculando…")
def c_base(k):
    return L.base_metodoA(datos(), _P(k))


@st.cache_data(show_spinner="Calculando capacidades…")
def c_sectores(k):
    return L.sectores(datos(), _P(k), c_base(k))


@st.cache_data(show_spinner="Calculando complejidad…")
def c_cx_campos(k, red):
    return L.complejidad_campos(datos(), _P(k), red)


@st.cache_data(show_spinner=False)
def c_cx_sectores(k, nivel):
    return L.complejidad_sectores(datos(), _P(k), nivel, c_cx_campos(k, "S")[0], c_cx_campos(k, "T")[0])


@st.cache_data(show_spinner=False)
def c_icr(k):
    return L.icr(datos(), _P(k), c_base(k))


@st.cache_data(show_spinner=False)
def c_potencial(k):
    return L.potencial(datos(), _P(k), c_sectores(k)[0], c_cx_sectores(k, "ciiu2"), c_icr(k))


@st.cache_data(show_spinner=False)
def c_matriz(k, nivel, a1, a2):
    return L.matriz_sector(datos(), _P(k), nivel, (a1, a2))


@st.cache_data(show_spinner=False)
def c_rca(k, nivel, dim):
    return L.rca_sector_campo(datos(), _P(k), nivel, dim)


def a_excel(tablas):
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        for nombre, df in tablas.items():
            df.to_excel(w, sheet_name=str(nombre)[:31], index=False)
    return b.getvalue()


@st.cache_data(show_spinner=False, max_entries=20)
def _csv(df):
    return df.to_csv(index=False).encode("utf-8-sig")


def descargas(df, nombre, key=None):
    c1, c2, _ = st.columns([1, 1, 6])
    c1.download_button("⬇ CSV", _csv(df), f"{nombre}.csv", "text/csv", key=f"csv_{key or nombre}")
    if len(df) <= 20000:
        c2.download_button("⬇ Excel", a_excel({nombre: df}), f"{nombre}.xlsx", key=f"xls_{key or nombre}")
    elif c2.button("Preparar Excel", key=f"px_{key or nombre}"):
        c2.download_button("⬇ Excel", a_excel({nombre: df}), f"{nombre}.xlsx", key=f"xls_{key or nombre}")


def figura(fig, nombre, key=None):
    b = io.BytesIO()
    fig.savefig(b, format="png", dpi=170, bbox_inches="tight")
    plt.close(fig)
    st.image(b.getvalue(), width="stretch")
    st.download_button("⬇ Figura (PNG)", b.getvalue(), f"{nombre}.png", "image/png", key=f"png_{key or nombre}")


def tabla(df, nombre, fmt=None, key=None, alto=None):
    st.dataframe(df.style.format(fmt or {}, na_rep=""), width="stretch", hide_index=True, height=alto or "auto")
    descargas(df, nombre, key)


def nota(txt):
    st.caption(txt)


# =============================================================================
# Barra lateral: vista y parámetros
# =============================================================================
D = datos()
OF = L.PARAM

st.sidebar.title("OS5 · Tablero")
nivel = st.sidebar.radio("Vista sectorial", ["g7", "s14"], format_func=lambda x: L.NIVELES[x],
                         help="7 grandes sectores = informe. 14 actividades del INEI = apertura del tablero; "
                              "suman exactamente los 7 sectores.")
NIV = L.NIVELES[nivel]

with st.sidebar.expander("Periodo", expanded=False):
    a1, a2 = st.slider("Años del análisis", 2010, 2025, (OF["anio_ini"], OF["anio_fin"]))
    st.caption("Informe: 2010-2024 (2025 es año especial y se reporta aparte).")

with st.sidebar.expander("Opciones metodológicas", expanded=False):
    excl72 = st.checkbox("Excluir la división 72 (Investigación y desarrollo)", OF["excluir72"])
    alp = st.radio("Perspectiva de asignación de patentes", [False, True],
                   format_func=lambda x: "ALP sin restringir" if x else "Fabricante (informe)", index=0)
    pat_baja = st.checkbox("Incluir solicitudes de baja confianza", OF["pat_baja"])
    pat_dup = st.checkbox("Incluir posibles duplicados", OF["pat_dup"])
    pat_otor = st.checkbox("Solo solicitudes otorgadas", OF["pat_otor"])
    modal = st.selectbox("Modalidad", [0, 1, 2], format_func={0: "Todas (informe)", 1: "Solo invención",
                                                               2: "Solo modelos de utilidad"}.get)
    scoremin = st.selectbox("Artículos por puntaje del modelo", [1, 2, 3],
                            format_func={1: "Todos (informe)", 2: "Puntaje ≥ p10", 3: "Puntaje ≥ p50"}.get)
    ssh = st.checkbox("Incluir ciencias sociales y humanidades", OF["ssh"])
    rca_u = st.number_input("Umbral de RCA", 0.5, 2.0, float(OF["rca_u"]), 0.1)
    mult = st.number_input("Múltiplo de N efectivo", 1.0, 5.0, float(OF["mult"]), 0.5)
    min_cel = st.number_input("Mínimo de registros por celda", 1, 30, int(OF["min_cel"]), 1)

P = dict(OF, excluir72=excl72, alp=alp, pat_baja=pat_baja, pat_dup=pat_dup, pat_otor=pat_otor,
         modal=modal, scoremin=scoremin, ssh=ssh, rca_u=rca_u, mult=mult, min_cel=min_cel)
K = clave(P)
distinto = [k for k in P if P[k] != OF[k]] + (["periodo"] if (a1, a2) != (OF["anio_ini"], OF["anio_fin"]) else [])

st.sidebar.markdown("---")
if distinto:
    st.sidebar.warning("Parámetros distintos del informe: " + ", ".join(distinto))
else:
    st.sidebar.success("Parámetros oficiales del informe")
st.sidebar.caption("Fuentes: Scopus (Producto 3), INDECOPI (Producto 4), INEI (VAB a precios de 2007). "
                   "Elaboración: DIE-CONCYTEC.")

st.title("Capacidades científicas y tecnológicas y estructura productiva del Perú")
st.markdown(f"**Vista:** {NIV} · **Periodo:** {a1}-{a2}"
            + ("  ·  ⚠️ *Parámetros distintos del informe*" if distinto else "  ·  ✅ *Versión del informe*"))

SECCIONES = ["Universo", "Sectores y VAB", "Capacidades y RCA", "Complejidad", "Correspondencia",
             "Intensidad y alineamiento", "Potencial y tipología", "Sensibilidad sin la 72", "Bases"]
SEC = st.segmented_control("Sección", SECCIONES, default="Universo", label_visibility="collapsed") or "Universo"

# =============================================================================
# 1. Universo
# =============================================================================
if SEC == SECCIONES[0]:
    st.subheader("Universo de datos del estudio")
    st.markdown("Periodo principal **2010-2024** en dos ventanas (2010-2017 y 2018-2024). **2025** es un año "
                "especial: las solicitudes llegan al corte del 31/10/2025 y los artículos aún se indexan; se "
                "reporta aparte y no entra en los indicadores. En todas las tablas, 2010-2024 + 2025 = total.")
    art, pat = D["art"], D["pat"]
    ppa, ppp = art["year"].between(2010, 2024), pat["year"].between(2010, 2024)
    c = st.columns(5)
    c[0].metric("Artículos (P3)", f"{len(art):,}".replace(",", " "))
    c[1].metric("Artículos 2010-2024", f"{ppa.sum():,}".replace(",", " "))
    c[2].metric("Solicitudes (P4)", f"{len(pat):,}".replace(",", " "))
    c[3].metric("Solicitudes 2010-2024", f"{ppp.sum():,}".replace(",", " "))
    c[4].metric("Modelos de utilidad", f"{100 * (pat.modalidad == 2).mean():.1f} %")

    s = L.serie_anual(D)
    col1, col2 = st.columns(2)
    with col1:
        fig, ax = plt.subplots(figsize=(6.5, 3.6))
        ax.bar(s["Año"], s["Artículos"], color=[NAR if y <= 2024 else ESP for y in s["Año"]], width=.75)
        for x, y in zip(s["Año"], s["Artículos"]):
            ax.text(x, y, f"{y:,}".replace(",", " "), ha="center", va="bottom", fontsize=6.5, color="#444")
        ax.axvline(2017.5, ls="--", c="#aaa", lw=.8)
        ax.axvline(2024.5, c="#666", lw=.8)
        ax.set_title("F01. Artículos con afiliación peruana por año")
        ax.set_xticks(s["Año"])
        ax.tick_params(axis="x", rotation=45)
        figura(fig, "F01_articulos_anio")
    with col2:
        fig, ax = plt.subplots(figsize=(6.5, 3.6))
        ax.bar(s["Año"], s["Solicitudes"], color=[AZUL + "59" if y <= 2024 else ESP for y in s["Año"]], width=.75,
               label="Modelos de utilidad")
        ax.bar(s["Año"], s["Patentes de invención"], color=[AZUL if y <= 2024 else "#999" for y in s["Año"]],
               width=.75, label="Patentes de invención")
        for x, y in zip(s["Año"], s["Solicitudes"]):
            ax.text(x, y, str(y), ha="center", va="bottom", fontsize=6.5, color="#444")
        ax.axvline(2017.5, ls="--", c="#aaa", lw=.8)
        ax.axvline(2024.5, c="#666", lw=.8)
        ax.set_title("F02. Solicitudes por año y modalidad")
        ax.set_xticks(s["Año"])
        ax.tick_params(axis="x", rotation=45)
        ax.legend(frameon=False, fontsize=7)
        figura(fig, "F02_solicitudes_anio")
    tabla(s, "serie_anual_articulos_solicitudes")

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**T03. Conciliación del universo de artículos**")
        tabla(L.conciliacion_articulos(D), "T03_conciliacion_articulos", {c: "{:,.0f}" for c in ["2010-2024", "2025", "Total"]})
    with c2:
        st.markdown("**T04. Conciliación del universo de solicitudes**")
        tabla(L.conciliacion_patentes(D), "T04_conciliacion_patentes", {c: "{:,.0f}" for c in ["2010-2024", "2025", "Total"]})

    st.markdown(f"**Artículos y solicitudes por año y sector ({NIV})**")
    aa = L.agrega_nivel(L.articulos(D, P, periodo=None), nivel, D).groupby(["year", "sector"]).size().unstack(fill_value=0)
    pp = L.agrega_nivel(L.pat_ciiu(D, P, periodo=None), nivel, D).groupby(["year", "sector"])["peso"].sum().unstack(fill_value=0)
    for nom, x, col in (("Artículos", aa, "art"), ("Solicitudes (fraccional)", pp, "pat")):
        x.columns = [L.etiqueta(nivel, k, D) for k in x.columns]
        fig, ax = plt.subplots(figsize=(10, 3.6))
        x.plot.bar(stacked=True, ax=ax, width=.8, colormap="tab20", legend=False)
        ax.set_title(f"{nom} por año y sector")
        ax.set_xlabel("")
        ax.legend(fontsize=6.5, ncol=4, frameon=False, bbox_to_anchor=(0, -0.25), loc="upper left")
        figura(fig, f"{col}_anio_sector_{nivel}")
        tabla(x.reset_index().rename(columns={"year": "Año"}), f"{col}_anio_sector_{nivel}", key=f"tab_{col}")

# =============================================================================
# 2. Sectores y VAB
# =============================================================================
if SEC == SECCIONES[1]:
    st.subheader(f"Ciencia, tecnología y producción por sector — {NIV}")
    m = c_matriz(K, nivel, a1, a2)
    t = m[["nombre", "art", "sh_art", "pat", "sh_pat", "vab", "sh_vab", "iec", "iet"]].rename(columns={
        "nombre": "Sector", "art": "Artículos", "sh_art": "% art.", "pat": "Solicitudes", "sh_pat": "% sol.",
        "vab": "VAB (mill. S/ 2007)", "sh_vab": "% VAB", "iec": "Ciencia/VAB", "iet": "Tecnología/VAB"})
    if nivel == "s14":
        t.insert(1, "Gran sector (informe)", m["g7"])
    tabla(t, f"T08_matriz_{nivel}", {"Artículos": "{:,.0f}", "Solicitudes": "{:,.1f}", "VAB (mill. S/ 2007)": "{:,.0f}",
                                     "% art.": "{:.1f}", "% sol.": "{:.1f}", "% VAB": "{:.1f}",
                                     "Ciencia/VAB": "{:.2f}", "Tecnología/VAB": "{:.2f}"})
    nota("Artículos: universo sectorial (sin división 99). Solicitudes: conteo fraccional (pesos que suman 1). "
         "VAB sin impuestos a los productos ni derechos de importación. Ciencia/VAB = IEC; Tecnología/VAB = IET.")

    x = m.sort_values("sh_vab")
    fig, ax = plt.subplots(figsize=(9, 0.42 * len(x) + 1))
    yy = np.arange(len(x))
    ax.barh(yy - .27, x["sh_vab"], .27, color=GRIS, label="% VAB")
    ax.barh(yy, x["sh_art"], .27, color=NAR, label="% artículos")
    ax.barh(yy + .27, x["sh_pat"], .27, color=AZUL, label="% solicitudes")
    ax.set_yticks(yy, x["nombre"])
    ax.set_xlabel("%")
    ax.legend(frameon=False, ncol=3, loc="lower right")
    ax.set_title("Participación en VAB, artículos y solicitudes")
    figura(fig, f"participaciones_{nivel}")

    st.markdown("**Serie del VAB (millones de soles de 2007, sin impuestos)**")
    v = L.vab_nivel(D, nivel).pivot(index="year", columns="sector", values="vab")
    v.columns = [L.etiqueta(nivel, k, D) for k in v.columns]
    v["VAB"] = v.sum(axis=1)
    est = D["vab14"].drop_duplicates("year").set_index("year")["estado"]
    v.insert(0, "Estado INEI", est)
    tabla(v.loc[2007:2025].reset_index().rename(columns={"year": "Año"}), f"T27_vab_{nivel}",
          {c: "{:,.0f}" for c in v.columns if c != "Estado INEI"})
    tot = D["vab_tot"].set_index("year")
    yrs = range(a1, min(a2, 2025) + 1)
    pimp = 100 * (tot.loc[yrs, "Impuestos a los productos"].sum() + tot.loc[yrs, "Derechos de Importación"].sum()) \
        / tot.loc[yrs, "Producto Bruto Interno"].sum()
    nota(f"Fuente: INEI, PBI por 14 actividades a precios de 2007. D definitivo, P preliminar, E estimado. "
         f"Impuestos y derechos de importación = {pimp:.1f} % del PBI en {a1}-{a2}; no se asignan a ninguna actividad.")

    st.markdown("**Correspondencia: 14 actividades del INEI, 7 grandes sectores y divisiones CIIU**")
    cat = D["ciiu"].copy()
    cat["g7_nom"] = cat["g7"].map(G7)
    corr = (cat[cat["ciiu2"] != "99"].groupby(["s14", "s14_label", "g7_nom"])["ciiu2"]
            .agg(lambda s: ", ".join(sorted(s))).reset_index()
            .rename(columns={"s14": "Código INEI", "s14_label": "Actividad INEI (nivel 14)",
                             "g7_nom": "Gran sector del informe", "ciiu2": "Divisiones CIIU Rev.4"}))
    tabla(corr, "correspondencia_inei14_g7_ciiu", {"Código INEI": "{:.0f}"})
    nota("La división 99 (organizaciones extraterritoriales) se excluye de los indicadores sectoriales.")

# =============================================================================
# 3. Capacidades y RCA
# =============================================================================
if SEC == SECCIONES[2]:
    st.subheader("Capacidades relativas, absolutas y combinadas")
    st.latex(r"\mathrm{RCA}_{cf}=\frac{y_{cf}/\sum_f y_{cf}}{\sum_c y_{cf}/\sum_c\sum_f y_{cf}}\qquad "
             r"N^{ef}_f=\Big(\sum_c s_{cf}^2\Big)^{-1}\qquad "
             r"M_{cf}=1\iff\big(R_{cf}\le N^{ef}_f\ \text{o}\ (\mathrm{RCA}_{cf}\ge 1\ \text{y}\ R_{cf}\le 3N^{ef}_f)\big)\ \text{y}\ y_{cf}\ge 5")
    st.markdown("RCA ≥ 1: el campo pesa en el sector más que en el país. Capacidad absoluta: el sector está entre "
                "los N efectivos que concentran el campo. Capacidad combinada: cualquiera de las dos, con masa crítica.")
    dim = st.radio("Dimensión", ["S", "T"], horizontal=True,
                   format_func={"S": "Ciencia (áreas ASJC)", "T": "Tecnología (campos WIPO)"}.get)
    niv_rca = st.radio("Unidad", [nivel, "ciiu2"], horizontal=True, format_func=lambda x: L.NIVELES[x], key="nr")
    r = c_rca(K, niv_rca, dim)
    if niv_rca == "ciiu2":
        sec = c_sectores(K)[0]
        top = sec.sort_values(f"rk{dim}").head(20)["ciiu2"].tolist()
        r = r[r["sector"].isin(top)]
        r["orden"] = r["sector"].map({c: i for i, c in enumerate(top)})
        st.caption("Veinte divisiones con mayor índice de capacidad (como la Figura 5 del informe).")
    else:
        r["orden"] = r["sector"].astype(float)
    piv = r.pivot_table(index=["orden", "sector_nom"], columns="campo", values="rsca")
    capm = r.pivot_table(index=["orden", "sector_nom"], columns="campo", values="cap").reindex_like(piv)
    nomc = dict(zip(r["campo"], r["campo_nom"]))
    piv.columns = [nomc[c] for c in piv.columns]
    fig, ax = plt.subplots(figsize=(min(16, 2 + .38 * piv.shape[1]), 1.2 + .33 * piv.shape[0]))
    ax.set_facecolor("#e6e6e6")
    im = ax.imshow(piv.values, cmap="RdBu_r", vmin=-1, vmax=1, aspect="auto")
    yy, xx = np.where(capm.values == 1)
    ax.scatter(xx, yy, s=10, c="k")
    ax.set_yticks(range(piv.shape[0]), [i[1] for i in piv.index], fontsize=7)
    ax.set_xticks(range(piv.shape[1]), piv.columns, rotation=60, ha="right", fontsize=7)
    plt.colorbar(im, ax=ax, fraction=.02, label="RCA simétrica (RCA−1)/(RCA+1)")
    ax.set_title("Especialización (rojo: RCA>1; azul: RCA<1; gris: sin registros). Punto: capacidad combinada")
    figura(fig, f"mapa_rca_{dim}_{niv_rca}")
    tt = r[["sector_nom", "campo_nom", "y", "rca", "neff", "rango", "cap_rel", "cap_abs", "cap"]].rename(columns={
        "sector_nom": "Sector", "campo_nom": "Campo", "y": "Producción", "rca": "RCA", "neff": "N efectivo",
        "rango": "Rango", "cap_rel": "Relativa", "cap_abs": "Absoluta", "cap": "Combinada"})
    tabla(tt.sort_values(["Sector", "RCA"], ascending=[True, False]), f"rca_{dim}_{niv_rca}",
          {"Producción": "{:,.1f}", "RCA": "{:.2f}", "N efectivo": "{:.1f}", "Rango": "{:.0f}"})

    st.markdown("**T09. Capacidades identificadas según el método (divisiones CIIU)**")
    c0 = c_sectores(K)[1]
    c0 = c0[c0["per"] == 0]
    t9 = c0.groupby("dim").agg(celdas=("y", "size"), relativas=("cap_rel", "sum"), absolutas=("cap_abs", "sum"),
                               combinadas=("cap", "sum")).reset_index()
    ne = c0.drop_duplicates(["dim", "campo"]).groupby("dim")["neff"].agg(["mean", "min", "max"]).reset_index()
    t9 = t9.merge(ne, on="dim").replace({"dim": {"S": "Ciencia", "T": "Tecnología"}})
    tabla(t9.rename(columns={"dim": "Dimensión", "mean": "N efectivo medio", "min": "Mín.", "max": "Máx."}),
          "T09_capacidades", {"N efectivo medio": "{:.1f}", "Mín.": "{:.1f}", "Máx.": "{:.1f}"})

    st.markdown("**T10 / T11. Rankings de capacidad por división**")
    sec = c_sectores(K)[0].copy()
    sec["sector"] = [L.etiqueta(nivel, k, D) for k in sec[nivel]]
    filtro = st.multiselect(f"Filtrar por sector ({NIV})", sorted(sec["sector"].dropna().unique()))
    for d, nom in (("S", "científica"), ("T", "tecnológica")):
        x = sec[sec[f"icap{d}"].notna()]
        if filtro:
            x = x[x["sector"].isin(filtro)]
        x = x.sort_values(f"rk{d}")
        cols = ["ciiu2", "ciiu_nom", "sector", f"vol{d}", f"sh{d}", f"ncap{d}", f"div_ef{d}", f"crec{d}", f"icap{d}", f"rk{d}"]
        if d == "T":
            cols[-2:-2] = ["tasa_otorg", "pct_univ"]
        xx = x[cols].rename(columns={f"vol{d}": "Volumen", f"sh{d}": "%", f"ncap{d}": "Capac.", f"div_ef{d}": "Div. ef.",
                                     f"crec{d}": "Crec.", f"icap{d}": f"ICap-{d}", f"rk{d}": "N.º",
                                     "tasa_otorg": "Otorg. (%)", "pct_univ": "Univ. (%)", "ciiu_nom": "División",
                                     "sector": "Sector"})
        xx["Crec."] = 100 * xx["Crec."]
        st.markdown(f"Capacidad {nom}")
        tabla(xx, f"ranking_{d}", {"Volumen": "{:,.1f}", "%": "{:.1f}", "Div. ef.": "{:.1f}", "Crec.": "{:.1f}",
                                    f"ICap-{d}": "{:.1f}", "N.º": "{:.0f}", "Otorg. (%)": "{:.1f}",
                                    "Univ. (%)": "{:.1f}", "Capac.": "{:.0f}"}, alto=320)
    nota("ICap = promedio de los rangos percentiles (0-100) de volumen (log), capacidades combinadas y diversidad "
         "efectiva, entre divisiones con al menos 30 registros.")

# =============================================================================
# 4. Complejidad
# =============================================================================
if SEC == SECCIONES[3]:
    st.subheader("Complejidad relativa de la base de conocimiento")
    st.markdown("Se estima con **redes de actores** (instituciones peruanas con ≥ 20 artículos × áreas ASJC; "
                "solicitantes con ≥ 5 solicitudes × campos WIPO), no con sectores: la división de una patente se "
                "deriva de su IPC y la matriz sector × campo sería casi diagonal por construcción.")
    st.latex(r"\tilde M = U^{-1}M'D^{-1}M,\quad D=\mathrm{diag}(k),\ U=\mathrm{diag}(u)\quad"
             r"\Rightarrow\ PCI_f=\text{2.º vector propio (estandarizado, signo opuesto a la ubicuidad)}")
    st.latex(r"CX^S_c=\sum_f \frac{y_{cf}}{\sum_f y_{cf}}PCI^S_f\qquad CX^T_c=\sum_t\frac{y_{ct}}{\sum_t y_{ct}}PCI^T_t")
    st.markdown("**Cómo se calcula, paso a paso.** (1) Matriz binaria actor × campo con la capacidad combinada. "
                "(2) Diversidad del actor $k_a$ y ubicuidad del campo $u_f$. (3) Segundo vector propio de "
                "$\\tilde M$ (Hidalgo y Hausmann, 2009) = complejidad del campo; se estandariza. (4) Cada sector "
                "hereda el promedio de la complejidad de sus campos, ponderado por su producción. Robustez: "
                "Fitness-Complexity (Tacchella et al., 2012). Es una medida **relativa al ecosistema peruano**: "
                "no mide sofisticación ni es comparable con la complejidad internacional.")
    fS, aS, iS = c_cx_campos(K, "S")
    fT, aT, iT = c_cx_campos(K, "T")
    c1, c2 = st.columns(2)
    for col, f, i, nom, colr, fid in ((c1, fS, iS, "áreas científicas (ASJC)", NAR, "F06"),
                                      (c2, fT, iT, "campos tecnológicos (WIPO)", AZUL, "F07")):
        with col:
            x = f.sort_values("fx")
            fig, ax = plt.subplots(figsize=(6, .22 * len(x) + 1))
            ax.barh(x["nombre"], x["fx"], color=colr)
            ax.axvline(0, c="#888", lw=.6)
            ax.set_title(f"{fid}. Complejidad relativa de las {nom}")
            ax.set_xlabel("z")
            ax.tick_params(axis="y", labelsize=7)
            figura(fig, f"{fid}_complejidad_campos")
            st.caption(f"{i['actores']} actores · {i['campos']} campos · λ₂ = {i['lambda2']:.2f} · "
                       f"Spearman PCI-Fitness = {i['spear_pf']:.2f} · PCI-ubicuidad = {i['spear_pu']:.2f}")
            tabla(f[["campo", "nombre", "Yf", "cx_ubi", "fx", "cx_cpx"]].rename(columns={
                "Yf": "Producción", "cx_ubi": "Ubicuidad", "fx": "Complejidad (z)", "cx_cpx": "Fitness (log Q)"}),
                f"{fid}_datos", {"Producción": "{:,.1f}", "Complejidad (z)": "{:.2f}", "Fitness (log Q)": "{:.2f}"},
                alto=260)

    st.markdown(f"**Complejidad heredada por sector — {NIV}**")
    cs = c_cx_sectores(K, nivel)
    tabla(cs[["nombre", "volS", "volT", "cxS", "cxT", "zS", "zT", "cx_base"]].rename(columns={
        "nombre": "Sector", "volS": "Artículos", "volT": "Solicitudes", "cxS": "CX ciencia", "cxT": "CX tecnología",
        "zS": "Compl. S (z)", "zT": "Compl. T (z)", "cx_base": "Índice"}), f"complejidad_{nivel}",
        {c: "{:.2f}" for c in ["CX ciencia", "CX tecnología", "Compl. S (z)", "Compl. T (z)", "Índice"]} |
        {"Artículos": "{:,.0f}", "Solicitudes": "{:,.1f}"})
    nota("CX: promedio ponderado de la complejidad (z) de los campos en que produce el sector; z estandariza entre "
         "los sectores de la vista.")

    st.markdown("**F08. Complejidad científica y tecnológica por división**")
    cd = c_cx_sectores(K, "ciiu2")
    cd = cd[cd["cx_tipo"] == "S y T"].copy()
    cd["grupo"] = [L.etiqueta(nivel, k, D) for k in L.agrega_nivel(cd.rename(columns={"sector": "ciiu2"}), nivel, D)["sector"]]
    fig, ax = plt.subplots(figsize=(9, 6.5))
    grupos = sorted(cd["grupo"].unique())
    cmap = plt.get_cmap("tab20", max(len(grupos), 2))
    for i, g in enumerate(grupos):
        z = cd[cd["grupo"] == g]
        ax.scatter(z["zS"], z["zT"], s=np.sqrt(z["volS"] + z["volT"]) * 4, alpha=.65, color=cmap(i), label=g)
    for _, rr in cd.iterrows():
        ax.annotate(rr["nombre"], (rr["zS"], rr["zT"]), fontsize=6, xytext=(3, 0), textcoords="offset points")
    ax.axhline(0, ls="--", c="#aaa", lw=.7)
    ax.axvline(0, ls="--", c="#aaa", lw=.7)
    ax.set_xlabel("Complejidad relativa de la base científica (z)")
    ax.set_ylabel("Complejidad relativa de la base tecnológica (z)")
    ax.legend(fontsize=6.5, frameon=False, loc="upper left", bbox_to_anchor=(1, 1))
    figura(fig, f"F08_complejidad_S_T_{nivel}")

# =============================================================================
# 5. Correspondencia
# =============================================================================
if SEC == SECCIONES[4]:
    st.subheader("Correspondencia entre publicaciones y solicitudes")
    st.markdown("Describe correspondencias; **no** mide transferencia, conversión ni causalidad.")
    st.latex(r"\rho_a^{(-c)}=\frac{\sum_{d\ne c}S_{da}r_d}{\sum_{d\ne c}S_{da}},\quad \hat T_c=\sum_a S_{ca}\rho_a^{(-c)},"
             r"\quad \mathrm{ICR}_c=\frac{T_c}{\hat T_c}")
    ic = c_icr(K)
    ic["sector"] = [L.etiqueta(nivel, k, D) for k in L.agrega_nivel(ic, nivel, D)["sector"]]
    x = ic[ic["icr"].notna()].sort_values("dif75", ascending=False)
    st.markdown(f"**T14. ICR por división** (divisiones de bienes 01-39 con ≥ 30 artículos: {len(x)}; "
                f"con ICR < 1: {(x['icr'] < 1).sum()}). Escenarios: p50 = {x['k50'].iloc[0]:.2f}, "
                f"p75 = {x['k75'].iloc[0]:.2f}, p90 = {x['k90'].iloc[0]:.2f}.")
    tabla(x[["ciiu2", "ciiu_nom", "sector", "S", "T", "pat100", "That", "icr", "icr_nac", "ref75", "dif75"]].rename(columns={
        "ciiu_nom": "División", "sector": "Sector", "S": "Artículos", "T": "Solicitudes", "pat100": "Sol./100 art.",
        "That": "Referencia", "icr": "ICR", "icr_nac": "ICR nac.", "ref75": "Escenario p75", "dif75": "Diferencia"}),
        "T14_icr", {"Artículos": "{:,.0f}", "Solicitudes": "{:,.1f}", "Sol./100 art.": "{:.1f}", "Referencia": "{:,.1f}",
                    "ICR": "{:.2f}", "ICR nac.": "{:.2f}", "Escenario p75": "{:,.1f}", "Diferencia": "{:,.1f}"})
    mm = x[x["ciiu2"].astype(int).between(10, 33)].sort_values("icr")
    fig, ax = plt.subplots(figsize=(8, .3 * len(mm) + 1))
    ax.scatter(np.maximum(mm["icr"], .01), range(len(mm)), c=[NAR if v < 1 else AZUL for v in mm["icr"]], s=30)
    ax.set_xscale("log")
    ax.axvline(1, ls="--", c="#888")
    ax.set_yticks(range(len(mm)), mm["ciiu2"] + " " + mm["ciiu_nom"], fontsize=7)
    ax.set_xlabel("ICR (escala logarítmica)")
    ax.set_title("F09. ICR de las divisiones manufactureras")
    figura(fig, "F09_icr_manufactura")

    st.markdown("**T15. Solicitudes vinculadas por cada 100 artículos, por área ASJC**")
    ca = L.correspondencia_area(D, P)
    tabla(ca[["area", "art", "pct_b", "rho_all", "rho_b"]].rename(columns={
        "area": "Área ASJC", "art": "Artículos", "pct_b": "% en divisiones de bienes", "rho_all": "Sol./100 art. (todas)",
        "rho_b": "Sol./100 art. (bienes)"}), "T15_correspondencia_area",
        {"Artículos": "{:,.0f}", "% en divisiones de bienes": "{:.1f}", "Sol./100 art. (todas)": "{:.1f}",
         "Sol./100 art. (bienes)": "{:.1f}"})

    st.markdown("**T16 / F10. Distribución tecnológica estimada desde el perfil científico**")
    dt = L.distribucion_tecnologica(D, P, c_cx_campos(K, "T")[0])
    tabla(dt[["nombre", "sh_d", "sh_t", "ref", "T", "razon", "fx"]].rename(columns={
        "nombre": "Campo", "sh_d": "% estimado desde la ciencia", "sh_t": "% solicitudes", "ref": "Referencia",
        "T": "Solicitudes", "razon": "Observadas/referencia", "fx": "Complejidad"}), "T16_distribucion_tecnologica",
        {"% estimado desde la ciencia": "{:.2f}", "% solicitudes": "{:.2f}", "Referencia": "{:,.0f}",
         "Solicitudes": "{:,.0f}", "Observadas/referencia": "{:.2f}", "Complejidad": "{:.2f}"}, alto=300)
    x = dt.head(20).iloc[::-1]
    fig, ax = plt.subplots(figsize=(8, 6))
    yy = np.arange(len(x))
    ax.barh(yy + .2, x["ref"], .4, color=NAR + "73", label="Referencia según el perfil científico")
    ax.barh(yy - .2, x["T"], .4, color=AZUL, label="Solicitudes observadas")
    ax.set_yticks(yy, x["nombre"], fontsize=7)
    ax.legend(frameon=False, loc="lower right")
    ax.set_title("F10. Solicitudes observadas y referencia, 20 campos con mayor referencia")
    figura(fig, "F10_distribucion_tecnologica")

    st.markdown("**T17. Asociación entre publicaciones y solicitudes según el rezago**")
    tabla(L.rezagos(D, P).rename(columns={"k": "Rezago (años)", "obs": "Obs. división-año", "rho_pool": "Spearman",
                                          "rho_within": "Dentro de la división"}), "T17_rezagos",
          {"Spearman": "{:.2f}", "Dentro de la división": "{:.2f}"})

# =============================================================================
# 6. Intensidad y alineamiento
# =============================================================================
if SEC == SECCIONES[5]:
    st.subheader(f"Intensidad y alineamiento con la estructura productiva — {NIV}")
    st.latex(r"IntCient_i=\frac{Art_i}{VAB_i/1000},\ IntTec_i=\frac{Pat_i}{VAB_i/1000},\quad "
             r"IEC_i=\frac{s_i}{w_i},\ IET_i=\frac{p_i}{w_i},\ IACEP_i=\sqrt{IEC_i\cdot IET_i}")
    st.markdown("**Cómo se ajusta.** $s_i$, $p_i$ y $w_i$ son las participaciones del sector en artículos, solicitudes "
                "(fraccionales) y VAB del periodo. IACEP es una media geométrica: vale 1 si el sector pesa lo mismo en "
                "ciencia, tecnología y economía, y **0 si no tiene solicitudes** (un valor alto en una dimensión no "
                "compensa un cero en la otra). Por eso se reportan también IEC, IET y las distancias "
                "$d_S=s_i-w_i$, $d_T=p_i-w_i$. Tipología con cortes IEC = 1 e IET = 1; *alto peso* si $w_i$ ≥ mediana. "
                "Con 14 sectores, la mayoría de los servicios tiene IET ≈ 0 porque la concordancia asigna las patentes "
                "al sector que **fabrica** la tecnología.")
    m = c_matriz(K, nivel, a1, a2)
    t = m[["nombre", "sh_vab", "sh_art", "sh_pat", "int_c", "int_t", "iec", "iet", "iacep", "dS", "dT", "tipologia"]].rename(
        columns={"nombre": "Sector", "sh_vab": "VAB (%)", "sh_art": "Art. (%)", "sh_pat": "Sol. (%)", "int_c": "Int. cient.",
                 "int_t": "Int. tecn.", "iec": "IEC", "iet": "IET", "iacep": "IACEP", "dS": "d_S", "dT": "d_T",
                 "tipologia": "Tipología"}).sort_values("VAB (%)", ascending=False)
    if nivel == "s14":
        t.insert(1, "Gran sector (informe)", m.set_index("nombre").loc[t["Sector"], "g7"].values)
    tabla(t, f"T18_intensidad_alineamiento_{nivel}",
          {c: "{:.1f}" for c in ["VAB (%)", "Art. (%)", "Sol. (%)", "Int. cient.", "Int. tecn.", "d_S", "d_T"]}
          | {c: "{:.2f}" for c in ["IEC", "IET", "IACEP"]})
    c1, c2 = st.columns(2)
    with c1:
        x = m.sort_values("int_c")
        fig, ax = plt.subplots(figsize=(6.5, .4 * len(x) + 1.2))
        yy = np.arange(len(x))
        ax.barh(yy + .2, x["int_c"], .4, color=NAR, label="Intensidad científica")
        ax.barh(yy - .2, x["int_t"], .4, color=AZUL, label="Intensidad tecnológica")
        for i, (a, b) in enumerate(zip(x["int_c"], x["int_t"])):
            ax.text(a, i + .2, f" {a:.1f}", va="center", fontsize=6.5)
            ax.text(b, i - .2, f" {b:.1f}", va="center", fontsize=6.5)
        ax.set_yticks(yy, x["nombre"], fontsize=7.5)
        ax.set_xlabel("Registros por 1 000 millones de S/ de VAB (2007)")
        ax.legend(frameon=False, fontsize=7, loc="lower right")
        ax.set_title("F12. Intensidad científica y tecnológica")
        figura(fig, f"F12_intensidad_{nivel}")
    with c2:
        fig, ax = plt.subplots(figsize=(6.5, 5))
        ia = np.maximum(m["iacep"], .01)
        ax.scatter(m["sh_vab"], ia, s=80, color=AZUL)
        for _, rr in m.iterrows():
            ax.annotate(rr["nombre"], (rr["sh_vab"], max(rr["iacep"], .01)), fontsize=6.5, xytext=(0, 6),
                        textcoords="offset points", ha="center")
        ax.set_xscale("log")
        ax.set_yscale("log")
        ax.axhline(1, ls="--", c="#aaa")
        ax.axvline(m["sh_vab"].median(), ls="--", c="#aaa")
        ax.set_xlabel("Participación en el VAB (%, log)")
        ax.set_ylabel("IACEP (log)")
        ax.set_title("F13. IACEP y peso en el VAB (IACEP = 0 se muestra en 0,01)")
        figura(fig, f"F13_iacep_{nivel}")

    st.markdown("**IEC frente a IET (cuadrantes de la tipología)**")
    fig, ax = plt.subplots(figsize=(7, 5))
    ax.scatter(np.maximum(m["iec"], .01), np.maximum(m["iet"], .005), s=m["sh_vab"] * 25, alpha=.6, color=VERDE)
    for _, rr in m.iterrows():
        ax.annotate(rr["nombre"], (max(rr["iec"], .01), max(rr["iet"], .005)), fontsize=6.5, xytext=(4, 2),
                    textcoords="offset points")
    ax.set_xscale("log")
    ax.set_yscale("log")
    ax.axhline(1, ls="--", c="#888")
    ax.axvline(1, ls="--", c="#888")
    ax.set_xlabel("IEC (participación en artículos / en el VAB)")
    ax.set_ylabel("IET (participación en solicitudes / en el VAB)")
    ax.set_title("Tamaño: peso en el VAB")
    figura(fig, f"iec_iet_{nivel}")
    nota("Escala logarítmica: los sectores con IEC o IET = 0 se dibujan en el borde del gráfico (0,01 y 0,005).")

    st.markdown("**Cambio entre ventanas (2010-2017 y 2018-2024)**")
    w1 = c_matriz(K, nivel, 2010, 2017).set_index("nombre")
    w2 = c_matriz(K, nivel, 2018, 2024).set_index("nombre")
    cmb = pd.DataFrame({"IEC 2010-17": w1["iec"], "IEC 2018-24": w2["iec"], "IET 2010-17": w1["iet"],
                        "IET 2018-24": w2["iet"], "IACEP 2010-17": w1["iacep"], "IACEP 2018-24": w2["iacep"],
                        "Int. cient. 2010-17": w1["int_c"], "Int. cient. 2018-24": w2["int_c"]}).reset_index()
    tabla(cmb.rename(columns={"nombre": "Sector"}), f"cambio_ventanas_{nivel}", {c: "{:.2f}" for c in cmb.columns[1:]})

    st.markdown("**T19. Participación tecnológica según la perspectiva de asignación**")
    pf = L.matriz_sector(D, dict(P, alp=False), nivel, (a1, a2)).set_index("nombre")
    pa = L.matriz_sector(D, dict(P, alp=True), nivel, (a1, a2)).set_index("nombre")
    t19 = pd.DataFrame({"% fabricante": pf["sh_pat"], "% ALP": pa["sh_pat"], "IET fabricante": pf["iet"],
                        "IET ALP": pa["iet"]}).reset_index().rename(columns={"nombre": "Sector"})
    tabla(t19, f"T19_perspectivas_{nivel}", {c: "{:.2f}" for c in t19.columns[1:]})
    nota("La vista usuario del Producto 4 (base_uso.dta) está disponible solo por gran sector y no se incluye aquí.")

# =============================================================================
# 7. Potencial y tipología
# =============================================================================
if SEC == SECCIONES[6]:
    st.subheader("Índice de potencial (IPI) y tipología de divisiones")
    st.markdown("IPI (0-100) = promedio simple de ICap-S, ICap-T y los rangos percentiles de la complejidad y del "
                "crecimiento entre ventanas. Ordena divisiones según capacidades **observadas**; no predice innovación.")
    pt = c_potencial(K).copy()
    pt["sector"] = [L.etiqueta(nivel, k, D) for k in pt[nivel]]
    st.markdown(" · ".join(f"**{k}**: {v}" for k, v in pt["tipologia"].value_counts().items()))
    filtro = st.multiselect(f"Filtrar por sector ({NIV})", sorted(pt["sector"].dropna().unique()), key="fpt")
    x = pt[pt["sector"].isin(filtro)] if filtro else pt
    tabla(x[["rk_ipi", "ciiu2", "ciiu_nom", "sector", "volS", "volT", "icS", "icT", "zS", "zT", "pc_cx", "pc_crec", "icr",
             "ipi", "tipologia"]].rename(columns={
        "rk_ipi": "N.º", "ciiu_nom": "División", "sector": "Sector", "volS": "Art.", "volT": "Sol.", "icS": "ICap-S",
        "icT": "ICap-T", "zS": "Compl. S", "zT": "Compl. T", "pc_cx": "Compl. (pct.)", "pc_crec": "Crec. (pct.)",
        "icr": "ICR", "ipi": "IPI", "tipologia": "Tipología"}), "T20_T23_potencial_tipologia",
        {"N.º": "{:.0f}", "Art.": "{:,.0f}", "Sol.": "{:,.1f}", "ICap-S": "{:.0f}", "ICap-T": "{:.0f}",
         "Compl. S": "{:.2f}", "Compl. T": "{:.2f}", "Compl. (pct.)": "{:.0f}", "Crec. (pct.)": "{:.0f}",
         "ICR": "{:.2f}", "IPI": "{:.0f}"})
    fig, ax = plt.subplots(figsize=(8, 6.5))
    est = {1: (VERDE, "o"), 2: (NAR, "o"), 3: (NAR, "o"), 4: (AZUL, "o"), 5: (GRIS, "D"), 6: ("#cccccc", "o")}
    for k, (colr, mk) in est.items():
        z = x[x["tipo"] == k]
        ax.scatter(z["icS"], z["icT"], c="none" if k in (3, 6) else colr, edgecolors=colr, marker=mk, s=40,
                   label=L.TIPOS[k])
    for _, rr in x[x["rk_ipi"] <= 12].iterrows():
        ax.annotate(rr["ciiu_nom"], (rr["icS"], rr["icT"]), fontsize=6.5, xytext=(3, 0), textcoords="offset points")
    ax.axhline(50, ls="--", c="#aaa")
    ax.axvline(50, ls="--", c="#aaa")
    ax.set_xlabel("Índice de capacidad científica (0-100)")
    ax.set_ylabel("Índice de capacidad tecnológica (0-100)")
    ax.legend(fontsize=7, frameon=False, loc="upper left", bbox_to_anchor=(1, 1))
    ax.set_title("F14. Capacidades por tipología")
    figura(fig, "F14_tipologia")
    if nivel != "ciiu2":
        st.markdown(f"**Tipologías por sector ({NIV})**")
        ct = pd.crosstab(pt["sector"], pt["tipologia"]).reset_index().rename(columns={"sector": "Sector"})
        tabla(ct, f"tipologia_por_sector_{nivel}")

# =============================================================================
# 8. Sensibilidad sin la división 72
# =============================================================================
if SEC == SECCIONES[7]:
    st.subheader("Sensibilidad: resultados sin la división 72 (Investigación y desarrollo)")
    a72 = D["art"][(D["art"]["year"].between(2010, 2024)) & (D["art"]["ciiu2"] == "72")]
    a_ok = D["art"][(D["art"]["year"].between(2010, 2024)) & (D["art"]["ciiu2"] != "99")]
    st.markdown(f"""
**Por qué.** La división 72 de la CIIU (*Investigación científica y desarrollo*) reúne {f"{len(a72):,}".replace(",", " ")} artículos en
2010-2024 ({100 * len(a72) / len(a_ok):.1f} % del universo sectorial), la tercera más numerosa. El modelo de lenguaje la
asigna a títulos de investigación que no nombran un sector productivo: funciona como **destino por defecto de la
investigación**, no como una actividad económica en sí. Como el INEI la incluye en *Servicios prestados a empresas*,
infla la ciencia de ese sector (y de Otros servicios en los 7 grandes sectores) frente a su VAB. Además, la división
casi no recibe solicitudes, porque la concordancia asigna las patentes al sector que fabrica la tecnología.
Quitarla muestra cuánto de la especialización científica de los servicios depende de esa asignación.
""")
    base = c_matriz(clave(dict(P, excluir72=False)), nivel, a1, a2).set_index("nombre")
    sin = c_matriz(clave(dict(P, excluir72=True)), nivel, a1, a2).set_index("nombre")
    cmp = pd.DataFrame({"Art. (%) con 72": base["sh_art"], "Art. (%) sin 72": sin["sh_art"],
                        "IEC con 72": base["iec"], "IEC sin 72": sin["iec"],
                        "IACEP con 72": base["iacep"], "IACEP sin 72": sin["iacep"],
                        "Tipología con 72": base["tipologia"], "Tipología sin 72": sin["tipologia"]}).reset_index()
    cmp["¿Cambia la tipología?"] = np.where(cmp["Tipología con 72"] != cmp["Tipología sin 72"], "Sí", "")
    tabla(cmp.rename(columns={"nombre": "Sector"}), f"sensibilidad_72_{nivel}",
          {c: "{:.2f}" for c in cmp.columns if "(%)" in c or "IEC" in c or "IACEP" in c})
    x = cmp.sort_values("IEC con 72")
    fig, ax = plt.subplots(figsize=(8, .4 * len(x) + 1))
    yy = np.arange(len(x))
    ax.barh(yy + .2, x["IEC con 72"], .4, color=NAR, label="Con la división 72")
    ax.barh(yy - .2, x["IEC sin 72"], .4, color=NAR + "66", label="Sin la división 72")
    ax.axvline(1, ls="--", c="#888")
    ax.set_yticks(yy, x["nombre"], fontsize=7.5)
    ax.set_xlabel("IEC")
    ax.legend(frameon=False)
    ax.set_title("Especialización científica con y sin la división 72")
    figura(fig, f"sensibilidad_72_iec_{nivel}")
    st.markdown("**Divisiones de 'Servicios prestados a empresas' (INEI 12) en el universo sectorial 2010-2024**")
    s12 = a_ok[a_ok["s14"] == 12].groupby(["ciiu2"]).size().rename("Artículos").reset_index()
    s12["División"] = s12["ciiu2"].map(D["nom"])
    s12["% del sector"] = 100 * s12["Artículos"] / s12["Artículos"].sum()
    tabla(s12.sort_values("Artículos", ascending=False)[["ciiu2", "División", "Artículos", "% del sector"]],
          "divisiones_servicios_empresas", {"% del sector": "{:.1f}"})

# =============================================================================
# 9. Bases
# =============================================================================
if SEC == SECCIONES[8]:
    st.subheader("Bases totales del estudio")
    st.markdown("Bases a nivel de registro, sin filtros (incluyen 2025 y la división 99 con sus marcas), para que "
                "cualquier cifra del tablero se pueda reproducir.")
    bases = {
        "articulos": (D["art"], "1 fila por artículo (Producto 3): año, división CIIU (XLM-RoBERTa, título), sector "
                                "INEI 14 y 54, área ASJC (primera subárea), institución peruana y puntaje."),
        "solicitudes": (D["pat"], "1 fila por solicitud (Producto 4): modalidad, estado, primer solicitante, IPC y "
                                  "división CIIU principal."),
        "solicitud_ciiu": (D["pat_ciiu"], "Solicitud × división CIIU con pesos fraccionales: w (fabricante) y w_alp."),
        "solicitud_wipo": (D["pat_ipc"].assign(campo=D["pat_ipc"]["wipo35"].map(wipo35.nombre)),
                           "Solicitud × campo WIPO, peso v = 1 / n.º de IPC de la solicitud."),
        "vab_inei14": (D["vab14"], "VAB del INEI por 14 actividades, millones de soles de 2007."),
        "catalogo_ciiu": (D["ciiu"], "Divisiones CIIU Rev.4 con nombre corto, gran sector (g7) y sector INEI 14/54."),
        "puente_ciiu_wipo": (D["puente"].assign(campo=D["puente"]["wipo35"].map(wipo35.nombre)),
                             "P(campo WIPO | división CIIU), concordancia ALP (Lybbert y Zolas, 2014)."),
    }
    eleg = st.selectbox("Base", list(bases), format_func=lambda k: k.replace("_", " ").capitalize())
    df, desc = bases[eleg]
    st.caption(desc + f"  ·  {len(df):,} filas × {df.shape[1]} columnas".replace(",", " "))
    st.dataframe(df.head(1000), width="stretch", hide_index=True, height=360)
    descargas(df, f"base_{eleg}", key=f"b_{eleg}")

    st.markdown("---")
    if st.button("Preparar todas las bases en un ZIP"):
        z = io.BytesIO()
        with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as f:
            for k, (d, _) in bases.items():
                f.writestr(f"{k}.csv", d.to_csv(index=False).encode("utf-8-sig"))
        st.download_button("⬇ Descargar ZIP de bases", z.getvalue(), "bases_OS5.zip", "application/zip")
    if st.button(f"Preparar Excel con las tablas principales ({NIV})"):
        m = c_matriz(K, nivel, a1, a2)
        x = a_excel({
            "T03_articulos": L.conciliacion_articulos(D), "T04_solicitudes": L.conciliacion_patentes(D),
            "T08_T18_matriz": m, "complejidad_sector": c_cx_sectores(K, nivel), "complejidad_S": c_cx_campos(K, "S")[0],
            "complejidad_T": c_cx_campos(K, "T")[0], "T14_icr": c_icr(K), "T15_area": L.correspondencia_area(D, P),
            "T17_rezagos": L.rezagos(D, P), "T20_T23_potencial": c_potencial(K),
            "parametros": pd.DataFrame([(k, str(v)) for k, v in P.items()], columns=["parametro", "valor"])})
        st.download_button("⬇ Descargar Excel de tablas", x, f"OS5_tablas_{nivel}.xlsx")

st.markdown("---")
st.caption("Réplica en Python de main_OS5.do (mismas reglas y parámetros). Las cifras oficiales son las del "
           "informe; en la dimensión tecnológica pueden diferir en décimas porque el catálogo IPC→WIPO se "
           "aplica a nivel de subclase.")
