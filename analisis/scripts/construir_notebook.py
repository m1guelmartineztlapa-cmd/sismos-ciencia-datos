# -*- coding: utf-8 -*-
"""Construye analisis/Analisis_Final_Sismos.ipynb.

1) Copia literal de las 29 celdas de insumos/Limpieza_Sismos.ipynb (limpieza aprobada).
   Único cambio: la ruta del CSV, porque el notebook vive en analisis/ y el CSV en insumos/.
2) Añade las celdas de análisis de los 4 objetivos, figuras, tablas y cifras clave.
Ejecutar desde la carpeta del proyecto:  python analisis/scripts/construir_notebook.py
"""
import json, copy, pathlib

RAIZ = pathlib.Path(__file__).resolve().parents[2]
orig = json.loads((RAIZ / "insumos" / "Limpieza_Sismos.ipynb").read_text(encoding="utf-8"))

celdas = []
for c in orig["cells"]:
    c = copy.deepcopy(c)
    if c["cell_type"] == "code":
        c["outputs"] = []
        c["execution_count"] = None
        src = "".join(c["source"])
        if 'RUTA = "Earthquake.csv"' in src:
            src = src.replace('RUTA = "Earthquake.csv"   # cambien la ruta si lo guardaron en otra carpeta',
                              'RUTA = "../insumos/Earthquake.csv"   # única línea cambiada: el CSV está en insumos/')
            c["source"] = src.splitlines(keepends=True)
    celdas.append(c)


def md(t):
    return {"cell_type": "markdown", "metadata": {}, "source": t.strip("\n").splitlines(keepends=True)}


def code(t):
    return {"cell_type": "code", "metadata": {}, "execution_count": None, "outputs": [],
            "source": t.strip("\n").splitlines(keepends=True)}


nuevas = []
nuevas.append(md("""
---
# Parte 2. Análisis final (Proyecto Final, Equipo 5)

Todo lo anterior es la limpieza aprobada, copiada sin cambios (salvo la ruta del CSV). A partir de aquí se responden los cuatro objetivos específicos con la base limpia `df` (3,482 sismos).

**Niveles geográficos usados en el análisis** (igual que en el avance): *Resto del mundo* (todo lo que no es México), *México (total)* (incluye Oaxaca) y *Oaxaca*. Para la comparación entre niveles se usan además los grupos excluyentes *Resto del mundo*, *México (otros estados)* y *Oaxaca*.

Nivel de significancia: α = 0.05.
"""))

nuevas.append(code(r'''
import json, pathlib
import matplotlib as mpl
from scipy.stats import kruskal
import scikit_posthocs as sp

FIG = pathlib.Path("../entregables/figuras"); FIG.mkdir(parents=True, exist_ok=True)
TAB = pathlib.Path("tablas"); TAB.mkdir(parents=True, exist_ok=True)
ALFA = 0.05
CM = 1 / 2.54
ANCHO = 13 * CM                      # 13 cm de base, como pide la plantilla

mpl.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 8, "axes.titlesize": 8.5, "axes.labelsize": 8,
    "xtick.labelsize": 7, "ytick.labelsize": 7, "legend.fontsize": 7,
    "axes.spines.top": False, "axes.spines.right": False,
    "axes.edgecolor": "#52514e", "axes.labelcolor": "#0b0b0b", "xtick.color": "#52514e", "ytick.color": "#52514e",
    "axes.grid": True, "grid.color": "#e4e3df", "grid.linewidth": 0.5, "axes.axisbelow": True,
    "svg.fonttype": "none",          # texto editable dentro del SVG
    "figure.facecolor": "white", "savefig.facecolor": "white",
})
COLOR = {"Resto del mundo": "#2a78d6", "México (total)": "#eb6834", "México": "#eb6834",
         "México (otros estados)": "#eb6834", "Oaxaca": "#1baf7a"}
TINTA2 = "#52514e"

def guardar(fig, nombre):
    fig.savefig(FIG / f"{nombre}.png", dpi=300, bbox_inches="tight", pad_inches=0.03)
    fig.savefig(FIG / f"{nombre}.svg", bbox_inches="tight", pad_inches=0.03)
    plt.show()

NIVELES = {"Resto del mundo": df["mexico"] == "Resto del mundo",
           "México (total)": df["mexico"] == "México",
           "Oaxaca": df["nivel"] == "Oaxaca"}
CATS = ["< 6.0", "6.0 a 6.9", "7.0 a 7.9", "≥ 8.0"]
cifras = {"registros": int(len(df)), "con_muertes": int(df["muertes_reportadas"].sum()),
          "por_nivel": {k: int(m.sum()) for k, m in NIVELES.items()},
          "mexico_otros": int((df["nivel"] == "México (otros estados)").sum())}
print(cifras)
assert cifras["registros"] == 3482 and cifras["con_muertes"] == 1348, "No cuadra con el avance"
'''))

nuevas.append(md("""
## Objetivo 1. Descripción de magnitud, profundidad, intensidad y muertes por nivel
Estadísticos: n (datos no vacíos), media, mediana, desviación estándar, Q1, Q3, mínimo y máximo. Las muertes se describen solo con los sismos que las reportan.
"""))

nuevas.append(code(r'''
VARS = {"magnitud": "Magnitud", "profundidad_km": "Profundidad (km)", "intensidad": "Intensidad (MMI)", "muertes": "Muertes"}
filas = []
for nivel, m in NIVELES.items():
    g = df[m]
    for v, etiqueta in VARS.items():
        x = g[v].dropna()
        filas.append({"nivel": nivel, "variable": etiqueta, "n": len(x), "media": x.mean(), "mediana": x.median(),
                      "de": x.std(), "q1": x.quantile(.25), "q3": x.quantile(.75), "min": x.min(), "max": x.max()})
descriptivos = pd.DataFrame(filas)
descriptivos.to_csv(TAB / "t_descriptivos.csv", index=False)
descriptivos.round(2)
'''))

nuevas.append(code(r'''
# Frecuencia por categoría de magnitud (todos los sismos) y porcentaje de sismos con muertes reportadas
frec = (pd.concat({n: df[m]["cat_magnitud"].value_counts().reindex(CATS) for n, m in NIVELES.items()}, axis=1).fillna(0).astype(int))
frec.to_csv(TAB / "t_frecuencia_categorias.csv")
pct_reportan = {n: round(df[m]["muertes_reportadas"].mean() * 100, 1) for n, m in NIVELES.items()}
cifras["pct_con_muertes"] = pct_reportan
# Faltantes por variable dentro de la base limpia
falt = (df[["profundidad_km", "magnitud", "intensidad", "muertes"]].isna().mean() * 100).round(1)
cifras["faltantes_pct"] = falt.to_dict()
print(frec); print(pct_reportan); print(falt)
'''))

nuevas.append(code(r'''
# Figura: mapa de epicentros (lat/long)
fig, ax = plt.subplots(figsize=(ANCHO, ANCHO * 0.44))
orden = [("Resto del mundo", df["nivel"] == "Resto del mundo", 4),
         ("México (otros estados)", df["nivel"] == "México (otros estados)", 9),
         ("Oaxaca", df["nivel"] == "Oaxaca", 9)]
for nombre, m, s in orden:
    ax.scatter(df.loc[m, "longitud"], df.loc[m, "latitud"], s=s, color=COLOR[nombre], alpha=.55 if s == 4 else .9,
               edgecolor="white", linewidth=.3, label=f"{nombre} (n = {int(m.sum()):,})")
ax.set_xlim(-180, 180); ax.set_ylim(-60, 80)
ax.set_xlabel("Longitud (grados)"); ax.set_ylabel("Latitud (grados)")
ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.2), ncol=3, frameon=False, markerscale=1.6, fontsize=6.5)
guardar(fig, "fig03_mapa_epicentros")
'''))

nuevas.append(code(r'''
# Figura: distribución de magnitud, profundidad y muertes (log) por nivel, en porcentaje dentro de cada nivel
fig, axs = plt.subplots(3, 1, figsize=(ANCHO, ANCHO * 0.68))
specs = [("magnitud", np.arange(1.5, 10.01, 0.5), "Magnitud", False),
         ("profundidad_km", np.arange(0, 701, 25), "Profundidad focal (km)", False),
         ("muertes", np.arange(0, 6.01, 0.5), "Muertes (log10)", True)]
for ax, (v, bins, et, log) in zip(axs, specs):
    for nivel, m in NIVELES.items():
        x = df.loc[m, v].dropna()
        if log: x = np.log10(x)
        w = np.ones(len(x)) / len(x) * 100
        ax.hist(x, bins=bins, weights=w, histtype="step", linewidth=1.6, color=COLOR[nivel], label=f"{nivel} (n = {len(x):,})")
    ax.set_xlabel(et); ax.set_ylabel("% del nivel")
    ax.legend(frameon=False, loc="upper left" if v == "magnitud" else "upper right")
axs[1].set_xlim(0, 300)
axs[2].set_xticks(range(0, 7)); axs[2].set_xticklabels(["1", "10", "100", "1 mil", "10 mil", "100 mil", "1 millón"])
fig.tight_layout(h_pad=0.6)
guardar(fig, "fig02_distribuciones")
'''))

nuevas.append(md("""
## Objetivo 2 y 3. Correlación de Spearman: magnitud–muertes y profundidad–muertes
Solo sismos con muertes reportadas (y, para profundidad, con profundidad registrada). Se añade un intervalo de confianza del 95 % para ρ por *bootstrap* (5,000 remuestreos, semilla fija) para dimensionar la incertidumbre, sobre todo en Oaxaca.
"""))

nuevas.append(code(r'''
rng = np.random.default_rng(2026)
def ic_bootstrap(x, y, B=5000):
    x, y = np.asarray(x), np.asarray(y); n = len(x); r = []
    for _ in range(B):
        i = rng.integers(0, n, n)
        if np.unique(x[i]).size > 1 and np.unique(y[i]).size > 1:
            r.append(spearmanr(x[i], y[i])[0])
    return np.percentile(r, [2.5, 97.5])

filas = []
for nivel, m in NIVELES.items():
    gm = df[m & df["muertes_reportadas"]]
    for var, et in [("magnitud", "Magnitud"), ("profundidad_km", "Profundidad")]:
        d = gm.dropna(subset=[var])
        rho, p = spearmanr(d[var], d["muertes"])
        lo, hi = ic_bootstrap(d[var], d["muertes"])
        filas.append({"nivel": nivel, "variable": et, "n": len(d), "rho": rho, "p": p, "ic95_inf": lo, "ic95_sup": hi,
                      "significativo": p < ALFA})
spearman = pd.DataFrame(filas)
spearman.to_csv(TAB / "t_spearman.csv", index=False)
spearman.round(4)
'''))

nuevas.append(code(r'''
def fmt_p(p):
    return "p < 0.001" if p < 0.001 else f"p = {p:.3f}"

for var, nombre, xl in [("magnitud", "fig04_dispersion_magnitud", "Magnitud"),
                        ("profundidad_km", "fig05_dispersion_profundidad", "Profundidad focal (km)")]:
    fig, axs = plt.subplots(1, 3, figsize=(ANCHO, ANCHO * 0.40), sharey=True)
    for ax, (nivel, m) in zip(axs, NIVELES.items()):
        d = df[m & df["muertes_reportadas"]].dropna(subset=[var])
        ax.scatter(d[var], d["muertes"], s=9 if nivel == "Resto del mundo" else 16, color=COLOR[nivel],
                   alpha=.45 if nivel == "Resto del mundo" else .85, edgecolor="white", linewidth=.3)
        ax.set_yscale("log"); ax.set_yticks([1, 10, 100, 1e3, 1e4, 1e5]); ax.set_yticklabels(["1", "10", "100", "1 mil", "10 mil", "100 mil"])
        fila = spearman[(spearman.nivel == nivel) & (spearman.variable == ("Magnitud" if var == "magnitud" else "Profundidad"))].iloc[0]
        ax.set_title(f"{nivel}\nρ = {fila.rho:.3f}; {fmt_p(fila.p)}\nn = {int(fila.n):,}", color="#0b0b0b", fontsize=7.5)
        ax.set_xlabel(xl)
        if var == "profundidad_km": ax.set_xscale("symlog", linthresh=10); ax.set_xlim(0, 750); ax.set_xticks([0, 10, 100, 600]); ax.set_xticklabels(["0", "10", "100", "600"])
    axs[0].set_ylabel("Muertes (escala log)")
    fig.tight_layout(w_pad=0.6)
    guardar(fig, nombre)
'''))

nuevas.append(md("""
## Objetivo 4. Muertes por categoría de magnitud y nivel; Kruskal-Wallis y Dunn
Regla de n suficiente (decisión del equipo): una categoría entra a la prueba si tiene al menos 5 sismos con muertes reportadas, y la prueba se aplica si quedan al menos 2 categorías. Si Kruskal-Wallis es significativa, se aplica la prueba post hoc de Dunn con corrección de Bonferroni. Tamaño del efecto: ε² = H / (n − 1).
"""))

nuevas.append(code(r'''
filas = []
for nivel, m in NIVELES.items():
    gm = df[m & df["muertes_reportadas"]]
    for cat in CATS:
        x = gm.loc[gm["cat_magnitud"] == cat, "muertes"]
        filas.append({"nivel": nivel, "categoria": cat, "n": len(x),
                      "mediana": x.median() if len(x) else np.nan,
                      "q1": x.quantile(.25) if len(x) else np.nan, "q3": x.quantile(.75) if len(x) else np.nan})
medianas = pd.DataFrame(filas)
medianas.to_csv(TAB / "t_medianas_categoria_nivel.csv", index=False)
medianas.pivot(index="categoria", columns="nivel", values=["n", "mediana"]).reindex(CATS)
'''))

nuevas.append(code(r'''
N_MIN = 5
kw_filas, dunn_tablas = [], {}
for nivel, m in NIVELES.items():
    gm = df[m & df["muertes_reportadas"]]
    cats_ok = [c for c in CATS if (gm["cat_magnitud"] == c).sum() >= N_MIN]
    if len(cats_ok) < 2:
        kw_filas.append({"nivel": nivel, "categorias": ", ".join(cats_ok) or "—", "n": int(gm["cat_magnitud"].isin(cats_ok).sum()),
                         "H": np.nan, "gl": np.nan, "p": np.nan, "epsilon2": np.nan, "nota": "n insuficiente: solo 1 categoría con n ≥ 5"})
        continue
    sub = gm[gm["cat_magnitud"].isin(cats_ok)]
    H, p = kruskal(*[sub.loc[sub["cat_magnitud"] == c, "muertes"] for c in cats_ok])
    n = len(sub)
    kw_filas.append({"nivel": nivel, "categorias": ", ".join(cats_ok), "n": n, "H": H, "gl": len(cats_ok) - 1, "p": p,
                     "epsilon2": H / (n - 1), "nota": "significativa" if p < ALFA else "no significativa"})
    if p < ALFA:
        sub = sub.assign(cat=sub["cat_magnitud"].astype(str))
        dunn = sp.posthoc_dunn(sub, val_col="muertes", group_col="cat", p_adjust="bonferroni").reindex(index=cats_ok, columns=cats_ok)
        dunn_tablas[nivel] = dunn
kw = pd.DataFrame(kw_filas)
kw.to_csv(TAB / "t_kruskal_wallis.csv", index=False)
filas = []
for nivel, d in dunn_tablas.items():
    for i, a in enumerate(d.index):
        for b in d.columns[i + 1:]:
            filas.append({"nivel": nivel, "comparacion": f"{a} vs {b}", "p_bonferroni": d.loc[a, b], "significativo": d.loc[a, b] < ALFA})
dunn_df = pd.DataFrame(filas)
dunn_df.to_csv(TAB / "t_dunn_bonferroni.csv", index=False)
display(kw.round(4)); dunn_df.round(4)
'''))

nuevas.append(code(r'''
# Comparación entre niveles geográficos (grupos excluyentes): todas las magnitudes y dentro de 7.0 a 7.9
GRUPOS = ["Resto del mundo", "México (otros estados)", "Oaxaca"]
cm = df[df["muertes_reportadas"]]
filas = []
for etiqueta, base in [("Todas las magnitudes", cm), ("Solo 7.0 a 7.9", cm[cm["cat_magnitud"] == "7.0 a 7.9"])]:
    grupos = [base.loc[base["nivel"] == g, "muertes"] for g in GRUPOS]
    H, p = kruskal(*grupos)
    n = sum(len(x) for x in grupos)
    filas.append({"comparacion": etiqueta, **{f"n_{g}": len(x) for g, x in zip(GRUPOS, grupos)},
                  **{f"mediana_{g}": x.median() for g, x in zip(GRUPOS, grupos)}, "H": H, "p": p, "epsilon2": H / (n - 1)})
kw_niveles = pd.DataFrame(filas)
kw_niveles.to_csv(TAB / "t_kruskal_niveles.csv", index=False)
kw_niveles.round(4).T
'''))

nuevas.append(code(r'''
# Figura: cajas de muertes por categoría de magnitud (Resto del mundo vs México total)
fig, ax = plt.subplots(figsize=(ANCHO, ANCHO * 0.47))
ancho = .34
for k, (nivel, desp) in enumerate([("Resto del mundo", -.2), ("México (total)", .2)]):
    gm = df[NIVELES[nivel] & df["muertes_reportadas"]]
    datos = [gm.loc[gm["cat_magnitud"] == c, "muertes"].values for c in CATS]
    pos = [i + desp for i, d in enumerate(datos) if len(d)]
    datos = [d for d in datos if len(d)]
    bp = ax.boxplot(datos, positions=pos, widths=ancho, patch_artist=True, showfliers=True,
                    medianprops=dict(color="#0b0b0b", linewidth=1.4),
                    flierprops=dict(marker="o", markersize=2.5, markerfacecolor=COLOR[nivel], markeredgecolor="none", alpha=.5),
                    whiskerprops=dict(color=TINTA2, linewidth=.8), capprops=dict(color=TINTA2, linewidth=.8))
    for b in bp["boxes"]:
        b.set(facecolor=COLOR[nivel], alpha=.55, edgecolor=COLOR[nivel])
    ax.plot([], [], "s", color=COLOR[nivel], alpha=.7, label=nivel)
ax.set_yscale("log"); ax.set_yticks([1, 10, 100, 1e3, 1e4, 1e5]); ax.set_yticklabels(["1", "10", "100", "1 mil", "10 mil", "100 mil"])
ax.set_xticks(range(4)); ax.set_xticklabels(CATS)
ax.set_xlabel("Categoría de magnitud"); ax.set_ylabel("Muertes (escala log)")
ax.legend(frameon=False, loc="upper left")
guardar(fig, "fig06_cajas_categoria")
'''))

nuevas.append(code(r'''
# Figura: barras de la mediana de muertes por categoría y nivel, con n en cada barra
fig, ax = plt.subplots(figsize=(ANCHO, ANCHO * 0.47))
w = .26
for k, nivel in enumerate(NIVELES):
    sub = medianas[medianas.nivel == nivel].set_index("categoria").reindex(CATS)
    xs = np.arange(4) + (k - 1) * w
    for x, (cat, r) in zip(xs, sub.iterrows()):
        if r["n"] > 0:
            ax.bar(x, r["mediana"], width=w - .03, color=COLOR[nivel], label=nivel if cat == next(c for c in CATS if sub.loc[c, "n"] > 0) else None)
            ax.text(x, r["mediana"] * 1.1, f"{r['mediana']:g}", ha="center", va="bottom", fontsize=6.5, color="#0b0b0b")
            ax.text(x, 1.12, f"n={int(r['n'])}", ha="center", va="bottom", fontsize=5.5, color="white", rotation=90, fontweight="bold")
        else:
            ax.text(x, 1.05, "sin\ndatos", ha="center", va="bottom", fontsize=5.5, color=TINTA2)
ax.set_yscale("log"); ax.set_ylim(1, 1000)
ax.set_xticks(range(4)); ax.set_xticklabels(CATS)
ax.set_xlabel("Categoría de magnitud"); ax.set_ylabel("Mediana de muertes (escala log)")
ax.set_yticks([1, 10, 100, 1000]); ax.set_yticklabels(["1", "10", "100", "1,000"])
ax.legend(frameon=False, loc="upper left")
guardar(fig, "fig07_medianas_categoria")
'''))

nuevas.append(md("""
## Casos de referencia sacados de la base: México 1985 y septiembre de 2017
La base no trae mes ni día; los eventos se identifican por año, magnitud y ubicación.
"""))

nuevas.append(code(r'''
casos = df[(df["mexico"] == "México") & (df["anio"].isin([1985, 2017]))][
    ["anio", "magnitud", "profundidad_km", "intensidad", "muertes", "nivel", "ubicacion"]].sort_values(["anio", "magnitud"])
casos.to_csv(TAB / "t_casos_1985_2017.csv", index=False)
top = (df[df["muertes_reportadas"]].sort_values("muertes", ascending=False)
       .groupby("mexico").head(5)[["mexico", "anio", "magnitud", "profundidad_km", "muertes", "ubicacion"]])
top.to_csv(TAB / "t_top5_mortales.csv", index=False)
display(casos); top
'''))

nuevas.append(md("""
## Evaluación: sensibilidad de las correlaciones magnitud–muertes
1. Si se dejara el registro del Chichón (1982), ¿cambia ρ en México?
2. Solo sismos desde 1960 (mejor registro instrumental y de víctimas).
3. Sin el sismo de 1985 en México (el valor más extremo).
"""))

nuevas.append(code(r'''
def rho_de(d):
    d = d[d["muertes"].notna()]
    r, p = spearmanr(d["magnitud"], d["muertes"]); return len(d), r, p

base_con_volcan = df_original.drop_duplicates().rename(columns=columnas)
base_con_volcan = base_con_volcan[(base_con_volcan["anio"] >= 1900)]
mx_volcan = base_con_volcan[base_con_volcan["pais"].str.strip() == "MEXICO"]
filas = []
for nivel, m in NIVELES.items():
    n, r, p = rho_de(df[m]); filas.append({"escenario": "Base final", "nivel": nivel, "n": n, "rho": r, "p": p})
n, r, p = rho_de(mx_volcan); filas.append({"escenario": "Con el registro del Chichón", "nivel": "México (total)", "n": n, "rho": r, "p": p})
for nivel, m in NIVELES.items():
    n, r, p = rho_de(df[m & (df["anio"] >= 1960)]); filas.append({"escenario": "Desde 1960", "nivel": nivel, "n": n, "rho": r, "p": p})
sin85 = df[NIVELES["México (total)"] & ~((df["anio"] == 1985) & (df["muertes"] == 9500))]
n, r, p = rho_de(sin85); filas.append({"escenario": "Sin México 1985", "nivel": "México (total)", "n": n, "rho": r, "p": p})
sens = pd.DataFrame(filas)
sens.to_csv(TAB / "t_sensibilidad.csv", index=False)
sens.round(4)
'''))

nuevas.append(md("""
## Figura del ciclo de la metodología IBM (Rollins, 2015), elaborada por el equipo
"""))

nuevas.append(code(r'''
etapas = ["1. Comprensión\ndel negocio", "2. Enfoque\nanalítico", "3. Requisitos\nde datos", "4. Recolección\nde datos",
          "5. Comprensión\nde datos", "6. Preparación\nde datos", "7. Modelado", "8. Evaluación", "9. Despliegue", "10. Retro-\nalimentación"]
fig, ax = plt.subplots(figsize=(ANCHO, ANCHO * 0.72)); ax.set_aspect("equal"); ax.axis("off"); ax.grid(False)
R = 1.05; ang = np.pi / 2 - np.arange(10) * 2 * np.pi / 10
pal = ["#2a78d6"] * 2 + ["#1baf7a"] * 4 + ["#eb6834"] * 2 + ["#6250d6"] * 2
for i, (a, t) in enumerate(zip(ang, etapas)):
    x, y = 1.2 * np.cos(a), 0.98 * np.sin(a)
    ax.add_patch(mpl.patches.FancyBboxPatch((x - .27, y - .1), .54, .2, boxstyle="round,pad=0.02,rounding_size=0.05",
                                            facecolor=pal[i], edgecolor="white", alpha=.92))
    ax.text(x, y, t, ha="center", va="center", fontsize=5.6, color="white", fontweight="bold")
    a2 = ang[(i + 1) % 10]
    ax.annotate("", xy=(1.0 * np.cos(a2 + .14), 0.76 * np.sin(a2 + .12)),
                xytext=(1.0 * np.cos(a - .14), 0.76 * np.sin(a - .12)),
                arrowprops=dict(arrowstyle="-|>", color=TINTA2, lw=.9, connectionstyle="arc3,rad=-0.25"))
# bucles de regreso característicos del modelo
ax.text(0, .12, "Metodología fundamental\nde ciencia de datos", ha="center", va="center", fontsize=8, fontweight="bold", color="#0b0b0b")
ax.text(0, -.2, "Ciclo iterativo: se regresa a etapas\nprevias cuando un resultado lo exige", ha="center", va="center", fontsize=6.3, color=TINTA2)
leyenda = [("Problema", "#2a78d6"), ("Datos", "#1baf7a"), ("Modelo y evaluación", "#eb6834"), ("Uso y mejora", "#6250d6")]
for k, (t, c) in enumerate(leyenda):
    x0 = [-1.42, -0.72, -0.08, 0.86][k]
    ax.add_patch(mpl.patches.Rectangle((x0, -1.36), .07, .07, color=c)); ax.text(x0 + .1, -1.325, t, fontsize=6.3, va="center")
ax.set_xlim(-1.5, 1.5); ax.set_ylim(-1.4, 1.15)
guardar(fig, "fig01_ciclo_ibm")
'''))

nuevas.append(md("""
## Cifras clave (para que documento y diapositivas usen exactamente los mismos números)
"""))

nuevas.append(code(r'''
def limpio(o):
    if isinstance(o, dict): return {str(k): limpio(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)): return [limpio(v) for v in o]
    if isinstance(o, (np.integer,)): return int(o)
    if isinstance(o, (np.floating, float)): return None if np.isnan(o) else float(o)
    if isinstance(o, (np.bool_,)): return bool(o)
    return o
cifras["spearman"] = spearman.to_dict("records")
cifras["medianas"] = medianas.to_dict("records")
cifras["kruskal"] = kw.to_dict("records")
cifras["dunn"] = dunn_df.to_dict("records")
cifras["kruskal_niveles"] = kw_niveles.to_dict("records")
cifras["sensibilidad"] = sens.to_dict("records")
cifras["casos"] = casos.to_dict("records")
cifras["top5"] = top.to_dict("records")
cifras["descriptivos"] = descriptivos.to_dict("records")
cifras["frecuencias"] = {c: frec[c].to_dict() for c in frec.columns}
pathlib.Path(TAB / "cifras_clave.json").write_text(json.dumps(limpio(cifras), ensure_ascii=False, indent=1), encoding="utf-8")
print("Cifras guardadas en", TAB / "cifras_clave.json")
print(sorted(p.name for p in FIG.iterdir()))
'''))

nb = copy.deepcopy(orig)
nb["cells"] = celdas + nuevas
nb["metadata"]["kernelspec"] = {"display_name": "Python 3", "language": "python", "name": "python3"}
nb["metadata"]["language_info"] = {"name": "python"}
salida = RAIZ / "analisis" / "Analisis_Final_Sismos.ipynb"
salida.write_text(json.dumps(nb, ensure_ascii=False, indent=1), encoding="utf-8")
print("Escrito:", salida, "celdas:", len(nb["cells"]))
