# -*- coding: utf-8 -*-
"""Genera gráficos PNG con los datos reales consultados a GA4."""
import sys
import io
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

ROOT = Path(r"C:\Users\Usuario\Desktop\CURSOS\CURSO MARTES\PROYECTO_DGZONAGAMER")
XLSX = ROOT / "03_Reportes_GA4" / "reporte_ga4.xlsx"
OUT = ROOT / "03_Reportes_GA4" / "graficos"

plt.rcParams.update({
    "figure.dpi": 120,
    "font.size": 10,
    "axes.grid": True,
    "grid.alpha": 0.3,
    "axes.spines.top": False,
    "axes.spines.right": False,
})


def save(fig, name):
    OUT.mkdir(exist_ok=True)
    fig.savefig(OUT / name, bbox_inches="tight")
    plt.close(fig)
    print("OK:", name)


# 1. Evolución diaria: usuarios, sesiones, páginas vistas
df_date = pd.read_excel(XLSX, sheet_name="date").sort_values("date")
fig, ax = plt.subplots(figsize=(9, 4))
ax.plot(df_date["date"].astype(str), df_date["sessions"], marker="o", label="Sesiones", linewidth=2)
ax.plot(df_date["date"].astype(str), df_date["totalUsers"], marker="s", label="Usuarios", linewidth=2)
ax.set_title("Evolución del tráfico por día (GA4)")
ax.set_xlabel("Fecha (AAAA-MM-DD)")
ax.set_ylabel("Cantidad")
ax.legend()
plt.xticks(rotation=45, ha="right")
save(fig, "evolucion_diaria.png")

# 2. Canales de tráfico (adquisición)
df_chan = pd.read_excel(XLSX, sheet_name="sessionDefaultChannelGroup").sort_values("sessions", ascending=False)
fig, ax = plt.subplots(figsize=(7, 4))
colors = ["#1f4e79", "#2e75b6", "#9dc3e6"]
bars = ax.bar(df_chan["sessionDefaultChannelGroup"], df_chan["sessions"], color=colors[: len(df_chan)])
ax.bar_label(bars, padding=2)
ax.set_title("Sesiones por canal de tráfico (adquisición)")
ax.set_ylabel("Sesiones")
save(fig, "canales_trafico.png")

# 3. Dispositivos (comportamiento)
df_dev = pd.read_excel(XLSX, sheet_name="deviceCategory").sort_values("sessions", ascending=False)
fig, ax = plt.subplots(figsize=(6, 4))
bars = ax.bar(df_dev["deviceCategory"], df_dev["sessions"], color=["#1f4e79", "#2e75b6"])
ax.bar_label(bars, padding=2)
ax.set_title("Sesiones por dispositivo")
ax.set_ylabel("Sesiones")
save(fig, "dispositivos.png")

# 4. Países (audiencia)
df_pais = pd.read_excel(XLSX, sheet_name="country").sort_values("sessions", ascending=False)
fig, ax = plt.subplots(figsize=(7, 4))
ax.bar(df_pais["country"], df_pais["sessions"], color="#2e75b6")
ax.set_title("Sesiones por país")
ax.set_ylabel("Sesiones")
save(fig, "paises.png")

# 5. Páginas más vistas (comportamiento)
df_pag = pd.read_excel(XLSX, sheet_name="pagePath").sort_values("screenPageViews", ascending=False).head(8)
labels = [p[:28] + "…" if len(p) > 28 else p for p in df_pag["pagePath"]]
fig, ax = plt.subplots(figsize=(8, 5))
bars = ax.barh(labels[::-1], df_pag["screenPageViews"][::-1], color="#1f4e79")
ax.bar_label(bars, padding=2)
ax.set_title("Páginas más vistas (comportamiento)")
ax.set_xlabel("Vistas de página")
save(fig, "paginas_top.png")

# 5b. Evolución semanal (bitácora)
df_w = df_date.copy()
df_w["date"] = pd.to_datetime(df_w["date"].astype(str))
df_w["week"] = df_w["date"].dt.isocalendar().week.astype(str) + " (semana)"
agg = df_w.groupby("week").agg(
    usuarios=("totalUsers", "sum"), sesiones=("sessions", "sum")
).reset_index()
fig, ax = plt.subplots(figsize=(9, 4))
ax.bar(agg["week"], agg["sesiones"], color="#2e75b6", label="Sesiones")
ax.plot(agg["week"], agg["usuarios"], marker="o", color="#1f4e79", linewidth=2, label="Usuarios")
ax.set_title("Evaluación semanal de métricas (GA4)")
ax.set_xlabel("Semana del año")
ax.set_ylabel("Cantidad")
ax.legend()
plt.xticks(rotation=45, ha="right")
save(fig, "evolucion_semanal.png")

# 6. Dashboard de KPIs (resumen)
tot_users = int(df_date["totalUsers"].sum())
tot_new = int(df_date["newUsers"].sum())
tot_sess = int(df_date["sessions"].sum())
tot_pv = int(df_date["screenPageViews"].sum())
eng = df_date["engagementRate"].mean()
bounce = df_date["bounceRate"].mean()

fig = plt.figure(figsize=(9, 4.5))
fig.patch.set_facecolor("white")
ax = fig.add_axes([0, 0, 1, 1]); ax.axis("off")
ax.set_facecolor("#f2f5fa")
ax.add_patch(plt.Rectangle((0, 0.70), 1, 0.30, color="#1f4e79", transform=ax.transAxes))
ax.text(0.03, 0.83, "Dashboard DGZONAGAMER", color="white", fontsize=16, weight="bold", transform=ax.transAxes)
ax.text(0.03, 0.73, "Período: 05/05/2026 – 11/08/2026  ·  Property GA4: 536370367", color="white", fontsize=10, transform=ax.transAxes)

kpis = [
    ("Usuarios", tot_users),
    ("Usuarios nuevos", tot_new),
    ("Sesiones", tot_sess),
    ("Páginas vistas", tot_pv),
    ("Tasa de interacción", f"{eng:.1%}"),
    ("Tasa de rebote", f"{bounce:.1%}"),
]
x = 0.03
for titulo, valor in kpis:
    ax.add_patch(plt.Rectangle((x, 0.06), 0.145, 0.56, facecolor="white", edgecolor="#c9d4e4", transform=ax.transAxes))
    ax.text(x + 0.072, 0.47, str(valor), ha="center", fontsize=20, weight="bold", color="#1f4e79", transform=ax.transAxes)
    ax.text(x + 0.072, 0.12, titulo, ha="center", fontsize=10, color="#595959", transform=ax.transAxes)
    x += 0.156
save(fig, "dashboard_kpis.png")

print("Gráficos generados en:", OUT)
