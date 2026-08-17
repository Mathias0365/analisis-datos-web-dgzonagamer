# -*- coding: utf-8 -*-
"""Genera la tarjeta de evidencia de PageSpeed Insights (Core Web Vitals)."""
import sys
import io
import json
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

ROOT = Path(r"C:\Users\Usuario\Desktop\CURSOS\CURSO MARTES\PROYECTO_DGZONAGAMER")
data = json.load(open(ROOT / "03_Reportes_GA4" / "_psi_raw.json", encoding="utf-8"))
lr = data["lighthouseResult"]
audits = lr["audits"]

perf = round(lr["categories"]["performance"]["score"] * 100)
lcp = audits["largest-contentful-paint"]["displayValue"]
fcp = audits["first-contentful-paint"]["displayValue"]
tbt = audits["total-blocking-time"]["displayValue"]
cls = audits["cumulative-layout-shift"]["displayValue"]
speed = audits["speed-index"]["displayValue"]
tt = lr.get("fetchTime", "")[:10]

OUT = ROOT / "03_Reportes_GA4" / "graficos" / "pagespeed_evidencia.png"

fig = plt.figure(figsize=(8.2, 4.6))
fig.patch.set_facecolor("#f2f5fa")
ax = fig.add_axes([0, 0, 1, 1])
ax.axis("off")

ax.add_patch(FancyBboxPatch((0.02, 0.60), 0.96, 0.38, boxstyle="round,pad=0.01",
                            linewidth=0, facecolor="#1f4e79"))
ax.text(0.05, 0.86, "PageSpeed Insights — stardomine.alwaysdata.net", color="white",
        fontsize=15, weight="bold", transform=ax.transAxes)
ax.text(0.05, 0.77, f"Análisis móvil · fecha de medición: {tt}", color="#c9d4e4",
        fontsize=10, transform=ax.transAxes)

score_color = "#2e7d32" if perf >= 90 else ("#f9a825" if perf >= 50 else "#c62828")
ax.text(0.05, 0.63, "Rendimiento", color="white", fontsize=11, transform=ax.transAxes)
ax.text(0.50, 0.66, f"{perf}", color=score_color, fontsize=34, weight="bold",
        ha="center", transform=ax.transAxes)
ax.text(0.50, 0.60, "/100", color="#595959", fontsize=11, ha="center", transform=ax.transAxes)

metas = [
    ("LCP", "Carga del contenido", lcp),
    ("FCP", "Primera pintura", fcp),
    ("TBT", "Bloqueo total", tbt),
    ("CLS", "Estabilidad visual", cls),
    ("SI", "Índice de velocidad", speed),
]
x = 0.05
for name, desc, val in metas:
    ax.add_patch(FancyBboxPatch((x, 0.03), 0.175, 0.52, boxstyle="round,pad=0.01",
                                linewidth=1, edgecolor="#c9d4e4", facecolor="white"))
    ax.text(x + 0.0875, 0.43, name, ha="center", fontsize=11, weight="bold",
            color="#1f4e79", transform=ax.transAxes)
    ax.text(x + 0.0875, 0.16, val, ha="center", fontsize=15, weight="bold",
            color="#333333", transform=ax.transAxes)
    ax.text(x + 0.0875, 0.07, desc, ha="center", fontsize=8, color="#595959",
            transform=ax.transAxes)
    x += 0.185

fig.savefig(OUT, bbox_inches="tight")
plt.close(fig)
print("OK:", OUT)
print(f"Performance {perf} | LCP {lcp} | FCP {fcp} | TBT {tbt} | CLS {cls} | SI {speed}")
