# -*- coding: utf-8 -*-
"""Эскиз «Запорная скоба» — вид сверху (средний вид) на чистом белом фоне.

Геометрия по фото эскиза:
  заготовка 56x15 -> гибка по 40 мм, средняя полка 12 мм,
  два отверстия Ø3,1 мм, расстояние между центрами 28 мм.
"""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle, Circle

LW = 1.9          # толщина основной линии
LW_THIN = 1.0     # выносные/размерные линии
FS = 15           # кегль надписей
C = "black"

W, H = 40.0, 15.0        # вид сверху: 40 x 15 мм
SHELF = 12.0             # ширина средней полки
X1 = (W - SHELF) / 2     # левая линия гибки
X2 = X1 + SHELF          # правая линия гибки
HOLE_D = 3.1
BETWEEN = 28.0           # между центрами отверстий
CX = [(W - BETWEEN) / 2, (W + BETWEEN) / 2]
CY = H / 2

fig, ax = plt.subplots(figsize=(6.4, 4.6), dpi=300)
fig.patch.set_facecolor("white")
ax.set_facecolor("white")

# --- контур детали -----------------------------------------------------------
ax.add_patch(Rectangle((0, 0), W, H, fill=False, lw=LW, ec=C, joinstyle="miter"))

# --- линии гибки -------------------------------------------------------------
for x in (X1, X2):
    ax.plot([x, x], [0, H], lw=LW_THIN, color=C)

# --- отверстия ---------------------------------------------------------------
for cx in CX:
    ax.add_patch(Circle((cx, CY), HOLE_D / 2, fill=False, lw=LW, ec=C))
    ax.plot([cx - 2.2, cx + 2.2], [CY, CY], lw=0.7, color=C)   # осевые
    ax.plot([cx, cx], [CY - 2.2, CY + 2.2], lw=0.7, color=C)


def dim_h(x1, x2, y, text, ext_from):
    """Горизонтальный размер со стрелками."""
    ax.annotate("", xy=(x2, y), xytext=(x1, y),
                arrowprops=dict(arrowstyle="<|-|>", color=C, lw=LW_THIN,
                                mutation_scale=11, shrinkA=0, shrinkB=0))
    for x in (x1, x2):
        ax.plot([x, x], [ext_from, y + 1.0], lw=0.8, color=C)
    ax.text((x1 + x2) / 2, y + 0.9, text, ha="center", va="bottom",
            fontsize=FS, color=C)


# --- размеры 40 и 28 ---------------------------------------------------------
dim_h(CX[0], CX[1], H + 4.5, "28", H)
dim_h(0, W, H + 10.5, "40", H + 4.5 + 1.6)

# --- выноска Ø3,1 / 2 отв. ---------------------------------------------------
hx, hy = CX[1], CY
k = 1.55 / (2 ** 0.5)                 # точка на окружности под 45°
lx, ly = W + 8.0, 3.2                 # начало полки выноски
ax.plot([hx + k, lx], [hy - k, ly], lw=LW_THIN, color=C)
ax.plot([lx, lx + 11.5], [ly, ly], lw=LW_THIN, color=C)
ax.text(lx + 5.8, ly + 0.8, "Ø3,1", ha="center", va="bottom", fontsize=FS, color=C)
ax.text(lx + 5.8, ly - 0.9, "2 отв.", ha="center", va="top", fontsize=FS - 1, color=C)

ax.set_xlim(-5, W + 22)
ax.set_ylim(-9, H + 17)
ax.set_aspect("equal")
ax.axis("off")
fig.subplots_adjust(0, 0, 1, 1)

out = "skoba/tp_new/02_view_top.png"
fig.savefig(out, dpi=300, facecolor="white")
print("сохранено:", out)
