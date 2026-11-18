"""Генерация графиков и иллюстративных схем по ГОСТ в assets/generated/."""

import os
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches

from generators.paths import GENERATED_FIGS_DIR

OUT_DIR = str(GENERATED_FIGS_DIR)


def make_chart1():
    """Generate Рисунок 1 (график динамики разработки) в черно-белом стиле ГОСТ."""
    os.makedirs(OUT_DIR, exist_ok=True)
    weeks = list(range(33))
    est = [625] * 8 + [625 + (661.111 - 625) * (i - 7) / 13 for i in range(8, 21)] + [
        670.46, 679.81, 689.17, 698.52, 707.87, 720, 720, 720, 720, 720, 720, 720
    ]
    impl = [
        0, 21, 40, 60, 80, 100, 120, 140, 160, 180, 200, 220, 240, 260, 320,
        337.14, 354.29, 371.43, 388.57, 405.71, 422.86, 440.0, 445, 465,
        530, 560, 640, 665, 685, 720, 720, 720, 720,
    ]
    rev = [
        0, 30, 50, 70, 73, 110, 125, 130, 140, 200, 235, 280, 300, 317, 334,
        351, 368, 385, 402, 419, 425, 490, 510, 620, 640, 660, 680, 700, 720, 720,
        720, 720, 720,
    ]
    test = [
        0, 15, 20, 50, 60, 70, 80, 90, 100, 110, 120, 200, 220, 270, 300,
        316.67, 333.33, 350.0, 366.67, 383.33, 400.0, 450, 500, 600, 620, 650,
        670, 680, 700, 720, 720, 720, 720,
    ]

    plt.rcParams["font.family"] = "Times New Roman"
    plt.rcParams["font.size"] = 11
    fig, ax = plt.subplots(figsize=(6.4, 3.6), dpi=300)

    series = [(est, "o"), (impl, "s"), (rev, "D"), (test, "^")]
    for vals, marker in series:
        ax.plot(
            weeks, vals, color="black", linewidth=0.9,
            marker=marker, markersize=4.5, markerfacecolor="white",
            markeredgecolor="black", markeredgewidth=0.9,
        )

    ax.set_xlim(0, 33)
    ax.set_ylim(0, 800)
    ax.set_xticks(range(0, 34, 2))
    ax.set_yticks(range(0, 801, 100))
    ax.grid(True, linestyle="-", linewidth=0.5, color="#888888")
    ax.set_axisbelow(True)
    ax.set_xlabel("Фаза реализации, неделя", fontsize=11, labelpad=6)
    ax.set_ylabel("Размер системы, модуль", fontsize=11, labelpad=6)
    for spine in ["top", "right"]:
        ax.spines[spine].set_linewidth(0.8)
    for spine in ["bottom", "left"]:
        ax.spines[spine].set_linewidth(1.1)

    plt.tight_layout()
    out = os.path.join(OUT_DIR, "fig_chart1.png")
    fig.savefig(out, dpi=300, facecolor="white")
    plt.close(fig)
    print("Saved", out)


def make_table_anatomy():
    """Generate Рисунок 5 ('Элементы таблицы') в стиле ГОСТ 2.105."""
    os.makedirs(OUT_DIR, exist_ok=True)
    plt.rcParams["font.family"] = "Times New Roman"
    fig, ax = plt.subplots(figsize=(6.7, 4.3), dpi=300)
    ax.set_xlim(0, 114)
    ax.set_ylim(0, 74)
    ax.axis("off")

    ax.text(6, 67, "Т а б л и ц а   ______  —  ___________________________________", fontsize=10, ha="left", va="bottom")
    ax.annotate("номер", xy=(20, 66.5), xytext=(20, 61.5), ha="center", fontsize=8.5,
                arrowprops=dict(arrowstyle="->", lw=0.7, color="#333333"))
    ax.annotate("наименование таблицы", xy=(49, 66.5), xytext=(49, 61.5), ha="center", fontsize=8.5,
                arrowprops=dict(arrowstyle="->", lw=0.7, color="#333333"))
    ax.text(46, 56.5, "__________________________________________________", fontsize=9, ha="center")
    ax.text(46, 53.3, "продолжение наименования таблицы", fontsize=8.5, ha="center", style="italic")

    tx, ty, tw, th = 6, 15, 84, 34
    ax.add_patch(patches.Rectangle((tx, ty), tw, th, fill=False, edgecolor="black", lw=1.3))
    head_y = ty + th - 12
    ax.plot([tx, tx + tw], [head_y, head_y], color="black", lw=1.1)

    col1 = tx + 24
    col2 = col1 + 15
    col3 = col2 + 15
    col4 = col3 + 15
    ax.plot([col1, col1], [ty, ty + th], color="black", lw=1.1)
    ax.plot([col1, tx + tw], [ty + th - 6, ty + th - 6], color="black", lw=0.9)
    for cx in [col2, col3, col4]:
        ax.plot([cx, cx], [ty, ty + th - 6], color="black", lw=0.9)
    for ry in [ty + 14.5, ty + 7.5]:
        ax.plot([tx, tx + tw], [ry, ry], color="black", lw=0.8)

    ax.text(tx + 12, head_y + 6, "Заголовок\nбоковика", ha="center", va="center", fontsize=8.5, fontweight="bold")
    ax.text((col1 + col3) / 2, ty + th - 3, "Заголовок граф", ha="center", va="center", fontsize=8.5, fontweight="bold")
    ax.text((col3 + tx + tw) / 2, ty + th - 3, "Заголовок граф", ha="center", va="center", fontsize=8.5, fontweight="bold")
    for x0, x1 in [(col1, col2), (col2, col3), (col3, col4), (col4, tx + tw)]:
        ax.text((x0 + x1) / 2, head_y + 3, "Подза-\nголовок", ha="center", va="center", fontsize=7.5)

    ax.text(tx + 12, ty + 18.2, "Боковик\n(графа\nнаименований)", ha="center", va="center", fontsize=8)
    ax.text(tx + 12, ty + 11, "Строка 1", ha="center", va="center", fontsize=8)
    ax.text(tx + 12, ty + 3.8, "Строка 2", ha="center", va="center", fontsize=8)

    wb = dict(facecolor="white", edgecolor="none", pad=2.0)
    ax.text((col1 + tx + tw) / 2, ty + 11, "Горизонтальные ряды (строки) данных",
            ha="center", va="center", fontsize=8.5, color="#222222", bbox=wb)
    ax.text((col1 + tx + tw) / 2, ty + 3.8, "Графы (колонки)",
            ha="center", va="center", fontsize=8.5, color="#222222", bbox=wb)

    bx = tx + tw + 1.8
    ax.plot([bx, bx + 1.8, bx + 1.8, bx], [head_y + 0.4, head_y + 0.4, ty + th - 0.2, ty + th - 0.2], color="black", lw=0.9)
    ax.plot([bx + 1.8, bx + 3.5], [(head_y + ty + th) / 2, (head_y + ty + th) / 2], color="black", lw=0.9)
    ax.text(bx + 4.3, (head_y + ty + th) / 2, "Головка\nтаблицы", ha="left", va="center", fontsize=8.5)

    ax.plot([bx, bx + 1.8, bx + 1.8, bx], [ty + 0.2, ty + 0.2, head_y - 0.4, head_y - 0.4], color="black", lw=0.9)
    ax.plot([bx + 1.8, bx + 3.5], [(ty + head_y) / 2, (ty + head_y) / 2], color="black", lw=0.9)
    ax.text(bx + 4.3, (ty + head_y) / 2, "Основная\nчасть", ha="left", va="center", fontsize=8.5)

    ax.annotate("Боковик", xy=(tx + 12, ty - 0.5), xytext=(tx + 12, 7.5),
                ha="center", va="top", fontsize=8.5,
                arrowprops=dict(arrowstyle="->", lw=0.8, color="black"))
    ax.annotate("Прографка (графы)", xy=((col1 + tx + tw) / 2, ty - 0.5), xytext=((col1 + tx + tw) / 2, 7.5),
                ha="center", va="top", fontsize=8.5,
                arrowprops=dict(arrowstyle="->", lw=0.8, color="black"))

    plt.tight_layout()
    out = os.path.join(OUT_DIR, "fig_table_anatomy.png")
    fig.savefig(out, dpi=300, facecolor="white")
    plt.close(fig)
    print("Saved", out)


def generate_all_charts():
    make_chart1()
    make_table_anatomy()


if __name__ == "__main__":
    generate_all_charts()
