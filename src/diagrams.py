"""Шематски дијаграми за документацијата: MDP формулација и архитектура на системот."""
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch

FIG = Path(__file__).resolve().parents[1] / "results" / "figures"
FIG.mkdir(parents=True, exist_ok=True)
plt.rcParams["font.family"] = "DejaVu Sans"


def box(ax, x, y, w, h, text, color, fs=11, weight="normal"):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.08",
                                fc=color, ec="#264653", lw=1.5))
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=fs, weight=weight, wrap=True)


def arrow(ax, p, q, text="", rad=0.0, fs=10, offset=(0, 0)):
    ax.add_patch(FancyArrowPatch(p, q, arrowstyle="-|>", mutation_scale=18, lw=1.6, color="#264653",
                                 connectionstyle=f"arc3,rad={rad}"))
    if text:
        ax.text((p[0] + q[0]) / 2 + offset[0], (p[1] + q[1]) / 2 + offset[1], text, ha="center",
                va="center", fontsize=fs, style="italic",
                bbox=dict(fc="white", ec="none", pad=1))


def mdp_diagram():
    fig, ax = plt.subplots(figsize=(10, 5.2))
    ax.set(xlim=(0, 10), ylim=(0, 5.2))
    ax.axis("off")
    box(ax, 2.9, 3.7, 4.2, 1.2, "АГЕНТ\nDouble DQN: Q(s, a; θ)", "#a8dadc", 12, "bold")
    box(ax, 2.9, 0.3, 4.2, 1.3, "ОКОЛИНА\nпримероци почва\n+ вистински класи", "#f4e3b1", 11, "bold")
    arrow(ax, (7.1, 4.3), (8.6, 2.6), rad=-0.2)
    arrow(ax, (8.6, 2.0), (7.1, 0.95), rad=-0.2)
    ax.text(8.75, 2.3, "акција a_t\n= класа\n(ниво на ризик\n или извор)", ha="left", va="center", fontsize=10,
            style="italic")
    arrow(ax, (2.9, 0.95), (1.4, 2.0), rad=-0.2)
    arrow(ax, (1.4, 2.6), (2.9, 4.3), rad=-0.2)
    ax.text(1.25, 2.3, "награда r_t = ±w_c\nнова состојба s_t+1\n(следен примерок:\n8 log-концентрации)",
            ha="right", va="center", fontsize=10, style="italic")
    ax.text(5, 2.45, "точна класа → +w_c\nпогрешна класа → −w_c\nw_c ∝ 1 / (број примероци во класа c)",
            ha="center", va="center", fontsize=10, bbox=dict(fc="#f1faee", ec="#457b9d", boxstyle="round"))
    fig.tight_layout()
    fig.savefig(FIG / "00_mdp_diagram.png", dpi=200, bbox_inches="tight")
    plt.close(fig)


def pipeline_diagram():
    fig, ax = plt.subplots(figsize=(13, 3.6))
    ax.set(xlim=(0, 13), ylim=(0, 3.6))
    ax.axis("off")
    steps = [
        ("1. Податоци", "229 примероци\n8 тешки метали\n(mg/kg)", "#f4e3b1"),
        ("2. Обработка", "log10, DL/2\nиндекси PI, Igeo,\nEr, RI", "#f4e3b1"),
        ("3. Обрасци", "корелации, PCA,\nгрупирање,\nанализа на извори", "#e9c46a"),
        ("4. DRL агент", "MDP околина\nDouble DQN\nexperience replay", "#a8dadc"),
        ("5. Евалуација", "5-кратна CV\nспоредба со\nбазни модели", "#a8dadc"),
        ("6. XAI", "SHAP, пермутации,\nдрво-сурогат\n→ правила mg/kg", "#e76f51"),
    ]
    w, gap = 1.85, 0.27
    for i, (title, body, c) in enumerate(steps):
        x = 0.15 + i * (w + gap)
        box(ax, x, 0.4, w, 2.3, "", c)
        ax.text(x + w / 2, 2.35, title, ha="center", va="center", fontsize=11, weight="bold")
        ax.text(x + w / 2, 1.35, body, ha="center", va="center", fontsize=9.5)
        if i < len(steps) - 1:
            arrow(ax, (x + w + 0.02, 1.55), (x + w + gap - 0.02, 1.55))
    ax.text(6.5, 3.3, "Систем за детекција на загадување на почвата со DRL и објаснувачка ВИ",
            ha="center", fontsize=12, weight="bold")
    fig.tight_layout()
    fig.savefig(FIG / "00_pipeline.png", dpi=200, bbox_inches="tight")
    plt.close(fig)


if __name__ == "__main__":
    mdp_diagram()
    pipeline_diagram()
