# -*- coding: utf-8 -*-
"""中文实验曲线绘图模板（Agg + SimHei）。

用法：
    from plot_fig import setup, new_fig, style_axes, save, COLORS
    setup(font_size=13)                     # 缩到 7cm 宽时把字号调大
    fig, ax = new_fig((4.9, 3.7))
    ...
    save(fig, "fig1.png")

直接运行本脚本会在同目录生成 3 张自检示例图（_selfcheck_*.png），
用于确认中文字体与负号显示正常。
"""
import os
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import MultipleLocator
import matplotlib.font_manager as fm

COLORS = {"blue": "#1f4e79", "red": "#c00000", "gray": "#7f7f7f"}
BLUE, RED, GRAY = COLORS["blue"], COLORS["red"], COLORS["gray"]


def setup(font_size=12):
    """配置中文字体；缺 SimHei 时按候选回退并给出警告。"""
    names = {f.name for f in fm.fontManager.ttflist}
    if "SimHei" in names:
        chosen = ["SimHei"]
    else:
        # Windows / macOS / Linux 常见中文字体，按平台顺序回退
        candidates = (
            "Microsoft YaHei", "SimSun", "DengXian", "KaiTi",          # Windows
            "PingFang SC", "Heiti SC", "STHeiti", "Arial Unicode MS",   # macOS
            "Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Zen Hei",
            "Noto Sans CJK JP",                                        # Linux
        )
        for cand in candidates:
            if cand in names:
                chosen = [cand]
                print("[warn] 未找到 SimHei，改用 " + cand)
                break
        else:
            chosen = ["SimHei"]
            print("[warn] 未找到中文字体，中文可能显示为方块；"
                  "请安装 SimHei（Windows）/ PingFang SC（macOS）/ "
                  "Noto Sans CJK SC（Linux），或把字体文件放入 matplotlib 字体目录后"
                  "删除缓存 ~/.matplotlib/fontList*.json 重试")
    plt.rcParams.update({
        "font.sans-serif": chosen,
        "axes.unicode_minus": False,
        "font.size": font_size,
        "axes.linewidth": 1.0,
        "xtick.direction": "in", "ytick.direction": "in",
        "xtick.top": True, "ytick.right": True,
        "xtick.major.size": 5, "ytick.major.size": 5,
        "savefig.dpi": 300, "figure.dpi": 150,
        "axes.labelsize": font_size, "axes.titlesize": font_size,
    })


def new_fig(figsize=(6.2, 4.6)):
    return plt.subplots(figsize=figsize)


def style_axes(ax, xlabel, ylabel, xlim, ylim, xstep=None, ystep=None):
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    ax.set_xlim(*xlim)
    ax.set_ylim(*ylim)
    if xstep:
        ax.xaxis.set_major_locator(MultipleLocator(xstep))
    if ystep:
        ax.yaxis.set_major_locator(MultipleLocator(ystep))
    ax.grid(ls=":", color="#dcdcdc", lw=0.7)
    ax.set_axisbelow(True)
    return ax


def note(ax, x, y, text, *, fc="#f4f7fb", ec="#b8cbdf", fontsize=10, **kw):
    """带底色的说明框；放在曲线空白区，避免遮挡数据点。"""
    return ax.text(x, y, text, fontsize=fontsize, va="top", ha="left",
                   bbox=dict(boxstyle="round,pad=0.4", fc=fc, ec=ec, lw=0.9), **kw)


def save(fig, path, pad=0.4):
    fig.tight_layout(pad=pad)
    fig.savefig(path)
    plt.close(fig)
    return path


def example_ui(path, compact=False):
    """U–I 拟合直线 + 作图法取点标注（大学物理伏安特性）。"""
    U = np.array([4.536, 4.008, 3.529, 3.057, 2.531, 2.070, 1.582, 1.092])
    I = np.array([8.907, 7.871, 6.951, 6.004, 4.972, 4.067, 3.107, 2.142])
    k, b = np.polyfit(I, U, 1)
    figsize = (4.9, 3.7) if compact else (6.4, 4.7)
    fig, ax = new_fig(figsize)
    xx = np.array([0, 9.3])
    ax.plot(xx, k * xx + b, "-", color=RED, lw=1.5, zorder=4, label="拟合直线")
    ax.plot(I, U, "o", ms=6, mfc="white", mec=BLUE, mew=1.4, zorder=5, label="实验点")
    ia, ib = 2.0, 8.5
    ua, ub = k * ia + b, k * ib + b
    for i, u in ((ia, ua), (ib, ub)):
        ax.plot([i, i], [0, u], ls=(0, (4, 3)), color=GRAY, lw=0.9)
        ax.plot([0, i], [u, u], ls=(0, (4, 3)), color=GRAY, lw=0.9)
    ax.plot([ia, ib], [ua, ub], "s", ms=4.5, color=RED, zorder=6)
    ax.annotate("", xy=(ia, 0.35), xytext=(ib, 0.35),
                arrowprops=dict(arrowstyle="<->", color="#1a1a1a", lw=1.0))
    ax.text((ia + ib) / 2, 0.48, "ΔI = 6.50 mA", ha="center", va="bottom", fontsize=11)
    ax.annotate("", xy=(0.4, ua), xytext=(0.4, ub),
                arrowprops=dict(arrowstyle="<->", color="#1a1a1a", lw=1.0))
    ax.text(0.62, (ua + ub) / 2, "ΔU = 3.31 V", ha="left", va="center",
            fontsize=11, rotation=90)
    note(ax, 1.05, 4.95,
         "k = ΔU/ΔI = 0.509 V/mA\n$R$ + $R_A$ = 509 Ω，$R_A$ = 9 Ω", fontsize=10.5)
    style_axes(ax, "I / mA", "U / V", (0, 10), (0, 5.2), 1, 1)
    if not compact:
        ax.legend(loc="lower right", frameon=False, fontsize=10)
    return save(fig, path)


def example_ir(path, compact=False):
    """I–R 双曲线 + 理论曲线对照。"""
    R = np.array([500, 600, 700, 800, 900, 1000, 1100, 1200], float)
    I = np.array([6.037, 5.031, 4.317, 3.778, 3.353, 3.019, 2.742, 2.513])
    figsize = (4.9, 3.7) if compact else (6.4, 4.7)
    fig, ax = new_fig(figsize)
    rr = np.linspace(440, 1330, 400)
    ax.plot(rr, 3.000 / rr * 1000, "-", color=GRAY, lw=1.3, label="理论 I = U/R")
    ax.plot(R, I, "o", ms=6, mfc="white", mec=RED, mew=1.4, zorder=5, label="实验点")
    note(ax, 470, 1.15, "实测点高于理论约 +0.6%\n（电压表分流 + 电流表偏大）",
         fc="#fdf4f4", ec="#e6bcbc", fontsize=9.5)
    style_axes(ax, "R / Ω", "I / mA", (400, 1350), (0, 7), 150, 1)
    ax.legend(loc="upper right", frameon=False, fontsize=10)
    return save(fig, path)


def example_bars(path):
    """误差对比柱状图；正文已用数字说清时可删掉此图以省版面。"""
    fig, ax = new_fig((6.2, 4.2))
    x = np.arange(2)
    w = 0.34
    b1 = ax.bar(x - w / 2, [0.97, 4.75], w, color=BLUE, label="电流表内接")
    b2 = ax.bar(x + w / 2, [4.31, 0.52], w, color=RED, label="电流表外接")
    for bars in (b1, b2):
        for r in bars:
            ax.text(r.get_x() + r.get_width() / 2, r.get_height() + 0.12,
                    "%.2f%%" % r.get_height(), ha="center", fontsize=10.5)
    ax.set_xticks(x)
    ax.set_xticklabels(["$R$ = 50 000 Ω（大电阻）", "$R$ = 200 Ω（小电阻）"])
    ax.set_ylabel("相对误差  $E_r$ / %")
    ax.set_ylim(0, 5.8)
    ax.yaxis.set_major_locator(MultipleLocator(1))
    ax.grid(axis="y", ls=":", color="#e0e0e0", lw=0.8)
    ax.set_axisbelow(True)
    ax.legend(frameon=False, fontsize=10, loc="upper center")
    return save(fig, path)


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    setup(font_size=13)
    print("selfcheck ->", example_ui(os.path.join(here, "_selfcheck_ui.png"), compact=True))
    print("selfcheck ->", example_ir(os.path.join(here, "_selfcheck_ir.png"), compact=True))
    print("selfcheck ->", example_bars(os.path.join(here, "_selfcheck_bars.png")))
