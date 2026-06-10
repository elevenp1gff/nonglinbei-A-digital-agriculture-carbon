"""
绘图工具函数 — SCI 学术风格
遵循电工杯论文格式规范：Times New Roman、封闭边框、向内刻度、四色系
"""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
import matplotlib.font_manager as fm
import numpy as np
import os
from pathlib import Path

from config import COLOR_PALETTE as CP, MPL_RC, FIG_DIR

plt.rcParams.update(MPL_RC)
plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'SimSun', 'Times New Roman', 'DejaVu Sans']
plt.rcParams['font.family'] = 'sans-serif'
plt.rcParams['axes.unicode_minus'] = False
plt.rcParams['axes.linewidth'] = 1.0
plt.rcParams['xtick.direction'] = 'in'
plt.rcParams['ytick.direction'] = 'in'

# 注册中文字体回退
for font_name in ['SimHei', 'SimSun', 'Microsoft YaHei', 'KaiTi']:
    try:
        font_path = fm.findfont(fm.FontProperties(family=font_name))
        if font_path:
            fm.fontManager.addfont(font_path)
    except Exception:
        pass

# 尝试注册中文字体（仅用于论文插图，规范要求尽量避免）
try:
    from matplotlib.font_manager import FontProperties
    _cn_font = FontProperties(fname=r'C:\Windows\Fonts\simhei.ttf', size=10)
    _has_cn_font = True
except Exception:
    _cn_font = None
    _has_cn_font = False


def set_sci_style(ax: plt.Axes):
    """顶刊风格：细边框、向内刻度、去除冗余spine、淡灰网格"""
    for spine in ['top', 'right']:
        ax.spines[spine].set_visible(False)
    for spine in ['bottom', 'left']:
        ax.spines[spine].set_visible(True)
        ax.spines[spine].set_linewidth(1.0)
        ax.spines[spine].set_color('#333333')
    ax.tick_params(direction="in", length=4, width=1.0, colors="#333333")
    ax.grid(True, linestyle='--', alpha=0.3, color='gray')


def save_figure(fig: plt.Figure, filename: str, dpi: int = 300):
    """输出 PNG + SVG + PDF 三格式"""
    base = Path(filename).stem
    for fmt, ext in [("png", ".png"), ("svg", ".svg"), ("pdf", ".pdf")]:
        out = FIG_DIR / f"{base}{ext}"
        fig.savefig(out, dpi=dpi, format=fmt, bbox_inches="tight", pad_inches=0.05,
                    facecolor="white", edgecolor="none")
    plt.close(fig)
    return FIG_DIR / f"{base}.png"


def get_color_cycle(n: int):
    """自动循环学术配色"""
    ordered = [
        CP["primary_blue"], CP["warm_orange"], CP["gain_green"],
        CP["light_blue"], CP["alert_red"], CP["secondary_blue"],
        CP["semi_disabled"], CP["self_care"],
    ]
    return [ordered[i % len(ordered)] for i in range(n)]


def line_plot_ts(x, y_list, labels, title, ylabel, filename,
                 xlabel="Year", figsize=(9, 5)):
    """顶刊时序折线图"""
    fig, ax = plt.subplots(figsize=figsize)
    set_sci_style(ax)
    colors = get_color_cycle(len(y_list))
    for y, lb, c in zip(y_list, labels, colors):
        ax.plot(x, y, color=c, linewidth=2.0, marker="o", markersize=5,
                markeredgecolor='white', markeredgewidth=1.0, label=lb)
    ax.set_xlabel(xlabel, fontsize=11)
    ax.set_ylabel(ylabel, fontsize=11)
    ax.set_title(title, fontsize=12, fontweight="bold", pad=10)
    ax.legend(frameon=True, edgecolor="#CCCCCC", fontsize=9, loc="best")
    ax.xaxis.set_major_locator(ticker.MaxNLocator(integer=True))
    return save_figure(fig, filename)


def bar_plot_comparison(categories, values1, values2, label1, label2,
                        title, ylabel, filename, figsize=(10, 5)):
    """双组对比柱状图"""
    fig, ax = plt.subplots(figsize=figsize)
    set_sci_style(ax)

    x = np.arange(len(categories))
    w = 0.35
    ax.bar(x - w/2, values1, w, color=CP["primary_blue"], alpha=0.85, label=label1)
    ax.bar(x + w/2, values2, w, color=CP["warm_orange"], alpha=0.85, label=label2)

    ax.set_xticks(x)
    ax.set_xticklabels(categories, rotation=45, ha="right", fontsize=7)
    ax.set_ylabel(ylabel, fontsize=10)
    ax.set_title(title, fontsize=11, fontweight="bold", pad=8)
    ax.legend(frameon=True, edgecolor="#CCCCCC", fontsize=8)

    return save_figure(fig, filename)


def heatmap(data, row_labels, col_labels, title, filename,
            cmap_name="Blues", figsize=(10, 8), annotate=True):
    """热力图 — 用于时空特征分析"""
    fig, ax = plt.subplots(figsize=figsize)

    cmap = plt.cm.get_cmap(cmap_name)
    im = ax.imshow(data, aspect="auto", cmap=cmap, origin="upper")

    ax.set_xticks(np.arange(len(col_labels)))
    ax.set_yticks(np.arange(len(row_labels)))
    ax.set_xticklabels(col_labels, fontsize=7, rotation=45, ha="right")
    ax.set_yticklabels(row_labels, fontsize=7)

    if annotate and data.shape[0] * data.shape[1] <= 300:
        for i in range(data.shape[0]):
            for j in range(data.shape[1]):
                ax.text(j, i, f"{data[i, j]:.2f}", ha="center", va="center",
                        fontsize=5, color="white" if data[i, j] > data.mean() else "#333333")

    ax.set_title(title, fontsize=11, fontweight="bold", pad=8)
    fig.colorbar(im, ax=ax, shrink=0.8, aspect=30)
    set_sci_style(ax)

    return save_figure(fig, filename)


def scatter_with_fit(x, y, xlabel, ylabel, title, filename, figsize=(6, 5)):
    """散点图 + 线性拟合线"""
    fig, ax = plt.subplots(figsize=figsize)
    set_sci_style(ax)

    ax.scatter(x, y, c=CP["primary_blue"], s=20, alpha=0.5, edgecolors="none")

    # 线性拟合
    mask = ~(np.isnan(x) | np.isnan(y))
    if mask.sum() > 2:
        coeffs = np.polyfit(x[mask], y[mask], 1)
        x_fit = np.linspace(x[mask].min(), x[mask].max(), 100)
        ax.plot(x_fit, np.polyval(coeffs, x_fit),
                color=CP["alert_red"], linewidth=1.5, linestyle="--",
                label=f"y = {coeffs[0]:.4f}x + {coeffs[1]:.2f}")
        ax.legend(frameon=True, edgecolor="#CCCCCC", fontsize=8)

    ax.set_xlabel(xlabel, fontsize=10)
    ax.set_ylabel(ylabel, fontsize=10)
    ax.set_title(title, fontsize=11, fontweight="bold", pad=8)

    return save_figure(fig, filename)


def multi_panel_figure(panel_funcs, filename, nrows=1, ncols=2, figsize=(12, 5)):
    """多子图面板 — 用于论文中的组合图"""
    fig, axes = plt.subplots(nrows, ncols, figsize=figsize)
    axes = np.atleast_1d(axes).flatten()

    for ax, func in zip(axes, panel_funcs):
        func(ax)
        set_sci_style(ax)

    # 隐藏多余的 axes
    for ax in axes[len(panel_funcs):]:
        ax.set_visible(False)

    return save_figure(fig, filename)
