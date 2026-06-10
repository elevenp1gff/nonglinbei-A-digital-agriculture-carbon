"""
gen_new_figures.py — 顶级SCI视觉改造版 (全英文, Times New Roman, 高信息密度)
=========================================================
"""
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from scipy.stats import gaussian_kde
from pathlib import Path
from mpl_toolkits.axes_grid1 import make_axes_locatable

plt.rcParams.update({
    'font.family': 'serif',
    'font.serif': ['Times New Roman'],
    'axes.linewidth': 1.0,
    'xtick.direction': 'in',
    'ytick.direction': 'in',
    'axes.unicode_minus': False,
    'figure.dpi': 200,
    'savefig.dpi': 300
})

FIG_DIR = Path(r'C:\Users\eleve\Desktop\OH-WorkSpace\农林杯\results\figures')
FIG_DIR.mkdir(parents=True, exist_ok=True)

df = pd.read_csv(Path(r'C:\Users\eleve\Desktop\OH-WorkSpace\农林杯\results\tables\full_panel.csv'))

PROV_EN = {
    '北京': 'Beijing', '天津': 'Tianjin', '河北': 'Hebei', '山西': 'Shanxi', '内蒙古': 'Inner Mongolia',
    '辽宁': 'Liaoning', '吉林': 'Jilin', '黑龙江': 'Heilongjiang', '上海': 'Shanghai', '江苏': 'Jiangsu',
    '浙江': 'Zhejiang', '安徽': 'Anhui', '福建': 'Fujian', '江西': 'Jiangxi', '山东': 'Shandong',
    '河南': 'Henan', '湖北': 'Hubei', '湖南': 'Hunan', '广东': 'Guangdong', '广西': 'Guangxi',
    '海南': 'Hainan', '重庆': 'Chongqing', '四川': 'Sichuan', '贵州': 'Guizhou', '云南': 'Yunnan',
    '西藏': 'Tibet', '陕西': 'Shaanxi', '甘肃': 'Gansu', '青海': 'Qinghai', '宁夏': 'Ningxia', '新疆': 'Xinjiang'
}

# ============================================================
# FIGURE A: 数字经济指数省份排名 (棒棒糖图 Lollipop Chart)
# ============================================================
df2021 = df[df['year']==2021].sort_values('digital_index', ascending=True)
fig, ax = plt.subplots(figsize=(8, 10))

colors = ['#1F4E79' if r in ['东部'] else '#6BAED6' if r in ['中部'] else '#D4845A' if r in ['东北'] else '#B8454B'
          for r in df2021['region']]
y_pos = range(len(df2021))
x_vals = df2021['digital_index'].values
prov_labels = [PROV_EN.get(p, p) for p in df2021['province'].values]

ax.hlines(y=y_pos, xmin=0, xmax=x_vals, color=colors, alpha=0.6, linewidth=1.5)
ax.scatter(x_vals, y_pos, color=colors, s=60, edgecolor='white', linewidth=1, zorder=3)

ax.set_yticks(y_pos)
ax.set_yticklabels(prov_labels, fontsize=10)
ax.set_xlabel('Digital Economy Index', fontsize=12, fontweight='bold')
ax.set_title('Provincial Digital Economy Index Ranking (2021)', fontsize=13, fontweight='bold', pad=15)

ax.spines['top'].set_visible(False)
ax.spines['right'].set_visible(False)
ax.xaxis.grid(True, linestyle='--', alpha=0.3)

plt.tight_layout()
plt.savefig(FIG_DIR/'fig_prov_digi_rank.png', dpi=300, bbox_inches='tight')
plt.close()
print('OK fig_prov_digi_rank.png')

# ============================================================
# FIGURE B: SBM效率省份排名 (棒棒糖图)
# ============================================================
df2021e = df[df['year']==2021].sort_values('sbm_efficiency', ascending=True)
fig, ax = plt.subplots(figsize=(8, 10))

colors_e = ['#3A7D5A' if v >= 0.6 else '#1F4E79' if v >= 0.4 else '#D4845A' if v >= 0.2 else '#B8454B'
            for v in df2021e['sbm_efficiency'].values]
y_pos_e = range(len(df2021e))
x_vals_e = df2021e['sbm_efficiency'].values
prov_labels_e = [PROV_EN.get(p, p) for p in df2021e['province'].values]

ax.hlines(y=y_pos_e, xmin=0, xmax=x_vals_e, color=colors_e, alpha=0.6, linewidth=1.5)
ax.scatter(x_vals_e, y_pos_e, color=colors_e, s=60, edgecolor='white', linewidth=1, zorder=3)

ax.set_yticks(y_pos_e)
ax.set_yticklabels(prov_labels_e, fontsize=10)
ax.set_xlabel('SBM Efficiency (Global VRS)', fontsize=12, fontweight='bold')
ax.set_title('Provincial Carbon Emission Efficiency Ranking (2021)', fontsize=13, fontweight='bold', pad=15)

ax.spines['top'].set_visible(False)
ax.spines['right'].set_visible(False)
ax.xaxis.grid(True, linestyle='--', alpha=0.3)

plt.tight_layout()
plt.savefig(FIG_DIR/'fig_prov_eff_rank.png', dpi=300, bbox_inches='tight')
plt.close()
print('OK fig_prov_eff_rank.png')

# ============================================================
# FIGURE C: 效率核密度 (带统计锚点)
# ============================================================
fig, ax = plt.subplots(figsize=(8, 5))
x_grid = np.linspace(0, 1.2, 200)

for yr, c, ls in [(2011, '#6BAED6', '--'), (2021, '#1F4E79', '-')]:
    vals = df[df['year']==yr]['sbm_efficiency'].dropna().values
    kde = gaussian_kde(vals)
    mean_val = np.mean(vals)
    
    ax.plot(x_grid, kde(x_grid), color=c, linestyle=ls, linewidth=2, label=f'Year {yr}')
    ax.fill_between(x_grid, kde(x_grid), color=c, alpha=0.15)
    
    ax.axvline(mean_val, color=c, linestyle=':', linewidth=1.5, zorder=1)
    y_top = ax.get_ylim()[1] if ax.get_ylim()[1] > 0 else kde(x_grid).max()*1.2
    ax.text(mean_val + 0.02, y_top*0.85, f'Mean={mean_val:.2f}', color=c, fontsize=9)

ax.set_xlabel('SBM Efficiency', fontsize=12, fontweight='bold')
ax.set_ylabel('Probability Density', fontsize=12, fontweight='bold')
ax.set_title('Kernel Density Evolution of Carbon Emission Efficiency', fontsize=13, fontweight='bold', pad=15)
ax.legend(frameon=False, fontsize=11, loc='upper right')
ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
plt.tight_layout()
plt.savefig(FIG_DIR/'fig_kde_efficiency.png', dpi=300, bbox_inches='tight')
plt.close()
print('OK fig_kde_efficiency.png')

# ============================================================
# FIGURE D: 散点 + 边缘KDE (JointPlot)
# ============================================================
from statsmodels.nonparametric.smoothers_lowess import lowess

df2021p = df[df['year']==2021].dropna(subset=['digital_index','sbm_efficiency'])
x_vals = df2021p['digital_index'].values
y_vals = df2021p['sbm_efficiency'].values
prov_labels_p = [PROV_EN.get(p, p) for p in df2021p['province'].values]

fig, ax = plt.subplots(figsize=(8, 8))

lowess_fit = lowess(y_vals, x_vals, frac=0.6)
ax.scatter(x_vals, y_vals, c='#1F4E79', s=70, alpha=0.7, edgecolors='white', linewidth=1, zorder=3)
ax.plot(lowess_fit[:,0], lowess_fit[:,1], color='#D4845A', linewidth=3, zorder=4, label='LOWESS fit (frac=0.6)')

for i, prov in enumerate(prov_labels_p):
    if y_vals[i] > 0.5 or x_vals[i] > 0.4:
        ax.annotate(prov, (x_vals[i], y_vals[i]), fontsize=9, ha='center', va='bottom',
                    textcoords='offset points', xytext=(0, 6), zorder=5)

ax.set_xlabel('Digital Economy Index', fontsize=12, fontweight='bold')
ax.set_ylabel('SBM Efficiency', fontsize=12, fontweight='bold')
ax.legend(frameon=False, fontsize=11, loc='upper left')

divider = make_axes_locatable(ax)
ax_histx = divider.append_axes("top", size=1.2, pad=0.1, sharex=ax)
ax_histy = divider.append_axes("right", size=1.2, pad=0.1, sharey=ax)
ax_histx.xaxis.set_tick_params(labelbottom=False)
ax_histy.yaxis.set_tick_params(labelleft=False)

kde_x = gaussian_kde(x_vals)
x_grid_marg = np.linspace(min(x_vals)*0.8, max(x_vals)*1.2, 100)
ax_histx.plot(x_grid_marg, kde_x(x_grid_marg), color='#1F4E79', linewidth=1.5)
ax_histx.fill_between(x_grid_marg, kde_x(x_grid_marg), color='#1F4E79', alpha=0.2)

kde_y = gaussian_kde(y_vals)
y_grid_marg = np.linspace(min(y_vals)*0.8, max(y_vals)*1.2, 100)
ax_histy.plot(kde_y(y_grid_marg), y_grid_marg, color='#1F4E79', linewidth=1.5)
ax_histy.fill_betweenx(y_grid_marg, 0, kde_y(y_grid_marg), color='#1F4E79', alpha=0.2)

for a in [ax, ax_histx, ax_histy]:
    a.spines['top'].set_visible(False); a.spines['right'].set_visible(False)
ax_histx.spines['bottom'].set_visible(False); ax_histy.spines['left'].set_visible(False)
ax_histx.set_yticks([]); ax_histy.set_xticks([])

fig.suptitle('Digital Economy vs Carbon Emission Efficiency (2021)', fontsize=14, fontweight='bold', y=0.98)
plt.savefig(FIG_DIR/'fig_scatter_digi_eff.png', dpi=300, bbox_inches='tight')
plt.close()
print('OK fig_scatter_digi_eff.png')

print('\nDone. 4 SCI-level figures generated.')
