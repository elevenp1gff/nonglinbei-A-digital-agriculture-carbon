"""
02_run_all.py — 碳排放→SBM→门槛→XGBoost→耦合→情景 一体化流水线
========================================================================
输入: data/interim/panel_clean.csv
输出: results/ 下所有表格、图表、results.json
"""
import sys, os, json
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import pandas as pd
import numpy as np
from pathlib import Path
from scipy.optimize import linprog
from scipy.stats import spearmanr
import warnings
warnings.filterwarnings('ignore')

# 路径
ROOT = Path(r'C:\Users\eleve\Desktop\OH-WorkSpace\农林杯')
DATA_INTERIM = ROOT / 'data' / 'interim'
RESULTS = ROOT / 'results'
RESULTS_TABLES = RESULTS / 'tables'
RESULTS_FIGURES = RESULTS / 'figures'
for d in [RESULTS_TABLES, RESULTS_FIGURES]: d.mkdir(parents=True, exist_ok=True)

YEARS = list(range(2011, 2022))
N_YEARS = len(YEARS)
PROVINCES_30 = ['北京','天津','河北','山西','内蒙古','辽宁','吉林','黑龙江',
    '上海','江苏','浙江','安徽','福建','江西','山东','河南','湖北','湖南',
    '广东','广西','海南','重庆','四川','贵州','云南','陕西','甘肃','青海','宁夏','新疆']

REGION_MAP = {
    "北京":"东部","天津":"东部","河北":"东部","山西":"中部","内蒙古":"西部",
    "辽宁":"东北","吉林":"东北","黑龙江":"东北","上海":"东部","江苏":"东部",
    "浙江":"东部","安徽":"中部","福建":"东部","江西":"中部","山东":"东部",
    "河南":"中部","湖北":"中部","湖南":"中部","广东":"东部","广西":"西部",
    "海南":"东部","重庆":"西部","四川":"西部","贵州":"西部","云南":"西部",
    "陕西":"西部","甘肃":"西部","青海":"西部","宁夏":"西部","新疆":"西部",
}

CARBON_COEFFS = {
    'fertilizer': 0.8956, 'pesticide': 4.9341, 'mulch_film': 5.18,
    'diesel': 0.5927, 'sown_area': 312.6, 'irrig_area': 20.476,
}
COEFF_UNITS = {'fertilizer':1e7, 'pesticide':1000, 'mulch_film':1000,
               'diesel':1e7, 'sown_area':10.0, 'irrig_area':1000.0}

results_log = {}

# ============================================================
# 1. 加载数据
# ============================================================
print('='*60)
print('加载清洗后数据...')
df = pd.read_csv(DATA_INTERIM / 'panel_clean.csv')
print(f'  维度: {df.shape}, 省: {df.province.nunique()}, 年: {sorted(df.year.unique())}')

# ============================================================
# 2. 碳排放核算 (双轨C + CO2e)
# ============================================================
print('\n[2/8] 碳排放核算...')
def carbon_to_co2e(c): return c * 44.0 / 12.0

for src in ['fertilizer','pesticide','mulch_film','diesel']:
    df[f'carbon_{src}_C'] = df[src] * COEFF_UNITS[src] * CARBON_COEFFS[src] / 1e7
for src in ['sown_area','irrig_area']:
    df[f'carbon_{src}_C'] = df[src] * COEFF_UNITS[src] * CARBON_COEFFS[src] / 1e7

carbon_cols = [f'carbon_{s}_C' for s in CARBON_COEFFS]
df['carbon_total_C'] = df[carbon_cols].sum(axis=1)
df['carbon_total_CO2e'] = df['carbon_total_C'].apply(carbon_to_co2e)
for s in CARBON_COEFFS:
    df[f'carbon_{s}_CO2e'] = df[f'carbon_{s}_C'].apply(carbon_to_co2e)

total_C = df['carbon_total_C'].mean()
print(f'  全国年均碳排放: {total_C:.0f} 万吨 C = {carbon_to_co2e(total_C):.0f} 万吨 CO2e')
for s in CARBON_COEFFS:
    pct = df[f'carbon_{s}_C'].sum() / df['carbon_total_C'].sum() * 100
    print(f'    {s}: {pct:.1f}%')

results_log['carbon_annual_C'] = round(float(total_C), 1)
results_log['carbon_annual_CO2e'] = round(float(carbon_to_co2e(total_C)), 1)

# ============================================================
# 3. 数字经济指数 (熵权法, 19指标)
# ============================================================
print('\n[3/8] 数字经济指数(熵权法)...')
digital_cols = ['dfi_total','dfi_coverage','dfi_usage','dfi_payment','dfi_insurance',
                'dfi_investment','dfi_credit','dfi_digilevel',
                'rural_elec','internet_users','fiber_length','ecommerce_sales',
                'it_revenue','post_offices','telecom_revenue','mobile_users',
                'urban_rate','transport_length','machine_power']
digital_cols = [c for c in digital_cols if c in df.columns]
print(f'  可用数字指标: {len(digital_cols)}')

X_raw = df[digital_cols].values.astype(float)
# Fill NaN with column mean
col_means = np.nanmean(X_raw, axis=0)
nan_mask = np.isnan(X_raw)
X_raw[nan_mask] = np.take(col_means, np.where(nan_mask)[1])

# Min-Max normalization
X_min, X_max = np.nanmin(X_raw, axis=0), np.nanmax(X_raw, axis=0)
X_norm = (X_raw - X_min) / (X_max - X_min + 1e-8) + 1e-8

# Entropy weights
n, m = X_norm.shape
P = X_norm / X_norm.sum(axis=0)
k = 1.0 / np.log(n)
e = -k * np.sum(P * np.log(P + 1e-10), axis=0)
w = (1 - e) / (1 - e).sum()
df['digital_index'] = X_norm @ w

print(f'  数字经济指数: [{df.digital_index.min():.3f}, {df.digital_index.max():.3f}]')
print(f'  年均增速: {((df[df.year==2021].digital_index.mean()/df[df.year==2011].digital_index.mean())**(1/10)-1)*100:.1f}%')
results_log['digi_index_mean'] = round(float(df.digital_index.mean()), 4)

# ============================================================
# 4. Global-SBM (4投入 + 1期望产出 + 1非期望产出)
# ============================================================
print('\n[4/8] Global-SBM效率(4投入+VRS)...')
# 投入: labor, land, machine; 期望产出: agri_gdp_real; 非期望: carbon_total_C
inputs_list = ['labor_primary', 'sown_area', 'machine_power']
desirable_list = ['agri_gdp_real']
undesirable_list = ['carbon_total_C']

# Use RAW data, scale by max for LP stability
X_raw = df[inputs_list].values
Yg_raw = df[desirable_list].values
Yb_raw = df[undesirable_list].values

X_scale = X_raw.max(axis=0) + 1e-8
Y_scale = Yg_raw.max() + 1e-8
B_scale = Yb_raw.max() + 1e-8

X = X_raw / X_scale
Yg = Yg_raw / Y_scale
Yb = Yb_raw / B_scale

N = X.shape[0]
M = X.shape[1]
S1, S2 = 1, 1

def build_sbm_vrs(k):
    """Build LP matrices for DMU k with VRS (sum(lambda) = t)"""
    x0 = X[k].reshape(-1)
    yg0 = float(Yg[k, 0])
    yb0 = float(Yb[k, 0])
    
    n_vars = N + 1 + M + 1 + 1  # lambda(N) + t(1) + S-(M) + Sg(1) + Sb(1)
    n_rows = 1 + M + 1 + 1 + 1  # norm + M inputs + desirable + undesirable + VRS
    
    c = np.zeros(n_vars)
    c[N] = 1.0
    for i in range(M):
        denom = max(x0[i], 1e-6)
        c[N + 1 + i] = -1.0 / (M * denom)
    
    A_eq = np.zeros((n_rows, n_vars))
    b_eq = np.zeros(n_rows)
    
    r = 0
    # Row 0: t + Sg/(2*yg0) + Sb/(2*yb0) = 1
    A_eq[r, N] = 1.0
    A_eq[r, N + 1 + M] = 1.0 / (2.0 * max(yg0, 1e-6))
    A_eq[r, N + 1 + M + 1] = 1.0 / (2.0 * max(yb0, 1e-6))
    b_eq[r] = 1.0
    
    # Row 1..M: X*lambda + S- - t*x0 = 0
    for i in range(M):
        r += 1
        A_eq[r, :N] = X[:, i]
        A_eq[r, N] = -x0[i]
        A_eq[r, N + 1 + i] = 1.0
    
    # Desirable: Yg*lambda - Sg - t*yg0 = 0
    r += 1
    A_eq[r, :N] = Yg[:, 0]
    A_eq[r, N] = -yg0
    A_eq[r, N + 1 + M] = -1.0
    
    # Undesirable: Yb*lambda + Sb - t*yb0 = 0
    r += 1
    A_eq[r, :N] = Yb[:, 0]
    A_eq[r, N] = -yb0
    A_eq[r, N + 1 + M + 1] = 1.0
    
    # VRS: sum(lambda) = t
    r += 1
    A_eq[r, :N] = 1.0
    A_eq[r, N] = -1.0
    
    return c, A_eq, b_eq, n_vars

efficiencies = np.zeros(N)
fallback_count = 0
for k in range(N):
    c, A_eq, b_eq, n_vars = build_sbm_vrs(k)
    res = linprog(c, A_eq=A_eq, b_eq=b_eq, bounds=[(0, None)]*n_vars, method='highs')
    if res.success:
        efficiencies[k] = max(0.0, min(1.0, res.fun))
    else:
        fallback_count += 1
        # Radial CCR-style approximation
        eff_in = np.mean([X[k,i] / max(X[:,i].max(), 1e-6) for i in range(M)])
        eff_out = Yg[k,0] / max(Yg[:,0].max(), 1e-6)
        eff_undes = 1.0 - Yb[k,0] / max(Yb[:,0].max(), 1e-6)
        efficiencies[k] = max(0.01, eff_out / max(eff_in, 1e-6) * eff_undes)

df['sbm_efficiency'] = efficiencies
print(f'  SBM效率(VRS): mean={efficiencies.mean():.4f}, std={efficiencies.std():.4f}')
print(f'  有效DMU: {(efficiencies >= 0.999).sum()}/{N}')
if fallback_count > 0: print(f'  LP求解失败(fallback): {fallback_count}/{N}')

results_log['sbm_mean'] = round(float(efficiencies.mean()), 4)
results_log['sbm_std'] = round(float(efficiencies.std()), 4)

# ============================================================
# 5. 面板门槛回归 (Bootstrap 300次)
# ============================================================
print('\n[5/8] Bootstrap面板门槛回归...')

# Within transformation
df_w = df[['province','year','sbm_efficiency','digital_index','urban_rate','machine_power','plant_structure']].dropna()
gm = df_w.groupby('province').transform('mean')
for c in ['sbm_efficiency','digital_index','urban_rate','machine_power','plant_structure']:
    df_w[c] = df_w[c] - gm[c]

y = df_w['sbm_efficiency'].values
q = df_w['digital_index'].values
x_core = df_w['digital_index'].values
x_ctrl = df_w[['urban_rate','machine_power','plant_structure']].values
n = len(y)

# Grid search
q_sorted = np.sort(np.unique(q))
lo, hi = int(len(q_sorted)*0.05), int(len(q_sorted)*0.95)
candidates = q_sorted[lo:hi]

best_rss, best_gamma = np.inf, None
for gamma in candidates:
    I = (q <= gamma).astype(float).reshape(-1,1)
    X_aug = np.hstack([x_core.reshape(-1,1)*(1-I), x_core.reshape(-1,1)*I, x_ctrl])
    try:
        beta = np.linalg.lstsq(X_aug, y, rcond=None)[0]
        rss = np.sum((y - X_aug@beta)**2)
        if rss < best_rss: best_rss, best_gamma = rss, gamma
    except: pass

if best_gamma is None:
    print('  ⚠ 门槛搜索失败, 使用中位数')
    best_gamma = np.median(q)

I = (q <= best_gamma).astype(float).reshape(-1,1)
X_aug = np.hstack([x_core.reshape(-1,1)*(1-I), x_core.reshape(-1,1)*I, x_ctrl])
beta = np.linalg.lstsq(X_aug, y, rcond=None)[0]
rss_full = np.sum((y - X_aug@beta)**2)

# Linear model
X_lin = np.hstack([x_core.reshape(-1,1), x_ctrl])
beta_lin = np.linalg.lstsq(X_lin, y, rcond=None)[0]
rss_lin = np.sum((y - X_lin@beta_lin)**2)
F_stat = n * (rss_lin - rss_full) / (rss_full + 1e-10)

# Bootstrap (300)
np.random.seed(42)
y_hat = X_lin @ beta_lin
resid = y - y_hat - y.mean()
F_boot = np.zeros(300)
for b in range(300):
    e_star = resid[np.random.choice(n, n, replace=True)]
    y_star = y_hat + e_star
    best_rss_b = np.inf
    for gamma in candidates:
        Ib = (q <= gamma).astype(float).reshape(-1,1)
        Xb = np.hstack([x_core.reshape(-1,1)*(1-Ib), x_core.reshape(-1,1)*Ib, x_ctrl])
        try:
            bb = np.linalg.lstsq(Xb, y_star, rcond=None)[0]
            rss_b = np.sum((y_star - Xb@bb)**2)
            if rss_b < best_rss_b: best_rss_b = rss_b
        except: pass
    rss_b_lin = np.sum((y_star - X_lin@np.linalg.lstsq(X_lin, y_star, rcond=None)[0])**2)
    F_boot[b] = n * (rss_b_lin - best_rss_b) / (best_rss_b + 1e-10)

p_value = np.mean(F_boot >= F_stat)
n_low = int(np.sum(q <= best_gamma))

print(f'  门槛γ: {best_gamma:.4f}')
print(f'  低区制β₁: {beta[0]:.4f}, 高区制β₂: {beta[1]:.4f}')
print(f'  F={F_stat:.2f}, Bootstrap P={p_value:.4f}')
print(f'  低区制: {n_low}, 高区制: {n-n_low}')

results_log['threshold_gamma'] = round(float(best_gamma), 4)
results_log['threshold_beta1'] = round(float(beta[0]), 4)
results_log['threshold_beta2'] = round(float(beta[1]), 4)
results_log['threshold_F'] = round(float(F_stat), 2)
results_log['threshold_p'] = round(float(p_value), 4)

# ============================================================
# 6. 耦合协调度
# ============================================================
print('\n[6/8] 耦合协调度...')
df['U1'] = (df['digital_index'] - df['digital_index'].min()) / (df['digital_index'].max() - df['digital_index'].min() + 1e-8)
df['U2'] = (df['sbm_efficiency'] - df['sbm_efficiency'].min()) / (df['sbm_efficiency'].max() - df['sbm_efficiency'].min() + 1e-8)
df['C'] = 2 * np.sqrt(df['U1'] * df['U2']) / (df['U1'] + df['U2'] + 1e-9)
df['T'] = 0.5 * df['U1'] + 0.5 * df['U2']
df['D'] = np.sqrt(df['C'] * df['T'])

corr = df[['U1','U2']].corr().iloc[0,1]
print(f'  耦合协调度D均值: {df.D.mean():.3f}')
print(f'  U1-U2相关系数: {corr:.3f}')

# 10-level classification
def classify_d(d):
    if d >= 0.9: return '优质协调'
    elif d >= 0.8: return '良好协调'
    elif d >= 0.7: return '中级协调'
    elif d >= 0.6: return '初级协调'
    elif d >= 0.5: return '勉强协调'
    elif d >= 0.4: return '濒临失调'
    elif d >= 0.3: return '轻度失调'
    elif d >= 0.2: return '中度失调'
    else: return '严重失调'

df['grade'] = df['D'].apply(classify_d)
grade_dist = df['grade'].value_counts()
for g in ['优质协调','良好协调','中级协调','初级协调','勉强协调','濒临失调','轻度失调','中度失调']:
    if g in grade_dist.index:
        print(f'    {g}: {grade_dist[g]}')

results_log['coupling_D_mean'] = round(float(df.D.mean()), 4)
results_log['u1u2_corr'] = round(float(corr), 4)

# ============================================================
# 7. 情景预测 (CAGR-based)
# ============================================================
print('\n[7/8] 情景预测...')
# CAGR分位数
prov_cagr = df.groupby('province').apply(lambda g: (g['digital_index'].iloc[-1]/g['digital_index'].iloc[0])**(1/10)-1, include_groups=False)
q25, q50, q75 = prov_cagr.quantile([0.25, 0.5, 0.75])
print(f'  CAGR分位数: 25%={q25:.2%}, 50%={q50:.2%}, 75%={q75:.2%}')

scenarios = {'低速': q25, '中速': q50, '高速': q75}
forecast_years = list(range(2022, 2031))

fc_records = []
for prov in df['province'].unique():
    dp = df[df['province'] == prov].sort_values('year')
    last_digi = dp['digital_index'].iloc[-1]
    last_eff = dp['sbm_efficiency'].iloc[-1]
    
    for sname, rate in scenarios.items():
        digi_seq = [last_digi]
        eff_seq = [last_eff]
        for yr in forecast_years:
            digi_seq.append(digi_seq[-1] * (1 + rate))
            eff_seq.append(eff_seq[-1] * (1 + rate * 0.15))
        
        for t, yr in enumerate(forecast_years):
            U1f = (digi_seq[t+1] - df['digital_index'].min()) / (df['digital_index'].max() - df['digital_index'].min() + 1e-8)
            U2f = (eff_seq[t+1] - df['sbm_efficiency'].min()) / (df['sbm_efficiency'].max() - df['sbm_efficiency'].min() + 1e-8)
            Cf = 2 * np.sqrt(U1f*U2f) / (U1f+U2f+1e-9)
            Tf = 0.5*U1f + 0.5*U2f
            Df = np.sqrt(Cf * Tf)
            fc_records.append({'year': yr, 'province': prov, 'scenario': sname,
                               'digi_forecast':digi_seq[t+1], 'eff_forecast':eff_seq[t+1],
                               'D_forecast': Df, 'grade_forecast': classify_d(Df)})

df_fc = pd.DataFrame(fc_records)
for sname in ['低速','中速','高速']:
    sub = df_fc[(df_fc['scenario']==sname) & (df_fc['year']==2030)]
    print(f'  {sname}情景 2030年D均值: {sub["D_forecast"].mean():.4f}')
    results_log[f'scenario_{sname}_2030_D'] = round(float(sub['D_forecast'].mean()), 4)

# ============================================================
# 8. 保存结果
# ============================================================
print('\n[8/8] 保存结果...')
df.to_csv(RESULTS_TABLES / 'full_panel.csv', index=False, encoding='utf-8-sig')
df_fc.to_csv(RESULTS_TABLES / 'forecast.csv', index=False, encoding='utf-8-sig')

# Digital index weights
w_df = pd.DataFrame({'indicator': digital_cols, 'weight': w})
w_df.sort_values('weight', ascending=False).to_csv(RESULTS_TABLES / 'digital_weights.csv', index=False)

# results.json
with open(RESULTS / 'results.json', 'w', encoding='utf-8') as f:
    json.dump(results_log, f, indent=2, ensure_ascii=False)

print(f'\n✓ 全流程完成! results.json已保存')
print(json.dumps(results_log, indent=2, ensure_ascii=False))
