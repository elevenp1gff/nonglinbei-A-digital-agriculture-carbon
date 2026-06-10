"""
03_advanced.py — 高级分析模块
===============================
XGBoost-SHAP三模型 + Moran's I + Super-SBM + 门槛稳健性 + PCA + 敏感性
依赖: 02_run_all.py 已运行, results/tables/full_panel.csv 存在
"""
import sys, os, json, warnings
warnings.filterwarnings('ignore')
from pathlib import Path
import pandas as pd
import numpy as np
from scipy.optimize import linprog
from scipy.stats import spearmanr
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

# Paths
ROOT = Path(r'C:\Users\eleve\Desktop\OH-WorkSpace\农林杯')
RESULTS = ROOT / 'results'
TABLES = RESULTS / 'tables'
FIGURES = RESULTS / 'figures'
TABLES.mkdir(parents=True, exist_ok=True)
FIGURES.mkdir(parents=True, exist_ok=True)

# Style
plt.rcParams.update({'font.family':'sans-serif',
    'font.sans-serif':['SimHei','Microsoft YaHei','SimSun','Times New Roman','DejaVu Sans'],
    'svg.fonttype':'none','pdf.fonttype':42,'figure.dpi':200,'savefig.dpi':300,
    'axes.linewidth':1.0,'xtick.direction':'in','ytick.direction':'in',
    'axes.unicode_minus':False})

REGION_MAP = {"北京":"东部","天津":"东部","河北":"东部","山西":"中部","内蒙古":"西部",
    "辽宁":"东北","吉林":"东北","黑龙江":"东北","上海":"东部","江苏":"东部","浙江":"东部",
    "安徽":"中部","福建":"东部","江西":"中部","山东":"东部","河南":"中部","湖北":"中部",
    "湖南":"中部","广东":"东部","广西":"西部","海南":"东部","重庆":"西部","四川":"西部",
    "贵州":"西部","云南":"西部","陕西":"西部","甘肃":"西部","青海":"西部","宁夏":"西部","新疆":"西部"}

print('='*60)
print('03_advanced.py — 高级分析')
print('='*60)

# Load data
df = pd.read_csv(TABLES / 'full_panel.csv')
rlog = json.load(open(RESULTS / 'results.json', 'r', encoding='utf-8'))
print(f'  数据: {df.shape}, SBM均值={rlog["sbm_mean"]:.4f}')

# ============================================================
# 1. XGBoost-SHAP 三模型
# ============================================================
print('\n[1/6] XGBoost-SHAP三模型...')
try:
    import xgboost as xgb
    import shap
    from sklearn.model_selection import TimeSeriesSplit
except ImportError:
    print('  ⚠ xgboost/shap未安装, 跳过')
    xgb = None

if xgb:
    # Feature engineering
    df_xgb = df.sort_values(['province','year']).copy()
    digital_feats = ['dfi_total','dfi_coverage','dfi_usage','dfi_payment','dfi_insurance',
        'dfi_investment','dfi_credit','dfi_digilevel','internet_users','fiber_length',
        'ecommerce_sales','it_revenue','telecom_revenue','mobile_users','post_offices',
        'urban_rate','transport_length','rural_elec','machine_power']
    digital_feats = [c for c in digital_feats if c in df_xgb.columns]
    
    ctrl_feats = ['urban_rate','plant_structure']
    ctrl_feats = [c for c in ctrl_feats if c in df_xgb.columns]
    
    # Expanding mean (防泄漏)
    df_xgb['prov_eff_em'] = np.nan
    for prov in df_xgb['province'].unique():
        mask = df_xgb['province'] == prov
        idx = df_xgb.loc[mask].index
        vals = df_xgb.loc[mask,'sbm_efficiency'].values.copy()
        cumsum = np.cumsum(np.nan_to_num(vals, nan=0.0))
        counts = np.maximum(np.arange(1, len(vals)+1), 1)
        em = cumsum / counts
        em_shifted = np.roll(em, 1)
        em_shifted[0] = np.nan
        df_xgb.loc[idx, 'prov_eff_em'] = em_shifted
    
    df_xgb['digital_lag1'] = df_xgb.groupby('province')['digital_index'].shift(1)
    df_xgb['digital_growth'] = df_xgb.groupby('province')['digital_index'].pct_change()
    df_xgb['year_trend'] = df_xgb['year'] - 2010
    
    # Target
    y = df_xgb['sbm_efficiency'].values
    
    # M1: 全特征 (含历史均值)
    feats_m1 = digital_feats + ctrl_feats + ['digital_lag1','digital_growth','year_trend','prov_eff_em']
    feats_m1 = [c for c in feats_m1 if c in df_xgb.columns]
    
    # M2: 纯数字经济 (无历史均值)
    feats_m2 = [c for c in feats_m1 if c != 'prov_eff_em']
    
    # M3: 差分模型
    df_xgb['delta_rho'] = df_xgb.groupby('province')['sbm_efficiency'].diff()
    y3 = df_xgb['delta_rho'].values
    
    feats_m3 = digital_feats + ctrl_feats + ['digital_growth','year_trend']
    feats_m3 = [c for c in feats_m3 if c in df_xgb.columns]
    
    results_xgb = {}
    for model_name, feats, y_var in [('M1_full', feats_m1, y), ('M2_pure_digital', feats_m2, y), ('M3_delta', feats_m3, y3)]:
        X = df_xgb[feats].values
        mask = ~np.isnan(y_var) & ~np.any(np.isnan(X), axis=1)
        X, yv = X[mask], y_var[mask]
        
        if len(yv) < 50: 
            print(f'  {model_name}: 样本不足, 跳过')
            continue
        
        n_test = max(int(len(yv)*0.2), 1)
        X_train, X_test = X[:-n_test], X[-n_test:]
        y_train, y_test = yv[:-n_test], yv[-n_test:]
        
        model = xgb.XGBRegressor(n_estimators=150, max_depth=4, learning_rate=0.05,
            subsample=0.8, random_state=42, missing=np.nan, tree_method='hist')
        model.fit(X_train, y_train)
        
        r2_train = model.score(X_train, y_train)
        r2_test = model.score(X_test, y_test)
        rmse = np.sqrt(np.mean((model.predict(X_test) - y_test)**2))
        
        # SHAP
        explainer = shap.TreeExplainer(model)
        shap_vals = explainer.shap_values(X_test[:min(100, len(X_test))])
        
        # Top features
        mean_abs = np.abs(shap_vals).mean(axis=0)
        top5_idx = np.argsort(-mean_abs)[:5]
        
        print(f'  {model_name}: R2_train={r2_train:.4f}, R2_test={r2_test:.4f}, RMSE={rmse:.4f}')
        print(f'    Top5: {[(feats[i], f"{mean_abs[i]:.4f}") for i in top5_idx]}')
        
        results_xgb[model_name] = {
            'r2_train': round(float(r2_train), 4), 'r2_test': round(float(r2_test), 4),
            'rmse': round(float(rmse), 4),
            'top_features': [(feats[i], round(float(mean_abs[i]), 4)) for i in top5_idx]
        }
        
        # Save SHAP summary plot with custom colormap
        from matplotlib.colors import LinearSegmentedColormap
        custom_cmap = LinearSegmentedColormap.from_list('custom_shap', ['#1F4E79', '#D4845A', '#B8454B'])
        fig, ax = plt.subplots(figsize=(8, 5))
        shap.summary_plot(shap_vals, X_test[:min(100, len(X_test))],
                          feature_names=feats, show=False, cmap=custom_cmap)
        ax = plt.gca()
        ax.spines['top'].set_visible(False)
        ax.spines['right'].set_visible(False)
        ax.xaxis.grid(True, linestyle='--', alpha=0.4, color='gray')
        plt.tight_layout()
        plt.savefig(FIGURES / f'shap_{model_name}.png', dpi=300, bbox_inches='tight')
        plt.close()
    
    rlog['xgb_models'] = results_xgb

# ============================================================
# 2. Super-SBM 稳健性
# ============================================================
print('\n[2/6] Super-SBM稳健性检验...')
# For efficient DMUs (rho>=0.99), re-solve excluding self from reference set
eff_mask = df['sbm_efficiency'] >= 0.999
n_eff = eff_mask.sum()
print(f'  有效DMU: {n_eff}/{len(df)}')

if n_eff > 1 and n_eff < 100:
    # Re-solve for efficient DMUs with super-efficiency
    X_raw = df[['labor_primary','sown_area','machine_power']].values
    Yg_raw = df[['agri_gdp_real']].values
    Yb_raw = df[['carbon_total_C']].values
    X_s = X_raw / (X_raw.max(axis=0) + 1e-8)
    Yg_s = Yg_raw / (Yg_raw.max() + 1e-8)
    Yb_s = Yb_raw / (Yb_raw.max() + 1e-8)
    
    super_eff = df['sbm_efficiency'].copy()
    eff_indices = np.where(eff_mask)[0]
    all_indices = np.arange(len(df))
    
    for ki in eff_indices:
        # Exclude self from reference set
        ref_idx = all_indices[all_indices != ki]
        Ns = len(ref_idx)
        x0 = X_s[ki].reshape(-1); yg0 = float(Yg_s[ki,0]); yb0 = float(Yb_s[ki,0])
        n_vars = Ns + 1 + 3 + 1 + 1 + 1  # lambda + t + S- + Sg + Sb + VRS
        c = np.zeros(n_vars); c[Ns] = 1.0
        for i in range(3): c[Ns+1+i] = -1.0/(3*max(x0[i],1e-6))
        A_eq = np.zeros((7, n_vars)); b_eq = np.zeros(7)
        A_eq[0,Ns]=1.0; A_eq[0,Ns+4]=1/(2*max(yg0,1e-6)); A_eq[0,Ns+5]=1/(2*max(yb0,1e-6)); b_eq[0]=1
        for i in range(3):
            A_eq[1+i,:Ns]=X_s[ref_idx,i]; A_eq[1+i,Ns]=-x0[i]; A_eq[1+i,Ns+1+i]=1
        A_eq[4,:Ns]=Yg_s[ref_idx,0]; A_eq[4,Ns]=-yg0; A_eq[4,Ns+4]=-1
        A_eq[5,:Ns]=Yb_s[ref_idx,0]; A_eq[5,Ns]=-yb0; A_eq[5,Ns+5]=1
        A_eq[6,:Ns]=1; A_eq[6,Ns]=-1
        res = linprog(c, A_eq=A_eq, b_eq=b_eq, bounds=[(0,None)]*n_vars, method='highs')
        if res.success: super_eff[ki] = max(res.fun, 1.0)
    
    rho, p = spearmanr(df['sbm_efficiency'], super_eff)
    print(f'  Spearman ρ(Global vs Super): {rho:.4f}, p={p:.4f}')
    rlog['super_sbm_spearman'] = round(float(rho), 4)
else:
    print(f'  有效DMU数量不适合Super-SBM')

# ============================================================
# 3. Moran's I 空间自相关
# ============================================================
print('\n[3/6] Moran\'s I空间自相关...')
# Manual adjacency matrix for 30 provinces
ADJACENCY = {
    '北京':['天津','河北'],'天津':['北京','河北'],'河北':['北京','天津','山西','内蒙古','辽宁','山东','河南'],
    '山西':['河北','内蒙古','陕西','河南'],'内蒙古':['河北','山西','辽宁','吉林','黑龙江','陕西','甘肃','宁夏'],
    '辽宁':['河北','内蒙古','吉林'],'吉林':['内蒙古','辽宁','黑龙江'],'黑龙江':['内蒙古','吉林'],
    '上海':['江苏','浙江'],'江苏':['上海','浙江','安徽','山东'],'浙江':['上海','江苏','安徽','福建','江西'],
    '安徽':['江苏','浙江','江西','山东','河南','湖北'],'福建':['浙江','江西','广东'],
    '江西':['浙江','安徽','福建','湖北','湖南','广东'],'山东':['河北','江苏','安徽','河南'],
    '河南':['河北','山西','安徽','山东','湖北','陕西'],'湖北':['安徽','江西','河南','湖南','重庆','陕西'],
    '湖南':['江西','湖北','广东','广西','重庆','贵州'],'广东':['福建','江西','湖南','广西','海南'],
    '广西':['湖南','广东','海南','贵州','云南'],'海南':['广东','广西'],
    '重庆':['湖北','湖南','四川','贵州','陕西'],'四川':['重庆','贵州','云南','陕西','甘肃','青海'],
    '贵州':['湖南','广西','重庆','四川','云南'],'云南':['广西','贵州','四川'],
    '陕西':['山西','内蒙古','河南','湖北','重庆','四川','甘肃','宁夏'],
    '甘肃':['内蒙古','四川','陕西','青海','宁夏','新疆'],'青海':['四川','甘肃','新疆'],
    '宁夏':['内蒙古','陕西','甘肃'],'新疆':['甘肃','青海'],
}

prov_list = sorted(df['province'].unique())
n_prov = len(prov_list)
W = np.zeros((n_prov, n_prov))
for i, p1 in enumerate(prov_list):
    neighbors = ADJACENCY.get(p1, [])
    for p2 in neighbors:
        if p2 in prov_list:
            j = prov_list.index(p2)
            W[i,j] = 1
            W[j,i] = 1

# Row-standardize
W_row = W / (W.sum(axis=1, keepdims=True) + 1e-8)

moran_results = {}
for year in sorted(df['year'].unique()):
    sub = df[df['year']==year].sort_values('province')
    if len(sub) != n_prov: continue
    D_vals = sub['D'].values
    D_centered = D_vals - D_vals.mean()
    I_num = D_centered @ W_row @ D_centered
    I_den = D_centered @ D_centered
    moran_I = I_num / (I_den + 1e-10) * (n_prov / W.sum())
    moran_results[int(year)] = round(float(moran_I), 4)

print(f'  Moran\'s I by year:')
for yr, mi in sorted(moran_results.items()):
    sig = '***' if abs(mi)>0.3 else '**' if abs(mi)>0.15 else '*' if abs(mi)>0.05 else ''
    print(f'    {yr}: {mi:.4f} {sig}')
rlog['moran_I'] = moran_results

# Save Moran's I trend plot with heatmap strip
from mpl_toolkits.axes_grid1.inset_locator import inset_axes
fig, ax = plt.subplots(figsize=(8, 4.5))
years_list = sorted(moran_results.keys())
mi_vals = [moran_results[y] for y in years_list]
ax.fill_between(years_list, 0, mi_vals, color='#BDD7EE', alpha=0.3, zorder=1)
ax.plot(years_list, mi_vals, 'o-', color='#1F4E79', linewidth=2, markersize=7,
        markeredgecolor='white', markeredgewidth=1.5, zorder=3)
ax.axhline(0, color='gray', linestyle='--', linewidth=0.8, zorder=2)
axins = inset_axes(ax, width="100%", height="4%", loc='lower center', borderpad=0)
mi_array = np.array(mi_vals).reshape(1, -1)
axins.imshow(mi_array, aspect='auto', cmap='Blues', alpha=0.9)
axins.set_axis_off()
ax.set_xlabel('Year', fontsize=11, labelpad=12)
ax.set_ylabel("Moran's I", fontsize=11)
ax.set_title("Spatial Autocorrelation of Coupling Coordination (2011-2021)", fontsize=12, fontweight='bold', pad=15)
ax.set_xticks(years_list)
ax.spines['top'].set_visible(False)
ax.spines['right'].set_visible(False)
plt.tight_layout(); plt.savefig(FIGURES/'moran_I_trend.png', dpi=300); plt.close()

# ============================================================
# 4. 门槛稳健性 (替换门槛变量)
# ============================================================
print('\n[4/6] 门槛稳健性检验...')
df_w = df[['province','year','sbm_efficiency','digital_index','urban_rate','machine_power','plant_structure']].dropna()
gm = df_w.groupby('province').transform('mean')
for c in ['sbm_efficiency','digital_index','urban_rate','machine_power','plant_structure']:
    df_w[c] = df_w[c] - gm[c]

y_w = df_w['sbm_efficiency'].values
n = len(y_w)

def quick_threshold(q_var, x_var, n_boot=100):
    q = q_var.copy()
    x = x_var.copy()
    q_s = np.sort(np.unique(q))
    lo, hi = int(len(q_s)*0.05), int(len(q_s)*0.95)
    cand = q_s[lo:hi]
    best_rss, best_g = np.inf, None
    for g in cand:
        I = (q<=g).astype(float).reshape(-1,1)
        Xa = np.hstack([x.reshape(-1,1)*(1-I), x.reshape(-1,1)*I])
        try:
            b = np.linalg.lstsq(Xa, y_w, rcond=None)[0]
            if np.sum((y_w-Xa@b)**2) < best_rss: best_rss, best_g = np.sum((y_w-Xa@b)**2), g
        except: pass
    if best_g is None: return {'gamma':float(np.median(q)), 'F':0, 'p':1.0}
    I = (q<=best_g).astype(float).reshape(-1,1)
    Xa = np.hstack([x.reshape(-1,1)*(1-I), x.reshape(-1,1)*I])
    b = np.linalg.lstsq(Xa, y_w, rcond=None)[0]
    rss_f = np.sum((y_w-Xa@b)**2)
    bl = np.linalg.lstsq(x.reshape(-1,1), y_w, rcond=None)[0]
    rss_l = np.sum((y_w-x.reshape(-1,1)@bl)**2)
    F = n*(rss_l-rss_f)/(rss_f+1e-10)
    # Bootstrap
    y_hat = x.reshape(-1,1)@bl
    resid = y_w - y_hat - y_w.mean()
    Fb = np.zeros(n_boot)
    for bi in range(n_boot):
        es = resid[np.random.choice(n, n, replace=True)]
        ys = y_hat + es
        brss = np.inf
        for g in cand:
            Ib = (q<=g).astype(float).reshape(-1,1)
            try:
                bb = np.linalg.lstsq(np.hstack([x.reshape(-1,1)*(1-Ib), x.reshape(-1,1)*Ib]), ys, rcond=None)[0]
                rss_b = np.sum((ys-np.hstack([x.reshape(-1,1)*(1-Ib), x.reshape(-1,1)*Ib])@bb)**2)
                if rss_b<brss: brss=rss_b
            except: pass
        rss_bl = np.sum((ys-x.reshape(-1,1)@np.linalg.lstsq(x.reshape(-1,1), ys, rcond=None)[0])**2)
        Fb[bi]=n*(rss_bl-brss)/(brss+1e-10)
    p_val = np.mean(Fb>=F)
    return {'gamma':float(best_g), 'F':float(F), 'p':float(p_val), 'beta1':float(b[0]), 'beta2':float(b[1])}

threshold_robust = {}
for name, q_col in [('digital_index','digital_index'),('urban_rate','urban_rate'),('machine_power','machine_power')]:
    if q_col in df_w.columns:
        res = quick_threshold(df_w[q_col].values, df_w['digital_index'].values)
        threshold_robust[name] = res
        sig = '***' if res['p']<0.01 else '**' if res['p']<0.05 else '*' if res['p']<0.1 else ''
        print(f'  门槛变量={name}: γ={res["gamma"]:.4f}, F={res["F"]:.2f}, P={res["p"]:.4f} {sig}')
        print(f'    β1={res["beta1"]:.4f}, β2={res["beta2"]:.4f}')

rlog['threshold_robustness'] = threshold_robust

# ============================================================
# 5. 耦合权重敏感性
# ============================================================
print('\n[5/6] 耦合权重敏感性分析...')
alpha_values = [0.3, 0.5, 0.7]
D_alpha = {}
for alpha in alpha_values:
    T_alt = alpha * df['U1'] + (1-alpha) * df['U2']
    D_alt = np.sqrt(df['C'] * T_alt)
    D_alpha[f'alpha={alpha}'] = round(float(D_alt.mean()), 4)
    print(f'  α={alpha}: D_mean={D_alt.mean():.4f}')
rlog['coupling_sensitivity'] = D_alpha

# ============================================================
# 6. PCA对照
# ============================================================
print('\n[6/6] PCA对照...')
from sklearn.decomposition import PCA
digital_cols = ['dfi_total','dfi_coverage','dfi_usage','dfi_payment','dfi_insurance',
    'dfi_investment','dfi_credit','dfi_digilevel','internet_users','fiber_length',
    'ecommerce_sales','it_revenue','telecom_revenue','mobile_users','post_offices',
    'urban_rate','transport_length','rural_elec','machine_power']
digital_cols = [c for c in digital_cols if c in df.columns]
X_pca = df[digital_cols].values.astype(float)
col_m = np.nanmean(X_pca, axis=0)
X_pca[np.isnan(X_pca)] = np.take(col_m, np.where(np.isnan(X_pca))[1])
X_std = (X_pca - X_pca.mean(axis=0)) / (X_pca.std(axis=0) + 1e-8)
pca = PCA(n_components=0.85)
X_pca_trans = pca.fit_transform(X_std)
df['digital_index_pca'] = (X_pca_trans[:,0] - X_pca_trans[:,0].min()) / (X_pca_trans[:,0].max() - X_pca_trans[:,0].min() + 1e-8)
rho_pca, p_pca = spearmanr(df['digital_index'], df['digital_index_pca'])
print(f'  PCA第1主成分解释方差: {pca.explained_variance_ratio_[0]:.2%}')
print(f'  熵权法 vs PCA Spearman ρ: {rho_pca:.4f}')
rlog['pca_vs_entropy_spearman'] = round(float(rho_pca), 4)

# ============================================================
# Save results
# ============================================================
with open(RESULTS / 'results.json', 'w', encoding='utf-8') as f:
    json.dump(rlog, f, indent=2, ensure_ascii=False)

print(f'\n✓ 高级分析完成! results.json已更新')
print(json.dumps({k: v for k, v in rlog.items() if k not in ['xgb_models','threshold_robustness','moran_I']}, indent=2, ensure_ascii=False))
