"""
任务三 — 协调机制: XGBoost+SHAP + Bootstrap门槛 + 自回归情景预测
=========================================================================
"""
import numpy as np
import pandas as pd
from typing import Tuple, Dict, List, Optional
from sklearn.model_selection import train_test_split
from sklearn.metrics import r2_score, mean_squared_error
import xgboost as xgb
import shap

from task1_digital_economy.entropy_weight import (
    coupling_coordination_degree, classify_coordination, scenario_prediction,
)

# ============================================================
# Part 1: 面板门槛回归 + Bootstrap P值 (Hansen, 1999)
# ============================================================

def panel_threshold_bootstrap(
    df, y_col, x_cols, threshold_var, control_cols=None,
    id_col="province", n_bootstrap=300, trim_pct=0.05, seed=42,
):
    """
    面板门槛回归 + Bootstrap 检验
    
    Returns: gamma, beta_low, beta_high, F_stat, p_value, n_low, n_high
    """
    rng = np.random.RandomState(seed)
    control_cols = control_cols or []
    
    # 数据准备
    q = df[threshold_var].values
    y = df[y_col].values
    X_core = df[x_cols].values
    X_ctrl = df[control_cols].values if control_cols else np.zeros((len(df), 0))
    X_all = np.hstack([X_core, X_ctrl])
    
    mask = ~(np.isnan(y) | np.isnan(q) | np.any(np.isnan(X_all), axis=1))
    y, q, X_all, X_core, X_ctrl = y[mask], q[mask], X_all[mask], X_core[mask], \
        X_ctrl[mask] if control_cols else np.zeros((mask.sum(), 0))
    ids = df[id_col].values[mask]
    n = len(y)
    
    # Within transformation
    df_w = pd.DataFrame({"y": y, "q": q, "id": ids})
    for j in range(X_all.shape[1]):
        df_w[f"x{j}"] = X_all[:, j]
    
    gm = df_w.groupby("id").transform("mean")
    y_dm = df_w["y"].values - gm["y"].values
    X_dm = np.column_stack([df_w[f"x{j}"].values - gm[f"x{j}"].values
                             for j in range(X_all.shape[1])])
    q_dm = df_w["q"].values - gm["q"].values
    
    # 网格搜索最优门槛
    q_sorted = np.sort(np.unique(q_dm))
    lo, hi = int(len(q_sorted)*trim_pct), int(len(q_sorted)*(1-trim_pct))
    candidates = q_sorted[lo:hi]
    
    best_rss, best_gamma = np.inf, None
    for gamma in candidates:
        I = (q_dm <= gamma).astype(float).reshape(-1, 1)
        X_aug = np.hstack([X_core * (1-I), X_core * I, X_ctrl])
        try:
            beta = np.linalg.lstsq(X_aug, y_dm, rcond=None)[0]
            rss = np.sum((y_dm - X_aug @ beta)**2)
            if rss < best_rss:
                best_rss, best_gamma = rss, gamma
        except np.linalg.LinAlgError:
            continue
    
    if best_gamma is None:
        return {"status": "failed"}
    
    # 最终估计
    I = (q_dm <= best_gamma).astype(float).reshape(-1, 1)
    X_aug = np.hstack([X_core*(1-I), X_core*I, X_ctrl])
    beta = np.linalg.lstsq(X_aug, y_dm, rcond=None)[0]
    rss_full = np.sum((y_dm - X_aug@beta)**2)
    
    # 线性模型 (H₀: 无门槛)
    X_linear = np.hstack([X_core, X_ctrl])
    beta_lin = np.linalg.lstsq(X_linear, y_dm, rcond=None)[0]
    rss_linear = np.sum((y_dm - X_linear@beta_lin)**2)
    
    F_stat = n * (rss_linear - rss_full) / (rss_full + 1e-10)
    
    # Bootstrap P值
    m_core = X_core.shape[1]
    y_hat = X_linear @ beta_lin
    resid = y_dm - y_hat
    resid_centered = resid - resid.mean()
    
    F_boot = np.zeros(n_bootstrap)
    for b in range(n_bootstrap):
        e_star = resid_centered[rng.choice(n, n, replace=True)]
        y_star = y_hat + e_star
        
        best_rss_b = np.inf
        for gamma in candidates:
            Ib = (q_dm <= gamma).astype(float).reshape(-1, 1)
            Xb = np.hstack([X_core*(1-Ib), X_core*Ib, X_ctrl])
            try:
                bb = np.linalg.lstsq(Xb, y_star, rcond=None)[0]
                rss_b = np.sum((y_star - Xb@bb)**2)
                if rss_b < best_rss_b:
                    best_rss_b = rss_b
            except np.linalg.LinAlgError:
                continue
        rss_lin_b = np.sum((y_star - X_linear@np.linalg.lstsq(X_linear, y_star, rcond=None)[0])**2)
        F_boot[b] = n * (rss_lin_b - best_rss_b) / (best_rss_b + 1e-10)
    
    p_value = np.mean(F_boot >= F_stat)
    
    n_low = int(np.sum(q_dm <= best_gamma))
    
    return {
        "gamma": float(best_gamma),
        "beta_low": beta[:m_core].tolist(),
        "beta_high": beta[m_core:2*m_core].tolist(),
        "F_stat": float(F_stat),
        "p_value": float(p_value),
        "n_obs": n, "n_low": n_low, "n_high": n - n_low,
        "n_bootstrap": n_bootstrap,
        "status": "ok",
    }

# ============================================================
# Part 2: XGBoost + SHAP 非线性分析
# ============================================================

def build_xgb_panel_features(df, y_col, id_col="province", year_col="year"):
    """
    面板特征工程: Expanding Window Target Encoding + 时序特征
    所有NaN保留, 利用XGBoost的稀疏感知分裂
    """
    df = df.sort_values([id_col, year_col]).copy()
    feature_cols = [c for c in df.columns
                    if c not in (y_col, id_col, year_col, "province_name")
                    and df[c].dtype in ('float64', 'int64', 'float32', 'int32')]
    
    # Expanding window mean (防泄漏)
    df["prov_eff_expanding"] = np.nan
    for prov in df[id_col].unique():
        mask = df[id_col] == prov
        idx = df.loc[mask].index
        vals = df.loc[mask, y_col].values.copy()
        cumsum = np.cumsum(np.nan_to_num(vals, nan=0.0))
        counts = np.maximum(np.arange(1, len(vals)+1), 1)
        em = cumsum / counts
        # shift: t期用t-1期前的均值
        em_shifted = np.roll(em, 1)
        em_shifted[0] = np.nan
        df.loc[idx, "prov_eff_expanding"] = em_shifted
    
    # 区域 expanding mean
    if "region" not in df.columns:
        from config import REGION_MAP
        df["region"] = df[id_col].map(REGION_MAP)
    df["region_eff_expanding"] = np.nan
    for reg in df["region"].dropna().unique():
        mask = df["region"] == reg
        df_reg = df.loc[mask].sort_values([id_col, year_col])
        for yr in sorted(df_reg[year_col].unique()):
            yr_mask = df_reg[year_col] < yr
            if yr_mask.sum() > 0:
                mean_val = df_reg.loc[yr_mask, y_col].mean()
                idx = df_reg[df_reg[year_col] == yr].index
                df.loc[idx, "region_eff_expanding"] = mean_val
    
    # 时序特征 (NaN保留)
    df["year_trend"] = df[year_col] - 2010
    
    digital_col = "digital_index" if "digital_index" in df.columns else "D15"
    if digital_col in df.columns:
        df["digital_lag1"] = df.groupby(id_col)[digital_col].shift(1)
        df["digital_growth"] = df.groupby(id_col)[digital_col].pct_change()
        df["digital_ma3"] = df.groupby(id_col)[digital_col].transform(
            lambda x: x.rolling(3, min_periods=1).mean()
        ).where(df.groupby(id_col)[digital_col].transform(
            lambda x: x.rolling(3, min_periods=3).count()
        ) >= 3, np.nan)
    
    # 丢掉不再需要的列
    drop_cols = ["region"]
    df = df.drop(columns=[c for c in drop_cols if c in df.columns])
    
    return df

def train_xgb_shap(df, feature_cols, y_col, n_estimators=200, max_depth=5,
                   learning_rate=0.05, subsample=0.8, seed=42):
    """训练XGBoost并计算SHAP值"""
    X = df[feature_cols].values
    y = df[y_col].values
    mask = ~np.isnan(y)
    X, y = X[mask], y[mask]
    
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.2, random_state=seed
    )
    
    model = xgb.XGBRegressor(
        n_estimators=n_estimators, max_depth=max_depth,
        learning_rate=learning_rate, subsample=subsample,
        random_state=seed, n_jobs=-1,
        missing=np.nan,  # 稀疏感知分裂
        tree_method='hist',
    )
    model.fit(X_train, y_train, eval_set=[(X_test, y_test)], verbose=False)
    
    y_pred_train = model.predict(X_train)
    y_pred_test = model.predict(X_test)
    
    r2_tr = r2_score(y_train, y_pred_train)
    r2_te = r2_score(y_test, y_pred_test)
    rmse_te = np.sqrt(mean_squared_error(y_test, y_pred_test))
    
    # SHAP
    explainer = shap.TreeExplainer(model)
    shap_values = explainer.shap_values(X_test)
    
    return {
        "model": model, "explainer": explainer,
        "shap_values": shap_values, "X_test": X_test,
        "feature_names": feature_cols,
        "r2_train": round(r2_tr, 4), "r2_test": round(r2_te, 4),
        "rmse_test": round(rmse_te, 4),
    }

def shap_dimension_report(shap_result, indicator_groups, n_top=10):
    """
    按维度聚合SHAP值，输出"数字基础设施贡献 +15%"这类结论
    """
    shap_vals = shap_result["shap_values"]
    names = shap_result["feature_names"]
    
    mean_abs_shap = np.abs(shap_vals).mean(axis=0)
    feature_importance = sorted(zip(names, mean_abs_shap), key=lambda x: -x[1])
    
    report = {"top_features": feature_importance[:n_top], "dimension_shap": {}}
    
    for dim, codes in indicator_groups.items():
        dim_shap = 0.0
        for code in codes:
            if code in names:
                idx = names.index(code)
                dim_shap += shap_vals[:, idx].mean()
        report["dimension_shap"][dim] = round(float(dim_shap), 6)
    
    return report

# ============================================================
# Part 3: 自回归滚动预测
# ============================================================

def autoregressive_forecast(model, prov_df, feature_order, scenario_growth,
                            digital_col="digital_index", start_year=2022, steps=5):
    """
    Teacher-Forcing → Autoregressive 滚动预测
    prov_df: 单省历史数据, 按年份排序, 最后一行为2021
    """
    digital_hist = prov_df[digital_col].tolist()
    state = prov_df.iloc[-1].to_dict()
    records = []
    
    for yr in range(start_year, start_year + steps):
        last_digital = state.get(digital_col, digital_hist[-1])
        new_digital = last_digital * (1 + scenario_growth)
        digital_hist.append(new_digital)
        
        feat = state.copy()
        feat["year"] = yr
        feat["year_trend"] = yr - 2010
        feat[digital_col] = new_digital
        feat["digital_lag1"] = last_digital
        feat["digital_growth"] = scenario_growth
        feat["digital_ma3"] = np.mean(digital_hist[-3:])
        # Expanding mean保持2021年静态, 防止未来信息泄露
        
        X_pred = pd.DataFrame([feat])
        avail = [c for c in feature_order if c in X_pred.columns]
        # 缺失的特征用0填充(静态假设: 非数字经济指标保持2021水平)
        X_input = np.zeros((1, len(feature_order)))
        for j, fname in enumerate(feature_order):
            if fname in X_pred.columns:
                X_input[0, j] = X_pred[fname].values[0]
        pred_eff = model.predict(X_input)[0]
        feat["predicted_efficiency"] = pred_eff
        records.append(feat)
        state = feat
    
    return pd.DataFrame(records)

# ============================================================
# Part 4: 耦合协调度 + 情景预测
# ============================================================

def calculate_coordination_panel(df, u1_col="digital_index", u2_col="efficiency"):
    records = []
    for _, row in df.iterrows():
        U1, U2 = row[u1_col], row[u2_col]
        if pd.isna(U1) or pd.isna(U2): continue
        C, T, D = coupling_coordination_degree(np.array([U1]), np.array([U2]))
        grade, gtype = classify_coordination(float(D[0]))
        records.append({
            "year": int(row["year"]), "province": row["province"],
            "U1_digital": round(float(U1), 4),
            "U2_carbon_efficiency": round(float(U2), 4),
            "coupling_C": round(float(C[0]), 4),
            "coordination_T": round(float(T[0]), 4),
            "coordination_D": round(float(D[0]), 4),
            "grade": grade, "grade_type": gtype,
        })
    return pd.DataFrame(records)

def run_scenario_forecast(model, df_hist, feature_order, digital_col="digital_index",
                          forecast_years=None, scenario_growths=None):
    if forecast_years is None:
        forecast_years = [2022, 2023, 2024, 2025, 2026]
    if scenario_growths is None:
        scenario_growths = {"低速发展": 0.03, "中速发展": 0.06, "高速发展": 0.10}
    
    provinces = df_hist["province"].unique()
    records = []
    for prov in provinces:
        df_p = df_hist[df_hist["province"] == prov].sort_values("year")
        if len(df_p) < 3: continue
        for sname, rate in scenario_growths.items():
            df_pred = autoregressive_forecast(
                model, df_p, feature_order, rate, digital_col,
                forecast_years[0], len(forecast_years)
            )
            for _, row in df_pred.iterrows():
                U1 = row[digital_col]
                U2 = row["predicted_efficiency"]
                C, T, D = coupling_coordination_degree(np.array([U1]), np.array([U2]))
                grade, _ = classify_coordination(float(D[0]))
                records.append({
                    "year": int(row["year"]), "province": prov,
                    "scenario": sname,
                    "digital_index_forecast": round(float(U1), 4),
                    "efficiency_forecast": round(float(U2), 4),
                    "coordination_D_forecast": round(float(D[0]), 4),
                    "grade_forecast": grade,
                })
    return pd.DataFrame(records)

if __name__ == "__main__":
    np.random.seed(123)
    n_p, n_t = 29, 11
    df_test = pd.DataFrame({
        "province": np.repeat([f"P{i}" for i in range(n_p)], n_t),
        "year": np.tile(range(2011, 2022), n_p),
        "digital_index": np.random.rand(n_p*n_t)*0.8+0.1,
        "efficiency": np.random.rand(n_p*n_t)*0.5+0.3,
        "urbanization": np.random.rand(n_p*n_t)*60+30,
    })
    res = panel_threshold_bootstrap(
        df_test, "efficiency", ["digital_index"], "digital_index",
        control_cols=["urbanization"], n_bootstrap=100
    )
    print("Bootstrap门槛:", {k: v for k, v in res.items() if k != "status"})
