"""
任务二 — 农业碳排放总量测算与碳排放效率评估
============================================
1. 碳排放总量：E = Σ(T_i × δ_i)，六大碳源，双轨报告 C + CO₂e
2. 碳排放效率：Global-SBM 全局前沿面(时序可比)
"""

import numpy as np
import pandas as pd
from dataclasses import dataclass
from typing import Dict, Tuple, Optional
from scipy.optimize import linprog

from config import CARBON_COEFFICIENTS, YEARS, PROVINCES_29

# ============================================================
# Part 1: 碳排放总量测算
# ============================================================

@dataclass
class CarbonSource:
    name: str
    coeff: float
    coeff_unit: str
    data_unit: str
    source_ref: str
    convert_factor: float = 1.0

CARBON_SOURCES = [
    CarbonSource("化肥", 0.8956, "kg C/kg", "万吨", "West & ORNL", 1e7),
    CarbonSource("农药", 4.9341, "kg C/kg", "吨", "ORNL", 1000),
    CarbonSource("农膜", 5.18, "kg C/kg", "吨", "IREEA(南京农大)", 1000),
    CarbonSource("柴油", 0.5927, "kg C/kg", "万吨", "IPCC", 1e7),
    CarbonSource("翻耕", 312.6, "kg C/km²", "千公顷", "IABCR,CAS", 10.0),
    CarbonSource("灌溉", 20.476, "kg C/hm²", "千公顷", "Dubey;田云修正", 1000.0),
]

def calculate_single_carbon(data_amount: float, src: CarbonSource) -> float:
    amount_kg = data_amount * src.convert_factor
    return amount_kg * src.coeff / 1e7

def carbon_to_co2e(carbon_c: float) -> float:
    """纯碳(C) → 二氧化碳当量(CO₂e), ×44/12"""
    return carbon_c * 44.0 / 12.0

def calculate_total_carbon(data_dict: Dict[str, float]) -> Tuple[float, Dict[str, float]]:
    detail = {}
    total = 0.0
    for src in CARBON_SOURCES:
        amount = data_dict.get(src.name, 0)
        if pd.isna(amount): amount = 0
        e_i = calculate_single_carbon(amount, src)
        detail[src.name] = e_i
        total += e_i
    return total, detail

def calculate_carbon_panel(df_raw: pd.DataFrame) -> pd.DataFrame:
    name_map = {
        "化肥_万吨": "化肥", "农药_吨": "农药", "农膜_吨": "农膜",
        "柴油_万吨": "柴油", "播种面积_千公顷": "翻耕", "灌溉面积_千公顷": "灌溉",
    }
    records = []
    for _, row in df_raw.iterrows():
        data = {cname: row.get(col, 0) for col, cname in name_map.items()}
        total, detail = calculate_total_carbon(data)
        rec = {"year": int(row["year"]), "province": row["province"],
               "carbon_total_C": round(total, 4)}
        for sn, val in detail.items():
            rec[f"carbon_{sn}_C"] = round(val, 4)
            rec[f"carbon_{sn}_CO2e"] = round(carbon_to_co2e(val), 2)
        rec["carbon_total_CO2e"] = round(carbon_to_co2e(total), 2)
        records.append(rec)
    return pd.DataFrame(records)

# ============================================================
# Part 2: Global-SBM (Tone, 2001) — 全局前沿面
# ============================================================

def _build_sbm_matrices(X_all, Yg_all, Yb_all, x0, yg0, yb0):
    """Charnes-Cooper LP. 变量: Λ[0:N-1], t[N], S⁻[N+1], Sᵍ[N+2], Sᵇ[N+3]"""
    N = len(X_all)
    n_vars = N + 4
    
    c = np.zeros(n_vars)
    c[N] = 1.0
    c[N + 1] = -1.0 / max(x0, 1e-6)
    
    A_eq = np.zeros((4, n_vars))
    b_eq = np.zeros(4)
    
    A_eq[0, N] = 1.0
    A_eq[0, N+2] = 1.0 / (2.0 * max(yg0, 1e-6))
    A_eq[0, N+3] = 1.0 / (2.0 * max(yb0, 1e-6))
    b_eq[0] = 1.0
    
    A_eq[1, :N] = X_all.flatten()
    A_eq[1, N] = -x0
    A_eq[1, N+1] = 1.0
    b_eq[1] = 0.0
    
    A_eq[2, :N] = Yg_all.flatten()
    A_eq[2, N] = -yg0
    A_eq[2, N+2] = -1.0
    b_eq[2] = 0.0
    
    A_eq[3, :N] = Yb_all.flatten()
    A_eq[3, N] = -yb0
    A_eq[3, N+3] = 1.0
    b_eq[3] = 0.0
    
    return c, A_eq, b_eq

def global_sbm_efficiency(inputs, desirable, undesirable):
    """所有DMU共享同一全局前沿面，时序严格可比"""
    N = inputs.shape[0]
    X = inputs.reshape(N, -1)
    Yg = desirable.reshape(N, -1)
    Yb = undesirable.reshape(N, -1)
    n_vars = N + 4
    eff = np.zeros(N)
    
    for k in range(N):
        x0, yg0, yb0 = float(X[k,0]), float(Yg[k,0]), float(Yb[k,0])
        c, A_eq, b_eq = _build_sbm_matrices(X, Yg, Yb, x0, yg0, yb0)
        res = linprog(c, A_eq=A_eq, b_eq=b_eq,
                      bounds=[(0,None)]*n_vars, method='highs')
        if res.success:
            eff[k] = max(0.0, min(1.0, res.fun))
        else:
            eff[k] = _sbm_fallback(x0, yg0, yb0, X, Yg, Yb)
    return eff

def _sbm_fallback(x0, yg0, yb0, X, Yg, Yb):
    s_in = max(0, 1 - x0/(X.mean()+1e-8))
    s_g = max(0, 1 - yg0/(Yg.max()+1e-8))
    s_b = max(0, yb0/(Yb.min()+1e-8)-1)
    return max(0.01, min(1.0, (1-s_in)/(1+(s_g+s_b)/2+1e-8)))

# ============================================================
# Part 3: 效率面板
# ============================================================

def calculate_efficiency_panel(inputs, desirable, undesirable, years, provinces):
    N = inputs.shape[0]
    eff = global_sbm_efficiency(inputs, desirable, undesirable)
    records = []
    for j in range(N):
        c = float(inputs[j,0])
        records.append({
            "year": int(years[j]), "province": str(provinces[j]),
            "efficiency": round(float(eff[j]), 6),
            "carbon_total_C": round(c, 2),
            "carbon_total_CO2e": round(carbon_to_co2e(c), 2),
        })
    return pd.DataFrame(records)

if __name__ == "__main__":
    test = {"化肥":300,"农药":50000,"农膜":60000,"柴油":100,"翻耕":5000,"灌溉":3000}
    total, detail = calculate_total_carbon(test)
    print(f"碳排放: {total:.2f} 万吨 C = {carbon_to_co2e(total):.2f} 万吨 CO₂e")
    for k,v in detail.items():
        print(f"  {k}: {v:.2f} 万吨 C ({v/total*100:.1f}%)")
