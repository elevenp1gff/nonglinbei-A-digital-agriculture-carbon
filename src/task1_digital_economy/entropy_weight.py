"""
任务一 — 农村数字经济发展水平综合评价
========================================
方法：熵权法 (Entropy Weight Method)
从四大维度构建指标体系 → 赋权 → 综合指数
"""

import numpy as np
import pandas as pd
from typing import List, Dict, Tuple, Optional
from dataclasses import dataclass, field


# ============================================================
# 指标体系定义
# ============================================================

@dataclass
class Indicator:
    """单个指标定义"""
    code: str          # 指标代码
    name: str          # 指标中文名
    dimension: str     # 所属维度
    direction: str     # "positive" (越大越好) 或 "negative" (越小越好)
    weight: float = 0.0  # 熵权法赋权结果
    data_source: str = ""  # 数据来源备注

    def __post_init__(self):
        if self.direction not in ("positive", "negative"):
            raise ValueError(f"direction must be 'positive' or 'negative', got '{self.direction}'")


# 四大维度指标体系（完整19个指标）
DIGITAL_ECONOMY_INDICATORS = [
    # --- 维度一：数字经济发展基础 ---
    Indicator("D01", "农村用电量（亿千瓦时）", "数字经济发展基础", "positive",
              data_source="《中国农村统计年鉴》3-8"),
    Indicator("D02", "平均每一邮政网点服务人口（万人）", "数字经济发展基础", "negative",
              data_source="《中国统计年鉴》16-35"),
    Indicator("D03", "农村居民交通通信支出（元/人）", "数字经济发展基础", "positive",
              data_source="《中国统计年鉴》6-21"),
    Indicator("D04", "城镇化率（%）", "数字经济发展基础", "positive",
              data_source="《中国统计年鉴》2-6"),

    # --- 维度二：农村数字基础设施建设 ---
    Indicator("D05", "光缆线路长度（公里）", "农村数字基础设施建设", "positive",
              data_source="《中国统计年鉴》16-33"),
    Indicator("D06", "农村互联网宽带接入用户（万户）", "农村数字基础设施建设", "positive",
              data_source="《中国统计年鉴》16-36"),
    Indicator("D07", "数字普惠金融覆盖广度指数", "农村数字基础设施建设", "positive",
              data_source="北大数字金融研究中心"),

    # --- 维度三：农业数字化产业发展 ---
    Indicator("D08", "农业数字技术投入（亿元）", "农业数字化产业发展", "positive",
              data_source="《中国统计年鉴》20-7"),
    Indicator("D09", "信息技术服务收入（亿元）", "农业数字化产业发展", "positive",
              data_source="《中国统计年鉴》16-37"),
    Indicator("D10", "融合产业产出水平（%）", "农业数字化产业发展", "positive",
              data_source="农林牧渔专业及辅助性活动产值/农林牧渔业总产值"),
    Indicator("D11", "电子商务销售额（亿元）", "农业数字化产业发展", "positive",
              data_source="《中国统计年鉴》16-39"),

    # --- 维度四：农村数字技术应用水平 ---
    Indicator("D12", "数字普惠金融使用深度指数", "农村数字技术应用水平", "positive",
              data_source="北大数字金融研究中心"),
    Indicator("D13", "数字普惠金融数字化程度指数", "农村数字技术应用水平", "positive",
              data_source="北大数字金融研究中心"),
    Indicator("D14", "淘宝村数量（个）", "农村数字技术应用水平", "positive",
              data_source="阿里研究院"),
    Indicator("D15", "数字普惠金融总指数", "农村数字技术应用水平", "positive",
              data_source="北大数字金融研究中心"),
    # 补充指标：可根据数据可得性增减
    Indicator("D16", "支付业务指数", "农村数字技术应用水平", "positive",
              data_source="北大数字金融研究中心"),
    Indicator("D17", "信贷业务指数", "农村数字技术应用水平", "positive",
              data_source="北大数字金融研究中心"),
    Indicator("D18", "保险业务指数", "农村数字技术应用水平", "positive",
              data_source="北大数字金融研究中心"),
    Indicator("D19", "投资业务指数", "农村数字技术应用水平", "positive",
              data_source="北大数字金融研究中心"),
]

DIMENSIONS = [
    "数字经济发展基础",
    "农村数字基础设施建设",
    "农业数字化产业发展",
    "农村数字技术应用水平",
]


# ============================================================
# 数据预处理
# ============================================================

def normalize_matrix(X: np.ndarray, directions: List[str]) -> np.ndarray:
    """
    极差标准化（Min-Max Normalization）
    
    正向指标: x' = (x - min) / (max - min)
    负向指标: x' = (max - x) / (max - min)
    
    为避免 0 值影响对数运算，平移 ε = 1e-6
    """
    n, m = X.shape
    X_norm = np.zeros_like(X, dtype=np.float64)
    eps = 1e-6

    for j in range(m):
        col = X[:, j].astype(np.float64)
        col_min = np.nanmin(col)
        col_max = np.nanmax(col)
        denom = col_max - col_min

        if denom < eps:
            X_norm[:, j] = 0.5
            continue

        if directions[j] == "positive":
            X_norm[:, j] = (col - col_min) / denom
        else:
            X_norm[:, j] = (col_max - col) / denom

    return X_norm + eps


# ============================================================
# 熵权法核心算法
# ============================================================

def entropy_weight_method(
    X: np.ndarray,
    directions: List[str],
) -> Tuple[np.ndarray, np.ndarray, np.ndarray]:
    """
    熵权法计算指标权重
    
    Parameters
    ----------
    X : (n_samples, m_indicators) 原始数据矩阵
    directions : 各指标方向列表
    
    Returns
    -------
    weights : (m,) 指标权重，Σw = 1
    scores : (n,) 综合得分
    P : (n, m) 比重矩阵
    """
    n, m = X.shape

    # Step 1: 数据标准化
    X_norm = normalize_matrix(X, directions)

    # Step 2: 计算比重 p_ij
    col_sums = X_norm.sum(axis=0)
    P = X_norm / col_sums  # (n, m)

    # Step 3: 计算熵值 e_j
    # e_j = -k Σ p_ij ln(p_ij), k = 1/ln(n)
    k = 1.0 / np.log(n) if n > 1 else 1.0
    e = np.zeros(m)
    for j in range(m):
        p_col = P[:, j]
        # 忽略 p=0 的项 (p*ln(p) → 0)
        mask = p_col > 0
        e[j] = -k * np.sum(p_col[mask] * np.log(p_col[mask]))

    # Step 4: 计算差异系数 g_j = 1 - e_j
    g = 1.0 - e

    # Step 5: 计算权重 w_j = g_j / Σ g_j
    weights = g / g.sum()

    # Step 6: 计算综合得分 S_i = Σ w_j × p'_ij
    # 使用标准化后的值计算得分
    scores = X_norm @ weights

    return weights, scores, P


def evaluate_digital_economy(
    df_data: pd.DataFrame,
    indicator_list: List[Indicator] = DIGITAL_ECONOMY_INDICATORS,
) -> pd.DataFrame:
    """
    从面板数据计算数字经济综合指数
    
    Parameters
    ----------
    df_data : DataFrame
        包含 year, province 及各指标列的面板数据
    indicator_list : 指标体系
    
    Returns
    -------
    df_index : DataFrame
        包含 year, province, digital_index, dim_1~4 维度得分
    """
    # 提取指标列
    indicator_codes = [ind.code for ind in indicator_list]
    available_codes = [c for c in indicator_codes if c in df_data.columns]

    if len(available_codes) < 5:
        raise ValueError(f"可用指标不足: {len(available_codes)}/{len(indicator_codes)}")

    # 过滤可用指标
    active_indicators = [ind for ind in indicator_list if ind.code in available_codes]
    directions = [ind.direction for ind in active_indicators]
    indicator_names = [ind.name for ind in active_indicators]

    # 构建数据矩阵
    X = df_data[available_codes].values.astype(np.float64)

    # 处理缺失值：列均值填充
    col_means = np.nanmean(X, axis=0)
    nan_mask = np.isnan(X)
    X[nan_mask] = np.take(col_means, np.where(nan_mask)[1])

    # 熵权法
    weights, scores, P = entropy_weight_method(X, directions)

    # 将权重写回指标
    ind_lookup = {ind.code: ind for ind in indicator_list}
    for code, w in zip(available_codes, weights):
        if code in ind_lookup:
            ind_lookup[code].weight = round(float(w), 4)

    # 计算各维度得分
    dim_scores = {}
    for dim_name in DIMENSIONS:
        dim_codes = [ind.code for ind in active_indicators if ind.dimension == dim_name]
        if dim_codes:
            dim_indices = [available_codes.index(c) for c in dim_codes]
            dim_w = weights[dim_indices]
            dim_w = dim_w / dim_w.sum()
            dim_scores[dim_name] = X[:, dim_indices] @ dim_w

    # 组装结果
    df_result = df_data[["year", "province"]].copy()
    df_result["digital_index"] = scores
    for dim_name, dim_score in dim_scores.items():
        col_name = dim_name.replace("农村", "").replace("农业", "")
        df_result[f"dim_{col_name}"] = dim_score

    return df_result, active_indicators, weights


def get_weight_summary(indicators: List[Indicator]) -> pd.DataFrame:
    """生成权重汇总表"""
    records = []
    for ind in indicators:
        records.append({
            "维度": ind.dimension,
            "指标代码": ind.code,
            "指标名称": ind.name,
            "方向": "正向" if ind.direction == "positive" else "负向",
            "权重": ind.weight,
        })
    return pd.DataFrame(records)


# ============================================================
# 耦合协调度（供任务三使用）
# ============================================================

def coupling_coordination_degree(U1: np.ndarray, U2: np.ndarray) -> Tuple[np.ndarray, np.ndarray, np.ndarray]:
    """
    计算两个系统的耦合协调度
    
    耦合度 C = 2 × √(U1 × U2) / (U1 + U2)
    协调指数 T = α·U1 + β·U2  (默认 α=β=0.5)
    耦合协调度 D = √(C × T)
    
    Parameters
    ----------
    U1 : 系统1得分 (数字经济发展指数)
    U2 : 系统2得分 (碳排放效率)
    
    Returns
    -------
    C : 耦合度
    T : 协调指数
    D : 耦合协调度
    """
    eps = 1e-8
    U1 = np.asarray(U1, dtype=np.float64)
    U2 = np.asarray(U2, dtype=np.float64)

    # 耦合度
    numerator = 2.0 * np.sqrt(U1 * U2)
    denominator = U1 + U2
    C = np.where(denominator > eps, numerator / denominator, 0.0)
    C = np.clip(C, 0, 1)

    # 协调指数 (α = β = 0.5)
    T = 0.5 * U1 + 0.5 * U2

    # 耦合协调度
    D = np.sqrt(C * T)

    return C, T, D


def classify_coordination(D: float) -> Tuple[str, str]:
    """
    耦合协调度等级划分（十级标准）
    
    Returns
    -------
    grade : 协调等级
    type_str : 协调类型
    """
    if D >= 0.90:
        return "优质协调", "协调发展类"
    elif D >= 0.80:
        return "良好协调", "协调发展类"
    elif D >= 0.70:
        return "中级协调", "协调发展类"
    elif D >= 0.60:
        return "初级协调", "过渡发展类"
    elif D >= 0.50:
        return "勉强协调", "过渡发展类"
    elif D >= 0.40:
        return "濒临失调", "过渡发展类"
    elif D >= 0.30:
        return "轻度失调", "失调衰退类"
    elif D >= 0.20:
        return "中度失调", "失调衰退类"
    elif D >= 0.10:
        return "严重失调", "失调衰退类"
    else:
        return "极度失调", "失调衰退类"


# ============================================================
# 情景预测（任务三子任务2）
# ============================================================

def scenario_prediction(
    historical: np.ndarray,
    growth_rates: Dict[str, float],
    n_forecast: int = 5,
) -> Dict[str, np.ndarray]:
    """
    多情景趋势预测
    
    Parameters
    ----------
    historical : 历史数据序列
    growth_rates : {"低速": 0.03, "中速": 0.06, "高速": 0.10}
    n_forecast : 预测期数
    
    Returns
    -------
    scenarios : {"低速": array, "中速": array, "高速": array}
    """
    last_value = historical[-1]
    scenarios = {}

    for name, rate in growth_rates.items():
        future = [last_value]
        for _ in range(n_forecast):
            future.append(future[-1] * (1 + rate))
        scenarios[name] = np.array(future[1:])  # 不含初始值

    return scenarios


if __name__ == "__main__":
    # 单元测试：熵权法
    np.random.seed(42)
    n, m = 50, 5
    X_test = np.random.rand(n, m) * 100
    directions = ["positive", "positive", "negative", "positive", "negative"]

    w, s, P = entropy_weight_method(X_test, directions)
    print(f"权重: {np.round(w, 4)}, 总和={w.sum():.4f}")
    print(f"得分: min={s.min():.3f}, max={s.max():.3f}, mean={s.mean():.3f}")

    # 耦合协调度测试
    U1 = np.random.rand(30)
    U2 = np.random.rand(30) * 0.8
    C, T, D = coupling_coordination_degree(U1, U2)
    print(f"\n耦合度: min={C.min():.3f}, max={C.max():.3f}")
    print(f"耦合协调度: min={D.min():.3f}, max={D.max():.3f}")
    for d_val in [0.95, 0.75, 0.55, 0.35, 0.15]:
        grade, typ = classify_coordination(d_val)
        print(f"  D={d_val:.2f} → {grade} ({typ})")
