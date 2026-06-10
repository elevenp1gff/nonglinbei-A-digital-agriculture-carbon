"""
主控脚本 — 农林杯A题完整流程
=============================
运行顺序：数据加载 → 任务一 → 任务二 → 任务三 → 论文生成
"""
import sys
import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt

# 将 src 加入路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from config import (
    DATA_RAW, DATA_PROCESSED, FIG_DIR, TAB_DIR, YEARS, PROVINCES_29,
    REGION_MAP, CARBON_COEFFICIENTS,
)
from task1_digital_economy.entropy_weight import (
    evaluate_digital_economy, get_weight_summary,
    DIGITAL_ECONOMY_INDICATORS, DIMENSIONS,
)
from task2_carbon.carbon_emission import (
    calculate_carbon_panel, calculate_efficiency_panel, carbon_to_co2e,
    CARBON_SOURCES, calculate_total_carbon,
)
from task3_coordination.coordination_model import (
    panel_threshold_bootstrap, build_xgb_panel_features, train_xgb_shap,
    shap_dimension_report, autoregressive_forecast,
    calculate_coordination_panel, run_scenario_forecast,
)
from utils.plot_utils import (
    line_plot_ts, bar_plot_comparison, heatmap, scatter_with_fit,
)
from utils.paper_builder import build_paper


# ============================================================
# Step 0: 数据加载
# ============================================================

def load_data():
    """
    从 processed 目录加载预处理后的面板数据
    如数据尚未处理，将尝试从 raw 目录读取并预处理
    """
    processed_path = DATA_PROCESSED / "panel_data.csv"
    
    if processed_path.exists():
        print(f"[数据] 从缓存加载: {processed_path}")
        return pd.read_csv(processed_path)
    
    # 尝试从 raw 目录读取
    raw_files = list(DATA_RAW.glob("*.xlsx")) + list(DATA_RAW.glob("*.csv"))
    if not raw_files:
        print("[警告] raw 目录无数据文件，将生成模拟数据用于框架测试")
        return _generate_mock_data()
    
    # 读取第一个数据文件
    f = raw_files[0]
    if f.suffix == ".xlsx":
        df = pd.read_excel(f)
    else:
        df = pd.read_csv(f, encoding="utf-8")
    
    # 预处理：标准化列名、筛选年份/省份
    df = preprocess_data(df)
    df.to_csv(processed_path, index=False, encoding="utf-8-sig")
    
    return df


def preprocess_data(df: pd.DataFrame) -> pd.DataFrame:
    """数据预处理"""
    # 标准化年份和省份列名
    rename_map = {}
    for col in df.columns:
        cl = col.lower().strip()
        if "year" in cl or "年份" in col:
            rename_map[col] = "year"
        elif "province" in cl or "省份" in col or "地区" in col:
            rename_map[col] = "province"
    df = df.rename(columns=rename_map)
    
    if "year" not in df.columns:
        raise ValueError("数据中未找到 year/年份 列")
    if "province" not in df.columns:
        raise ValueError("数据中未找到 province/省份 列")
    
    # 筛选年份
    df = df[df["year"].between(YEARS[0], YEARS[-1])]
    
    # 筛选 29 省
    df = df[df["province"].isin(PROVINCES_29)]
    
    return df


def _generate_mock_data() -> pd.DataFrame:
    """生成模拟面板数据（用于框架测试和预演）"""
    np.random.seed(42)
    n = len(YEARS) * len(PROVINCES_29)
    
    records = []
    idx = 0
    for year in YEARS:
        for prov in PROVINCES_29:
            rec = {"year": year, "province": prov}
            
            # 农业基础数据（模拟合理范围）
            rec["化肥_万吨"] = round(np.random.uniform(50, 600), 2)
            rec["农药_吨"] = round(np.random.uniform(2000, 150000), 2)
            rec["农膜_吨"] = round(np.random.uniform(3000, 200000), 2)
            rec["柴油_万吨"] = round(np.random.uniform(10, 200), 2)
            rec["播种面积_千公顷"] = round(np.random.uniform(2000, 15000), 2)
            rec["灌溉面积_千公顷"] = round(np.random.uniform(1000, 8000), 2)
            rec["机械总动力_万千瓦"] = round(np.random.uniform(1000, 12000), 2)
            rec["农村用电量_亿千瓦时"] = round(np.random.uniform(20, 1500), 2)
            rec["农业生产总值_亿元"] = round(np.random.uniform(100, 5000), 2)
            
            # 数字经济指标（模拟）
            rec["D01"] = rec["农村用电量_亿千瓦时"]
            rec["D02"] = round(np.random.uniform(0.5, 5.0), 2)
            rec["D03"] = round(np.random.uniform(500, 3000), 2)
            rec["D04"] = round(np.random.uniform(30, 85), 2)
            rec["D05"] = round(np.random.uniform(10, 300), 2)
            rec["D06"] = round(np.random.uniform(100, 8000), 2)
            rec["D07"] = round(np.random.uniform(50, 350), 2)
            rec["D08"] = round(np.random.uniform(1, 100), 2)
            rec["D09"] = round(np.random.uniform(50, 5000), 2)
            rec["D10"] = round(np.random.uniform(0.01, 0.15), 4)
            rec["D11"] = round(np.random.uniform(100, 50000), 2)
            rec["D12"] = round(np.random.uniform(50, 400), 2)
            rec["D13"] = round(np.random.uniform(100, 450), 2)
            rec["D14"] = round(np.random.uniform(0, 500), 0)
            rec["D15"] = round(np.random.uniform(80, 420), 2)
            rec["D16"] = round(np.random.uniform(40, 380), 2)
            rec["D17"] = round(np.random.uniform(30, 350), 2)
            rec["D18"] = round(np.random.uniform(20, 400), 2)
            rec["D19"] = round(np.random.uniform(10, 300), 2)
            
            # 控制变量
            rec["城镇化率"] = round(np.random.uniform(35, 90), 2)
            rec["种植结构"] = round(np.random.uniform(0.3, 0.9), 4)
            rec["农业化学品投入强度"] = round(np.random.uniform(0.1, 1.5), 4)
            
            records.append(rec)
            idx += 1
    
    df = pd.DataFrame(records)
    df.to_csv(DATA_PROCESSED / "panel_data.csv", index=False, encoding="utf-8-sig")
    print(f"[模拟数据] 生成 {len(df)} 行 ({len(YEARS)} 年 × {len(PROVINCES_29)} 省)")
    return df


# ============================================================
# Step 1: 任务一 — 数字经济发展水平测度
# ============================================================

def run_task1(df: pd.DataFrame):
    """数字经济综合评价"""
    print("\n" + "=" * 60)
    print("任务一：农村数字经济发展水平综合评价")
    print("=" * 60)
    
    df_index, indicators, weights = evaluate_digital_economy(df)
    
    # 保存结果
    df_index.to_csv(DATA_PROCESSED / "digital_economy_index.csv", 
                    index=False, encoding="utf-8-sig")
    
    # 权重表
    df_weights = get_weight_summary(indicators)
    df_weights.to_csv(TAB_DIR / "indicator_weights.csv", 
                      index=False, encoding="utf-8-sig")
    
    # 可视化
    _plot_digital_index_timeseries(df_index)
    _plot_dimension_heatmap(df_index)
    
    print(f"  指标数: {len(indicators)}")
    print(f"  综合指数范围: [{df_index['digital_index'].min():.4f}, "
          f"{df_index['digital_index'].max():.4f}]")
    print(f"  权重表已保存至: {TAB_DIR / 'indicator_weights.csv'}")
    
    return df_index


def _plot_digital_index_timeseries(df_index):
    """绘制各省数字经济指数时序图"""
    # 全国平均
    national_mean = df_index.groupby("year")["digital_index"].mean()
    
    line_plot_ts(
        x=YEARS,
        y_list=[national_mean.values],
        labels=["全国均值"],
        title="全国农村数字经济发展综合指数（2015—2021）",
        ylabel="Digital Economy Index",
        filename="fig_digital_index_national",
    )
    
    # 四大区域对比
    df_index["region"] = df_index["province"].map(REGION_MAP)
    for region in ["东部", "中部", "西部", "东北"]:
        region_data = df_index[df_index["region"] == region].groupby("year")["digital_index"].mean()
    
    four_regions = [
        df_index[df_index["region"] == r].groupby("year")["digital_index"].mean().values
        for r in ["东部", "中部", "西部", "东北"]
    ]
    
    line_plot_ts(
        x=YEARS,
        y_list=four_regions,
        labels=["东部", "中部", "西部", "东北"],
        title="四大区域农村数字经济指数时序对比",
        ylabel="Digital Economy Index",
        filename="fig_digital_index_regions",
    )


def _plot_dimension_heatmap(df_index):
    """绘制维度得分热力图"""
    dim_cols = [c for c in df_index.columns if c.startswith("dim_")]
    if not dim_cols:
        return
    
    pivot = df_index.pivot_table(
        values="digital_index", index="province", columns="year", aggfunc="mean"
    )
    
    heatmap(
        data=pivot.values,
        row_labels=pivot.index.tolist(),
        col_labels=[str(int(y)) for y in pivot.columns],
        title="Spatio-temporal Distribution of Digital Economy Index",
        filename="fig_digital_index_heatmap",
    )


# ============================================================
# Step 2: 任务二 — 碳排放测算
# ============================================================

def run_task2(df: pd.DataFrame):
    """碳排放总量与效率测算"""
    print("\n" + "=" * 60)
    print("任务二：农业碳排放总量与效率测算")
    print("=" * 60)
    
    # 2.1 碳排放总量
    df_carbon = calculate_carbon_panel(df)
    df_carbon.to_csv(DATA_PROCESSED / "carbon_emission.csv", 
                     index=False, encoding="utf-8-sig")
    
    carbon_cols = [c for c in df_carbon.columns if c.startswith("carbon_") and c.endswith("_C")]
    carbon_total_all = df_carbon.groupby("year")["carbon_total_C"].sum()
    
    print(f"  全国年均碳排放: {carbon_total_all.mean():.2f} 万吨 C = {carbon_to_co2e(carbon_total_all.mean()):.2f} 万吨 CO2e")
    print(f"  各碳源占比(C):")
    for src in CARBON_SOURCES:
        col = f"carbon_{src.name}_C"
        if col in df_carbon.columns:
            pct = df_carbon[col].sum() / df_carbon["carbon_total_C"].sum() * 100
            print(f"    {src.name}: {pct:.1f}%")
    
    # 可视化
    _plot_carbon_timeseries(df_carbon)
    _plot_carbon_composition(df_carbon)
    
    # 2.2 碳排放效率
    df_eff = _run_efficiency_analysis(df_carbon, df)
    df_eff.to_csv(DATA_PROCESSED / "carbon_efficiency.csv", 
                  index=False, encoding="utf-8-sig")
    
    return df_carbon, df_eff


def _plot_carbon_timeseries(df_carbon):
    """碳排放时序图"""
    national = df_carbon.groupby("year")["carbon_total_C"].sum()
    per_prov = df_carbon.groupby("year")["carbon_total_C"].mean()
    
    line_plot_ts(
        x=YEARS,
        y_list=[national.values, per_prov.values],
        labels=["National Total", "Provincial Average"],
        title="Total Agricultural Carbon Emission (2015-2021)",
        ylabel="Carbon Emission (10⁴ t C)",
        filename="fig_carbon_timeseries",
    )


def _plot_carbon_composition(df_carbon):
    """碳排放结构图"""
    src_names = [s.name for s in CARBON_SOURCES]
    src_cols = [f"carbon_{n}_C" for n in src_names]
    
    available = [c for c in src_cols if c in df_carbon.columns]
    if not available:
        return
    
    totals = [df_carbon[c].sum() for c in available]
    labels = [src_names[i] for i, c in enumerate(src_cols) if c in available]
    
    fig, ax = plt.subplots(figsize=(8, 6))
    colors = ["#1F4E79", "#D4845A", "#3A7D5A", "#6BAED6", "#B8454B", "#BDD7EE"]
    total_sum = sum(totals)
    percentages = [t/total_sum*100 for t in totals]
    wedges, texts = ax.pie(totals, labels=None, colors=colors[:len(totals)],
                           startangle=90, counterclock=False,
                           wedgeprops={"width": 0.35, "edgecolor": "white", "linewidth": 1.5})
    bbox_props = dict(boxstyle="square,pad=0.3", fc="w", ec="none", alpha=0)
    kw = dict(arrowprops=dict(arrowstyle="-", color="gray", linewidth=0.8), bbox=bbox_props, zorder=0, va="center")
    for i, p in enumerate(wedges):
        ang = (p.theta2 - p.theta1)/2. + p.theta1
        y = np.sin(np.deg2rad(ang))
        x = np.cos(np.deg2rad(ang))
        ha = {-1: "right", 1: "left"}[int(np.sign(x))]
        kw["arrowprops"].update({"connectionstyle": f"angle,angleA=0,angleB={ang}"})
        ax.annotate(f"{labels[i]}\n{percentages[i]:.1f}%", xy=(x, y), xytext=(1.25*np.sign(x), 1.25*y),
                    horizontalalignment=ha, fontsize=10, **kw)
    ax.text(0, 0, f"Total Emissions\n{total_sum:,.0f}", ha='center', va='center',
            fontsize=11, fontweight='bold', color='#1F4E79')
    ax.set_title("Carbon Emission Composition by Source", fontsize=12, fontweight="bold", pad=20)
    
    from utils.plot_utils import save_figure
    save_figure(fig, "fig_carbon_composition")


def _run_efficiency_analysis(df_carbon, df_original):
    """碳排放效率 SBM-DEA"""
    # 投入：碳排放总量
    # 期望产出：农业生产总值
    # 非期望产出：碳排放总量（作为非期望产出）
    
    # 合并数据
    df_merged = df_carbon.merge(
        df_original[["year", "province", "农业生产总值_亿元"]],
        on=["year", "province"], how="left"
    )
    
    # 构建矩阵
    mask = df_merged["农业生产总值_亿元"].notna()
    df_valid = df_merged[mask].copy()
    
    if len(df_valid) < 30:
        print("  [警告] 有效样本不足，效率评估跳过")
        return pd.DataFrame()
    
    inputs = df_valid[["carbon_total_C"]].values
    desirable = df_valid[["农业生产总值_亿元"]].values
    undesirable = df_valid[["carbon_total_C"]].values
    
    df_eff = calculate_efficiency_panel(
        inputs, desirable, undesirable,
        df_valid["year"].values,
        df_valid["province"].values,
    )
    
    print(f"  碳排放效率: mean={df_eff['efficiency'].mean():.4f}, "
          f"std={df_eff['efficiency'].std():.4f}")
    print(f"  有效省份数: {(df_eff['efficiency'] >= 0.99).sum()} / {len(df_eff)}")
    
    return df_eff


# ============================================================
# Step 3: 任务三 — 协调机制与预测
# ============================================================

def run_task3(df_index, df_eff):
    """耦合协调度 + Bootstrap门槛 + XGBoost+SHAP + 自回归预测"""
    print("\n" + "=" * 60)
    print("任务三：协调机制及趋势预测")
    print("=" * 60)
    
    # 3.1 耦合协调度
    df_merged = df_index.merge(df_eff, on=["year", "province"], how="inner")
    if len(df_merged) < 30:
        print("  [警告] 合并数据不足")
        return
    
    df_coord = calculate_coordination_panel(df_merged, "digital_index", "efficiency")
    df_coord.to_csv(DATA_PROCESSED / "coordination.csv", index=False, encoding="utf-8-sig")
    
    print(f"  平均耦合协调度: {df_coord['coordination_D'].mean():.4f}")
    print(f"  协调等级分布:")
    for grade in df_coord["grade"].value_counts().index[:5]:
        count = df_coord["grade"].value_counts()[grade]
        print(f"    {grade}: {count}")
    
    # 3.2 Bootstrap 门槛回归 (含控制变量)
    print("\n  --- Bootstrap面板门槛回归 ---")
    ctrl_cols = [c for c in ["城镇化率", "ln_机械总动力", "种植结构"] if c in df_merged.columns]
    result = panel_threshold_bootstrap(
        df_merged, "efficiency", ["digital_index"], "digital_index",
        control_cols=ctrl_cols, n_bootstrap=300
    )
    if result.get("status") == "ok":
        print(f"  门槛值 γ: {result['gamma']:.4f}")
        print(f"  低区制系数: {result['beta_low']}")
        print(f"  高区制系数: {result['beta_high']}")
        print(f"  F = {result['F_stat']:.2f}, Bootstrap P = {result.get('p_value', 'N/A'):.4f}")
        print(f"  低区制: {result['n_low']}, 高区制: {result['n_high']}")
    
    # 3.3 XGBoost + SHAP
    print("\n  --- XGBoost + SHAP ---")
    df_feat = build_xgb_panel_features(df_merged, "efficiency")
    y_col = "efficiency"
    exclude = [y_col, "year", "province", "U1_digital", "U2_carbon_efficiency",
               "coupling_C", "coordination_T", "coordination_D", "grade", "grade_type",
               "carbon_total_C", "carbon_total_CO2e", "农业生产总值_亿元",
               "农林牧渔业总产值_亿元", "农林牧渔服务业产值_亿元",
               "化肥_万吨", "农药_吨", "农膜_吨", "柴油_万吨",
               "播种面积_千公顷", "灌溉面积_千公顷", "粮食播种面积_千公顷",
               "机械总动力_万千瓦", "农村用电量_亿千瓦时"]
    feature_cols = [c for c in df_feat.columns
                    if c not in exclude and df_feat[c].dtype in ('float64','int64','float32','int32')]
    
    shap_result = train_xgb_shap(df_feat, feature_cols, y_col, n_estimators=150, max_depth=4)
    print(f"  R2 train: {shap_result['r2_train']:.4f}, R2 test: {shap_result['r2_test']:.4f}")
    print(f"  RMSE test: {shap_result['rmse_test']:.4f}")
    
    # SHAP Top特征
    shap_vals = shap_result["shap_values"]
    names = shap_result["feature_names"]
    mean_abs = np.abs(shap_vals).mean(axis=0)
    top_idx = np.argsort(-mean_abs)[:10]
    print(f"  Top-10 SHAP特征:")
    for idx in top_idx:
        print(f"    {names[idx]}: {mean_abs[idx]:.6f}")
    
    # 3.4 自回归滚动预测
    print("\n  --- 自回归滚动预测 ---")
    model = shap_result["model"]
    available_features = [c for c in feature_cols if c in df_feat.columns]
    df_forecast = run_scenario_forecast(
        model, df_merged, available_features, digital_col="digital_index",
        forecast_years=[2022, 2023, 2024, 2025, 2026],
    )
    if len(df_forecast) > 0:
        df_forecast.to_csv(DATA_PROCESSED / "scenario_forecast.csv", index=False, encoding="utf-8-sig")
        for scenario in ["低速发展", "中速发展", "高速发展"]:
            sub = df_forecast[df_forecast["scenario"] == scenario]
            if len(sub) > 0:
                avg_D = sub["coordination_D_forecast"].mean()
                print(f"  {scenario}: 平均 D(2026) = {avg_D:.4f}")
    
    return df_coord, result, df_forecast


# ============================================================
# 主入口
# ============================================================

if __name__ == "__main__":
    print("=" * 60)
    print("农林杯A题：农业数字经济与农业低碳发展协调分析建模")
    print("=" * 60)
    
    # 0. 数据加载
    df = load_data()
    print(f"数据维度: {df.shape}")
    
    # 1. 任务一
    df_index = run_task1(df)
    
    # 2. 任务二
    df_carbon, df_eff = run_task2(df)
    
    # 3. 任务三
    if len(df_eff) > 0:
        run_task3(df_index, df_eff)
    
    # 4. 论文框架
    print("\n" + "=" * 60)
    print("生成论文框架...")
    path = build_paper()
    print(f"论文框架: {path}")
    
    print("\n全部任务完成！")
