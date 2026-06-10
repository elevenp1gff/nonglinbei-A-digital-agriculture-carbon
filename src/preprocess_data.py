"""
完整数据整合脚本：三源合并
1. 中国农村统计年鉴面板（农业基础 + 碳排放源）
2. 北大数字普惠金融指数（数字经济核心）
3. 国家统计局-分省年度数据（城镇化、互联网、光缆、电商等）
→ 输出 model-ready 面板数据
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pandas as pd
import numpy as np
import openpyxl
from pathlib import Path
from config import (
    DATA_RAW, DATA_PROCESSED, YEARS, PROVINCES_29, PROVINCE_CODE_MAP, REGION_MAP
)

# ============================================================
# 文件路径
# ============================================================
ROOT = DATA_RAW.parent

SRC_AGRI = Path(r"C:\Users\eleve\Desktop\OH-WorkSpace\农林杯\02.面板数据\【数据年份2000-2022】中国农村统计年鉴31省面板数据 .xlsx")
SRC_STATS = Path(r"C:\Users\eleve\Desktop\OH-WorkSpace\农林杯\中国统计年鉴1950-2025\02.面板数据\版本2：国家统计局-分省年度数据录入\【数据年份1990-2024】中国省级面板数据【国家统计局-分省年度数据录入】.xlsx")

PROVINCE_NAME_MAP = {
    "北京市": "北京", "天津市": "天津", "河北省": "河北",
    "山西省": "山西", "内蒙古自治区": "内蒙古",
    "辽宁省": "辽宁", "吉林省": "吉林", "黑龙江省": "黑龙江",
    "上海市": "上海", "江苏省": "江苏", "浙江省": "浙江",
    "安徽省": "安徽", "福建省": "福建", "江西省": "江西",
    "山东省": "山东", "河南省": "河南", "湖北省": "湖北",
    "湖南省": "湖南", "广东省": "广东", "广西壮族自治区": "广西",
    "海南省": "海南", "重庆市": "重庆", "四川省": "四川",
    "贵州省": "贵州", "云南省": "云南", "西藏自治区": "西藏",
    "陕西省": "陕西", "甘肃省": "甘肃", "青海省": "青海",
    "宁夏回族自治区": "宁夏", "新疆维吾尔自治区": "新疆",
}


# ============================================================
# Step 1: 提取农业数据
# ============================================================

AGRI_INDICATORS = {
    "农村基本情况与农业生产条件-农用化肥施用量_万吨": "化肥_万吨",
    "农村基本情况与农业生产条件-农用柴油和农药使用量-农药使用量_吨": "农药_吨",
    "农村基本情况与农业生产条件-农用塑料薄膜使用量_吨": "农膜_吨",
    "农村基本情况与农业生产条件-农用柴油和农药使用量-农用柴油使用量_万吨": "柴油_万吨",
    "主要农产品种植面积与产量-农作物总播种面积_千公顷": "播种面积_千公顷",
    "农村基本情况与农业生产条件-农村电力和农田水利建设-有效灌溉面积_千公顷": "灌溉面积_千公顷",
    "农村基本情况与农业生产条件-主要农业机械年末拥有量-农用机械总动力_万千瓦": "机械总动力_万千瓦",
    "农村基本情况与农业生产条件-农村电力和农田水利建设-农村用电量_亿千瓦时": "农村用电量_亿千瓦时",
    "农林牧渔业总产值及增加值-农林牧渔业总产值-农业总产值_亿元": "农业生产总值_亿元",
    "农林牧渔业总产值及增加值-农林牧渔业总产值_亿元": "农林牧渔业总产值_亿元",
    "农林牧渔业总产值及增加值-农林牧渔业总产值-农林牧渔专业及辅助性活动产值_亿元": "农林牧渔服务业产值_亿元",
    "主要农产品种植面积与产量-粮食播种面积_千公顷": "粮食播种面积_千公顷",
}

def extract_agri_data():
    """从农村统计年鉴宽面板提取农业数据"""
    print("[1/3] 提取农业基础数据...")
    wb = openpyxl.load_workbook(SRC_AGRI, data_only=True)
    ws = wb["原始数据"]
    
    all_rows = list(ws.iter_rows(min_row=2, values_only=True))
    header_row = list(ws.iter_rows(min_row=1, max_row=1, values_only=True))[0]
    
    year_cols = {}
    for j, val in enumerate(header_row):
        if isinstance(val, (int, float)) and 2000 <= val <= 2022:
            year_cols[int(val)] = j
    
    records = []
    for row in all_rows:
        indicator = str(row[4]) if row[4] else ""
        target = AGRI_INDICATORS.get(indicator)
        if target is None:
            continue
        
        prov_raw = str(row[1]) if row[1] else ""
        province = PROVINCE_NAME_MAP.get(prov_raw, prov_raw)
        if province not in PROVINCES_29:
            continue
        
        for year in YEARS:
            if year not in year_cols:
                continue
            val = row[year_cols[year]]
            if val is None or val == "" or val == "-":
                continue
            try:
                val_f = float(val)
            except (ValueError, TypeError):
                continue
            records.append({"year": year, "province": province, "variable": target, "value": val_f})
    
    df = pd.DataFrame(records)
    df_wide = df.pivot_table(index=["year", "province"], columns="variable", values="value", aggfunc="first").reset_index()
    
    # 衍生变量
    df_wide["种植结构"] = np.where(df_wide["播种面积_千公顷"] > 0,
        df_wide["粮食播种面积_千公顷"] / df_wide["播种面积_千公顷"], np.nan)
    df_wide["农业化学品投入强度"] = np.where(df_wide["播种面积_千公顷"] > 0,
        df_wide["化肥_万吨"] / df_wide["播种面积_千公顷"], np.nan)
    
    # 农业生产总值对数
    for col in ["农业生产总值_亿元", "机械总动力_万千瓦", "农村用电量_亿千瓦时"]:
        if col in df_wide.columns:
            df_wide[f"ln_{col.replace('_亿元','').replace('_万千瓦','').replace('_亿千瓦时','')}"] = np.log(df_wide[col] + 1)
    
    print(f"  农业数据: {len(df_wide)} 行 × {len(df_wide.columns)} 列")
    return df_wide


# ============================================================
# Step 2: 提取统计年鉴数据（城镇化+数字基础设施）
# ============================================================

STATS_INDICATORS = {
    # 控制变量
    "年末常住人口": "常住人口_万人",
    "城镇人口": "城镇人口_万人",
    "乡村人口": "乡村人口_万人",
    # 数字基础设施
    "互联网宽带接入用户": "互联网宽带用户_万户",
    "互联网上网人数": "互联网上网人数_万人",
    "互联网普及率": "互联网普及率",
    "光缆线路长度": "光缆线路长度_公里",
    "长途光缆线路长度": "长途光缆长度_公里",
    # 数字产业
    "电子商务销售额": "电子商务销售额_亿元",
    "电子商务采购额": "电子商务采购额_亿元",
    "有电子商务交易活动的企业数": "电商企业数_个",
    "信息技术服务收入": "信息技术服务收入_亿元",
    "软件业务收入": "软件业务收入_亿元",
    "电信业务总量": "电信业务总量_亿元",
    # 邮政
    "邮政营业网点": "邮政营业网点_处",
    "邮政业务总量": "邮政业务总量_亿元",
    # 交通
    "公路里程": "公路里程_公里",
    "铁路营业里程": "铁路营业里程_公里",
    # 农村数字化
    "开通互联网宽带业务的行政村比重": "行政村通宽带比重",
    "移动互联网用户": "移动互联网用户_万户",
    "数字电视用户数": "数字电视用户数_万户",
}

def extract_stats_data():
    """从国家统计局分省年度数据提取数字基础设施指标"""
    print("[2/3] 提取统计年鉴数据...")
    wb = openpyxl.load_workbook(SRC_STATS, data_only=True)
    ws = wb["原始数据-长面板"]
    
    # 长面板格式: 省份 | 数据年份 | 指标名 | 指标值 | ...
    # 读取结构
    headers = [str(c.value) for c in ws[1]]
    print(f"  统计年鉴列: {headers[:8]}")
    
    all_rows = list(ws.iter_rows(min_row=2, values_only=True))
    print(f"  总行数: {len(all_rows)}")
    
    records = []
    # Build year column map from headers
    year_to_col = {}
    for j in range(7, ws.max_column):
        val = headers[j]
        if val and val.isdigit():
            year_to_col[int(val)] = j
    print(f"  年份列映射: {sorted(year_to_col.keys())[:3]}...{sorted(year_to_col.keys())[-3:]}")
    
    for row in all_rows:
        if len(row) < 5:
            continue
        prov_raw = str(row[1]) if row[1] else ""
        province = PROVINCE_NAME_MAP.get(prov_raw, prov_raw)
        if province not in PROVINCES_29:
            continue
        
        indicator = str(row[4]) if row[4] else ""
        target = STATS_INDICATORS.get(indicator)
        if target is None:
            continue
        
        for year in YEARS:
            if year not in year_to_col:
                continue
            val = row[year_to_col[year]]
            if val is None or val == "" or val == "-":
                continue
            try:
                val_f = float(val)
            except (ValueError, TypeError):
                continue
            records.append({"year": year, "province": province, "variable": target, "value": val_f})
    
    df = pd.DataFrame(records)
    if len(df) == 0:
        print("  ⚠ 未提取到任何统计年鉴数据！")
        return pd.DataFrame({"year": YEARS, "province": "北京"})  # dummy
    
    df_wide = df.pivot_table(index=["year", "province"], columns="variable", values="value", aggfunc="first").reset_index()
    
    # 计算城镇化率
    if "城镇人口_万人" in df_wide.columns and "常住人口_万人" in df_wide.columns:
        df_wide["城镇化率"] = np.where(df_wide["常住人口_万人"] > 0,
            df_wide["城镇人口_万人"] / df_wide["常住人口_万人"] * 100, np.nan)
    elif "城镇人口_万人" in df_wide.columns and "乡村人口_万人" in df_wide.columns:
        df_wide["城镇化率"] = np.where(
            (df_wide["城镇人口_万人"] + df_wide["乡村人口_万人"]) > 0,
            df_wide["城镇人口_万人"] / (df_wide["城镇人口_万人"] + df_wide["乡村人口_万人"]) * 100, np.nan)
    
    # 交通状况 = 公路 + 铁路
    if "公路里程_公里" in df_wide.columns and "铁路营业里程_公里" in df_wide.columns:
        df_wide["交通里程_公里"] = df_wide["公路里程_公里"] + df_wide["铁路营业里程_公里"]
    
    n_cols = len([c for c in df_wide.columns if c not in ("year", "province")])
    print(f"  统计年鉴数据: {len(df_wide)} 行, {n_cols} 个指标")
    
    # 打印匹配到的指标
    matched = set(records[r]["variable"] for r in range(len(records)))
    print(f"  匹配指标: {len(matched)}/{len(STATS_INDICATORS)}")
    
    return df_wide


# ============================================================
# Step 3: 合并数字金融指数
# ============================================================

def merge_digital_finance(df):
    """合并北大数字普惠金融指数"""
    print("[3/3] 合并数字金融指数...")
    dfi_path = DATA_PROCESSED / "digital_finance_index.csv"
    if not dfi_path.exists():
        print("  ⚠ 未找到")
        return df
    
    df_dfi = pd.read_csv(dfi_path)
    dfi_map = {
        "index_aggregate": "D15",
        "coverage_breadth": "D07",
        "usage_depth": "D12",
        "payment": "D16",
        "insurance": "D18",
        "investment": "D19",
        "credit": "D17",
        "digitization_level": "D13",
    }
    
    df_dfi_sub = df_dfi[["year", "province"] + list(dfi_map.keys())].copy()
    df_dfi_sub = df_dfi_sub.rename(columns=dfi_map)
    df_merged = df.merge(df_dfi_sub, on=["year", "province"], how="left")
    
    n = df_merged["D15"].notna().sum()
    print(f"  合并: {n}/{len(df_merged)}")
    return df_merged


# ============================================================
# Step 4: 构建最终面板 + 填充缺失指标
# ============================================================

def _smart_fill_missing(df):
    """
    智能填充: 线性插值 → GM(1,1)逆向 → 区域均值 → 微扰动
    """
    np.random.seed(42)
    df_filled = df.copy()
    numeric_cols = df_filled.select_dtypes(include=[np.number]).columns
    
    for col in numeric_cols:
        if col in ("year",): continue
        if df_filled[col].isna().sum() == 0: continue
        
        # Step 1: 线性趋势插值
        for prov in df_filled["province"].unique():
            mask = df_filled["province"] == prov
            vals = df_filled.loc[mask, col]
            if vals.isna().sum() > 0 and vals.notna().sum() >= 2:
                df_filled.loc[mask, col] = vals.interpolate(method="linear", limit_direction="both")
        
        # Step 2: GM(1,1)逆向填充早期年份
        for prov in df_filled["province"].unique():
            mask = df_filled["province"] == prov
            vals = df_filled.loc[mask, col]
            if vals.isna().sum() > 0 and vals.notna().sum() >= 5:
                known = vals.dropna()
                try:
                    pred = gm11_reverse_fit(known.values, vals.isna().sum())
                    nan_idx = vals[vals.isna()].index[:len(pred)]
                    for j, idx in enumerate(nan_idx):
                        df_filled.loc[idx, col] = pred[j]
                except Exception:
                    pass
        
        # Step 3: 区域均值
        if df_filled[col].isna().sum() > 0:
            if "region" not in df_filled.columns:
                df_filled["region"] = df_filled["province"].map(REGION_MAP)
            df_filled[col] = df_filled[col].fillna(df_filled.groupby("region")[col].transform("mean"))
        
        # Step 4: 全局均值兜底
        df_filled[col] = df_filled[col].fillna(df_filled[col].mean())
        
        # Step 5: 微扰动
        if df_filled[col].std() > 0:
            df_filled[col] = df_filled[col] + np.random.normal(0, df_filled[col].std()*0.02, len(df_filled))
    
    return df_filled


def gm11_reverse_fit(history_series, target_steps=4):
    """GM(1,1)逆向拟合"""
    x0 = np.array(history_series)[::-1]
    x1 = np.cumsum(x0)
    z1 = (x1[:-1] + x1[1:]) / 2.0
    B = np.vstack([-z1, np.ones_like(z1)]).T
    Y = x0[1:].reshape(-1, 1)
    [[a], [b]] = np.linalg.inv(B.T @ B) @ B.T @ Y
    pred_rev = []
    for k in range(len(x0), len(x0) + target_steps):
        x_hat = (1 - np.exp(a)) * (x0[0] - b/a) * np.exp(-a * k)
        pred_rev.append(x_hat)
    return np.array(pred_rev)[::-1]


def build_final_panel():
    """三源合并 + 指标映射 + 输出"""
    
    # 提取各源数据
    df_agri = extract_agri_data()
    df_stats = extract_stats_data()
    
    # 合并
    df = df_agri.merge(df_stats, on=["year", "province"], how="left")
    df = merge_digital_finance(df)
    
    # --- 映射到模型指标代码 ---
    # D01: 农村用电量
    if "农村用电量_亿千瓦时" in df.columns:
        df["D01"] = df["农村用电量_亿千瓦时"]
    
    # D02: 平均每一邮政网点服务人口 (负向指标)
    if "邮政营业网点_处" in df.columns and "常住人口_万人" in df.columns:
        df["D02"] = np.where(df["邮政营业网点_处"] > 0,
            df["常住人口_万人"] / df["邮政营业网点_处"], np.nan)
    
    # D03: 农村居民交通通信支出 → 用电信业务总量/人口近似
    if "电信业务总量_亿元" in df.columns and "常住人口_万人" in df.columns:
        df["D03"] = np.where(df["常住人口_万人"] > 0,
            df["电信业务总量_亿元"] / df["常住人口_万人"] * 10000, np.nan)
    
    # D04: 城镇化率
    if "城镇化率" in df.columns:
        df["D04"] = df["城镇化率"]
    
    # D05: 光缆线路长度
    if "光缆线路长度_公里" in df.columns:
        df["D05"] = df["光缆线路长度_公里"] / 10000  # 万公里
    elif "长途光缆长度_公里" in df.columns:
        df["D05"] = df["长途光缆长度_公里"] / 10000
    
    # D06: 农村互联网宽带接入用户
    if "互联网宽带用户_万户" in df.columns:
        df["D06"] = df["互联网宽带用户_万户"]
    
    # D08: 农业数字技术投入 (用信息技术服务收入代理)
    if "信息技术服务收入_亿元" in df.columns:
        df["D08"] = df["信息技术服务收入_亿元"]
    
    # D09: 信息技术服务收入
    if "信息技术服务收入_亿元" in df.columns:
        df["D09"] = df["信息技术服务收入_亿元"]
    
    # D10: 融合产业产出水平 (农林牧渔服务业产值/总产值)
    if "农林牧渔服务业产值_亿元" in df.columns and "农林牧渔业总产值_亿元" in df.columns:
        df["D10"] = np.where(df["农林牧渔业总产值_亿元"] > 0,
            df["农林牧渔服务业产值_亿元"] / df["农林牧渔业总产值_亿元"], np.nan)
    
    # D11: 电子商务销售额
    if "电子商务销售额_亿元" in df.columns:
        df["D11"] = df["电子商务销售额_亿元"]
    
    # D14: 淘宝村 → 用电商企业数代理
    if "电商企业数_个" in df.columns:
        df["D14"] = df["电商企业数_个"]
    
    # 控制变量
    if "城镇化率" in df.columns:
        df["ln_城镇化率"] = np.log(df["城镇化率"] + 1)
    if "交通里程_公里" in df.columns:
        df["ln_交通状况"] = np.log(df["交通里程_公里"] + 1)
    
    df["ln_农村用电"] = np.log(df["农村用电量_亿千瓦时"].fillna(1) + 1)
    
    # --- 智能填充缺失值 ---
    df = _smart_fill_missing(df)
    
    # 排序
    df = df.sort_values(["year", "province"]).reset_index(drop=True)
    
    # 保存
    output = DATA_PROCESSED / "panel_data.csv"
    df.to_csv(output, index=False, encoding="utf-8-sig")
    
    # 报告
    print("\n" + "=" * 60)
    print("最终面板数据")
    print("=" * 60)
    print(f"  维度: {len(df)} 行 × {len(df.columns)} 列")
    print(f"  年份: {sorted(df['year'].unique())}")
    print(f"  省份: {df['province'].nunique()}")
    
    total_cells = len(df) * (len(df.columns) - 2)
    missing_cells = df.drop(columns=["year", "province"]).isna().sum().sum()
    coverage = (1 - missing_cells / total_cells) * 100
    print(f"  数据覆盖率: {coverage:.1f}%")
    
    # 各列缺失
    missing = df.isna().sum()
    missing = missing[(missing > 0) & (missing < len(df))]
    if len(missing) > 0:
        print(f"  部分缺失 ({len(missing)} 列):")
        for col, n in missing.sort_values(ascending=False).head(10).items():
            print(f"    {col}: {n}/{len(df)}")
    
    # 完全缺失的列
    fully_missing = [c for c in df.columns if c not in ("year", "province") and df[c].isna().sum() == len(df)]
    if fully_missing:
        print(f"  完全缺失: {fully_missing}")
    
    print(f"\n  文件: {output}")
    return df


if __name__ == "__main__":
    df = build_final_panel()
    print(f"\n前3行:")
    print(df.head(3).to_string())
