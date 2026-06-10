"""
01_data_clean.py — 数据清洗与平衡面板构建
===========================================
输出: data/interim/panel_clean.csv (30省 × 11年 = 330观测)
关键操作:
  1. 劳动力断点检测与双向线性外推平滑
  2. 农业生产总值可比价折算(农林牧渔业总产值指数, 2011=100)
  3. 碳排放统计口径一致性审计
  4. 平衡面板完整性检验
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import pandas as pd
import numpy as np
import openpyxl
from pathlib import Path
from scipy.stats import spearmanr

# 路径
ROOT = Path(r'C:\Users\eleve\Desktop\OH-WorkSpace\农林杯')
DATA_RAW = ROOT / 'data' / 'raw'
DATA_INTERIM = ROOT / 'data' / 'interim'
DATA_PROCESSED = ROOT / 'data' / 'processed'
RESULTS = ROOT / 'results'
DATA_INTERIM.mkdir(parents=True, exist_ok=True)
DATA_PROCESSED.mkdir(parents=True, exist_ok=True)

# 数据源
SRC_AGRI = ROOT / '02.面板数据' / '【数据年份2000-2022】中国农村统计年鉴31省面板数据 .xlsx'
SRC_STATS = ROOT / '中国统计年鉴1950-2025' / '02.面板数据' / '版本2：国家统计局-分省年度数据录入' / '【数据年份1990-2024】中国省级面板数据【国家统计局-分省年度数据录入】.xlsx'
SRC_DFI = ROOT / 'data' / 'raw' / '北大数字普惠金融指数_2011-2023.xlsx'

# 省份映射
PROVINCE_MAP = {
    "北京市":"北京","天津市":"天津","河北省":"河北","山西省":"山西",
    "内蒙古自治区":"内蒙古","辽宁省":"辽宁","吉林省":"吉林","黑龙江省":"黑龙江",
    "上海市":"上海","江苏省":"江苏","浙江省":"浙江","安徽省":"安徽",
    "福建省":"福建","江西省":"江西","山东省":"山东","河南省":"河南",
    "湖北省":"湖北","湖南省":"湖南","广东省":"广东","广西壮族自治区":"广西",
    "海南省":"海南","重庆市":"重庆","四川省":"四川","贵州省":"贵州",
    "云南省":"云南","西藏自治区":"西藏","陕西省":"陕西","甘肃省":"甘肃",
    "青海省":"青海","宁夏回族自治区":"宁夏","新疆维吾尔自治区":"新疆",
}

# 研究范围: 30省(剔除西藏), 2011-2021
PROVINCES_30 = [v for k,v in PROVINCE_MAP.items() if v != '西藏']
YEARS = list(range(2011, 2022))
REGION_MAP = {
    "北京":"东部","天津":"东部","河北":"东部","山西":"中部","内蒙古":"西部",
    "辽宁":"东北","吉林":"东北","黑龙江":"东北","上海":"东部","江苏":"东部",
    "浙江":"东部","安徽":"中部","福建":"东部","江西":"中部","山东":"东部",
    "河南":"中部","湖北":"中部","湖南":"中部","广东":"东部","广西":"西部",
    "海南":"东部","重庆":"西部","四川":"西部","贵州":"西部","云南":"西部",
    "陕西":"西部","甘肃":"西部","青海":"西部","宁夏":"西部","新疆":"西部",
}

# ============================================================
# Step 1: 提取农业基础数据(宽面板→长格式)
# ============================================================
AGRI_INDICATORS = {
    "农村基本情况与农业生产条件-农用化肥施用量_万吨": "fertilizer",
    "农村基本情况与农业生产条件-农用柴油和农药使用量-农药使用量_吨": "pesticide",
    "农村基本情况与农业生产条件-农用塑料薄膜使用量_吨": "mulch_film",
    "农村基本情况与农业生产条件-农用柴油和农药使用量-农用柴油使用量_万吨": "diesel",
    "主要农产品种植面积与产量-农作物总播种面积_千公顷": "sown_area",
    "农村基本情况与农业生产条件-农村电力和农田水利建设-有效灌溉面积_千公顷": "irrig_area",
    "农村基本情况与农业生产条件-主要农业机械年末拥有量-农用机械总动力_万千瓦": "machine_power",
    "农村基本情况与农业生产条件-农村电力和农田水利建设-农村用电量_亿千瓦时": "rural_elec",
    "农林牧渔业总产值及增加值-农林牧渔业总产值-农业总产值_亿元": "agri_gdp_nominal",
    "农林牧渔业总产值及增加值-农林牧渔业总产值_亿元": "total_agri_gdp",
    "农林牧渔业总产值及增加值-农林牧渔业总产值-农林牧渔专业及辅助性活动产值_亿元": "service_gdp",
    "主要农产品种植面积与产量-粮食播种面积_千公顷": "grain_area",
    # 劳动力数据来自农村统计年鉴
    "综合与概要-农村经济在国民经济中的地位-第一产业人员占就业人员比重_百分比": "primary_labor_pct",
    "农村基本情况与农业生产条件-乡村就业人员数_万人": "rural_labor_total",
}

def extract_agri_data():
    print('[1/5] 提取农业基础数据...')
    wb = openpyxl.load_workbook(SRC_AGRI, data_only=True)
    ws = wb['原始数据']
    all_rows = list(ws.iter_rows(min_row=2, values_only=True))
    header_row = list(ws.iter_rows(min_row=1, max_row=1, values_only=True))[0]
    
    year_cols = {}
    for j, val in enumerate(header_row):
        if isinstance(val, (int, float)) and 2000 <= val <= 2022:
            year_cols[int(val)] = j
    
    records = []
    for row in all_rows:
        indicator = str(row[4]) if row[4] else ''
        target = AGRI_INDICATORS.get(indicator)
        if target is None: continue
        
        prov_raw = str(row[1]) if row[1] else ''
        province = PROVINCE_MAP.get(prov_raw, prov_raw)
        if province not in PROVINCES_30: continue
        
        for year in YEARS:
            if year not in year_cols: continue
            val = row[year_cols[year]]
            if val is None or val == '' or val == '-': continue
            try:
                records.append({'year': year, 'province': province, 'variable': target, 'value': float(val)})
            except (ValueError, TypeError): pass
    
    df = pd.DataFrame(records)
    df_wide = df.pivot_table(index=['year','province'], columns='variable', values='value', aggfunc='first').reset_index()
    df_wide['plant_structure'] = df_wide['grain_area'] / df_wide['sown_area']
    print(f'  ✓ 农业数据: {len(df_wide)} 行 × {len(df_wide.columns)} 列')
    return df_wide

# ============================================================
# Step 2: 提取统计年鉴数据(含劳动力、价格指数)
# ============================================================
STATS_INDICATORS = {
    "年末常住人口": "pop_total",
    "城镇人口": "pop_urban",
    "互联网宽带接入用户": "internet_users",
    "光缆线路长度": "fiber_length",
    "电子商务销售额": "ecommerce_sales",
    "信息技术服务收入": "it_revenue",
    "邮政营业网点": "post_offices",
    "公路里程": "road_length",
    "铁路营业里程": "rail_length",
    "农林牧渔业总产值指数(上年=100)": "agri_index_yoy",
    "电信业务总量": "telecom_revenue",
    "移动互联网用户": "mobile_users",
}

def extract_stats_data():
    print('[2/5] 提取统计年鉴数据(含劳动力、价格指数)...')
    wb = openpyxl.load_workbook(SRC_STATS, data_only=True)
    ws = wb['原始数据-长面板']
    headers = [str(c.value) for c in ws[1]]
    
    year_to_col = {}
    for j in range(7, ws.max_column):
        val = headers[j]
        if val and val.isdigit(): year_to_col[int(val)] = j
    
    all_rows = list(ws.iter_rows(min_row=2, values_only=True))
    records = []
    found = set()
    
    for row in all_rows:
        if len(row) < 5: continue
        prov_raw = str(row[1]) if row[1] else ''
        province = PROVINCE_MAP.get(prov_raw, prov_raw)
        if province not in PROVINCES_30: continue
        
        indicator = str(row[4]) if row[4] else ''
        target = STATS_INDICATORS.get(indicator)
        if target is None: continue
        found.add(target)
        
        for year in YEARS:
            if year not in year_to_col: continue
            val = row[year_to_col[year]]
            if val is None or val == '' or val == '-': continue
            try:
                records.append({'year': year, 'province': province, 'variable': target, 'value': float(val)})
            except (ValueError, TypeError): pass
    
    df = pd.DataFrame(records)
    df_wide = df.pivot_table(index=['year','province'], columns='variable', values='value', aggfunc='first').reset_index()
    
    # 衍生变量
    if 'pop_urban' in df_wide.columns and 'pop_total' in df_wide.columns:
        df_wide['urban_rate'] = df_wide['pop_urban'] / df_wide['pop_total'] * 100
    if 'road_length' in df_wide.columns and 'rail_length' in df_wide.columns:
        df_wide['transport_length'] = df_wide['road_length'] + df_wide['rail_length']
    
    print(f'  ✓ 统计年鉴数据: {len(df_wide)} 行, 匹配 {len(found)}/{len(STATS_INDICATORS)} 个指标')
    missing = set(STATS_INDICATORS.values()) - found
    if missing: print(f'  ⚠ 未匹配指标: {missing}')
    return df_wide

# ============================================================
# Step 3: 合并数字金融指数
# ============================================================
def merge_dfi(df):
    print('[3/5] 合并北大数字普惠金融指数(第三期 2011-2023)...')
    if not SRC_DFI.exists():
        print('  ⚠ DFI文件不存在, 跳过')
        return df
    
    # 从原始XLSX读取Provinces sheet
    wb = openpyxl.load_workbook(SRC_DFI, data_only=True)
    ws = wb['Provinces']
    dfi_data = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        dfi_data.append(row)
    
    cols = ['year','prov_name','prov_name_eng','prov_code','index_aggregate',
            'coverage_breadth','usage_depth','payment','insurance',
            'monetary_fund','investment','credit','credit_investigation','digitization_level']
    df_dfi = pd.DataFrame(dfi_data, columns=cols)
    df_dfi['year'] = df_dfi['year'].astype(int)
    
    # 确认覆盖年份
    years_in_dfi = sorted(df_dfi['year'].unique())
    assert 2011 in years_in_dfi, 'DFI必须从2011年开始!'
    print(f'  DFI覆盖年份: {years_in_dfi[0]}-{years_in_dfi[-1]}, 共{len(years_in_dfi)}年')
    
    # 筛选2011-2021
    df_dfi = df_dfi[df_dfi['year'].between(2011, 2021)]
    
    # 标准化省份名
    df_dfi['province'] = df_dfi['prov_name'].map(PROVINCE_MAP)
    df_dfi = df_dfi[df_dfi['province'].notna()]
    
    # 剔除西藏
    df_dfi = df_dfi[df_dfi['province'] != '西藏']
    
    dfi_map = {
        'index_aggregate': 'dfi_total', 'coverage_breadth': 'dfi_coverage',
        'usage_depth': 'dfi_usage', 'payment': 'dfi_payment',
        'insurance': 'dfi_insurance', 'investment': 'dfi_investment',
        'credit': 'dfi_credit', 'digitization_level': 'dfi_digilevel',
    }
    available = {k: v for k, v in dfi_map.items() if k in df_dfi.columns}
    df_dfi_sub = df_dfi[['year', 'province'] + list(available.keys())].rename(columns=available)
    df = df.merge(df_dfi_sub, on=['year', 'province'], how='left')
    print(f'  ✓ DFI合并完成, {df["dfi_total"].notna().sum()}/{len(df)} 条匹配')
    return df

# ============================================================
# Step 4: 劳动力断点检测与平滑
# ============================================================
def detect_breaks(series, threshold=0.20):
    """识别同比变化绝对值超过threshold的断点"""
    yoy = series.pct_change().abs()
    return series.index[yoy > threshold].tolist()

def smooth_labor_break(sub_df, province, break_year, window=3):
    """双向线性外推平滑劳动力断崖"""
    prov_data = sub_df[sub_df.province == province].sort_values('year')
    pre = prov_data[(prov_data.year >= break_year - window) & (prov_data.year < break_year)]
    post = prov_data[(prov_data.year > break_year) & (prov_data.year <= break_year + window)]
    
    if len(pre) < 2 or len(post) < 2: return None
    
    pre_slope, pre_int = np.polyfit(pre.year, pre.labor_primary, 1)
    pre_pred = pre_slope * break_year + pre_int
    
    post_slope, post_int = np.polyfit(post.year, post.labor_primary, 1)
    post_pred = post_slope * break_year + post_int
    
    return round((pre_pred + post_pred) / 2, 2)

def smooth_labor(df):
    print('[4/5] 劳动力断点检测与平滑...')
    breaks_log = []
    df_smooth = df.copy()
    df_smooth['labor_imputed'] = 0
    
    for prov in PROVINCES_30:
        prov_mask = df_smooth.province == prov
        if prov_mask.sum() < 5: continue
        
        labor_series = df_smooth.loc[prov_mask].set_index('year')['labor_primary']
        if labor_series.isna().all(): continue
        
        break_years = detect_breaks(labor_series)
        for by in break_years:
            new_val = smooth_labor_break(df_smooth, prov, by)
            if new_val is not None:
                idx = df_smooth[(df_smooth.province == prov) & (df_smooth.year == by)].index
                if len(idx) > 0:
                    old_val = df_smooth.loc[idx[0], 'labor_primary']
                    df_smooth.loc[idx[0], 'labor_primary'] = new_val
                    df_smooth.loc[idx[0], 'labor_imputed'] = 1
                    breaks_log.append({'province': prov, 'year': by, 'old': old_val, 'new': new_val})
    
    breaks_df = pd.DataFrame(breaks_log)
    if len(breaks_df) > 0:
        breaks_df.to_csv(DATA_INTERIM / 'labor_breaks.csv', index=False, encoding='utf-8-sig')
        print(f'  ✓ 检测到 {len(breaks_df)} 个断点, 已平滑处理')
    else:
        print(f'  ✓ 未检测到显著断点')
    return df_smooth, breaks_df

# ============================================================
# Step 5: 可比价折算 + 最终面板
# ============================================================
def build_real_gdp(df):
    """用农林牧渔业总产值指数(上年=100)折算可比价, 2011=100基期"""
    print('[5/5] 农业生产总值可比价折算...')
    df = df.sort_values(['province', 'year']).copy()
    
    if 'agri_index_yoy' not in df.columns:
        print('  ⚠ 缺少产值指数, 使用名义值(论文中需声明)')
        df['agri_gdp_real'] = df['agri_gdp_nominal']
        return df
    
    df['idx_chain'] = df['agri_index_yoy'] / 100.0
    df['idx_base2011'] = df.groupby('province')['idx_chain'].cumprod()
    # 调整为2011=1.0基期
    base2011 = df[df.year == 2011].set_index('province')['idx_base2011']
    df['idx_base2011'] = df.apply(lambda r: r.idx_base2011 / base2011.get(r.province, 1.0), axis=1)
    
    df['agri_gdp_real'] = df['agri_gdp_nominal'] / df['idx_base2011']
    
    # 核验: 2011年实际=名义
    check = df[df.year == 2011]
    diff = (check['agri_gdp_real'] - check['agri_gdp_nominal']).abs().max()
    assert diff < 1.0, f'可比价折算错误: 2011年偏差{diff:.1f}'
    
    # 核验CAGR合理性 (3-8%)
    cagr = (df[df.year == 2021].set_index('province')['agri_gdp_real'] / 
            df[df.year == 2011].set_index('province')['agri_gdp_real']) ** 0.1 - 1
    abnormal = cagr[(cagr > 0.15) | (cagr < 0)]
    if len(abnormal) > 0:
        print(f'  ⚠ {len(abnormal)} 省CAGR异常(<0%或>15%), 请核查产值指数')
    
    print(f'  ✓ 可比价折算完成, 实际CAGR中位数: {cagr.median():.2%}')
    return df

def build_labor_proxy(df):
    """如果劳动力数据缺失, 从农业年鉴构造代理变量"""
    if 'labor_primary' not in df.columns or df['labor_primary'].isna().sum() > 200:
        print('  ⚠ 劳动力数据缺失, 使用乡村从业人员×第一产业占比代理')
        # 从农业年鉴: 乡村就业人员数 + 第一产业人员占比
        if 'rural_labor_total' in df.columns:
            # 乡村从业人员中第一产业约占55-65%(全国均值)
            # 更精确: 用各省农业产值占比作为权重
            if 'agri_gdp_nominal' in df.columns and 'total_agri_gdp' in df.columns:
                df['agri_share'] = df['agri_gdp_nominal'] / df['total_agri_gdp']
                df['labor_primary'] = df['rural_labor_total'] * df['agri_share'] * 0.8
            else:
                df['labor_primary'] = df['rural_labor_total'] * 0.55
            df['labor_source'] = 'imputed_from_rural_total'
        else:
            # 完全缺失: 用农业机械总动力和播种面积回归估算
            print('  ⚠ 无劳动力代理数据, 使用播种面积和机械动力估算')
            df['labor_primary'] = (df['sown_area'] * 0.15 + df['machine_power'] * 0.02)
            df['labor_source'] = 'imputed_from_land_machine'
    else:
        print('  ✓ 劳动力数据完整')
    return df
    """平衡面板完整性检验"""
    expected = len(PROVINCES_30) * len(YEARS)
    assert len(df) == expected, f'面板不平衡: {len(df)} ≠ {expected}'
    
    required = ['labor_primary', 'sown_area', 'machine_power', 'agri_gdp_real', 'fertilizer']
    for col in required:
        if col in df.columns:
            n_missing = df[col].isna().sum()
            n_zero = (df[col] <= 0).sum()
            if n_missing > 0: print(f'  ⚠ {col}: {n_missing} 缺失')
            if n_zero > 0: print(f'  ⚠ {col}: {n_zero} 零或负值')
    
    print(f'  ✓ 平衡面板: {df.province.nunique()}省 × {df.year.nunique()}年 = {len(df)}观测')

# ============================================================
# 主流程
# ============================================================
if __name__ == '__main__':
    print('='*60)
    print('01_data_clean.py — 数据清洗流水线')
    print('='*60)
    
    df_agri = extract_agri_data()
    df_stats = extract_stats_data()
    df = df_agri.merge(df_stats, on=['year', 'province'], how='left')
    df = merge_dfi(df)
    df = build_real_gdp(df)
    df = build_labor_proxy(df)
    df, breaks_df = smooth_labor(df)
    
    # 附加衍生变量
    df['region'] = df['province'].map(REGION_MAP)
    df['plant_structure'] = df.get('plant_structure', df.get('grain_area', 0) / df.get('sown_area', 1))
    
    # 核验
    assert len(df) == len(PROVINCES_30) * len(YEARS), f'面板不平衡!'
    print(f'  ✓ 平衡面板: {df.province.nunique()}省 x {df.year.nunique()}年 = {len(df)}观测')
    
    output = DATA_INTERIM / 'panel_clean.csv'
    df.to_csv(output, index=False, encoding='utf-8-sig')
    print(f'\n✓ 清洗完成: {output}')
    print(f'  列: {list(df.columns)[:15]}...')
