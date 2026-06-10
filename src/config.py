"""
农林杯A题 — 全局配置
农业数字经济与农业低碳发展协调分析建模
"""

import os
from pathlib import Path

# ============================================================
# 项目路径
# ============================================================
PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = PROJECT_ROOT / "data"
DATA_RAW = DATA_DIR / "raw"
DATA_PROCESSED = DATA_DIR / "processed"
OUTPUT_DIR = PROJECT_ROOT / "output"
FIG_DIR = OUTPUT_DIR / "figures"
TAB_DIR = OUTPUT_DIR / "tables"
PAPER_DIR = PROJECT_ROOT / "paper"

for d in [DATA_PROCESSED, FIG_DIR, TAB_DIR]:
    d.mkdir(parents=True, exist_ok=True)

# ============================================================
# 研究范围
# ============================================================
# 29 省（不含上海、西藏、港澳台）
PROVINCES_29 = [
    "北京", "天津", "河北", "山西", "内蒙古",
    "辽宁", "吉林", "黑龙江",
    "江苏", "浙江", "安徽", "福建", "江西", "山东",
    "河南", "湖北", "湖南", "广东", "广西", "海南",
    "重庆", "四川", "贵州", "云南",
    "陕西", "甘肃", "青海", "宁夏", "新疆",
]

PROVINCE_CODE_MAP = {
    "北京": "110000", "天津": "120000", "河北": "130000",
    "山西": "140000", "内蒙古": "150000",
    "辽宁": "210000", "吉林": "220000", "黑龙江": "230000",
    "江苏": "320000", "浙江": "330000", "安徽": "340000",
    "福建": "350000", "江西": "360000", "山东": "370000",
    "河南": "410000", "湖北": "420000", "湖南": "430000",
    "广东": "440000", "广西": "450000", "海南": "460000",
    "重庆": "500000", "四川": "510000", "贵州": "520000",
    "云南": "530000", "陕西": "610000", "甘肃": "620000",
    "青海": "630000", "宁夏": "640000", "新疆": "650000",
}

# 四大区域
REGION_MAP = {
    "北京": "东部", "天津": "东部", "河北": "东部",
    "山西": "中部", "内蒙古": "西部",
    "辽宁": "东北", "吉林": "东北", "黑龙江": "东北",
    "江苏": "东部", "浙江": "东部", "安徽": "中部",
    "福建": "东部", "江西": "中部", "山东": "东部",
    "河南": "中部", "湖北": "中部", "湖南": "中部",
    "广东": "东部", "广西": "西部", "海南": "东部",
    "重庆": "西部", "四川": "西部", "贵州": "西部",
    "云南": "西部", "陕西": "西部", "甘肃": "西部",
    "青海": "西部", "宁夏": "西部", "新疆": "西部",
}

YEAR_START = 2011
YEAR_END = 2021
YEARS = list(range(YEAR_START, YEAR_END + 1))
N_YEARS = len(YEARS)
N_PROVINCES = len(PROVINCES_29)

# ============================================================
# 碳排放系数（农地利用六大碳源）
# ============================================================
CARBON_COEFFICIENTS = {
    "化肥": {
        "coefficient": 0.8956,
        "unit": "kg C / kg",
        "source": "West & ORNL (美国橡树岭国家实验室)",
    },
    "农药": {
        "coefficient": 4.9341,
        "unit": "kg C / kg",
        "source": "ORNL (美国橡树岭国家实验室)",
    },
    "农膜": {
        "coefficient": 5.18,
        "unit": "kg C / kg",
        "source": "IREEA (南京农业大学农业资源与生态环境研究所)",
    },
    "柴油": {
        "coefficient": 0.5927,
        "unit": "kg C / kg",
        "source": "IPCC (联合国气候变化政府间专门委员会)",
    },
    "翻耕": {
        "coefficient": 312.6,
        "unit": "kg C / km²",
        "source": "IABCR, CAS (中国农业大学生物技术学院)",
    },
    "灌溉": {
        "coefficient": 20.476,
        "unit": "kg C / hm²",
        "source": "Dubey et al.; 田云等修正 (火力发电间接碳排放)",
    },
}

# ============================================================
# 绘图配色 — SCI 学术风格
# ============================================================
COLOR_PALETTE = {
    "primary_blue": "#1F4E79",
    "secondary_blue": "#3A7BBF",
    "light_blue": "#6BAED6",
    "pale_blue": "#BDD7EE",
    "warm_orange": "#D4845A",
    "alert_red": "#B8454B",
    "gain_green": "#3A7D5A",
    "self_care": "#3A6B8C",
    "semi_disabled": "#D4845A",
    "disabled": "#B8454B",
    "dark_gray": "#4A4A4A",
    "medium_gray": "#888888",
    "light_gray": "#CCCCCC",
}

# ============================================================
# matplotlib 全局设置
# ============================================================
MPL_RC = {
    "font.family": "serif",
    "font.serif": ["Times New Roman", "DejaVu Serif"],
    "svg.fonttype": "none",
    "pdf.fonttype": 42,
    "axes.titlesize": 11,
    "axes.labelsize": 10,
    "xtick.labelsize": 8,
    "ytick.labelsize": 8,
    "legend.fontsize": 8,
    "figure.dpi": 300,
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.05,
}

# ============================================================
# python-docx 论文格式
# ============================================================
DOCX_STYLE = {
    "page_margin": 2.5,  # cm
    "body_font_name": "宋体",
    "body_font_name_en": "Times New Roman",
    "body_font_size": 12,  # pt (小四)
    "line_spacing": 1.5,
    "first_line_indent": 2,  # 字符
    "heading1_font_name": "黑体",
    "heading1_font_size": 16,  # 三号
    "heading2_font_name": "黑体",
    "heading2_font_size": 14,  # 四号
    "heading3_font_name": "黑体",
    "heading3_font_size": 12,  # 小四
    "table_title_font_size": 10.5,  # 五号
    "fig_title_font_size": 10.5,
    "ref_font_size": 10.5,
    "code_font_name": "Consolas",
    "code_font_size": 9,
}
