# 农林杯A题：农业数字经济与农业低碳发展协调分析建模

> 第六届农林杯大学生数学建模与计算机应用竞赛 · A题 · 完整开源

[![Python](https://img.shields.io/badge/Python-3.11-blue)](https://python.org)
[![License](https://img.shields.io/badge/License-MIT-green)](LICENSE)

## 项目简介

本项目为中国"农林杯"数学建模竞赛A题（农业数字经济与低碳发展协调分析）的完整建模方案。基于2011-2021年中国30个省份的面板数据，综合运用**熵权法、IPCC碳排放系数法、Global-SBM(VRS)效率评价、Bootstrap面板门槛回归、XGBoost-SHAP可解释性框架及耦合协调度模型**，系统研究了农村数字经济与农业碳排放效率之间的非线性协调机制。

### 核心发现

- **数字经济自身无显著门槛**（Bootstrap P=0.15），但**农业机械化水平是最关键的调节门槛**（P<0.001）：低机械化阶段β₁=-0.19，跨越高机械化门槛后跃升至β₂=1.03
- 农业碳排放近60%来自化肥使用，精准施肥是首要减排路径
- 2021年数字经济-碳效率耦合协调度均值0.506，处于濒临失调向勉强协调过渡阶段
- 高速情景下2030年协调度可达0.865（良好协调），但距离优质协调(D>0.90)仍有差距

## 项目结构

```
农林杯/
├── pipeline/              # 建模全流程代码
│   ├── 01_data_clean.py   # 数据清洗：三源合并+劳动力平滑+可比价
│   ├── 02_run_all.py      # 核心模型：碳排放→SBM→门槛→耦合→情景
│   ├── 03_advanced.py     # 高级分析：XGBoost+SHAP+Moran's I+Super-SBM
│   ├── gen_new_figures.py # SCI图表：棒棒糖图/KDE/JointPlot
│   ├── paper_v2.py        # 论文生成：python-docx，16图10表12公式
│   └── run_all.py         # 一键复现入口
├── src/                   # 工具模块
│   ├── config.py          # 全局配置（系数/配色/省份）
│   ├── task1_digital_economy/  # 数字经济指数（熵权法）
│   ├── task2_carbon/           # 碳排放+SBM-DEA
│   ├── task3_coordination/     # 耦合协调+门槛+XGBoost
│   └── utils/
│       ├── plot_utils.py  # SCI绘图工具
│       └── paper_builder.py    # python-docx论文框架
├── data/
│   ├── raw/               # 原始数据（北大DFI指数）
│   ├── interim/           # 清洗后中间产物
│   └── processed/         # 最终面板数据
└── 学习文档/               # 完整技术文档
    └── 学习文档_农林杯A题全流程.md
```

## 快速开始

```bash
# 安装依赖
pip install pandas numpy scipy xgboost shap statsmodels openpyxl python-docx matplotlib

# 一键复现（需先放置原始数据到 data/raw/）
cd pipeline
python run_all.py
```

## 方法概览

| 步骤 | 方法 | 产出 |
|---|---|---|
| 数字经济测度 | 熵权法（19指标×4维度） | 数字经济综合指数 |
| 碳排放核算 | IPCC系数法（6碳源）+ C/CO₂e双轨报告 | 碳排放总量与结构 |
| 效率评价 | Global-SBM(VRS, 4投入) + Super-SBM稳健性 | 碳排放效率值 |
| 门槛检验 | Hansen(1999) + Bootstrap 300次 + 3门槛变量 | 门槛值γ与系数β |
| 非线性分析 | XGBoost三模型(M1/M2/M3) + SHAP可解释性 | 维度贡献排序 |
| 空间分析 | Moran's I + Queen邻接权重 | 空间集聚特征 |
| 情景预测 | CAGR分位数 + 自回归滚动至2030 | 三情景协调度趋势 |

## 数据来源

- 《中国农村统计年鉴》(2012-2022)
- 国家统计局分省年度数据库
- 北京大学数字普惠金融指数（第三期，2011-2023）

## 许可证

MIT License
