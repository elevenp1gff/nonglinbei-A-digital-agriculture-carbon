"""
run_all.py — 农林杯A题 一键复现
=================================
运行顺序: 数据清洗 → 核心模型 → 高级分析 → 图表生成 → 论文输出
所有随机种子固定为42, 确保可复现
"""
import subprocess, sys, os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

scripts = [
    ('01_data_clean.py',       '数据清洗与平衡面板构建'),
    ('02_run_all.py',           '核心模型(SBM/门槛/耦合/情景)'),
    ('03_advanced.py',          '高级分析(XGBoost+Moran+Super-SBM)'),
    ('gen_new_figures.py',      'SCI图表生成(4张)'),
    ('paper_v2.py',             '论文生成(16图+10表+12公式)'),
]

for script, desc in scripts:
    print(f'\n{\"=\"*60}')
    print(f'[{scripts.index((script,desc))+1}/{len(scripts)}] {desc}')
    print(f'{\"=\"*60}')
    result = subprocess.run([sys.executable, script], capture_output=False)
    if result.returncode != 0:
        print(f'✗ {script} 失败 (exit code {result.returncode})')
        sys.exit(1)

print(f'\n{\"=\"*60}')
print('✓ 全流程完成!')
print(f'  论文: paper/农林杯A题_精修论文_v2.docx')
print(f'  数据: results/ 目录')
print(f'  代码: pipeline/ 目录')
print(f'{\"=\"*60}')
