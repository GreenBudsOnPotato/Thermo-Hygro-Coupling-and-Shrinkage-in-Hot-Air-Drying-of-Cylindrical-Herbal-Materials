# -*- coding: utf-8 -*-
"""
附件1 数据可视化
绘制烘房温度随时间变化的曲线。

运行环境：Python 3 + pandas + matplotlib + openpyxl
安装依赖：pip install pandas matplotlib openpyxl
"""
import pandas as pd
import matplotlib
import matplotlib.pyplot as plt

# ---------- 1. 中文显示设置（Windows）----------
matplotlib.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei']
matplotlib.rcParams['axes.unicode_minus'] = False

# ---------- 2. 读取数据 ----------
FILE = r"附件1.xlsx"          # ← 改成你电脑上的实际路径
df = pd.read_excel(FILE, sheet_name=0)
df.columns = ['时间', '温度', '水分浓度']   # 保险起见重命名（原表头就是这三列）

t = df['时间'].to_numpy(dtype=float)        # 时间 / s
T = df['温度'].to_numpy(dtype=float)        # 温度 / °C


# ---------- 3. 绘图：温度 - 时间 ----------
fig, ax = plt.subplots(figsize=(10, 6))

ax.plot(t, T, color='#C0392B', lw=2.0, label='烘房温度')

# 标注两个阶段的转折（约 8000 s 后进入恒温平台）
ax.axhline(T.max(), color='gray', ls='--', lw=1, alpha=0.6)
ax.axvline(8000, color='gray', ls=':', lw=1, alpha=0.6)

ax.set_xlabel('时间 / s', fontsize=13)
ax.set_ylabel('烘房温度 / ℃', fontsize=13)
ax.set_title('附件1：烘房温度随时间的变化', fontsize=15)
ax.grid(True, ls='--', alpha=0.4)
ax.legend(fontsize=12)
ax.set_xlim(0, t.max())

fig.tight_layout()
plt.savefig('fig1_温度-时间.png', dpi=300)
plt.show()

