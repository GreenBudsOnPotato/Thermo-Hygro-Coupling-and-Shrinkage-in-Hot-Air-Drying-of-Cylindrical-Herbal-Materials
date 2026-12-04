# -*- coding: utf-8 -*-
"""
问题一：结果可视化
=====================================================================
读取同目录下的 result1.xlsx（由 solve_problem1.py 生成）与 附件1.xlsx，
输出 4 张图到同目录：

    fig1_曲线.png       多半径的温度 / 水分浓度 时程曲线（含烘房条件）
    fig2_径向剖面.png   不同时刻沿半径的剖面（温度 / 水分浓度）
    fig3_时空云图.png   r-t 平面云图 + 等值线
    fig4_模型校验.png   温度物理约束 + 能量收支

依赖：numpy pandas matplotlib openpyxl
    pip install numpy pandas matplotlib openpyxl
"""

import os

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ---------- 路径（相对于本脚本所在目录） ----------
_HERE = os.path.dirname(os.path.abspath(__file__))
RESULT_FILE = os.path.join(_HERE, "result1.xlsx")
ATTACH_FILE = os.path.join(_HERE, "附件1.xlsx")

# ---------- 中文显示 ----------
matplotlib.rcParams["font.sans-serif"] = ["SimHei", "Microsoft YaHei"]
matplotlib.rcParams["axes.unicode_minus"] = False

# ---------- 读取结果 ----------
T_df = pd.read_excel(RESULT_FILE, sheet_name="温度")
C_df = pd.read_excel(RESULT_FILE, sheet_name="水分浓度")

t = T_df.iloc[:, 0].to_numpy(dtype=float)                      # 时间 / s
r = np.array([float(c) for c in T_df.columns[1:]])             # 距离 / cm
TA = T_df.iloc[:, 1:].to_numpy(dtype=float)                    # 温度 (nt, 21)
CA = C_df.iloc[:, 1:].to_numpy(dtype=float)                    # 水分浓度 (nt, 21)

# 烘房条件（附件1）
att = pd.read_excel(ATTACH_FILE)
Tinf = np.interp(t, att.iloc[:, 0].to_numpy(float), att.iloc[:, 1].to_numpy(float))
Cinf = np.interp(t, att.iloc[:, 0].to_numpy(float), att.iloc[:, 2].to_numpy(float))

print(f"读取完成：{TA.shape[0]} 个时刻 × {TA.shape[1]} 个径向节点，"
      f"r = {r[0]:.1f} ~ {r[-1]:.1f} cm")

# 用于绘图的 5 个半径（0 / 0.5 / 1 / 1.5 / 2 cm）
sel = [int(round(d / (r[1] - r[0]))) for d in (0, 0.5, 1, 1.5, 2)]
colors = ["#2E86C1", "#28B463", "#F1C40F", "#E67E22", "#C0392B"]

# ============================================================
# 图1：多半径 温度-时间 / 水分浓度-时间
# ============================================================
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
ax[0].plot(t / 60, Tinf, "k--", lw=1.6, label="烘房温度（附件1）")
for k_, j in enumerate(sel):
    ax[0].plot(t / 60, TA[:, j], color=colors[k_], lw=1.8, label=f"r = {r[j]:.1f} cm")
ax[0].set_xlabel("时间 / min"); ax[0].set_ylabel("温度 / ℃")
ax[0].set_title("(a) 药材温度随时间变化"); ax[0].legend(fontsize=9); ax[0].grid(alpha=.3)
for k_, j in enumerate(sel):
    ax[1].plot(t / 60, CA[:, j], color=colors[k_], lw=1.8, label=f"r = {r[j]:.1f} cm")
ax[1].set_xlabel("时间 / min"); ax[1].set_ylabel("水分浓度 / (kg/kg)")
ax[1].set_title("(b) 药材水分浓度随时间变化"); ax[1].legend(fontsize=9); ax[1].grid(alpha=.3)
fig.tight_layout(); fig.savefig(os.path.join(_HERE, "fig1_曲线.png"), dpi=200); plt.close(fig)

# ============================================================
# 图2：不同时刻的径向剖面
# ============================================================
ts = [300, 600, 900, 1200, 1500, 1800]
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
for i, tt in enumerate(ts):
    n = int(tt) - 1
    c = plt.cm.viridis(i / max(len(ts) - 1, 1))
    ax[0].plot(r, TA[n, :], "o-", ms=3, color=c, lw=1.6, label=f"t = {tt} s")
    ax[1].plot(r, CA[n, :], "o-", ms=3, color=c, lw=1.6, label=f"t = {tt} s")
ax[0].set_xlabel("到中心距离 r / cm"); ax[0].set_ylabel("温度 / ℃")
ax[0].set_title("(a) 温度径向剖面"); ax[0].legend(fontsize=8); ax[0].grid(alpha=.3)
ax[1].set_xlabel("到中心距离 r / cm"); ax[1].set_ylabel("水分浓度 / (kg/kg)")
ax[1].set_title("(b) 水分浓度径向剖面"); ax[1].legend(fontsize=8); ax[1].grid(alpha=.3)
fig.tight_layout(); fig.savefig(os.path.join(_HERE, "fig2_径向剖面.png"), dpi=200); plt.close(fig)

# ============================================================
# 图3：r-t 平面时空云图
# ============================================================
X, Y = np.meshgrid(t / 60, r, indexing="ij")
fig, ax = plt.subplots(1, 2, figsize=(14, 5))
p0 = ax[0].pcolormesh(X, Y, TA, shading="auto", cmap="inferno")
cs0 = ax[0].contour(X, Y, TA, levels=8, colors="w", linewidths=0.6)
ax[0].clabel(cs0, inline=True, fontsize=7, fmt="%.0f")
ax[0].set_xlabel("时间 / min"); ax[0].set_ylabel("到中心距离 r / cm")
ax[0].set_title("(a) 温度时空演化 / ℃"); fig.colorbar(p0, ax=ax[0])
p1 = ax[1].pcolormesh(X, Y, CA, shading="auto", cmap="YlGnBu_r")
cs1 = ax[1].contour(X, Y, CA, levels=8, colors="r", linewidths=0.6)
ax[1].clabel(cs1, inline=True, fontsize=7, fmt="%.1f")
ax[1].set_xlabel("时间 / min"); ax[1].set_ylabel("到中心距离 r / cm")
ax[1].set_title("(b) 水分浓度时空演化 / (kg/kg)"); fig.colorbar(p1, ax=ax[1])
fig.tight_layout(); fig.savefig(os.path.join(_HERE, "fig3_时空云图.png"), dpi=200); plt.close(fig)

# ============================================================
# 图4：模型校验（物理约束 + 能量收支）
# ============================================================
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
ax[0].plot(t / 60, Tinf, "k--", lw=1.4, label="烘房温度")
ax[0].plot(t / 60, TA[:, -1], color="#C0392B", lw=1.8, label="药材表面 r = 2.0 cm")
ax[0].plot(t / 60, TA[:, 0], color="#2E86C1", lw=1.8, label="药材中心 r = 0 cm")
ax[0].set_xlabel("时间 / min"); ax[0].set_ylabel("温度 / ℃")
ax[0].set_title("(a) 药材始终低于烘房、表面高于中心")
ax[0].legend(fontsize=9); ax[0].grid(alpha=.3)

# 能量收支（30 min，单位面积）
rho, cp, km, h, Lv = 820.0, 2600.0, 8.0e-7, 25.0, 2.26e6
q_conv = np.sum(h * (Tinf - TA[:, -1])) * 1.0                 # J/m2
q_lat = np.sum(Lv * km * (CA[:, -1] - Cinf)) * 1.0            # J/m2
names = ["对流得热", "蒸发吸热"]
vals = [q_conv, q_lat]
bars = ax[1].bar(names, vals, color=["#E67E22", "#2E86C1"], width=0.5)
for b, v in zip(bars, vals):
    ax[1].text(b.get_x() + b.get_width() / 2, v, f"{v:.0f}", ha="center", va="bottom", fontsize=10)
ax[1].set_ylabel("热流密度 / (J/m2)")
ax[1].set_title(f"(b) 30 min 能量：潜热占对流得热 {q_lat/q_conv*100:.1f}%")
ax[1].grid(alpha=.3, axis="y")
fig.tight_layout(); fig.savefig(os.path.join(_HERE, "fig4_模型校验.png"), dpi=200); plt.close(fig)

print("已生成：fig1_曲线.png / fig2_径向剖面.png / fig3_时空云图.png / fig4_模型校验.png")
