# -*- coding: utf-8 -*-
"""
问题二：结果可视化
读取同目录下的 result2.xlsx 与 附件1.xlsx，输出 4 张图：
    fig2_1_曲线.png      多半径的温度 / 水分浓度 时程曲线（叠加烘房条件）
    fig2_2_剖面.png      不同时刻沿半径的剖面（温度 / 水分浓度）
    fig2_3_云图.png      r-t 平面时空云图 + 等值线
    fig2_4_诊断.png      药材与烘房温度对比及温差
依赖：numpy pandas matplotlib openpyxl
"""

import os

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ---------- 路径（相对于本脚本所在目录） ----------
_HERE = os.path.dirname(os.path.abspath(__file__))
RESULT_FILE = os.path.join(_HERE, "result2.xlsx")
ATTACH_FILE = os.path.join(_HERE, "附件1.xlsx")

# ---------- 时间轴单位：'h'（小时）/ 'min'（分钟）/ 's'（秒） ----------
TIME_UNIT = "h"
_TDIV = {"h": 3600.0, "min": 60.0, "s": 1.0}[TIME_UNIT]

# ---------- 中文显示 ----------
matplotlib.rcParams["font.sans-serif"] = ["SimHei", "Microsoft YaHei"]
matplotlib.rcParams["axes.unicode_minus"] = False

# ---------- 读取结果 ----------
T_df = pd.read_excel(RESULT_FILE, sheet_name="温度")
C_df = pd.read_excel(RESULT_FILE, sheet_name="水分浓度")

t = T_df.iloc[:, 0].to_numpy(dtype=float)                  # 时间 / s
r = np.array([float(c) for c in T_df.columns[1:]])         # 距离 / cm
TA = T_df.iloc[:, 1:].to_numpy(dtype=float)
CA = C_df.iloc[:, 1:].to_numpy(dtype=float)

# 烘房条件（附件1；T_SWITCH 之后按恒温处理）—— 与求解器保持一致
T_SWITCH = 7200.0          # 需与 问题二.py 中的 T_SWITCH 相同
att = pd.read_excel(ATTACH_FILE)
att_t = att.iloc[:, 0].to_numpy(float)
att_T = att.iloc[:, 1].to_numpy(float)
att_C = att.iloc[:, 2].to_numpy(float)
_tq = np.minimum(t, T_SWITCH)
Tinf = np.interp(_tq, att_t, att_T)
Cinf = np.interp(_tq, att_t, att_C)

print(f"读取完成：{TA.shape[0]} 个时刻 × {TA.shape[1]} 个径向节点，r = {r[0]:.1f} ~ {r[-1]:.1f} cm")

sel = [int(round(d / (r[1] - r[0]))) for d in (0, 0.5, 1.0, 1.5, 2.0)]
colors = ["#2E86C1", "#28B463", "#F1C40F", "#E67E22", "#C0392B"]
x = t / _TDIV

# ============================================================
# 图1：多半径 温度-时间 / 水分浓度-时间
# ============================================================
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
ax[0].plot(x, Tinf, "k--", lw=1.6, label="烘房温度（附件1）")
for k_, j in enumerate(sel):
    ax[0].plot(x, TA[:, j], color=colors[k_], lw=1.8, label=f"r = {r[j]:.1f} cm")
ax[0].set_xlabel(f"时间 / {TIME_UNIT}"); ax[0].set_ylabel("温度 / ℃")
ax[0].set_title("(a) 药材温度随时间变化"); ax[0].legend(fontsize=9); ax[0].grid(alpha=.3)
for k_, j in enumerate(sel):
    ax[1].plot(x, CA[:, j], color=colors[k_], lw=1.8, label=f"r = {r[j]:.1f} cm")
ax[1].plot(x, Cinf, "k--", lw=1.4, label="烘房水分浓度")
ax[1].set_xlabel(f"时间 / {TIME_UNIT}"); ax[1].set_ylabel("水分浓度 / (kg/kg)")
ax[1].set_title("(b) 药材水分浓度随时间变化"); ax[1].legend(fontsize=9); ax[1].grid(alpha=.3)
fig.tight_layout(); fig.savefig(os.path.join(_HERE, "fig2_1_曲线.png"), dpi=200); plt.close(fig)

# ============================================================
# 图2：不同时刻的径向剖面
# ============================================================
ts_h = [0.5, 1.0, 1.5, 2.0, 2.5, 3.0]
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
for i, th in enumerate(ts_h):
    n = min(int(th * 3600) - 1, len(t) - 1)
    c = plt.cm.viridis(i / max(len(ts_h) - 1, 1))
    ax[0].plot(r, TA[n, :], "o-", ms=3, color=c, lw=1.6, label=f"t = {th} h")
    ax[1].plot(r, CA[n, :], "o-", ms=3, color=c, lw=1.6, label=f"t = {th} h")
ax[0].set_xlabel("到中心距离 r / cm"); ax[0].set_ylabel("温度 / ℃")
ax[0].set_title("(a) 温度径向剖面"); ax[0].legend(fontsize=8); ax[0].grid(alpha=.3)
ax[1].set_xlabel("到中心距离 r / cm"); ax[1].set_ylabel("水分浓度 / (kg/kg)")
ax[1].set_title("(b) 水分浓度径向剖面"); ax[1].legend(fontsize=8); ax[1].grid(alpha=.3)
fig.tight_layout(); fig.savefig(os.path.join(_HERE, "fig2_2_剖面.png"), dpi=200); plt.close(fig)

# ============================================================
# 图3：r-t 平面时空云图
# ============================================================
X, Y = np.meshgrid(x, r, indexing="ij")
fig, ax = plt.subplots(1, 2, figsize=(14, 5))
p0 = ax[0].pcolormesh(X, Y, TA, shading="auto", cmap="inferno")
cs0 = ax[0].contour(X, Y, TA, levels=8, colors="w", linewidths=0.6)
ax[0].clabel(cs0, inline=True, fontsize=7, fmt="%.0f")
ax[0].set_xlabel(f"时间 / {TIME_UNIT}"); ax[0].set_ylabel("到中心距离 r / cm")
ax[0].set_title("(a) 温度时空演化 / ℃"); fig.colorbar(p0, ax=ax[0])
p1 = ax[1].pcolormesh(X, Y, CA, shading="auto", cmap="YlGnBu_r")
cs1 = ax[1].contour(X, Y, CA, levels=8, colors="r", linewidths=0.6)
ax[1].clabel(cs1, inline=True, fontsize=7, fmt="%.1f")
ax[1].set_xlabel(f"时间 / {TIME_UNIT}"); ax[1].set_ylabel("到中心距离 r / cm")
ax[1].set_title("(b) 水分浓度时空演化 / (kg/kg)"); fig.colorbar(p1, ax=ax[1])
fig.tight_layout(); fig.savefig(os.path.join(_HERE, "fig2_3_云图.png"), dpi=200); plt.close(fig)

# ============================================================
# 图4：模型诊断（药材 vs 烘房 + 温差）
# ============================================================
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
ax[0].plot(x, Tinf, "k--", lw=1.6, label="烘房温度 T∞")
ax[0].plot(x, TA[:, -1], color="#C0392B", lw=1.8, label="药材表面 r = 2.0 cm")
ax[0].plot(x, TA[:, 0], color="#2E86C1", lw=1.8, label="药材中心 r = 0 cm")
ax[0].set_xlabel(f"时间 / {TIME_UNIT}"); ax[0].set_ylabel("温度 / ℃")
ax[0].set_title("(a) 药材温度与烘房温度对比")
ax[0].legend(fontsize=9); ax[0].grid(alpha=.3)

ax[1].plot(x, TA[:, -1] - Tinf, color="#C0392B", lw=1.8, label="表面 - 烘房")
ax[1].plot(x, TA[:, 0] - Tinf, color="#2E86C1", lw=1.8, label="中心 - 烘房")
ax[1].axhline(0, color="gray", ls=":", lw=1)
ax[1].set_xlabel(f"时间 / {TIME_UNIT}"); ax[1].set_ylabel("温差 / K")
ax[1].set_title("(b) 药材与烘房的温差")
ax[1].legend(fontsize=9); ax[1].grid(alpha=.3)
fig.tight_layout(); fig.savefig(os.path.join(_HERE, "fig2_4_诊断.png"), dpi=200); plt.close(fig)

print("已生成：fig2_1_曲线.png / fig2_2_剖面.png / fig2_3_云图.png / fig2_4_诊断.png")
