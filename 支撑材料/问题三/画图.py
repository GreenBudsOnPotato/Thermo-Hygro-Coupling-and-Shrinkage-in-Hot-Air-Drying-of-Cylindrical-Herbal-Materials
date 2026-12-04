# -*- coding: utf-8 -*-
"""
问题三：结果可视化
=====================================================================
读取同目录下的 result3.xlsx 与 附件1.xlsx，输出 5 张图：

    fig3_1_阈值穿越.png   中心/表面含水率时程 + 0.15 阈值跨越（含末段放大）
    fig3_2_半对数.png     全域最大值 C_max(t) 的半对数图与后期指数拟合
    fig3_3_剖面.png       不同时刻的径向含水率剖面
    fig3_4_云图.png       r-t 平面含水率时空云图 + 等值线
    fig3_5_收敛性.png     网格 / 时间步长无关性（数值取自 _tools/q3_conv.txt 等实跑记录）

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
RESULT_FILE = os.path.join(_HERE, "result3.xlsx")
ATTACH_FILE = os.path.join(_HERE, "附件1.xlsx")

# ---------- 口径（与 solve_problem3.py 一致） ----------
T_SWITCH = 7200.0
C_CRIT = 0.15
T_HOLD, C_HOLD = 49.8520, 0.048940
T_DRY_S = 206261.4                 # t_dry 实跑值（s）
T_DRY_H = T_DRY_S / 3600.0         # = 57.2948 h

matplotlib.rcParams["font.sans-serif"] = ["SimHei", "Microsoft YaHei"]
matplotlib.rcParams["axes.unicode_minus"] = False

# ---------- 读取结果 ----------
df = pd.read_excel(RESULT_FILE, sheet_name="Sheet1")
t = df.iloc[:, 0].to_numpy(dtype=float)                 # 时间 / s
r_cm = np.array([float(c) for c in df.columns[1:]])     # 到中心距离 / cm
C = df.iloc[:, 1:].to_numpy(dtype=float)                # 含水率 / (kg/kg)
th = t / 3600.0
Cmax = C.max(axis=1)                                     # 全域最大值（应在中心）

att = pd.read_excel(ATTACH_FILE)
att_t = att.iloc[:, 0].to_numpy(float)
att_T = att.iloc[:, 1].to_numpy(float)
att_C = att.iloc[:, 2].to_numpy(float)
_tq = np.minimum(t, T_SWITCH)
C_inf = np.interp(_tq, att_t, att_C)                     # 烘房水分浓度（阶段切换后恒定）

print(f"读取完成：{C.shape[0]} 个时刻 × {C.shape[1]} 个径向节点，"
      f"r = {r_cm[0]:.1f} ~ {r_cm[-1]:.1f} cm，t = {th[0]:.4f} ~ {th[-1]:.4f} h")
print(f"t_dry = {T_DRY_H:.4f} h；末行时刻 = {t[-1]:.0f} s；C_max 末值 = {Cmax[-1]:.4f} kg/kg")

# ============================================================
# 图 1：阈值穿越（含末段放大）
# ============================================================
fig, ax = plt.subplots(1, 2, figsize=(13, 5))

for a, xlim in ((ax[0], None), (ax[1], (45, T_DRY_H + 1.5))):
    a.axhline(C_CRIT, color="crimson", ls="--", lw=1.5, label="烘干阈值 C = 0.15")
    a.axhline(C_HOLD, color="gray", ls=":", lw=1.3, label=f"烘房 C∞ = {C_HOLD:.4f}")
    a.plot(th, C[:, 0], color="#2E86C1", lw=1.9, label="中心 r = 0 cm")
    a.plot(th, C[:, -1], color="#C0392B", lw=1.9, label="表面 r = 2.0 cm")
    a.axvline(T_DRY_H, color="green", lw=1.6, alpha=0.8,
              label=f"t_dry = {T_DRY_H:.2f} h")
    a.set_xlabel("时间 / h")
    a.set_ylabel("水分浓度 C / (kg/kg)")
    a.grid(alpha=0.3)
    a.legend(fontsize=8.5)
    if xlim:
        a.set_xlim(*xlim)
        a.set_ylim(0.04, 0.20)
ax[0].set_title("(a) 中心与表面水分浓度时程")
ax[1].set_title("(b) 末段放大：中心穿越 0.15")
# 标注穿越点
ax[1].plot([T_DRY_H], [C_CRIT], "o", color="green", ms=7, zorder=5)
ax[1].annotate(f"({T_DRY_H:.2f} h, 0.15)", xy=(T_DRY_H, C_CRIT),
               xytext=(T_DRY_H - 9.5, 0.168), fontsize=9,
               arrowprops=dict(arrowstyle="->", color="green"))
fig.tight_layout()
fig.savefig(os.path.join(_HERE, "fig3_1_阈值穿越.png"), dpi=200)
plt.close(fig)

# ============================================================
# 图 2：半对数 + 后期指数拟合
# ============================================================
mask = Cmax > C_HOLD
y = Cmax[mask] - C_HOLD
x = th[mask]
# 后期（30 h 之后）线性拟合 ln(C_max - C∞)
sel = x >= 30.0
p = np.polyfit(x[sel], np.log(y[sel]), 1)
tau = -1.0 / p[0]
print(f"后期（t >= 30 h）拟合：ln(C_max - C∞) = {p[0]:.5f} t + {p[1]:.4f} ⇒ 时间常数 τ = {tau:.1f} h")

fig, ax = plt.subplots(1, 2, figsize=(13, 5))
ax[0].semilogy(x, y, color="#2E86C1", lw=1.9, label=r"$C_{\max}-C_\infty$")
ax[0].semilogy(x[sel], np.exp(p[1]) * np.exp(p[0] * x[sel]), "r--", lw=1.6,
               label=f"后期指数拟合 τ = {tau:.1f} h")
ax[0].axvline(T_DRY_H, color="green", lw=1.5, alpha=0.8, label=f"t_dry = {T_DRY_H:.2f} h")
ax[0].set_xlabel("时间 / h")
ax[0].set_ylabel(r"$C_{\max}-C_\infty$ / (kg/kg)")
ax[0].set_title("(a) 最大值与平衡值之差（半对数）")
ax[0].grid(alpha=0.3, which="both")
ax[0].legend(fontsize=9)

# 干燥速率（每小时的含水率降幅）
# 注意：result3.xlsx 按题面要求只存 4 位小数，干燥末期 C_max 每小时仅降约 1e-4，
#       逐点差分会被舍入台阶污染成方波，故改用 ±3 h 的宽窗口差分。
W = 180                                   # ±3 h = 180 步 × 60 s
rate = np.full(len(Cmax), np.nan)
for k in range(1, len(Cmax)):
    k0 = max(0, k - W)
    k1 = min(len(Cmax) - 1, k + W)
    if th[k1] > th[k0]:
        rate[k] = -(Cmax[k1] - Cmax[k0]) / (th[k1] - th[k0])
ax[1].semilogy(th[1:], rate[1:], color="#8E44AD", lw=1.9)
ax[1].axvline(T_DRY_H, color="green", lw=1.5, alpha=0.8, label=f"t_dry = {T_DRY_H:.2f} h")
ax[1].axvline(T_SWITCH / 3600.0, color="orange", lw=1.4, ls="--",
              label=f"阶段切换 {T_SWITCH/3600:.0f} h 后")
ax[1].set_xlabel("时间 / h")
ax[1].set_ylabel(r"$|\mathrm{d}C_{\max}/\mathrm{d}t|$ / (kg/kg/h)")
ax[1].set_title("(b) 最大含水率下降速率（半对数，$\\pm$3 h 窗口差分）")
ax[1].grid(alpha=0.3, which="both")
ax[1].legend(fontsize=9)
fig.tight_layout()
fig.savefig(os.path.join(_HERE, "fig3_2_半对数.png"), dpi=200)
plt.close(fig)

# ============================================================
# 图 3：径向剖面
# ============================================================
prof_h = [6, 12, 24, 48, T_DRY_H]
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
colors = plt.cm.viridis(np.linspace(0, 0.9, len(prof_h)))
for k, hh in enumerate(prof_h):
    i = int(np.argmin(abs(t - hh * 3600)))
    ax[0].plot(r_cm, C[i, :], "o-", ms=3.5, lw=1.7, color=colors[k],
               label=f"t = {t[i]/3600:.2f} h")
# 断面平均
vol = np.concatenate(([0.25 * (0.1 / 2) ** 2 * 2], r_cm[1:-1] * 0.1 * 2, [0]))
vol[0] = (0.1 / 2) ** 2 / 2
vol[-1] = (2.0 ** 2 - (2.0 - 0.1 / 2) ** 2) / 2
Cavg = (C * vol).sum(axis=1) / vol.sum()
ax[1].plot(th, Cmax, color="#C0392B", lw=1.9, label=r"$C_{\max}$（中心）")
ax[1].plot(th, Cavg, color="#2E86C1", lw=1.9, label=r"断面平均 $\bar C$")
ax[1].plot(th, C[:, -1], color="#28B463", lw=1.9, label=r"$C$（表面）")
ax[1].axhline(C_CRIT, color="crimson", ls="--", lw=1.5, label="阈值 0.15")
ax[1].axhline(C_HOLD, color="gray", ls=":", lw=1.3, label=f"C∞ = {C_HOLD:.4f}")
ax[1].axvline(T_DRY_H, color="green", lw=1.5, alpha=0.8, label=f"t_dry = {T_DRY_H:.2f} h")
ax[1].set_xlabel("时间 / h")
ax[1].set_ylabel("水分浓度 / (kg/kg)")
ax[1].set_title("(b) 中心 / 平均 / 表面 三条时程对比")
ax[1].grid(alpha=0.3)
ax[1].legend(fontsize=8.5)
ax[0].axhline(C_CRIT, color="crimson", ls="--", lw=1.4, label="阈值 0.15")
ax[0].set_xlabel("到药材中心的距离 r / cm")
ax[0].set_ylabel("水分浓度 / (kg/kg)")
ax[0].set_title("(a) 不同时刻的径向剖面")
ax[0].grid(alpha=0.3)
ax[0].legend(fontsize=8.5)
fig.tight_layout()
fig.savefig(os.path.join(_HERE, "fig3_3_剖面.png"), dpi=200)
plt.close(fig)

# ============================================================
# 图 4：r-t 时空云图
# ============================================================
X, Y = np.meshgrid(th, r_cm, indexing="ij")
fig, ax = plt.subplots(1, 2, figsize=(14, 5))
p0 = ax[0].pcolormesh(X, Y, C, shading="auto", cmap="YlGnBu_r", vmin=0.0, vmax=2.6)
cs0 = ax[0].contour(X, Y, C, levels=[0.15, 0.2, 0.3, 0.5, 0.8, 1.2, 1.8, 2.4],
                    colors="r", linewidths=0.7)
ax[0].clabel(cs0, inline=True, fontsize=7, fmt="%.2f")
ax[0].axvline(T_DRY_H, color="lime", lw=1.8)
ax[0].set_xlabel("时间 / h")
ax[0].set_ylabel("到药材中心的距离 r / cm")
ax[0].set_title("(a) 水分浓度时空演化 / (kg/kg)")
fig.colorbar(p0, ax=ax[0])

# 干燥锋位置：C = 0.15 等值线对应的半径（在相邻节点间线性插值，避免 0.1 cm 阶梯）
front = []
for i in range(C.shape[0]):
    row = C[i, :]
    idx = np.where(row <= C_CRIT)[0]
    if len(idx) == 0:
        front.append(np.nan)
    else:
        j = idx[0]
        if j == 0:
            front.append(r_cm[0])
        else:
            c0, c1 = row[j - 1], row[j]
            frac = (c0 - C_CRIT) / (c0 - c1) if c0 > c1 else 0.0
            front.append(r_cm[j - 1] + frac * (r_cm[j] - r_cm[j - 1]))
front = np.array(front)
ax[1].plot(th, front, color="#C0392B", lw=2.0)
ax[1].axvline(T_DRY_H, color="green", lw=1.6, alpha=0.8, label=f"t_dry = {T_DRY_H:.2f} h")
ax[1].set_xlabel("时间 / h")
ax[1].set_ylabel("干燥锋位置 $r_f$ / cm")
ax[1].set_title("(b) $C=0.15$ 等值线（干燥锋）向中心推进")
ax[1].set_ylim(-0.05, 2.05)
ax[1].grid(alpha=0.3)
ax[1].legend(fontsize=9)
fig.tight_layout()
fig.savefig(os.path.join(_HERE, "fig3_4_云图.png"), dpi=200)
plt.close(fig)

# ============================================================
# 图 5：网格 / 时间步长无关性
#   数值来源（建模手实跑记录，见 _tools/q3_conv.txt、_tools/q3_indep.txt）：
#     t_dry(Nr)  : 20/40/80/160/320 -> 56.7446/57.2948/57.5685/57.6959/57.7515 h
#     t_dry(Nr) 二阶表面边界 : 20/40/80 -> 57.7069/57.7887/57.8227 h
#     t_dry(dt)  : 60/20/5 s -> 57.2948/57.2600/57.2470 h（Nr = 40）
#     Richardson 外推极限 : 57.79 h
# ============================================================
NR_LIST = np.array([20, 40, 80, 160, 320])
TDRY_NR = np.array([56.7446, 57.2948, 57.5685, 57.6959, 57.7515])
NR_O2 = np.array([20, 40, 80])
TDRY_O2 = np.array([57.7069, 57.7887, 57.8227])
DT_LIST = np.array([60, 20, 5])
TDRY_DT = np.array([57.2948, 57.2600, 57.2470])
T_LIMIT = 57.79

fig, ax = plt.subplots(1, 2, figsize=(13, 5))
ax[0].plot(NR_LIST, TDRY_NR, "o-", color="#2E86C1", lw=1.8, ms=7,
           label="标准一阶表面边界")
ax[0].plot(NR_O2, TDRY_O2, "s--", color="#E67E22", lw=1.6, ms=7,
           label="二阶表面边界（复核）")
ax[0].axhline(T_LIMIT, color="crimson", ls=":", lw=1.6,
              label=f"Richardson 极限 {T_LIMIT} h")
ax[0].plot([40], [57.2948], "*", color="red", ms=16, zorder=5, label="本文采用 $N_r=40$")
ax[0].set_xscale("log")
ax[0].set_xticks(NR_LIST)
ax[0].set_xticklabels([str(v) for v in NR_LIST])
ax[0].set_xlabel("径向网格数 $N_r$")
ax[0].set_ylabel("$t_{dry}$ / h")
ax[0].set_title("(a) 空间网格无关性")
ax[0].grid(alpha=0.3, which="both")
ax[0].legend(fontsize=8.5)

ax[1].plot(DT_LIST, TDRY_DT, "o-", color="#28B463", lw=1.8, ms=7)
ax[1].axhline(TDRY_DT[-1], color="crimson", ls=":", lw=1.6,
              label=f"$\\Delta t=5$ s 基准 {TDRY_DT[-1]:.4f} h")
ax[1].plot([60], [57.2948], "*", color="red", ms=16, zorder=5, label="本文采用 $\\Delta t=60$ s")
ax[1].set_xscale("log")
ax[1].set_xticks(DT_LIST)
ax[1].set_xticklabels([str(v) for v in DT_LIST])
ax[1].set_xlabel("时间步长 $\\Delta t$ / s")
ax[1].set_ylabel("$t_{dry}$ / h")
ax[1].set_title("(b) 时间步长无关性（$N_r=40$）")
ax[1].grid(alpha=0.3, which="both")
ax[1].legend(fontsize=8.5)
_spread = TDRY_DT[0] - TDRY_DT[-1]
ax[1].text(0.42, 0.12,
           f"极差 {_spread:.4f} h\n相对 {_spread/TDRY_DT[-1]*100:.3f}%",
           transform=ax[1].transAxes, fontsize=9,
           bbox=dict(boxstyle="round", fc="white", ec="gray", alpha=0.9))
fig.tight_layout()
fig.savefig(os.path.join(_HERE, "fig3_5_收敛性.png"), dpi=200)
plt.close(fig)

print("已生成：fig3_1_阈值穿越.png / fig3_2_半对数.png / fig3_3_剖面.png / "
      "fig3_4_云图.png / fig3_5_收敛性.png")
