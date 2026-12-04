# -*- coding: utf-8 -*-
"""
问题四：结果可视化
=====================================================================
读取同目录下的 result4.xlsx、附件2.xlsx，并（若存在）读取 ../问题三/result3.xlsx
用于与问题三对照，输出 5 张图：

    fig4_1_收缩与干燥锋.png   R(t) 收缩曲线 + C=0.15 干燥锋位置推进
    fig4_2_含水率时程.png     各材料点 C(t) 与阈值穿越（含末段放大）
    fig4_3_剖面.png           不同时刻 C(r)：当前物理半径视角 + 材料坐标视角
    fig4_4_与问题三对比.png    两问 C_max(t) 对照 + 三算例 t_dry 柱状图
    fig4_5_半对数与速率.png    C_max-C∞ 半对数与后期指数拟合 + 下降速率

重要说明（列坐标含义）：
  result4.xlsx 的数字列标签是**材料点**（初始时刻到药材中心的距离 /cm），
  末列「药材表面」是 xi=1 的最外层材料点。当前物理半径为 r = xi * R(t)，
  其中 xi = 标签/2.0（末列 xi = 1），R(t) 由附件2 给出（2.000 cm -> 1.198 cm）。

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
RESULT_FILE = os.path.join(_HERE, "result4.xlsx")
ATTACH2 = os.path.join(_HERE, "附件2.xlsx")
RESULT3_FILE = os.path.normpath(os.path.join(_HERE, "..", "问题三", "result3.xlsx"))

# ---------- 口径常量（与 solve_problem4.py 一致） ----------
R0_CM = 2.0                     # 初始半径 cm
T_SWITCH = 7200.0
C_CRIT = 0.15
T_HOLD, C_HOLD = 49.8520, 0.048940
T_DRY_S = 184375.5              # 实跑 t_dry（s），见 _tools/q4_run_out.txt
T_DRY_H = T_DRY_S / 3600.0      # = 51.2154 h

# 对照算例的 t_dry / h（建模手实跑记录，见 _tools/q4_decomp.txt）：
#   问题三（附录3 + 不收缩）= 57.2948；附录4 + 不收缩 = 130.0037；问题四 = 51.2154
CMP_LABELS = ["问题三\n附录3·不收缩", "对照\n附录4·不收缩", "问题四\n附录4·收缩"]
CMP_TDRY = [57.2948, 130.0037, 51.2154]

matplotlib.rcParams["font.sans-serif"] = ["SimHei", "Microsoft YaHei"]
matplotlib.rcParams["axes.unicode_minus"] = False

# ---------- 读取结果 ----------
df = pd.read_excel(RESULT_FILE, sheet_name="Sheet1")
t = df.iloc[:, 0].to_numpy(dtype=float)                  # 时间 / s
labels = list(df.columns[1:])
th = t / 3600.0
C = df.iloc[:, 1:].to_numpy(dtype=float)                 # 含水率 / (kg/kg)

# 由列标签换算材料坐标 xi（数字列 = 初始距离 cm / R0；末列「药材表面」= 1）
xi_col = []
for lab in labels:
    if isinstance(lab, str):
        xi_col.append(1.0)
    else:
        xi_col.append(float(lab) / R0_CM)
xi_col = np.array(xi_col)
NCOL = len(labels)

# ---------- 附件2：收缩半径 ----------
att2 = pd.read_excel(ATTACH2)
t_R = att2.iloc[:, 0].to_numpy(float)
R_cm = att2.iloc[:, 1].to_numpy(float)                   # /cm


def R_of(ts):
    """半径插值 /cm；t 超出附件2 范围时取端点（t > 259200 s 后恒为 1.198 cm）"""
    return np.interp(ts, t_R, R_cm)


R_t = R_of(t)                                            # 每个时间层的半径
Cmax = C[:, 0]                                           # 中心材料点即全域最大值
Cmax3 = Cmax - C_HOLD

print(f"读取完成：{C.shape[0]} 个时刻 × {C.shape[1]} 列；"
      f"t = {th[0]:.4f} ~ {th[-1]:.4f} h")
print(f"材料坐标 xi：{xi_col[0]:.3f} ... {xi_col[-1]:.3f}")
print(f"半径：R(0) = {R_of(0):.4f} cm -> R(t_dry) = {R_of(T_DRY_S):.4f} cm；"
      f"t_dry = {T_DRY_H:.4f} h")
print(f"C_max 末值 = {Cmax[-1]:.4f} kg/kg（阈值 {C_CRIT}）")

# ---------- 物理半径坐标（每个时间层、每个材料点的当前位置） ----------
r_phys = xi_col[None, :] * R_t[:, None]                  # /cm，形状 (nt, ncol)

# ============================================================
# 图 1：收缩 R(t) 与 干燥锋推进
# ============================================================
front_t, front_r = [], []
for i in range(C.shape[0]):
    row = C[i, :]
    idx = np.where(row <= C_CRIT)[0]
    if len(idx) == 0:
        front_t.append(th[i]); front_r.append(np.nan); continue
    j = idx[0]
    if j == 0:
        rf = 0.0
    else:
        c0, c1 = row[j - 1], row[j]
        frac = (c0 - C_CRIT) / (c0 - c1) if c0 > c1 else 0.0
        rf = r_phys[i, j - 1] + frac * (r_phys[i, j] - r_phys[i, j - 1])
    front_t.append(th[i]); front_r.append(rf)
front_t = np.array(front_t); front_r = np.array(front_r)

fig, ax = plt.subplots(1, 2, figsize=(13, 5))
ax[0].plot(t_R / 3600.0, R_cm, "o-", ms=3, lw=1.7, color="#2E86C1",
           label="附件2 实测 + 分段线性插值")
ax[0].plot(th, R_t, "--", color="#E67E22", lw=1.4, label="计算所用 $R(t)$")
ax[0].axvline(T_DRY_H, color="green", lw=1.6, alpha=0.8,
              label=f"$t_{{dry}}$ = {T_DRY_H:.2f} h")
for hh, txt in ((0, "$R(0)$=2.000"), (24, "$R(24\\mathrm{h})$=1.204")):
    ax[0].annotate(txt, xy=(hh, float(R_of(hh * 3600))),
                   xytext=(hh + 4, float(R_of(hh * 3600)) + 0.16), fontsize=9,
                   arrowprops=dict(arrowstyle="->", color="gray"))
ax[0].set_xlabel("时间 / h")
ax[0].set_ylabel("药材半径 $R$ / cm")
ax[0].set_title("(a) 药材半径随时间收缩（$R/L$=8%，端面忽略）")
ax[0].grid(alpha=0.3)
ax[0].legend(fontsize=8.5, loc="upper right")

ax[1].plot(th, R_t, "-", color="#E67E22", lw=1.9, label="药材外表面 $R(t)$")
ax[1].plot(front_t, front_r, "-", color="#C0392B", lw=1.9,
           label="$C=0.15$ 干燥锋位置 $r_f$")
ax[1].axvline(T_DRY_H, color="green", lw=1.6, alpha=0.8,
              label=f"$t_{{dry}}$ = {T_DRY_H:.2f} h")
ax[1].set_xlabel("时间 / h")
ax[1].set_ylabel("到药材中心的距离 / cm")
ax[1].set_title("(b) 干燥锋自表面向中心推进（收缩域）")
ax[1].set_ylim(-0.05, 2.1)
ax[1].grid(alpha=0.3)
ax[1].legend(fontsize=8.5)
fig.tight_layout()
fig.savefig(os.path.join(_HERE, "fig4_1_收缩与干燥锋.png"), dpi=200)
plt.close(fig)

# ============================================================
# 图 2：含水率时程与阈值穿越
# ============================================================
sel_cols = [0, NCOL // 4, NCOL // 2, 3 * NCOL // 4, NCOL - 1]
sel_names = ["材料点 0 cm", "0.5 cm", "1.0 cm", "1.5 cm", "药材表面"]
colors = ["#2E86C1", "#28B463", "#F1C40F", "#E67E22", "#C0392B"]

fig, ax = plt.subplots(1, 2, figsize=(13, 5))
for a, xlim in ((ax[0], None), (ax[1], (40, T_DRY_H + 2))):
    a.axhline(C_CRIT, color="crimson", ls="--", lw=1.5, label="烘干阈值 0.15")
    a.axhline(C_HOLD, color="gray", ls=":", lw=1.3, label=f"$C_\\infty$ = {C_HOLD:.4f}")
    for k, j in enumerate(sel_cols):
        a.plot(th, C[:, j], color=colors[k], lw=1.8, label=sel_names[k])
    a.axvline(T_DRY_H, color="green", lw=1.6, alpha=0.8,
              label=f"$t_{{dry}}$ = {T_DRY_H:.2f} h")
    a.set_xlabel("时间 / h")
    a.set_ylabel("水分浓度 $C$ / (kg/kg)")
    a.grid(alpha=0.3)
    a.legend(fontsize=8, ncol=1)
    if xlim:
        a.set_xlim(*xlim); a.set_ylim(0.04, 0.22)
ax[0].set_title("(a) 各材料点水分浓度时程")
ax[1].set_title("(b) 末段放大：中心材料点穿越 0.15")
ax[1].plot([T_DRY_H], [C_CRIT], "o", color="green", ms=7, zorder=5)
ax[1].annotate(f"({T_DRY_H:.2f} h, 0.15)", xy=(T_DRY_H, C_CRIT),
               xytext=(T_DRY_H - 9.5, 0.185), fontsize=9,
               arrowprops=dict(arrowstyle="->", color="green"))
fig.tight_layout()
fig.savefig(os.path.join(_HERE, "fig4_2_含水率时程.png"), dpi=200)
plt.close(fig)

# ============================================================
# 图 3：径向剖面（当前物理半径视角 + 材料坐标视角）
# ============================================================
prof_h = [6, 12, 24, 48, T_DRY_H]
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
cmap = plt.cm.viridis(np.linspace(0, 0.9, len(prof_h)))
for k, hh in enumerate(prof_h):
    i = int(np.argmin(abs(th - hh)))
    # (a) 当前物理半径
    ax[0].plot(r_phys[i, :], C[i, :], "o-", ms=3.5, lw=1.7, color=cmap[k],
               label=f"t = {th[i]:.2f} h（$R$={R_t[i]:.3f} cm）")
    # (b) 材料坐标（初始距离）
    ax[1].plot(xi_col * R0_CM, C[i, :], "o-", ms=3.5, lw=1.7, color=cmap[k],
               label=f"t = {th[i]:.2f} h")
for a in ax:
    a.axhline(C_CRIT, color="crimson", ls="--", lw=1.4, label="阈值 0.15")
    a.set_ylabel("水分浓度 $C$ / (kg/kg)")
    a.grid(alpha=0.3)
    a.legend(fontsize=7.5)
ax[0].set_xlabel("当前到药材中心的距离 $r=\\xi R(t)$ / cm")
ax[0].set_title("(a) 当前物理半径视角（注意域在收缩）")
ax[1].set_xlabel("材料点初始到中心的距离 / cm")
ax[1].set_title("(b) 材料坐标视角（result4.xlsx 的列坐标）")
fig.tight_layout()
fig.savefig(os.path.join(_HERE, "fig4_3_剖面.png"), dpi=200)
plt.close(fig)

# ============================================================
# 图 4：与问题三对照 + 三算例 t_dry
# ============================================================
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
ax[0].plot(th, Cmax, color="#C0392B", lw=2.0, label="问题四（附录4 + 收缩）")
ax[0].plot(th, C[:, -1], color="#E67E22", lw=1.6, ls="-.",
           label="问题四 药材表面")
has3 = os.path.exists(RESULT3_FILE)
if has3:
    d3 = pd.read_excel(RESULT3_FILE, sheet_name="Sheet1")
    t3 = d3.iloc[:, 0].to_numpy(float) / 3600.0
    C3 = d3.iloc[:, 1:].to_numpy(float)
    T3_DRY = 57.2948
    ax[0].plot(t3, C3[:, 0], color="#2E86C1", lw=2.0, label="问题三（附录3 + 不收缩）")
    ax[0].axvline(T3_DRY, color="#2E86C1", lw=1.2, ls=":", alpha=0.8)
    print(f"对照：已读取 {RESULT3_FILE}")
else:
    print(f"对照：未找到 {RESULT3_FILE}，跳过问题三曲线")
    T3_DRY = 57.2948
ax[0].axhline(C_CRIT, color="crimson", ls="--", lw=1.5, label="阈值 0.15")
ax[0].axvline(T_DRY_H, color="green", lw=1.5, alpha=0.8,
              label=f"问题四 $t_{{dry}}$ = {T_DRY_H:.2f} h")
ax[0].set_xlabel("时间 / h")
ax[0].set_ylabel("中心水分浓度 $C_{\\max}$ / (kg/kg)")
ax[0].set_title("(a) 两问中心含水率时程对照")
ax[0].set_xlim(0, 62)
ax[0].grid(alpha=0.3)
ax[0].legend(fontsize=8)

bars = ax[1].bar(CMP_LABELS, CMP_TDRY,
                 color=["#2E86C1", "#95A5A6", "#C0392B"], width=0.55)
for b, v in zip(bars, CMP_TDRY):
    ax[1].text(b.get_x() + b.get_width() / 2, v + 2, f"{v:.2f} h",
               ha="center", fontsize=10)
ax[1].axhline(T_DRY_H, color="green", ls=":", lw=1.2)
ax[1].set_ylabel("烘干时长 $t_{dry}$ / h")
ax[1].set_title("(b) 物性变化与几何收缩对烘干时长的影响")
ax[1].set_ylim(0, 145)
ax[1].grid(alpha=0.3, axis="y")
ax[1].annotate(f"物性改变 $\\Delta$ = {CMP_TDRY[1]-CMP_TDRY[0]:+.1f} h\n"
               f"收缩 $\\Delta$ = {CMP_TDRY[2]-CMP_TDRY[1]:+.1f} h\n"
               f"净变化 {(CMP_TDRY[2]-CMP_TDRY[0]):+.1f} h",
               xy=(0.42, 0.72), xycoords="axes fraction", fontsize=9,
               bbox=dict(boxstyle="round", fc="white", ec="gray", alpha=0.9))
fig.tight_layout()
fig.savefig(os.path.join(_HERE, "fig4_4_与问题三对比.png"), dpi=200)
plt.close(fig)

# ============================================================
# 图 5：半对数与后期指数拟合 + 下降速率
#   速率用 ±3 h 宽窗口差分：result4.xlsx 只存 4 位小数，末期 C_max 每小时仅降约 1e-4，
#   逐点差分会被舍入台阶污染（与问题三画图脚本同一处理）
# ============================================================
mask = Cmax > C_HOLD
x = th[mask]; y = Cmax[mask] - C_HOLD
sel = x >= 30.0
p = np.polyfit(x[sel], np.log(y[sel]), 1)
tau = -1.0 / p[0]
print(f"后期（t >= 30 h）拟合：ln(C_max - C_inf) = {p[0]:.5f} t + {p[1]:.4f} "
      f"=> 时间常数 tau = {tau:.1f} h")

W = 180
rate = np.full(len(Cmax), np.nan)
for k in range(1, len(Cmax)):
    k0 = max(0, k - W); k1 = min(len(Cmax) - 1, k + W)
    if th[k1] > th[k0]:
        rate[k] = -(Cmax[k1] - Cmax[k0]) / (th[k1] - th[k0])

fig, ax = plt.subplots(1, 2, figsize=(13, 5))
ax[0].semilogy(x, y, color="#2E86C1", lw=1.9, label="$C_{\\max}-C_\\infty$")
ax[0].semilogy(x[sel], np.exp(p[1]) * np.exp(p[0] * x[sel]), "r--", lw=1.6,
               label=f"后期指数拟合 $\\tau$ = {tau:.1f} h")
ax[0].axvline(T_DRY_H, color="green", lw=1.5, alpha=0.8,
              label=f"$t_{{dry}}$ = {T_DRY_H:.2f} h")
ax[0].set_xlabel("时间 / h")
ax[0].set_ylabel("$C_{\\max}-C_\\infty$ / (kg/kg)")
ax[0].set_title("(a) 最大值与平衡值之差（半对数）")
ax[0].grid(alpha=0.3, which="both")
ax[0].legend(fontsize=8.5)

ax[1].semilogy(th[1:], rate[1:], color="#8E44AD", lw=1.9)
ax[1].axvline(T_DRY_H, color="green", lw=1.5, alpha=0.8,
              label=f"$t_{{dry}}$ = {T_DRY_H:.2f} h")
ax[1].axvline(T_SWITCH / 3600.0, color="orange", lw=1.4, ls="--",
              label=f"阶段切换 {T_SWITCH/3600:.0f} h 后")
ax[1].set_xlabel("时间 / h")
ax[1].set_ylabel("$|\\mathrm{d}C_{\\max}/\\mathrm{d}t|$ / (kg/kg/h)")
ax[1].set_title("(b) 中心含水率下降速率（半对数，$\\pm$3 h 窗口差分）")
ax[1].grid(alpha=0.3, which="both")
ax[1].legend(fontsize=8.5)
fig.tight_layout()
fig.savefig(os.path.join(_HERE, "fig4_5_半对数与速率.png"), dpi=200)
plt.close(fig)

print("已生成：fig4_1_收缩与干燥锋.png / fig4_2_含水率时程.png / fig4_3_剖面.png / "
      "fig4_4_与问题三对比.png / fig4_5_半对数与速率.png")
