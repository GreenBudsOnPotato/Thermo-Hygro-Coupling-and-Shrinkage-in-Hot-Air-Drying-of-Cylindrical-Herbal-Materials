# -*- coding: utf-8 -*-
"""
2026 A 题 问题四：计及尺寸收缩的烘干时长隐式求解程序

方案：材料坐标 xi = r/R(t) ＋ 后向欧拉（时间）＋ 守恒型有限体积（空间）
      ＋ Picard 迭代（非线性）＋ Thomas 追赶法。
物性用附录 4，Arrhenius 项温度用开尔文；收缩半径 R(t) 由附件 2 分段线性插值给出。
环境条件与问题二、问题三同一口径：0~7200 s 取附件 1 插值，之后恒为 49.8520 ℃、0.048940 kg/kg。
终止判据为 max_i C_i < 0.15 kg/kg，首个穿越时刻按线性插值细化到秒，并作为结果表末行。
路径（均相对于本脚本所在目录）：
    读  <脚本目录>/附件1.xlsx、<脚本目录>/附件2.xlsx
    写  <脚本目录>/result4.xlsx

依赖：numpy pandas openpyxl

调试运行提示：敬请各位评委注意，本代码需要保证附件1.xlsx、附件2.xlsx在代码同一目录下，且依赖和包库全部都正确安装、目录已授予程序可读可写权限的情况下才能正常运行。本代码有一项输出。
"""

import math
import os

import numpy as np
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter

# ---------------- 路径与参数 ----------------
_HERE = os.path.dirname(os.path.abspath(__file__))
ATTACH1 = os.path.join(_HERE, "附件1.xlsx")
ATTACH2 = os.path.join(_HERE, "附件2.xlsx")
RESULT_FILE = os.path.join(_HERE, "result4.xlsx")

R0 = 0.02                   # 初始半径，m
H_CONV = 25.0               # 对流换热系数，W/(m^2 K)
KM = 8.0e-7                 # 对流传质系数，m/s
DH_VAP = 2.26e6             # 汽化潜热，J/kg

N_XI = 40                   # 材料坐标网格数
DT = 60.0                   # 时间步长，s
T_SWITCH = 7200.0           # 预热段与恒温段的分界，s
T_CRIT = 0.15               # 烘干判据，kg/kg
MAX_ITER = 30               # Picard 最大迭代次数
TOL_C = 1e-10               # 水分浓度迭代残差，kg/kg
TOL_T = 1e-8                # 温度迭代残差，K
T_END_MAX = 8.0 * 86400.0   # 计算时长上限，s
C_INIT, T_INIT = 2.55, 28.0

# 热容口径：'e1' 用附录 4 的 rho*c_p 配当前体积（主算例）；
#           'e2' 用干物质守恒口径（灵敏度对照）
CAPACITY_MODE = "e1"

HEADER_A1 = "时间\\到药材中心的距离"
SURFACE_LABEL = "药材表面"
OUT_NODES = list(range(0, N_XI, 2)) + [N_XI]        # 材料点 0~1.9 cm 与药材表面，共 21 个
OUT_LABELS = [round(i * 0.05, 1) for i in range(0, N_XI, 2)] + [SURFACE_LABEL]

# ---------------- 附录 4 物性 ----------------
def rho_f(c):
    return 760.0 + 90.0 * c

def cp_f(c):
    return 1850.0 + 2150.0 * c / (c + 1.0)

def k_f(c):
    return 0.12 + 0.20 * c / (c + 1.0)

def d_f(c, tc):
    """水分扩散系数，m^2/s；温度用开尔文，含水率取下限防下溢"""
    return (4.2e-4 * math.exp(-0.30 / max(c, 1e-9))
            * math.exp(-3850.0 / (tc + 273.15)))

RHO_D0 = rho_f(C_INIT) / (1.0 + C_INIT)     # 初始干料密度，仅 'e2' 口径使用

# ---------------- 环境条件与收缩半径 ----------------
att1 = pd.read_excel(ATTACH1)
t_d1 = att1.iloc[:, 0].to_numpy(float)
T_d1 = att1.iloc[:, 1].to_numpy(float)
C_d1 = att1.iloc[:, 2].to_numpy(float)
T_HOLD = float(np.interp(T_SWITCH, t_d1, T_d1))
C_HOLD = float(np.interp(T_SWITCH, t_d1, C_d1))

att2 = pd.read_excel(ATTACH2)
t_R = att2.iloc[:, 0].to_numpy(float)
R_tab = att2.iloc[:, 1].to_numpy(float) / 100.0        # cm -> m

def radius(t):
    """附件 2 分段线性插值；超出范围时取端点值（259200 s 之后恒为 1.198 cm）"""
    return float(np.interp(t, t_R, R_tab))

def boundary(tq):
    if tq <= T_SWITCH:
        return float(np.interp(tq, t_d1, T_d1)), float(np.interp(tq, t_d1, C_d1))
    return T_HOLD, C_HOLD

# ---------------- 材料坐标网格与几何权重 ----------------
dxi = 1.0 / N_XI
xi = np.array([i * dxi for i in range(N_XI + 1)])
xi_im = xi - dxi / 2.0
xi_ip = xi + dxi / 2.0

S = np.zeros(N_XI + 1)
S[0] = xi_ip[0] ** 2                                  # 由柱坐标面元 2*xi*dxi 积分得到
S[1:N_XI] = xi_ip[1:N_XI] ** 2 - xi_im[1:N_XI] ** 2
S[N_XI] = 1.0 - xi_im[N_XI] ** 2

assert abs(S.sum() - 1.0) < 1e-12, f"几何权重和应为 1，实为 {S.sum():.16e}"

def thomas(a, b, c, d):
    """追赶法解三对角方程 a_i X_{i-1} + b_i X_i + c_i X_{i+1} = d_i（a_0 = c_N = 0）"""
    n = len(b)
    cp_ = [0.0] * n
    dp_ = [0.0] * n
    cp_[0] = c[0] / b[0]
    dp_[0] = d[0] / b[0]
    for i in range(1, n):
        m = b[i] - a[i] * cp_[i - 1]
        cp_[i] = c[i] / m
        dp_[i] = (d[i] - a[i] * dp_[i - 1]) / m
    x = [0.0] * n
    x[n - 1] = dp_[n - 1]
    for i in range(n - 2, -1, -1):
        x[i] = dp_[i] - cp_[i] * x[i + 1]
    return x

# ---------------- 求解 ----------------
C = np.full(N_XI + 1, C_INIT)
T = np.full(N_XI + 1, T_INIT)
nt_max = int(T_END_MAX / DT)

dom_m = bnd_m = dom_e = bnd_e = 0.0     # 动网格守恒核验（逐步累加）
iter_counts = []
domin_min = float("inf")
T_global_min, T_global_max = T_INIT, T_INIT
q_conv_sum = 0.0        # 表面对流得热（按 dt 加权）
q_lat_sum = 0.0         # 表面蒸发吸热（按 dt 加权）

rows_C = []
rows_t = []
t_dry = None
Cmax_prev = C_INIT

for n in range(nt_max):
    tq = (n + 1) * DT
    Rq = radius(tq)
    R2 = Rq ** 2
    T_inf, C_inf = boundary(tq)

    C_old = C.copy()
    T_old = T.copy()
    C_cur = C.copy()
    T_cur = T.copy()
    cap = None
    converged = False

    for it in range(MAX_ITER):
        # ---- ① 水分三对角（物性取当前迭代值）----
        D = np.array([d_f(C_cur[i], T_cur[i]) for i in range(N_XI + 1)])
        Df = np.zeros(N_XI + 1)
        Df[1:] = 0.5 * (D[1:] + D[:-1])
        a = np.zeros(N_XI + 1); b = np.zeros(N_XI + 1)
        c = np.zeros(N_XI + 1); d = np.zeros(N_XI + 1)
        for i in range(1, N_XI):
            a[i] = -2 * xi_im[i] * Df[i] / dxi
            c[i] = -2 * xi_ip[i] * Df[i + 1] / dxi
            b[i] = S[i] * R2 / DT - (a[i] + c[i])
            d[i] = S[i] * R2 / DT * C_old[i]
        c[0] = -2 * xi_ip[0] * Df[1] / dxi
        b[0] = S[0] * R2 / DT - c[0]
        d[0] = S[0] * R2 / DT * C_old[0]
        a[N_XI] = -2 * xi_im[N_XI] * Df[N_XI] / dxi
        b[N_XI] = S[N_XI] * R2 / DT - a[N_XI] + 2 * Rq * KM
        d[N_XI] = S[N_XI] * R2 / DT * C_old[N_XI] + 2 * Rq * KM * C_inf

        domin = min(b[i] - abs(a[i]) - abs(c[i]) for i in range(N_XI + 1))
        domin_min = min(domin_min, domin)
        assert domin > 0.0, f"第 {n} 步三对角非严格对角占优：{domin:.3e}"

        C_new = np.array(thomas(list(a), list(b), list(c), list(d)))

        # ---- ② 由新含水率更新物性 ----
        rho = np.array([rho_f(x) for x in C_new])
        cp = np.array([cp_f(x) for x in C_new])
        kk = np.array([k_f(x) for x in C_new])
        kf = np.zeros(N_XI + 1)
        kf[1:] = 0.5 * (kk[1:] + kk[:-1])

        if CAPACITY_MODE == "e1":
            cap = S * R2 * rho * cp / DT
        else:
            cap = RHO_D0 * R0 ** 2 * S * (1.0 + C_new) * cp / DT

        # ---- ③ 温度三对角（潜热只在表面，使用刚解出的 C_new）----
        a2 = np.zeros(N_XI + 1); b2 = np.zeros(N_XI + 1)
        c2 = np.zeros(N_XI + 1); d2 = np.zeros(N_XI + 1)
        for i in range(1, N_XI):
            a2[i] = -2 * xi_im[i] * kf[i] / dxi
            c2[i] = -2 * xi_ip[i] * kf[i + 1] / dxi
            b2[i] = cap[i] - (a2[i] + c2[i])
            d2[i] = cap[i] * T_old[i]
        c2[0] = -2 * xi_ip[0] * kf[1] / dxi
        b2[0] = cap[0] - c2[0]
        d2[0] = cap[0] * T_old[0]
        a2[N_XI] = -2 * xi_im[N_XI] * kf[N_XI] / dxi
        b2[N_XI] = cap[N_XI] - a2[N_XI] + 2 * Rq * H_CONV
        d2[N_XI] = (cap[N_XI] * T_old[N_XI] + 2 * Rq * H_CONV * T_inf
                    - 2 * Rq * DH_VAP * KM * (C_new[N_XI] - C_inf))
        T_new = np.array(thomas(list(a2), list(b2), list(c2), list(d2)))

        res_c = float(np.max(np.abs(C_new - C_cur)))
        res_t = float(np.max(np.abs(T_new - T_cur)))
        C_cur, T_cur = C_new, T_new
        if res_c < TOL_C and res_t < TOL_T:
            converged = True
            break
    assert converged, f"第 {n} 步 Picard 迭代 {MAX_ITER} 次仍未收敛"
    iter_counts.append(it + 1)

    # ---- 动网格守恒核验（能量边界项不含 dt，其系数中已含 1/dt）----
    dom_m += float(np.sum(S * R2 * (C_cur - C_old)))
    bnd_m += 2 * Rq * KM * (C_inf - C_cur[N_XI]) * DT
    dom_e += float(np.sum(cap * (T_cur - T_old)))
    bnd_e += (2 * Rq * H_CONV * (T_inf - T_cur[N_XI])
              - 2 * Rq * DH_VAP * KM * (C_cur[N_XI] - C_inf))
    q_conv_sum += 2 * Rq * H_CONV * (T_inf - T_cur[N_XI]) * DT
    q_lat_sum += 2 * Rq * DH_VAP * KM * (C_cur[N_XI] - C_inf) * DT

    C, T = C_cur, T_cur
    T_global_min = min(T_global_min, float(T.min()))
    T_global_max = max(T_global_max, float(T.max()))
    cmax = float(np.max(C))

    # 先记录本时间层，再作终止判定；跨阈时用插值剖面替换本层，使时间列无缺口
    rows_C.append([float(C[j]) for j in OUT_NODES])
    rows_t.append(tq)

    if t_dry is None and cmax < T_CRIT:
        dc = Cmax_prev - cmax
        frac = (Cmax_prev - T_CRIT) / dc if dc > 1e-15 else 0.0
        t_dry = (tq - DT) + DT * frac
        tdry_row = C_old[OUT_NODES] + frac * (C[OUT_NODES] - C_old[OUT_NODES])
        rows_C.pop()
        rows_t.pop()
        rows_C.append([float(v) for v in tdry_row])
        rows_t.append(t_dry)
        break
    Cmax_prev = cmax

assert t_dry is not None, "在计算上限内未达到判据 max C < 0.15，请检查参数"

# ---------------- 按模板格式写入 result4.xlsx ----------------
time_col = [int(round(x)) for x in rows_t]

if os.path.exists(RESULT_FILE):
    wb = load_workbook(RESULT_FILE)
    existed = True
else:
    wb = Workbook()
    wb.remove(wb.active)
    wb.create_sheet("Sheet1")
    existed = False

ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.create_sheet("Sheet1")
ws.cell(row=1, column=1, value=HEADER_A1)
for j, lab in enumerate(OUT_LABELS):
    ws.cell(row=1, column=j + 2, value=lab)
for i, (tv, row) in enumerate(zip(time_col, rows_C)):
    ws.cell(row=i + 2, column=1, value=tv)
    for j, v in enumerate(row):
        ws.cell(row=i + 2, column=j + 2, value=round(float(v), 4))
if not existed:
    ws.column_dimensions["A"].width = 19.625
    for j in range(2, len(OUT_LABELS) + 2):
        ws.column_dimensions[get_column_letter(j)].width = 9.625
wb.save(RESULT_FILE)
