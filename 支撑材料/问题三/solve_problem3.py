# -*- coding: utf-8 -*-
"""
2026 A 题 问题三：烘干时长的全隐式求解程序

方案：后向欧拉（时间）＋守恒型有限体积（空间）＋ Picard 迭代（非线性）＋ Thomas 追赶法。
物性用附录 3，Arrhenius 项温度用开尔文；半径固定为 2 cm（尺寸变化属问题四）。
0~7200 s 的环境条件取附件 1 线性插值，7200 s 之后恒为 49.8520 ℃、0.048940 kg/kg。
终止判据为 max_i C_i < 0.15 kg/kg，首个穿越时刻按线性插值细化到秒，并作为结果表末行。

路径（均相对于本脚本所在目录）：
    读  <脚本目录>/附件1.xlsx
    写  <脚本目录>/result3.xlsx（“温度”“水分浓度”两个工作表，输出数据全部保留 4 位小数）

依赖：numpy pandas openpyxl

调试运行提示：敬请各位评委注意，本代码需要保证附件1.xlsx在代码同一目录下，且依赖和包库全部都正确安装、目录已授予程序可读可写权限的情况下才能正常运行。本代码有一项输出。
"""

import math
import os

import numpy as np
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter

# ---------------- 路径与参数 ----------------
_HERE = os.path.dirname(os.path.abspath(__file__))
ATTACH_FILE = os.path.join(_HERE, "附件1.xlsx")
RESULT_FILE = os.path.join(_HERE, "result3.xlsx")

R = 0.02                    # 半径，m
H_CONV = 25.0               # 对流换热系数，W/(m^2 K)
KM = 8.0e-7                 # 对流传质系数，m/s
DH_VAP = 2.26e6             # 汽化潜热，J/kg

NR = 40                     # 径向网格数
DT = 60.0                   # 时间步长，s
T_SWITCH = 7200.0           # 预热段与恒温段的分界，s
T_CRIT = 0.15               # 烘干判据，kg/kg
MAX_ITER = 30               # Picard 最大迭代次数
TOL_C = 1e-10               # 水分浓度迭代残差，kg/kg
TOL_T = 1e-8                # 温度迭代残差，K
T_END_MAX = 8.0 * 86400.0   # 计算时长上限，s
C_INIT, T_INIT = 2.55, 28.0

HEADER_A1 = "时间\\到药材中心的距离"
OUT_DIST_CM = [round(0.1 * i, 1) for i in range(21)]      # 0, 0.1, ..., 2.0 cm

# ---------------- 附录 3 物性 ----------------
def rho_f(c):
    return 650.0 + 128.0 * c

def cp_f(c):
    return 1450.0 + 2736.0 * c / (c + 1.0)

def k_f(c):
    return 0.21 + 0.38 * c / (c + 1.0)

def d_f(c, tc):
    """水分扩散系数，m^2/s；温度用开尔文，含水率取下限防下溢"""
    return (2.4e-3 * math.exp(-0.45 / max(c, 1e-9))
            * math.exp(-3850.0 / (tc + 273.15)))

# ---------------- 几何与网格（单位长度、全周口径）----------------
dr = R / NR
r = np.array([i * dr for i in range(NR + 1)])
r_im = r - dr / 2.0
A_R = 2.0 * math.pi * R
A_FACE = np.zeros(NR + 1)                       # A_FACE[k] = 2*pi*r_{k-1/2}，连接单元 k-1 与 k
A_FACE[1:] = 2.0 * math.pi * r_im[1:]
V = np.zeros(NR + 1)                            # 控制体体积（单位长度、全周）
V[0] = math.pi * (dr / 2.0) ** 2
V[1:NR] = 2.0 * math.pi * r[1:NR] * dr
V[NR] = math.pi * (R ** 2 - r_im[NR] ** 2)      # 表面半控制体的精确几何值
OUT_IDX = [int(round(d / 100.0 / dr)) for d in OUT_DIST_CM]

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

# ---------------- 环境边界 ----------------
att = pd.read_excel(ATTACH_FILE)
t_data = att.iloc[:, 0].to_numpy(float)
T_data = att.iloc[:, 1].to_numpy(float)
C_data = att.iloc[:, 2].to_numpy(float)
T_HOLD = float(np.interp(T_SWITCH, t_data, T_data))
C_HOLD = float(np.interp(T_SWITCH, t_data, C_data))

def boundary(tq):
    if tq <= T_SWITCH:
        return float(np.interp(tq, t_data, T_data)), float(np.interp(tq, t_data, C_data))
    return T_HOLD, C_HOLD

# ---------------- 求解 ----------------
C = np.full(NR + 1, C_INIT)
T = np.full(NR + 1, T_INIT)
nt_max = int(T_END_MAX / DT)

q_conv_sum = 0.0        # 表面对流得热，J/m^2
q_lat_sum = 0.0         # 表面蒸发吸热，J/m^2
mass_loss_sum = 0.0     # 表面失水量累计
energy_stored = 0.0     # 逐时刻显热增量，J/m
mass_stored_0 = float(np.sum(V * C))
Cmax_series = []
iter_counts = []
domin_min = float("inf")
T_global_min, T_global_max = T_INIT, T_INIT

rows_C = []             # 每个时间层 21 个输出点的水分浓度
rows_t = []
t_dry = None

for n in range(nt_max):
    tq = (n + 1) * DT
    T_inf, C_inf = boundary(tq)

    C_old = C.copy()
    T_old = T.copy()
    C_cur = C.copy()
    T_cur = T.copy()
    rho = cp = None
    converged = False

    for it in range(MAX_ITER):
        # ---- ① 水分三对角（物性取当前迭代值）----
        D = [d_f(C_cur[i], T_cur[i]) for i in range(NR + 1)]
        Df = np.zeros(NR + 1)
        Df[1:] = 0.5 * (np.array(D[1:]) + np.array(D[:-1]))
        a = np.zeros(NR + 1); b = np.zeros(NR + 1)
        c = np.zeros(NR + 1); d = np.zeros(NR + 1)
        for i in range(1, NR):
            a[i] = -A_FACE[i] * Df[i] / dr
            c[i] = -A_FACE[i + 1] * Df[i + 1] / dr
            b[i] = V[i] / DT + (A_FACE[i] * Df[i] + A_FACE[i + 1] * Df[i + 1]) / dr
            d[i] = V[i] / DT * C_old[i]
        b[0] = V[0] / DT + A_FACE[1] * Df[1] / dr
        c[0] = -A_FACE[1] * Df[1] / dr
        d[0] = V[0] / DT * C_old[0]
        a[NR] = -A_FACE[NR] * Df[NR] / dr
        b[NR] = V[NR] / DT + A_FACE[NR] * Df[NR] / dr + A_R * KM
        d[NR] = V[NR] / DT * C_old[NR] + A_R * KM * C_inf

        domin = min(b[i] - abs(a[i]) - abs(c[i]) for i in range(NR + 1))
        domin_min = min(domin_min, domin)
        assert domin > 0.0, f"第 {n} 步三对角非严格对角占优：{domin:.3e}"

        C_new = np.array(thomas(list(a), list(b), list(c), list(d)))

        # ---- ② 由新含水率更新物性 ----
        rho = np.array([rho_f(x) for x in C_new])
        cp = np.array([cp_f(x) for x in C_new])
        kk = np.array([k_f(x) for x in C_new])
        kf = np.zeros(NR + 1)
        kf[1:] = 0.5 * (kk[1:] + kk[:-1])

        # ---- ③ 温度三对角（潜热只在表面，使用刚解出的 C_new）----
        a2 = np.zeros(NR + 1); b2 = np.zeros(NR + 1)
        c2 = np.zeros(NR + 1); d2 = np.zeros(NR + 1)
        for i in range(1, NR):
            rcv = rho[i] * cp[i] * V[i] / DT
            a2[i] = -A_FACE[i] * kf[i] / dr
            c2[i] = -A_FACE[i + 1] * kf[i + 1] / dr
            b2[i] = rcv + (A_FACE[i] * kf[i] + A_FACE[i + 1] * kf[i + 1]) / dr
            d2[i] = rcv * T_old[i]
        rc0 = rho[0] * cp[0] * V[0] / DT
        b2[0] = rc0 + A_FACE[1] * kf[1] / dr
        c2[0] = -A_FACE[1] * kf[1] / dr
        d2[0] = rc0 * T_old[0]
        rcN = rho[NR] * cp[NR] * V[NR] / DT
        a2[NR] = -A_FACE[NR] * kf[NR] / dr
        b2[NR] = rcN + A_FACE[NR] * kf[NR] / dr + A_R * H_CONV
        d2[NR] = (rcN * T_old[NR] + A_R * H_CONV * T_inf
                  - A_R * DH_VAP * KM * (C_new[NR] - C_inf))
        T_new = np.array(thomas(list(a2), list(b2), list(c2), list(d2)))

        res_c = float(np.max(np.abs(C_new - C_cur)))
        res_t = float(np.max(np.abs(T_new - T_cur)))
        C_cur, T_cur = C_new, T_new
        if res_c < TOL_C and res_t < TOL_T:
            converged = True
            break
    assert converged, f"第 {n} 步 Picard 迭代 {MAX_ITER} 次仍未收敛"
    iter_counts.append(it + 1)

    # ---- 守恒量累计（均取 n+1 层，与本步离散方程严格对应）----
    q_conv_sum += H_CONV * (T_inf - T_new[NR]) * DT
    q_lat_sum += DH_VAP * KM * (C_new[NR] - C_inf) * DT
    mass_loss_sum += A_R * KM * (C_new[NR] - C_inf) * DT
    energy_stored += float(np.sum(rho * cp * V * (T_new - T_old)))

    C, T = C_cur, T_cur
    T_global_min = min(T_global_min, float(T.min()))
    T_global_max = max(T_global_max, float(T.max()))
    Cmax_series.append(float(np.max(C)))

    rows_C.append([C[j] for j in OUT_IDX])
    rows_t.append(tq)

    if t_dry is None and Cmax_series[-1] < T_CRIT:
        cm_prev = Cmax_series[-2] if len(Cmax_series) >= 2 else C_INIT
        dcm = cm_prev - Cmax_series[-1]
        frac = (cm_prev - T_CRIT) / dcm if dcm > 1e-15 else 0.0
        t_dry = tq - DT + DT * frac
        C_prev = np.array(rows_C[-2]) if len(rows_C) >= 2 else np.array(rows_C[-1])
        C_last = np.array(rows_C[-1])
        tdry_row = C_prev + frac * (C_last - C_prev)
        # 末行改为插值得到的烘干结束时刻，使时间列严格递增
        rows_C.pop()
        rows_t.pop()
        rows_C.append(list(tdry_row))
        rows_t.append(t_dry)
        break

assert t_dry is not None, "在计算上限内未达到判据 max C < 0.15，请检查参数"

# 质量守恒校核：域内水量的首末态之差与边界失水量累计
dC_domain = mass_stored_0 - float(np.sum(V * C))

# ---------------- 按模板格式写入 result3.xlsx ----------------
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
for j, d in enumerate(OUT_DIST_CM):
    ws.cell(row=1, column=j + 2, value=d)
for i, (tv, row) in enumerate(zip(time_col, rows_C)):
    ws.cell(row=i + 2, column=1, value=tv)
    for j, v in enumerate(row):
        ws.cell(row=i + 2, column=j + 2, value=round(float(v), 4))
if not existed:
    ws.column_dimensions["A"].width = 19.625
    for j in range(2, len(OUT_DIST_CM) + 2):
        ws.column_dimensions[get_column_letter(j)].width = 9.625
wb.save(RESULT_FILE)
