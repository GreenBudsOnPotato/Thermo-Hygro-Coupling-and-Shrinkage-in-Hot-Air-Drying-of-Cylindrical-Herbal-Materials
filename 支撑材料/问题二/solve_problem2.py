# -*- coding: utf-8 -*-
"""
问题二：整个烘干过程药材温度与水分浓度的一维径向显式求解程序

物性按附录 3 随含水率变化，Arrhenius 项温度用 K；半径在烘干过程中不变。
传质边界 -D dC/dr|_R = km*(C_s - C_inf)，潜热只在表面计一次。
0~7200 s 的环境条件取附件 1 插值，7200 s 之后取该时刻的恒定值。

路径（均相对于本脚本所在目录）：
    读  <脚本目录>/附件1.xlsx
    写  <脚本目录>/result2.xlsx（“温度”“水分浓度”两个工作表，输出数据全部保留 4 位小数）

依赖：numpy pandas openpyxl

调试运行提示：敬请各位评委注意，本代码需要保证附件1.xlsx在代码同一目录下，且依赖和包库全部都正确安装、目录已授予程序可读可写权限的情况下才能正常运行。本代码有一项输出。
"""

import os
import numpy as np
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter

# ---------------- 路径与时间设置 ----------------
_HERE = os.path.dirname(os.path.abspath(__file__))
ATTACH_FILE = os.path.join(_HERE, "附件1.xlsx")
RESULT_FILE = os.path.join(_HERE, "result2.xlsx")

T_SWITCH = 7200.0      # 预热段与恒温段的分界，s
T_END = 10800.0        # 计算到 3 h
DT = 1.0               # 时间步长，s

# ---------------- 常数与附录 3 物性 ----------------
h = 25.0               # 对流换热系数，W/(m^2 K)
km = 8.0e-7            # 对流传质系数，m/s
dH = 2.26e6            # 汽化潜热，J/kg
R = 0.02               # 半径，m

rho_f = lambda C: 650.0 + 128.0 * C
cp_f = lambda C: 1450.0 + 2736.0 * C / (C + 1.0)
k_f = lambda C: 0.21 + 0.38 * C / (C + 1.0)
D_f = lambda C, Tc: 2.4e-3 * np.exp(-0.45 / np.maximum(C, 1e-9)) \
                    * np.exp(-3850.0 / (Tc + 273.15))

# ---------------- 网格 ----------------
Nr = 20
dr = R / Nr
r = np.linspace(0.0, R, Nr + 1)
A_in = 2 * np.pi * (R - dr / 2)
A_out = 2 * np.pi * R
V_N = np.pi * (R**2 - (R - dr / 2)**2)
r_ip = r + dr / 2.0
r_im = r - dr / 2.0

# ---------------- 显式稳定性自检 ----------------
alpha_max = max(k_f(Cv) / (rho_f(Cv) * cp_f(Cv)) for Cv in (2.55, 1.0, 0.5, 0.15, 0.01))
assert DT <= dr**2 / (4 * alpha_max), "时间步长不满足温度方程的显式稳定性"
assert DT <= dr**2 / (4 * D_f(2.55, 50.0)), "时间步长不满足水分方程的显式稳定性"

# ---------------- 环境边界 ----------------
att = pd.read_excel(ATTACH_FILE)
t_d = att.iloc[:, 0].to_numpy(float)
Ti_d = att.iloc[:, 1].to_numpy(float)
Ci_d = att.iloc[:, 2].to_numpy(float)
T_hold = float(np.interp(T_SWITCH, t_d, Ti_d))
C_hold = float(np.interp(T_SWITCH, t_d, Ci_d))

def boundary(tq):
    if tq <= T_SWITCH:
        return np.interp(tq, t_d, Ti_d), np.interp(tq, t_d, Ci_d)
    return T_hold, C_hold

# ---------------- 求解 ----------------
nt = int(T_END / DT)
T = np.full(Nr + 1, 28.0)
C = np.full(Nr + 1, 2.55)
T_hist = np.zeros((nt, Nr + 1))
C_hist = np.zeros((nt, Nr + 1))

for n in range(nt):
    T_inf, C_inf = boundary((n + 1) * DT)

    # 水分浓度：内节点、中心节点、表面节点
    D = D_f(C, T)
    Dip = 0.5 * (D[:-1] + D[1:])
    Dim = 0.5 * (D[1:] + D[:-1])
    C_new = C.copy()
    for i in range(1, Nr):
        C_new[i] = C[i] + DT / (r[i] * dr) * (
            r_ip[i] * Dip[i] * (C[i + 1] - C[i]) / dr
            - r_im[i] * Dim[i - 1] * (C[i] - C[i - 1]) / dr)
    C_new[0] = C[0] + 4 * DT / dr**2 * D[0] * (C[1] - C[0])
    C_new[Nr] = C[Nr] + DT / (r[Nr] * dr) * (
        r_im[Nr] * Dim[Nr - 1] * (C[Nr - 1] - C[Nr]) / dr
        - r[Nr] * km * (C[Nr] - C_inf))

    # 温度：按新含水率更新物性，潜热只在表面扣除
    rho = rho_f(C); cp = cp_f(C); kk = k_f(C)
    kip = 0.5 * (kk[:-1] + kk[1:]); kim = 0.5 * (kk[1:] + kk[:-1])
    q_lat = dH * km * (C[Nr] - C_inf)
    T_new = T.copy()
    for i in range(1, Nr):
        cond = (r_ip[i] * kip[i] * (T[i + 1] - T[i]) / dr
                - r_im[i] * kim[i - 1] * (T[i] - T[i - 1]) / dr) / (r[i] * dr)
        T_new[i] = T[i] + DT / (rho[i] * cp[i]) * cond
    T_new[0] = T[0] + DT / (rho[0] * cp[0]) * (4 * kk[0] * (T[1] - T[0]) / dr**2)
    T_new[Nr] = T[Nr] + DT / (rho[Nr] * cp[Nr] * V_N) * (
        kk[Nr] * A_in * (T[Nr - 1] - T[Nr]) / dr
        + A_out * (h * (T_inf - T[Nr]) - q_lat))

    T, C = T_new, C_new
    T_hist[n] = T
    C_hist[n] = C

# ---------------- 能量收支校核（显热增量按逐时刻热容积分）----------------
vol = 2 * np.pi * r * dr
vol[0] = np.pi * (dr / 2) ** 2
vol[-1] = V_N
Q_stored = 0.0
for n in range(1, nt):
    rc = rho_f(C_hist[n]) * cp_f(C_hist[n])
    Q_stored += np.sum(rc * vol * (T_hist[n] - T_hist[n - 1]))
q_conv_sum = 0.0
q_lat_sum = 0.0
for n in range(nt):
    Tinf_n, Cinf_n = boundary((n + 1) * DT)
    q_conv_sum += h * (Tinf_n - T_hist[n, -1]) * DT
    q_lat_sum += dH * km * (C_hist[n, -1] - Cinf_n) * DT
Q_in = (q_conv_sum - q_lat_sum) * A_out

# ---------------- 按模板格式写入 result2.xlsx ----------------
HEADER_A1 = "时间\\到药材中心的距离"
time_col = list(range(1, nt + 1))
dist_cols = [round(float(x), 1) for x in np.round(r * 100, 2)]

def write_result(path, data_map):
    """A1 为表头，第 1 行为距离(cm)，A 列为时间(s)，数值保留 4 位小数；
    path 已存在（模板文件）时在其上填写并保留原有样式。"""
    if os.path.exists(path):
        wb = load_workbook(path); existed = True
    else:
        wb = Workbook(); wb.remove(wb.active)
        wb.create_sheet("温度"); wb.create_sheet("水分浓度"); existed = False
    for name in ("温度", "水分浓度"):
        ws = wb[name] if name in wb.sheetnames else wb.create_sheet(name)
        ws.cell(row=1, column=1, value=HEADER_A1)
        for j, d in enumerate(dist_cols):
            ws.cell(row=1, column=j + 2, value=d)
        hist = data_map[name]
        for i in range(nt):
            ws.cell(row=i + 2, column=1, value=time_col[i])
            for j in range(Nr + 1):
                ws.cell(row=i + 2, column=j + 2, value=round(float(hist[i, j]), 4))
        if not existed:
            ws.column_dimensions["A"].width = 19.625
            for j in range(2, Nr + 3):
                ws.column_dimensions[get_column_letter(j)].width = 9.625
    wb.save(path)

write_result(RESULT_FILE, {"温度": T_hist, "水分浓度": C_hist})
