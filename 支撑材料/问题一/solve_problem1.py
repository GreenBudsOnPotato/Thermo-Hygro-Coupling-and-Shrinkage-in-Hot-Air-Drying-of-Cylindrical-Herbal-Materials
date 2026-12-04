# -*- coding: utf-8 -*-
"""
问题一：预热平衡阶段药材温度与水分浓度的一维径向显式求解程序

模型：圆柱坐标一维径向、显式时间推进、热-质交错耦合（先更新水分，再更新温度）

路径（均相对于本脚本所在目录）：
    读  <脚本目录>/附件1.xlsx
    写  <脚本目录>/result1.xlsx（“温度”“水分浓度”两个工作表，输出数据全部保留 4 位小数）

依赖：numpy pandas openpyxl

调试运行提示：敬请各位评委注意，本代码需要保证附件1.xlsx在代码同一目录下，且依赖和包库全部都正确安装、目录已授予程序可读可写权限的情况下才能正常运行。本代码有一项输出。
"""

import os
from copy import copy as _copy

import numpy as np
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter

# ---------------- 文件路径与输出格式常量 ----------------
_HERE = os.path.dirname(os.path.abspath(__file__))
ATTACH_FILE = os.path.join(_HERE, "附件1.xlsx")
RESULT_FILE = os.path.join(_HERE, "result1.xlsx")

HEADER_A1 = "时间\\到药材中心的距离"
SHEETS = ("温度", "水分浓度")
COL_A_WIDTH = 19.625
COL_OTHER_WIDTH = 9.625

# ---------------- 物性参数（附录 2）----------------
rho = 820.0
cp = 2600.0
k = 0.36
h = 25.0
km = 8.0e-7
Lv = 2.26e6
alpha = k / (rho * cp)

# ---------------- 网格与时间步 ----------------
R = 0.02
Nr = 20
dr = R / Nr
r = np.linspace(0.0, R, Nr + 1)
dt = 1.0
t_end = 1800.0
nt = int(t_end / dt)

# ---------------- 表面几何量与显式稳定性自检 ----------------
A_in = 2 * np.pi * (R - dr / 2)                 # 表面半控制体内侧面
A_out = 2 * np.pi * R                           # 外表面对流与蒸发面
vol_N = np.pi * (R**2 - (R - dr / 2)**2)        # 表面半控制体体积（单位长度）

dt_limit_T_surf = (rho * cp * vol_N) / (k * A_in / dr + A_out * h)
D_max = 7.0e-9 * np.exp(-0.89 / 2.55)
dt_limit_C = dr**2 / (4 * D_max)
assert dt <= dt_limit_T_surf and dt <= dt_limit_C, "不满足显式稳定性条件"

# ---------------- 环境边界（附件 1 线性插值）----------------
df = pd.read_excel(ATTACH_FILE)
t_data = df.iloc[:, 0].to_numpy(dtype=float)
Tdata_inf = df.iloc[:, 1].to_numpy(dtype=float)
Cdata_inf = df.iloc[:, 2].to_numpy(dtype=float)

def boundary(tq):
    return (np.interp(tq, t_data, Tdata_inf),
            np.interp(tq, t_data, Cdata_inf))

# ---------------- 节点控制体体积（单位长度）----------------
def node_vol():
    vol = 2 * np.pi * r * dr
    vol[0] = np.pi * (dr / 2) ** 2
    vol[-1] = vol_N
    return vol

vol = node_vol()

# ---------------- 求解 ----------------
D_fun = lambda Cc: 7.0e-9 * np.exp(-0.89 / Cc)

def solve():
    T = np.full(Nr + 1, 28.0)
    C = np.full(Nr + 1, 2.55)
    T_hist = np.zeros((nt, Nr + 1))
    C_hist = np.zeros((nt, Nr + 1))

    coef_T0 = 4 * alpha * dt / dr**2
    coef_C0 = 4.0 * dt / dr**2
    r_ip = r + dr / 2.0
    r_im = r - dr / 2.0
    vol_coef = dt / (rho * cp * vol_N)

    q_conv_sum = 0.0        # 表面累计对流得热，J/m^2
    q_lat_sum = 0.0         # 表面累计蒸发吸热，J/m^2

    for n in range(nt):
        T_inf, C_inf = boundary((n + 1) * dt)

        N_flux = km * (C[Nr] - C_inf)               # 表面脱湿通量
        q_conv_sum += h * (T_inf - T[Nr]) * dt
        q_lat_sum += Lv * N_flux * dt

        D = D_fun(C)
        D_ip = 0.5 * (D[:-1] + D[1:])
        D_im = 0.5 * (D[1:] + D[:-1])

        # 水分浓度：内节点、中心节点、表面节点
        C_new = C.copy()
        for i in range(1, Nr):
            C_new[i] = C[i] + dt / (r[i] * dr) * (
                r_ip[i] * D_ip[i] * (C[i + 1] - C[i]) / dr
                - r_im[i] * D_im[i - 1] * (C[i] - C[i - 1]) / dr)
        C_new[0] = C[0] + coef_C0 * D[0] * (C[1] - C[0])
        C_new[Nr] = C[Nr] + dt / (r[Nr] * dr) * (
            r_im[Nr] * D_im[Nr - 1] * (C[Nr - 1] - C[Nr]) / dr
            - r[Nr] * N_flux)

        # 温度：内节点、中心节点、表面节点（对流得热减蒸发吸热）
        T_new = T.copy()
        for i in range(1, Nr):
            lap = (T[i + 1] - 2 * T[i] + T[i - 1]) / dr**2 \
                  + (T[i + 1] - T[i - 1]) / (2 * r[i] * dr)
            T_new[i] = T[i] + alpha * dt * lap
        T_new[0] = T[0] + coef_T0 * (T[1] - T[0])
        T_new[Nr] = T[Nr] + vol_coef * (
            k * A_in * (T[Nr - 1] - T[Nr]) / dr
            + A_out * (h * (T_inf - T[Nr]) - Lv * N_flux))

        T, C = T_new, C_new
        T_hist[n, :] = T
        C_hist[n, :] = C

    return T_hist, C_hist, q_conv_sum, q_lat_sum

T_hist, C_hist, q_conv, q_lat = solve()

# 能量收支校核：表面净输入热量与内部显热增量
Q_stored = np.sum(rho * cp * vol * (T_hist[-1, :] - 28.0))
Q_in = (q_conv - q_lat) * A_out

# ---------------- 按模板格式写入 result1.xlsx ----------------
time_col = [int(t) for t in np.arange(1, nt + 1)]               # 1, 2, ..., 1800
dist_cols = [round(float(x), 1) for x in np.round(r * 100, 2)]  # 0, 0.1, ..., 2.0

def write_result(path, data_map):
    """A1 为表头，第 1 行为距离(cm)，A 列为时间(s)，数值保留 4 位小数；
    path 已存在（模板文件）时在其上填写并保留原有样式。"""
    if os.path.exists(path):
        wb = load_workbook(path)
        existed = True
    else:
        wb = Workbook()
        wb.remove(wb.active)
        wb.create_sheet("温度")
        wb.create_sheet("水分浓度")
        existed = False

    for name in SHEETS:
        ws = wb[name] if name in wb.sheetnames else wb.create_sheet(name)
        ws.cell(row=1, column=1, value=HEADER_A1)
        base_style = _copy(ws.cell(row=1, column=2)._style)
        for j, d in enumerate(dist_cols):
            c = ws.cell(row=1, column=j + 2, value=d)
            c._style = _copy(base_style)
        for i, tv in enumerate(time_col):
            ws.cell(row=i + 2, column=1, value=tv)
        hist = data_map[name]
        for i in range(nt):
            for j in range(Nr + 1):
                ws.cell(row=i + 2, column=j + 2, value=round(float(hist[i, j]), 4))
        if not existed:
            ws.column_dimensions["A"].width = COL_A_WIDTH
            for j in range(2, Nr + 2):
                ws.column_dimensions[get_column_letter(j)].width = COL_OTHER_WIDTH

    wb.save(path)

write_result(RESULT_FILE, {"温度": T_hist, "水分浓度": C_hist})
