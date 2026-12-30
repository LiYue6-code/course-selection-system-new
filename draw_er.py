# -*- coding: utf-8 -*-
import os, math
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.patches import Rectangle, Ellipse, Polygon

# --- 注册中文字体 ---
for f in [r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\msyh.ttf",
          r"C:\Windows\Fonts\simhei.ttf", r"C:\Windows\Fonts\simsun.ttc"]:
    if os.path.exists(f):
        font_manager.fontManager.addfont(f)
matplotlib.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "SimSun", "sans-serif"]
matplotlib.rcParams["axes.unicode_minus"] = False

# 数据坐标比例：点 -> 数据单位（aspect equal）
DPT = 2200.0 / (22 * 72.0)   # ≈1.389

# --- 实体（名称, 中心坐标） ---
entities = {
    "招聘单位":   (400, 1320),
    "岗位":       (1100, 1320),
    "岗位申请":   (1800, 1320),
    "学校负责人": (750, 800),
    "学生":       (1800, 800),
    "审核日志":   (750, 300),
    "就业信息":   (1400, 300),
}

# --- 属性（文字, 是否主键, 中心坐标） ---
attrs = {
    "招聘单位":   [("单位ID", True, 210, 1400), ("单位名称", False, 210, 1320), ("单位性质", False, 210, 1240)],
    "岗位":       [("岗位ID", True, 950, 1420), ("岗位名称", False, 1100, 1420), ("状态", False, 1250, 1420)],
    "岗位申请":   [("申请ID", True, 2010, 1400), ("申请时间", False, 2010, 1320), ("审核/录用状态", False, 2010, 1240)],
    "学校负责人": [("负责人ID", True, 500, 870), ("登录账号", False, 500, 800), ("姓名", False, 500, 730)],
    "学生":       [("学生ID", True, 2010, 870), ("学号", False, 2010, 800), ("姓名/专业", False, 2010, 730)],
    "审核日志":   [("日志ID", True, 600, 200), ("操作时间", False, 750, 200), ("动作/状态流转", False, 900, 200)],
    "就业信息":   [("上报ID", True, 1250, 200), ("审核状态", False, 1400, 200), ("单位/岗位", False, 1550, 200)],
}

# --- 联系（名称, 中心坐标, 1端实体, N端实体） ---
relations = [
    ("发布",     (750, 1320),  "招聘单位",   "岗位"),
    ("包含",     (1450, 1320), "岗位",       "岗位申请"),
    ("审核留痕", (1275, 1060), "学校负责人", "岗位申请"),
    ("提交",     (1800, 1060), "学生",       "岗位申请"),
    ("操作",     (750, 550),   "学校负责人", "审核日志"),
    ("上报",     (1600, 550),  "学生",       "就业信息"),
    ("留痕",     (1075, 300),  "就业信息",   "审核日志"),
]

# “操作”联系的三个属性
op_attrs = [("操作ID", True, 980, 630), ("操作时间", False, 980, 550), ("操作类型", False, 980, 470)]

fig, ax = plt.subplots(figsize=(22, 15), dpi=100)
ax.set_xlim(0, 2200)
ax.set_ylim(0, 1500)
ax.set_aspect("equal")
ax.axis("off")

# --- 1. 连线（先画，后续被图形覆盖） ---
# 实体-联系 连线
for name, (rx, ry), e1, e2 in relations:
    x1, y1 = entities[e1]
    x2, y2 = entities[e2]
    ax.plot([x1, rx, x2], [y1, ry, y2], color="black", lw=1.2, zorder=1)

# 实体-属性 连线
for ent, lst in attrs.items():
    ex, ey = entities[ent]
    for txt, pk, axx, ayy in lst:
        ax.plot([ex, axx], [ey, ayy], color="black", lw=1.0, zorder=1)

# “操作”联系-属性 连线
ox, oy = (750, 550)
for txt, pk, axx, ayy in op_attrs:
    ax.plot([ox, axx], [oy, ayy], color="black", lw=1.0, zorder=1)

# --- 2. 实体矩形 ---
for name, (ex, ey) in entities.items():
    w = max(120, len(name) * 16 * DPT + 30)
    h = 60
    ax.add_patch(Rectangle((ex - w/2, ey - h/2), w, h, facecolor="white",
                           edgecolor="black", lw=1.6, zorder=2))
    ax.text(ex, ey, name, ha="center", va="center", fontsize=16, fontweight="bold", zorder=3)

# --- 3. 联系菱形 ---
for name, (rx, ry), e1, e2 in relations:
    w = max(100, len(name) * 13 * DPT + 30)
    h = 70
    ax.add_patch(Polygon([(rx, ry + h/2), (rx + w/2, ry), (rx, ry - h/2), (rx - w/2, ry)],
                         facecolor="white", edgecolor="black", lw=1.4, zorder=2))
    ax.text(rx, ry, name, ha="center", va="center", fontsize=14, zorder=3)

# --- 4. 属性椭圆 ---
def draw_attr(axx, ayy, txt, pk, fs=13):
    w = max(90, len(txt) * fs * DPT + 24)
    h = 40
    ax.add_patch(Ellipse((axx, ayy), w, h, facecolor="white", edgecolor="black", lw=1.2, zorder=2))
    ax.text(axx, ayy, txt, ha="center", va="center", fontsize=fs,
            fontweight="bold" if pk else "normal", zorder=3)
    if pk:
        n = len(txt)
        uw = n * fs * DPT
        ax.plot([axx - uw/2, axx + uw/2], [ayy - fs*0.85*DPT, ayy - fs*0.85*DPT],
                color="black", lw=1.3, zorder=3)

for ent, lst in attrs.items():
    for txt, pk, axx, ayy in lst:
        draw_attr(axx, ayy, txt, pk)

for txt, pk, axx, ayy in op_attrs:
    draw_attr(axx, ayy, txt, pk)

# --- 5. 基数标注 1 / N ---
for name, (rx, ry), e1, e2 in relations:
    for e, lab, side in [(e1, "1", +1), (e2, "N", -1)]:
        ex, ey = entities[e]
        dx, dy = ex - rx, ey - ry
        L = math.hypot(dx, dy) or 1.0
        ux, uy = dx / L, dy / L
        px = rx + ux * 0.30 * L
        py = ry + uy * 0.30 * L
        # 垂直偏移，让标注落在线的两侧
        px += (-uy) * 30 * side
        py += (ux) * 30 * side
        ax.text(px, py, lab, ha="center", va="center", fontsize=15,
                fontweight="bold", color="#b30000", zorder=3)

# --- 6. 标题与图例 ---
ax.text(1100, 1480, "校园招聘 · 就业管理系统  ER 图（陈氏表示法）",
        ha="center", va="center", fontsize=22, fontweight="bold")
legend = ("图例： 矩形 = 实体    菱形 = 联系    椭圆 = 属性    下划线 = 主键\n"
          "“操作”联系新增属性：操作ID（主键）、操作时间、操作类型")
ax.text(1100, 30, legend, ha="center", va="center", fontsize=13, color="#444444")

out = r"C:\Users\LEGION\Desktop\就业管理系统_ER图.png"
plt.savefig(out, dpi=100, bbox_inches="tight", facecolor="white")
print("SAVED:", out)
