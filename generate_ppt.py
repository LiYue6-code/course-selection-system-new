# -*- coding: utf-8 -*-
"""生成《就业管理系统》综合实训答辩 PPT 骨架。

产出带标题、要点文本与截图占位框的 16:9 PPT，正文 13 页 + 5 页 Q&A 备用附录。
用户后续只需把占位框替换为实际页面截图即可。
"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

OUT = r"C:\Users\LEGION\web-summarizer\答辩PPT_就业管理系统_第22组.pptx"

# ---------- 配色 ----------
NAVY = RGBColor(0x1F, 0x38, 0x64)      # 深蓝（标题栏/主色）
ACCENT = RGBColor(0x2E, 0x74, 0xB5)    # 强调蓝
LIGHT = RGBColor(0xF2, 0xF4, 0xF7)     # 浅灰（占位框填充）
BORDER = RGBColor(0x9A, 0xA7, 0xB8)    # 占位框边框
DARK = RGBColor(0x33, 0x33, 0x33)      # 正文
MUTED = RGBColor(0x6B, 0x74, 0x7E)     # 次要文字
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT = "微软雅黑"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]  # 空白版式


def set_run(run, size=18, bold=False, color=DARK, font=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font
    # 同时设置东亚字体，保证中文正确渲染
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", font)


def add_text(slide, x, y, w, h, text, size=18, bold=False, color=DARK,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.2):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    if line_spacing:
        p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text
    set_run(run, size=size, bold=bold, color=color)
    return box


def add_bullets(slide, items, x=0.7, y=1.6, w=12.0, h=5.2, size=17, gap=0.16):
    """items: list[str] 或 list[(text, bold)]"""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        bold = False
        if isinstance(item, tuple):
            text, bold = item
        else:
            text = item
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = 1.25
        p.space_after = Pt(gap * 28)
        run = p.add_run()
        run.text = "▪  " + text
        set_run(run, size=size, bold=bold, color=DARK)
    return box


def add_title_bar(slide, title, subtitle=None):
    """顶部深蓝标题栏"""
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.95))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    bar.shadow.inherit = False
    add_text(slide, 0.6, 0.18, 12.2, 0.62, title, size=26, bold=True,
             color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    if subtitle:
        add_text(slide, 0.6, 0.62, 12.2, 0.3, subtitle, size=12,
                 color=RGBColor(0xC9, 0xD6, 0xE8))


def add_placeholder(slide, x, y, w, h, label):
    """截图占位框：浅灰填充 + 边框 + 居中说明文字"""
    ph = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    ph.fill.solid()
    ph.fill.fore_color.rgb = LIGHT
    ph.line.color.rgb = BORDER
    ph.line.width = Pt(1.25)
    ph.shadow.inherit = False
    tf = ph.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = "【截图】" + label
    set_run(run, size=14, bold=True, color=MUTED)
    return ph


def add_footer(slide, text):
    add_text(slide, 0.6, 7.05, 12.1, 0.35, text, size=10, color=MUTED)


# ==========================================================
# 第 1 页 · 封面
# ==========================================================
s = prs.slides.add_slide(BLANK)
bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
bg.fill.solid()
bg.fill.fore_color.rgb = NAVY
bg.line.fill.background()
bg.shadow.inherit = False
add_text(s, 1.0, 2.0, 11.3, 1.2, "就业管理系统", size=48, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, 1.0, 3.15, 11.3, 0.6, "Employment Management System", size=18, color=RGBColor(0xC9, 0xD6, 0xE8), align=PP_ALIGN.CENTER)
add_text(s, 1.0, 3.95, 11.3, 0.5, "软件工程综合实训 · 答辩汇报", size=22, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, 1.0, 4.75, 11.3, 0.4, "第 22 组 · 软件工程 2 班", size=16, color=RGBColor(0xC9, 0xD6, 0xE8), align=PP_ALIGN.CENTER)
add_text(s, 1.0, 5.25, 11.3, 0.4, "成员：李越（组长）、杨丰隆、王海宁、张伟旗", size=15, color=RGBColor(0xC9, 0xD6, 0xE8), align=PP_ALIGN.CENTER)
add_text(s, 1.0, 5.75, 11.3, 0.4, "任课教师：张德珍　　实训时间：9–12 周（2026/10/26–2026/11/22）", size=13, color=RGBColor(0x9F, 0xB3, 0xCE), align=PP_ALIGN.CENTER)

# ==========================================================
# 第 2 页 · 目录
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "目录")
toc = [
    "01  项目概述", "02  需求分析", "03  概要设计",
    "04  数据库设计", "05  详细设计", "06  编码实现",
    "07  测试", "08  成果展示", "09  总结与展望",
]
box = s.shapes.add_textbox(Inches(1.2), Inches(1.5), Inches(11.0), Inches(5.3))
tf = box.text_frame
tf.word_wrap = True
for i, t in enumerate(toc):
    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
    p.line_spacing = 1.15
    p.space_after = Pt(14)
    run = p.add_run()
    run.text = t
    set_run(run, size=20, bold=True, color=ACCENT)
add_footer(s, "重点讲解各环节的结论与成果，不展开详细过程")

# ==========================================================
# 第 3 页 · 项目概述
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "项目概述", "面向学生与学校负责人两类角色的就业管理信息化平台")
add_bullets(s, [
    ("项目定位", True),
    "覆盖「岗位发布 → 申请 → 面试 → 录用 → 就业上报 → 审核 → 统计」完整业务闭环",
    ("技术栈（一行结论）", True),
    "Java 17 + Spring Boot 3.5 + MyBatis + MySQL 8.0 + Thymeleaf，B/S 三层架构",
    ("团队分工", True),
    "李越（组长）：架构、数据库设计、登录权限、学生信息维护、项目管理",
    "杨丰隆：学生端（岗位查询申请、就业上报、进度查询）",
    "王海宁：负责人端 · 单位与岗位",
    "张伟旗：负责人端 · 审核与统计，牵头测试",
], size=16)
add_footer(s, "佐证：项目开发总结报告、README")

# ==========================================================
# 第 4 页 · 需求分析
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "02 · 需求分析", "结论性描述")
add_bullets(s, [
    "确定 5 大功能模块、12 项核心需求",
    "明确学生 / 负责人两类角色的权限边界与完整业务流程",
    "锁定「完整业务闭环」作为验收主线",
    "输出：需求分析说明书 + 功能模块划分图",
], x=0.7, y=1.5, w=6.0, h=5.0, size=17)
add_placeholder(s, 7.0, 1.6, 5.7, 4.9, "功能模块层次结构图")
add_footer(s, "佐证：需求分析说明书、docs/diagram.md")

# ==========================================================
# 第 5 页 · 概要设计
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "03 · 概要设计", "结论性描述")
add_bullets(s, [
    "确定 B/S 三层架构（Controller–Service–Mapper）",
    "按 5 大模块分解为 20 个设计子模块",
    "用 H 图 / HIPO 图 / Yourdon 结构图描述功能层次与调用关系",
    "输出：概要设计说明书",
], x=0.7, y=1.5, w=6.0, h=5.0, size=17)
add_placeholder(s, 7.0, 1.6, 5.7, 4.9, "H 图 / 结构图（选其一）")
add_footer(s, "佐证：概要设计说明书")

# ==========================================================
# 第 6 页 · 数据库设计
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "04 · 数据库设计", "结论性描述")
add_bullets(s, [
    "设计核心业务表：用户 / 学生 / 单位 / 岗位 / 申请 / 就业 / 审核日志等",
    "audit_log 审核日志表支撑「处理进度查询」与「审核留痕」",
    "输出：数据库设计说明书、sql/schema.sql",
], x=0.7, y=1.5, w=6.0, h=5.0, size=17)
add_placeholder(s, 7.0, 1.6, 5.7, 4.9, "ER 图")
add_footer(s, "佐证：数据库设计说明书、sql/schema.sql")

# ==========================================================
# 第 7 页 · 详细设计
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "05 · 详细设计", "结论性描述")
add_bullets(s, [
    "「申请审核」与「就业审核」引入状态机建模（ApplicationFlow / EmploymentFlow）",
    "状态流转由纯逻辑统一校验，页面按钮由状态机结果驱动，非法操作直接拒绝",
    "申请：待审核 → 通过/未通过 → 面试 → 录用",
    "就业：待审核 → 已确认/已退回 →（学生重报）待审核",
], x=0.7, y=1.5, w=6.0, h=5.0, size=16)
add_placeholder(s, 7.0, 1.6, 5.7, 4.9, "状态机流转图")
add_footer(s, "佐证：详细设计说明书")

# ==========================================================
# 第 8 页 · 编码实现
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "06 · 编码实现", "结论性描述")
add_bullets(s, [
    "4 人并行开发，统一编码规范、分支规范、数据库迁移规范，保证集成稳定",
    "实现学生端 3 大功能 + 负责人端 3 大功能",
    "安全加固：BCrypt 密码加密、CSRF 防护、登录失败锁定",
    "输出：编码规范、模块开发卷宗、各模块交付说明",
], size=17)
add_footer(s, "佐证：编码规范、CONTRIBUTING、模块开发卷宗")

# ==========================================================
# 第 9 页 · 测试
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "07 · 测试", "结论性描述")
add_bullets(s, [
    "46 个单元测试全绿；状态机为纯逻辑可单测",
    "覆盖正常 / 异常 / 边界三类场景",
    "输出：测试计划、测试用例表、测试分析报告",
], x=0.7, y=1.5, w=6.0, h=5.0, size=17)
add_placeholder(s, 7.0, 1.6, 5.7, 4.9, "测试用例汇总表")
add_footer(s, "佐证：测试计划、测试用例表（审核与统计模块）、测试分析报告")

# ==========================================================
# 第 10 页 · 学生端成果
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "08 · 成果展示（学生端）", "以页面截图说明问题，不做系统演示")
add_placeholder(s, 0.7, 1.5, 3.9, 5.2, "岗位列表 / 详情")
add_placeholder(s, 4.75, 1.5, 3.9, 5.2, "处理进度汇总 /my/progress")
add_placeholder(s, 8.8, 1.5, 3.9, 5.2, "就业上报 / 补正")
add_footer(s, "演示账号：学生 20230001 / 123456")

# ==========================================================
# 第 11 页 · 负责人端成果
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "08 · 成果展示（负责人端）", "以页面截图说明问题，不做系统演示")
add_placeholder(s, 0.7, 1.5, 3.9, 5.2, "申请审核列表 / 详情")
add_placeholder(s, 4.75, 1.5, 3.9, 5.2, "就业审核（材料下载/退回）")
add_placeholder(s, 8.8, 1.5, 3.9, 5.2, "查询统计 statistics")
add_footer(s, "演示账号：负责人 admin / 123456")

# ==========================================================
# 第 12 页 · 总结与展望
# ==========================================================
s = prs.slides.add_slide(BLANK)
add_title_bar(s, "09 · 总结与展望")
add_bullets(s, [
    ("收获", True),
    "完整经历软件生命周期；体会「架构先行、职责分明」对多人协作的价值",
    "规范（分支 / 迁移 / 编码）显著降低集成成本",
    ("后续规划", True),
    "消息通知、简历与求职意向、岗位/单位资质审核已列入 roadmap",
    "统计图表升级 ECharts、导出升级 .xlsx",
], size=17)
add_footer(s, "佐证：项目开发总结报告")

# ==========================================================
# 第 13 页 · 结束页
# ==========================================================
s = prs.slides.add_slide(BLANK)
bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
bg.fill.solid()
bg.fill.fore_color.rgb = NAVY
bg.line.fill.background()
bg.shadow.inherit = False
add_text(s, 1.0, 2.8, 11.3, 0.9, "汇报完毕，请各位老师批评指正", size=36, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, 1.0, 3.9, 11.3, 0.5, "就业管理系统 · 第 22 组", size=16, color=RGBColor(0xC9, 0xD6, 0xE8), align=PP_ALIGN.CENTER)

# ==========================================================
# 附录 · Q&A 备用页（陈述时不讲，老师追问时翻页）
# ==========================================================
appendix = [
    ("附录 A · 架构与模块", "H 图 + 三层架构图 + 模块编号表"),
    ("附录 B · 数据库", "ER 图 + audit_log 字段说明"),
    ("附录 C · 状态机", "ApplicationFlow / EmploymentFlow 流转图 + 校验点"),
    ("附录 D · 测试", "46 用例 + 测试用例表汇总 + 结论"),
    ("附录 E · 现场演示", "运行中的系统：申请→审核→录用 / 上报→退回→重报"),
]
for title, desc in appendix:
    s = prs.slides.add_slide(BLANK)
    add_title_bar(s, title, "备用页 · 陈述时不讲解")
    add_placeholder(s, 1.2, 1.7, 10.9, 4.6, desc)
    add_footer(s, "Q&A 备用")

prs.save(OUT)
print("saved:", OUT)
print("slides:", len(prs.slides.__iter__.__self__._sldIdLst))