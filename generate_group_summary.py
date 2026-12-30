# -*- coding: utf-8 -*-
"""生成《软件工程综合实训》总结报告（小组总结）Word 文档。

模板结构（源自老师下发的 .doc 模板）：
- 封面：标题 + 信息表（小组编号/组长/同组人姓名/项目名称/项目概要/任课教师/实训地点/实训时间）
- 正文七个章节：一实训目的 / 二实训内容 / 三实施方案 / 四提交的成果 /
  五有待完善的地方 / 六小组成员评价 / 七实训总结

格式与项目内其余报告一致：正文宋体小四、表格宋体五号、标题黑体、黑色。
"""
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

OUT = r"C:\Users\LEGION\Desktop\14.《软件工程综合实训》总结报告（小组总结）(第22组).docx"

SONG = "宋体"
HEI = "黑体"
BLACK = RGBColor(0, 0, 0)

doc = Document()
normal = doc.styles["Normal"]
normal.font.name = "Times New Roman"
normal.font.size = Pt(12)
normal.font.color.rgb = BLACK
normal._element.rPr.rFonts.set(qn("w:eastAsia"), SONG)
normal.paragraph_format.line_spacing = 1.5
normal.paragraph_format.space_after = Pt(4)


def _apply(run, font=SONG, size=12, bold=False):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = BLACK
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)


def para(text, font=SONG, size=12, bold=False, align=None, indent=True, before=0, after=4):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    if indent and align is None:
        p.paragraph_format.first_line_indent = Pt(size * 2)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.5
    r = p.add_run(text)
    _apply(r, font=font, size=size, bold=bold)
    return p


def heading(text):
    return para(text, font=HEI, size=12, bold=True, indent=False, before=10, after=4)


def table(headers, rows, widths=None, font_size=10.5):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, htext in enumerate(headers):
        hdr[i].text = ""
        r = hdr[i].paragraphs[0].add_run(htext)
        _apply(r, font=SONG, size=font_size, bold=True)
        hdr[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            r = cells[i].paragraphs[0].add_run(str(val))
            _apply(r, font=SONG, size=font_size)
    if widths:
        for i, w in enumerate(widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def clear_borders(t):
    for row in t.rows:
        for cell in row.cells:
            tcPr = cell._element.get_or_add_tcPr()
            borders = tcPr.find(qn("w:tcBorders"))
            if borders is None:
                borders = tcPr.makeelement(qn("w:tcBorders"), {})
                tcPr.append(borders)
            for edge in ("top", "left", "bottom", "right"):
                el = borders.find(qn("w:" + edge))
                if el is None:
                    el = borders.makeelement(qn("w:" + edge), {})
                    borders.append(el)
                el.set(qn("w:val"), "nil")


# ============================================================
# 封面
# ============================================================
for _ in range(4):
    doc.add_paragraph()
para("软件工程综合实训", size=18, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=10)
para("总 结 报 告", size=22, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=6)
para("（小组总结）", size=16, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=20)
for _ in range(5):
    doc.add_paragraph()

cover = doc.add_table(rows=8, cols=2)
cover.alignment = WD_TABLE_ALIGNMENT.CENTER
cover_info = [
    ("小组编号：", "第22组"),
    ("组长：", "李越"),
    ("同组人姓名：", "杨丰隆、王海宁、张伟旗"),
    ("项目名称：", "就业管理系统"),
    ("项目概要：", "面向高校学生与就业负责人的 B/S 就业管理与服务系统"),
    ("任课教师：", "张德珍"),
    ("实训地点：", "扬帆楼105、201"),
    ("实训时间：", "9周－12周（2026/10/26－2026/11/22）"),
]
for i, (k, v) in enumerate(cover_info):
    ck = cover.rows[i].cells[0]
    cv = cover.rows[i].cells[1]
    ck.text = ""
    cv.text = ""
    rk = ck.paragraphs[0].add_run(k)
    _apply(rk, size=14)
    ck.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rv = cv.paragraphs[0].add_run(v)
    _apply(rv, size=14)
    cv.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
    ck.width = Cm(4.0)
    cv.width = Cm(9.5)
clear_borders(cover)

doc.add_page_break()

# ============================================================
# 一、实训目的
# ============================================================
heading("一、实训目的")
para("本次软件工程综合实训旨在通过一个完整、贴近真实的软件项目开发过程，将软件工程课程所学的"
     "理论与方法应用于工程实践，使学生在需求分析、系统设计、编码实现、软件测试、项目管理与团队协作等"
     "各个环节得到系统训练。以小组为单位协作开发“就业管理系统”，具体目的如下：")
para("（1）掌握软件生命周期各阶段文档的编写规范与方法，熟悉国家标准下的文档体系；")
para("（2）熟练运用结构化与面向对象的方法进行需求建模、概要设计、数据库设计与详细设计；")
para("（3）掌握基于 B/S 架构的 Web 应用开发技术栈，能够独立完成从后端到前端的完整实现；")
para("（4）培养多人协作、版本管理与集成联调的工程能力，建立清晰的分工与接口约定意识；")
para("（5）树立软件质量与测试意识，能够对软件产品进行系统测试与客观评价，形成可验收的交付成果。")

# ============================================================
# 二、实训内容
# ============================================================
heading("二、实训内容")
para("本次实训以“就业管理系统”为载体，完成了从项目立项到最终交付的全过程，具体内容如下：")
para("（1）立项与计划：明确项目目标、范围、进度计划与人员分工，编写项目开发计划书；")
para("（2）需求分析：调研高校就业管理业务，确定功能需求与验收标准，编写软件需求说明书；")
para("（3）系统设计：完成概要设计（模块划分、层次图/HIPO 图/结构图）、数据库设计（E-R 图、数据字典）"
     "与详细设计，形成完整的设计文档；")
para("（4）编码实现：基于 Java 17 + Spring Boot 3.5 + MyBatis + Thymeleaf + MySQL 8.0 实现系统，"
     "覆盖学生端与负责人端两大角色；")
para("（5）测试验证：开展单元测试、状态机测试、端到端流程测试与页面冒烟测试，编写测试用例表；")
para("（6）文档与交付：整理测试计划、测试分析报告、操作手册、模块开发卷宗、项目开发总结报告等全套文档。")
para("功能上，系统实现了学生端（岗位查询与申请、就业信息上报、处理进度查询）与负责人端"
     "（单位与岗位管理、申请审核、就业审核、查询统计）两大角色共十余项功能，形成从岗位发布到"
     "就业上报的完整业务闭环。")

# ============================================================
# 三、实施方案
# ============================================================
heading("三、实施方案")
para("（1）项目计划：按“需求分析→概要设计→数据库设计→详细设计→编码→测试→交付”七个阶段推进，"
     "制定里程碑与人员分工，编码与测试采用并行方式以压缩周期。")
para("（2）开发环境：JDK 17、Maven 3.8+、MySQL 8.0、Spring Boot 3.5、MyBatis、Thymeleaf，"
     "版本管理使用 Git + GitHub。")
para("（3）实施路线：采用“骨干先行、模块并行、逐步集成”的路线。组长先搭建项目骨架，完成登录认证、"
     "权限控制与公共组件（分页、异常处理、文件存储），并确定分包与接口规范；随后四名成员按模块并行开发，"
     "通过 Git 分支与数据库迁移脚本保持一致性；最后由牵头测试的成员组织单元测试、端到端联调与验收。")
para("（4）协作规范：统一分包与命名规范、公共文件采用追加式修改、明确数据库迁移脚本执行顺序，"
     "有效降低了多人协作的集成冲突成本。")

# ============================================================
# 四、提交的成果
# ============================================================
heading("四、提交的成果")
para("本组完成并提交的成果如下：")
para("（1）项目文档：项目开发计划书、软件需求说明书（V3）、概要设计说明书（V2）、"
     "数据库设计说明书（V2）、详细设计说明书、测试计划、测试分析报告、操作手册、模块开发卷宗、"
     "项目开发总结报告、个人总结、小组总结等全套文档。")
para("（2）程序系统：就业管理系统 V1.0 可运行程序，含 Java 主程序 54 个类、约 3565 行，"
     "单元测试 5 个类、约 576 行，HTML 模板 24 个，数据库脚本 4 个，共 7 张数据表。")
para("（3）测试成果：46 个单元测试全部通过，42 条功能测试用例（41 条通过），"
     "端到端流程测试与页面冒烟测试全部通过。")
para("（4）各成员完成的任务如下表所示。")
table(
    ["成员", "角色", "完成的任务"],
    [
        ["李越", "组长", "系统总体架构、登录认证与权限控制、学生信息维护、数据库与接口设计、团队组织与进度管理"],
        ["杨丰隆", "成员", "学生端岗位查询与申请（筛选/分页/已申请标记）、就业信息上报（校验/补正重报）、处理进度汇总查询"],
        ["王海宁", "成员", "负责人端招聘单位管理与岗位管理"],
        ["张伟旗", "成员", "负责人端申请审核、就业审核（状态机与审核日志）、查询统计（8 项概览 + 6 类分布 + CSV 导出），并牵头测试"],
    ],
    widths=[2.5, 2.0, 10.5],
)

# ============================================================
# 五、有待完善的地方
# ============================================================
heading("五、有待完善的地方")
para("本组实训项目仍有以下有待完善的地方：")
para("（1）消息通知模块（站内信、状态变更通知、待办提醒）属第二优先级功能，本次未实现，有待补充；")
para("（2）单位资质审核与岗位审核、上下架及有效期自动管理有待完善；")
para("（3）系统当前仅有单一负责人角色，尚未实现多管理员的细粒度授权与数据权限划分；")
para("（4）岗位检索暂不支持按薪资区间、发布时间排序，缺少过期岗位自动下架机制；")
para("（5）统计图表为服务端渲染的 CSS 条形图、导出格式仅支持 CSV，可进一步引入 ECharts 交互图表"
     "与 .xlsx 导出；")
para("（6）未进行大规模数据量或高并发场景下的性能测试，接口自动化测试（MockMvc）也有待补充。")

# ============================================================
# 六、小组成员评价
# ============================================================
heading("六、小组成员评价")
para("根据小组成员在本次实训中的实际表现，评价如下表所示。")
table(
    ["成员", "角色", "评价"],
    [
        ["李越", "组长", "负责系统总体架构与登录权限、学生信息维护，工作认真负责，架构设计清晰、公共组件抽取到位，团队协调有序，为项目按期完成提供了有力保障"],
        ["杨丰隆", "成员", "负责学生端模块，功能实现完整、表单校验严谨，进度及时，代码质量高，联调配合良好"],
        ["王海宁", "成员", "负责单位与岗位管理模块，按时完成功能开发，与公共组件衔接顺畅，协作态度积极"],
        ["张伟旗", "成员", "负责审核与统计模块并牵头测试，状态机建模严谨，测试用例覆盖充分，质量把控到位，对项目整体质量提升贡献突出"],
    ],
    widths=[2.5, 2.0, 10.5],
)

# ============================================================
# 七、实训总结
# ============================================================
heading("七、实训总结")
para("本次实训中，本组共同完成了“就业管理系统”的设计与开发，形成了项目计划书、设计书、"
     "运行测试结果等完整成果。项目按照软件工程规范化的流程推进，各阶段文档齐全，"
     "最终完成并通过验收，达到了预期目标。")
para("通过实训，小组成员完整地经历了一个软件项目从需求到交付的全过程，深刻体会到"
     "“需求与设计先行、架构与职责分明、测试先行”的重要性。状态机建模、公共组件复用、"
     "单元测试先行等工程实践，有效减少了返工、提升了产品质量；Git 协作规范与接口约定，"
     "显著降低了多人协作的集成成本。团队成员的工程实践能力与协作能力均得到明显提升。")
para("同时，本组也认识到项目在功能完整性、非功能性质量与工程化自动化等方面仍有提升空间，"
     "如消息通知、多级权限、交互式图表、性能与接口自动化测试等，这些为后续的学习与实践指明了方向。")

doc.save(OUT)
print("saved:", OUT)