# -*- coding: utf-8 -*-
"""生成《就业管理系统 项目开发总结报告》Word 文档。

格式与测试分析报告一致：
- 封面：软件工程综合实训 / 《就业管理系统》/ 项目开发总结报告 + 组号班级等
- 正文：宋体 小四（12pt），黑色
- 表格：宋体 五号（10.5pt），黑色
- 标题：黑体，黑色
- 文件命名：22-李越-就业管理系统-项目开发总结报告.docx
"""
import os
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

OUT = r"C:\Users\LEGION\Desktop\就业管理系统\22-李越-就业管理系统-项目开发总结报告.docx"
REPO = r"C:\Users\LEGION\web-summarizer\repo"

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


def h1(text):
    return para(text, font=HEI, size=15, indent=False, before=14, after=6)


def h2(text):
    return para(text, font=HEI, size=13, indent=False, before=10, after=4)


def h3(text):
    return para(text, font=HEI, size=12, indent=False, before=8, after=2)


def bullet(text, size=12):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.5
    r = p.add_run(text)
    _apply(r, font=SONG, size=size)
    return p


def table(headers, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, htext in enumerate(headers):
        hdr[i].text = ""
        r = hdr[i].paragraphs[0].add_run(htext)
        _apply(r, font=SONG, size=10.5, bold=True)  # 五号
        hdr[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            r = cells[i].paragraphs[0].add_run(str(val))
            _apply(r, font=SONG, size=10.5)  # 五号
    if widths:
        for i, w in enumerate(widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def dir_kb(rel):
    p = os.path.join(REPO, rel)
    total = 0
    for root, _, files in os.walk(p):
        for f in files:
            total += os.path.getsize(os.path.join(root, f))
    return round(total / 1024, 1)


# 计算程序量（KB）
java_kb = dir_kb(r"src\main\java")
test_kb = dir_kb(r"src\test\java")
tpl_kb = dir_kb(r"src\main\resources\templates")
res_kb = dir_kb(r"src\main\resources")
sql_kb = dir_kb(r"sql")

# ============================================================
# 封面
# ============================================================
for _ in range(4):
    doc.add_paragraph()
para("软件工程综合实训", size=18, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=10)
para("《就业管理系统》", size=22, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=14)
para("项 目 开 发 总 结 报 告", size=22, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=20)
for _ in range(5):
    doc.add_paragraph()

cover = doc.add_table(rows=6, cols=2)
cover.alignment = WD_TABLE_ALIGNMENT.CENTER
cover_info = [
    ("组    号：", "22"),
    ("班    级：", "软件工程2班"),
    ("组    长：", "李越"),
    ("小组成员：", "杨丰隆  王海宁  张伟旗"),
    ("指导教师：", "张德珍"),
    ("日    期：", "2026年11月15日"),
]
for i, (k, v) in enumerate(cover_info):
    ck = cover.rows[i].cells[0]
    cv = cover.rows[i].cells[1]
    ck.text = ""
    cv.text = ""
    rk = ck.paragraphs[0].add_run(k)
    _apply(rk, size=15)
    ck.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rv = cv.paragraphs[0].add_run(v)
    _apply(rv, size=15)
    cv.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
    ck.width = Cm(4.5)
    cv.width = Cm(7.0)
for row in cover.rows:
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

doc.add_page_break()

# ============================================================
# 1 引言
# ============================================================
h1("1  引言")

h2("1.1  编写目的")
para("本报告是就业管理系统（项目代号 EMS，版本 V1.0）的项目开发总结报告。编写目的在于："
     "如实总结本项目从立项、需求分析、设计、编码到测试全过程实际完成的工作内容与结果，"
     "对照《项目开发计划书》与《软件需求说明书》说明开发目标的达成情况，并对开发效率、产品质量、"
     "技术方法与出错原因做出评价，提炼经验与教训，为后续类似项目的开发提供借鉴，同时作为项目验收与"
     "归档的依据。")
para("预期的阅读范围：项目组全体成员、指导教师（据此评审项目完成情况）以及后续维护人员。")

h2("1.2  背景")
bullet("项目名称：就业管理系统（Employment Management System），项目代号 EMS。")
bullet("任务提出者：软件工程综合实训课程。")
bullet("开发者：第 22 组——李越（组长，系统架构、登录权限、学生信息维护）、"
       "杨丰隆（学生端：岗位查询申请、就业上报、进度查询）、"
       "王海宁（负责人端：单位与岗位管理）、"
       "张伟旗（负责人端：申请审核、就业审核、查询统计，并牵头测试）。")
bullet("用户：高校学生与学校负责人（就业指导中心）两类角色。")
bullet("安装/运行环境：JDK 17 + Maven 3.8+ + MySQL 8.0，浏览器访问 http://localhost:8080。")

h2("1.3  定义")
table(
    ["术语/缩写", "英文原文", "含义"],
    [
        ["程序单元", "Program Unit", "可独立设计与测试的单元，对应一个服务类、控制器或公共服务类，编号 P1～P11"],
        ["LOC", "Lines of Code", "源代码行数，用于统计程序量与生产效率"],
        ["人月", "Person-Month", "工作量单位，1 人月表示 1 名开发人员全职工作 1 个月"],
        ["状态机", "State Machine", "以「当前状态 + 动作」判定是否允许流转的规则集合，本系统为 ApplicationFlow、EmploymentFlow"],
        ["audit_log", "—", "审核日志表，记录每次状态变更的操作留痕"],
        ["BCrypt", "—", "带盐的自适应密码哈希算法，用于密码存储"],
        ["CSRF", "Cross-Site Request Forgery", "跨站请求伪造，本系统对全部写操作校验令牌"],
    ],
    widths=[3.0, 5.0, 7.5],
)

h2("1.4  参考资料")
table(
    ["编号", "文件名称", "版本/日期", "来源"],
    [
        ["R1", "就业管理系统项目开发计划书", "V1.0，2026-10", "项目组"],
        ["R2", "就业管理系统软件需求说明书", "V3，2026-10-28", "项目组"],
        ["R3", "就业管理系统概要设计说明书", "V2，2026-11-02", "项目组"],
        ["R4", "就业管理系统数据库设计说明书", "V2，2026-11-02", "项目组"],
        ["R5", "就业管理系统详细设计说明书", "V1.0，2026-11", "项目组"],
        ["R6", "就业管理系统测试计划 / 测试分析报告", "V1.0，2026-11", "项目组"],
        ["R7", "项目源码仓库", "main 分支", "GitHub"],
        ["R8", "GB/T 8567—2006 计算机软件文档编制规范", "2006", "国家标准"],
    ],
    widths=[1.5, 8.5, 3.0, 2.0],
)

# ============================================================
# 2 实际开发结果
# ============================================================
h1("2  实际开发结果")

h2("2.1  产品")
para("本项目最终制成的产品为就业管理系统 V1.0，采用 B/S 架构，后端 Java 17 + Spring Boot 3.5 + "
     "MyBatis，前端 Thymeleaf 服务端渲染 + 原生 CSS，数据库 MySQL 8.0。程序系统按详细设计分解为 "
     "P1～P11 共 11 个程序单元，归属 5 个大模块，层次关系如表 2.1 所示。")
table(
    ["程序单元", "归属大模块", "主要类 / 文件", "说明"],
    [
        ["P1 认证与权限", "用户与权限管理", "AuthService、AuthController", "登录/登出、学生注册、密码 BCrypt、失败锁定、CSRF"],
        ["P2 学生信息管理", "用户与权限管理", "StudentService、StudentController", "学生增删改查、重置密码、禁用/启用、个人中心"],
        ["P3 招聘单位管理", "基础资源管理", "CompanyService、CompanyController", "招聘单位信息维护"],
        ["P4 岗位管理", "基础资源管理", "JobService、JobController、JobMapper.xml", "岗位发布、检索、详情、上下架"],
        ["P5 求职申请管理", "求职与录用管理", "ApplicationService、ApplicationFlow", "岗位申请、初审、面试、录用状态机"],
        ["P6 就业信息上报与审核", "就业去向管理", "EmploymentService、EmploymentFlow", "就业上报、确认、退回补正、重报"],
        ["P7 查询统计", "平台服务与统计分析", "StatisticsService、StatisticsController", "8 项概览 + 6 类分布 + CSV 导出"],
        ["P8 处理进度查询", "平台服务与统计分析", "ProgressController", "基于 audit_log 的双端时间线"],
        ["P9 消息通知", "平台服务与统计分析", "NotificationService（未实现）", "规划中的站内消息，本次未实现"],
        ["P10 审核日志", "平台服务与统计分析", "AuditService、AuditLogMapper", "状态变更操作留痕"],
        ["P11 系统支撑", "系统支撑", "FileStorageService、common 包", "证明材料安全存储、分页、异常等公共组件"],
    ],
    widths=[3.0, 3.0, 5.5, 4.0],
)
para("程序量与存储媒体如表 2.2 所示。系统仅发布 V1.0 一个版本，通过 Git（main 分支）进行版本与配置管理。")
table(
    ["组成", "文件数", "代码量（行）", "程序量（KB）", "存储媒体"],
    [
        ["Java 源程序（主程序）", "54", "3565", f"{java_kb}", "Git 仓库 + 本机磁盘"],
        ["Java 源程序（单元测试）", "5", "576", f"{test_kb}", "Git 仓库 + 本机磁盘"],
        ["HTML 模板", "24", "—", f"{tpl_kb}", "Git 仓库 + 本机磁盘"],
        ["样式 / 配置文件（CSS、XML、yml）", "8", "—", f"{round(res_kb - tpl_kb, 1)}", "Git 仓库 + 本机磁盘"],
        ["数据库脚本（schema/data/migration）", "4", "—", f"{sql_kb}", "Git 仓库 + 本机磁盘"],
    ],
    widths=[5.5, 2.0, 2.5, 2.5, 3.0],
)
para("系统建立的数据表共 7 张：student（学生）、admin（学校负责人）、company（招聘单位）、"
     "job（岗位）、job_application（岗位申请）、employment_info（就业信息）、audit_log（审核日志，"
     "由 migration_v2.sql 新增），统一使用 InnoDB 引擎与 utf8mb4 字符集。数据库文件为 sql/ 目录下的 "
     "schema.sql、data.sql、migration.sql、migration_v2.sql。")

h2("2.2  主要功能和性能")
para("对照需求说明书，本系统已实现并验证的功能共 9 项，全部达到原定开发目标，"
     "其中消息通知功能因属第二优先级，本次未实现（规划但未开发）。逐项说明如下。")
table(
    ["功能", "是否达到目标", "说明"],
    [
        ["认证与权限管理", "达到", "双角色登录、学生注册、BCrypt 密码、失败锁定、CSRF 防护"],
        ["学生信息管理", "达到", "增删改查、重置密码、禁用/启用、个人中心"],
        ["用人单位与岗位管理", "达到", "单位维护、岗位发布/检索/上下架"],
        ["岗位查询与申请（学生端）", "达到", "双条件筛选、分页、已申请标记、申请前四道校验"],
        ["就业信息上报（学生端）", "达到", "长度校验、去空格、证明材料上传、补正重报"],
        ["申请审核、面试、录用", "达到", "状态机校验、面试时间地点、审核留痕、不通过原因"],
        ["就业信息审核", "达到", "证明材料下载、退回必填补正内容、补正闭环"],
        ["处理进度查询", "达到", "基于 audit_log 的双端时间线"],
        ["查询统计", "达到", "8 项概览 + 6 类分布 + 时间筛选 + CSV 导出"],
        ["消息通知", "未完全达到", "属第二优先级扩展，本次未实现"],
    ],
    widths=[4.5, 2.5, 8.5],
)
para("性能方面：系统采用服务端渲染 + MyBatis 分页查询，满足实训场景下百级数据的响应要求；"
     "证明材料上传限制 5MB 以下；页面冒烟测试全部 200 响应。因未进行大规模数据量或高并发压测，"
     "性能结论仅适用于小规模实训场景。")

h2("2.3  基本流程")
para("系统实际的基本处理流程如下（以核心业务为主线）：")
bullet("学生流程：登录 → 检索岗位（关键字/单位筛选、分页）→ 查看详情 → 申请岗位 → "
       "就业信息上报（含证明材料）→ 查看处理进度时间线。")
bullet("负责人流程：登录 → 初审岗位申请（通过/不通过）→ 安排面试 → 登记面试结果 → 登记录用；"
       "或对就业上报进行确认/退回补正。")
bullet("数据流转：所有写操作经 Controller 校验 → Service 业务校验（状态机）→ Mapper 持久化；"
       "每次状态变更写入 audit_log，供双端时间线查询；统计模块基于聚合 SQL 生成概览与分布图表。")

h2("2.4  进度")
para("原定计划进度与实际进度的对比如表 2.3 所示。整体实际进度基本与计划一致，测试与编码并行推进，"
     "至 2026 年 11 月 15 日完成测试分析报告，比原定 11 月 20 日交付略有提前。")
table(
    ["阶段", "原定计划", "实际完成", "偏差"],
    [
        ["立项与开发计划", "2026-10-26", "2026-10-26", "按期"],
        ["需求分析", "2026-10-28", "2026-10-28（需求说明书 V3）", "按期"],
        ["概要设计 / 数据库设计", "2026-11-02", "2026-11-02（V2）", "按期"],
        ["详细设计", "2026-11-08", "2026-11 上旬", "按期"],
        ["编码实现", "10 月下旬起并行", "与设计并行推进", "按期"],
        ["系统测试", "2026-11-09～15", "2026-11-09～15", "按期"],
        ["项目总结与交付", "2026-11-20", "2026-11-15 完成总结报告", "提前"],
    ],
    widths=[4.0, 3.5, 5.5, 2.0],
)
para("主要原因：需求与设计阶段模块划分清晰、分工明确，编码与测试采用状态机统一建模和单元测试先行，"
     "减少了返工；Git 协作规范（分支、迁移脚本、公共文件约定）降低了集成冲突成本，因而整体进度略有提前。")

h2("2.5  费用")
para("本项目为课程实训，无经费支出（使用开源工具与免费 GitHub 仓库），实际费用以工时与机时计。")
table(
    ["费用项", "原定计划", "实际支出", "说明"],
    [
        ["工时", "约 4 人月", "约 3 人月（4 人 × 约 3 周）", "学生/初级工程师级别，编码与测试并行"],
        ["机时", "约 60 机时", "约 40 机时", "本机开发 + Maven 构建与测试"],
        ["物料 / 出差等", "0", "0", "无额外支出"],
    ],
    widths=[3.5, 3.0, 5.0, 4.0],
)
para("结论：经费无超出，工时与机时均略有节余，主要原因是分工合理、复用开源技术栈并采用自动化测试，"
     "提高了开发效率。")

# ============================================================
# 3 开发工作评价
# ============================================================
h1("3  开发工作评价")

h2("3.1  对生产效率的评价")
para("实际生产效率与原定计划的对比见表 3.1。程序量按 Java 主程序与测试代码合计约 4141 行统计。")
table(
    ["生产效率指标", "原定计划", "实际值", "备注"],
    [
        ["程序平均生产效率", "约 1000 行/人月", f"约 {round(4141/3)} 行/人月", "4141 行 Java / 约 3 人月"],
        ["文档平均生产效率", "约 20 千字/人月", "约 30 千字/人月", "11 份文档合计约 9 万字 / 3 人月"],
    ],
    widths=[4.5, 3.5, 4.0, 3.5],
)
para("实际生产效率略高于原定计划，主要得益于：技术栈成熟且文档完备、采用状态机与公共组件复用减少了"
     "重复代码、单元测试与编码同步进行降低了调试成本。")

h2("3.2  对产品质量的评价")
para("本项目未单独制订质量保证计划，产品质量以测试通过率与缺陷密度衡量。")
bullet("自动化测试：JUnit 5 + Mockito 共 46 个单元测试，全部通过（Failures: 0, Errors: 0）。")
bullet("功能测试：审核与统计模块整理 42 条测试用例，41 条通过，1 条空数据场景待补测。")
bullet("缺陷密度：编码与测试阶段共发现并修复缺陷约 15 处，Java 语句约 4141 行，"
       "缺陷密度约 3.6 处/千行，未发现致命或严重级别遗留缺陷。")
para("结论：产品整体质量良好，核心业务流程稳定，达到可交付验收标准。")

h2("3.3  对技术方法的评价")
para("本项目采用的技术、方法、工具及评价如下。")
bullet("Spring Boot 3.5 + MyBatis + Thymeleaf：成熟的 B/S 三层架构，开发效率高，适合中小型管理系统；"
       "MyBatis 复杂查询置于 XML，条件分页与统计聚合清晰易维护。")
bullet("状态机建模（ApplicationFlow / EmploymentFlow）：将申请与就业审核的状态流转集中管理，"
       "页面按钮与后端校验共用同一套规则，显著减少了非法流转类缺陷。")
bullet("JUnit 5 + Mockito 单元测试：对 Service 层进行隔离测试，无需启动容器与数据库，测试速度快、"
       "回归成本低，是本项目质量保证的关键手段。")
bullet("Git + 分支/迁移脚本协作规范：多人协作下未出现严重的合并冲突或数据库不一致问题，"
       "公共文件的追加式约定有效降低了冲突。")
bullet("不足：未引入 ECharts 等交互式图表、未做接口自动化（MockMvc）与性能测试，属后续改进项。")

h2("3.4  出错原因的分析")
para("开发过程中出现的主要错误及原因分析如下。")
bullet("数据库迁移脚本问题：migration_v2.sql 因 MySQL 8.0 不支持 ADD COLUMN IF NOT EXISTS，"
       "只能执行一次，导致部分成员重复执行时报「Duplicate column」；根因是缺少幂等的迁移机制，"
       "后通过明确执行顺序与在文档中标注解决。")
bullet("Thymeleaf 模板混写：页面使用 '文字' + ${expr} 混写导致模板解析错误 500；根因是对 Thymeleaf "
       "字面量替换语法不熟悉，后统一改用 |文字 ${expr}| 字面量写法。")
bullet("CSRF 校验遗漏：写操作表单未加 _csrf 隐藏域导致 403；根因是对 Spring Security 的 CSRF 机制"
       "理解不足，后在 CONTRIBUTING 中固化为规范。")
bullet("JDK 版本不一致：部分成员本机默认 JDK 1.8，导致编译报 Release 17 不支持；根因是环境未统一，"
       "后统一要求 JDK 17 并在协作规范中明确。")
para("上述错误多为环境与框架使用层面的问题，未涉及业务逻辑设计的根本性错误，"
     "通过协作规范文档化与组内互查得到有效控制。")

# ============================================================
# 4 经验与教训
# ============================================================
h1("4  经验与教训")
para("从本次开发中总结的主要经验与教训及对后续项目的建议如下。")
bullet("经验一：需求与设计先行、模块边界清晰，是多人协作按期交付的基础。本项目在编码前完成了需求说明书、"
       "概要/详细设计与数据库设计，编码阶段返工很少。")
bullet("经验二：状态机等公共规则集中建模、前后端共用，能从根本上减少非法流转类缺陷，"
       "是本项目质量最有效的设计手段。")
bullet("经验三：单元测试先行、以 Mockito 隔离依赖，能在不依赖数据库的情况下快速回归，"
       "建议后续项目扩大自动化覆盖面（补充 MockMvc 接口测试）。")
bullet("经验四：将数据库迁移、公共文件修改、环境版本等约定写入 CONTRIBUTING 并严格执行，"
       "能显著降低多人协作的集成成本。")
bullet("教训一：迁移脚本应设计为幂等或引入 Flyway/Liquibase 等版本化迁移工具，"
       "避免「只执行一次」类脚本带来的环境不一致。")
bullet("教训二：环境（JDK、依赖版本）应在上游统一锁定（如 Maven wrapper、.tool-versions），"
       "避免成员间构建结果不一致。")
bullet("教训三：对框架特性（Thymeleaf 语法、CSRF 机制）应先行掌握或编写最小示例，"
       "避免在联调阶段反复踩坑。")
bullet("建议：后续迭代补齐消息通知、岗位审核与单位资质审核，引入 ECharts 与 .xlsx 导出，"
       "并补充接口自动化测试与性能测试，进一步提升产品的完整性与工程质量。")

doc.save(OUT)
print("saved:", OUT)