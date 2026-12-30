# -*- coding: utf-8 -*-
"""生成《软件工程综合实训》个人总结（李越）。"""
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

OUT = r"C:\Users\LEGION\web-summarizer\_个人总结_李越.docx"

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


def title(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.line_spacing = 1.5
    r = p.add_run(text)
    _apply(r, font=HEI, size=16, bold=True)
    return p


def heading(text):
    return para(text, font=HEI, size=12, bold=True, indent=False, before=10, after=4)


# ---------- 标题 ----------
title("《软件工程综合实训》个人总结")

# ---------- 表头信息 ----------
fields = [
    ("学生学号", "2220231186"),
    ("学生姓名", "李越"),
    ("所属班级", "软件工程2班"),
    ("小组编号", "第22组"),
    ("同组人姓名", "杨丰隆、王海宁、张伟旗"),
    ("项目名称", "就业管理系统"),
    ("项目分工", "组长，负责系统总体架构、登录权限与学生信息维护"),
    ("任课教师", "张德珍"),
    ("实训地点", "扬帆楼105、201"),
    ("实训时间", "9周－12周（2026/10/26-2026/11/22）"),
]

t = doc.add_table(rows=len(fields), cols=2)
t.style = "Table Grid"
t.alignment = WD_TABLE_ALIGNMENT.CENTER
t.columns[0].width = Cm(3.2)
t.columns[1].width = Cm(11.8)
for i, (k, v) in enumerate(fields):
    c0 = t.rows[i].cells[0]
    c0.text = ""
    r0 = c0.paragraphs[0].add_run(k)
    _apply(r0, font=SONG, size=12)
    c0.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    c1 = t.rows[i].cells[1]
    c1.text = ""
    r1 = c1.paragraphs[0].add_run(v)
    _apply(r1, font=SONG, size=12)

# 表后空一行
para("", indent=False, after=2)

# ---------- 一、总体情况说明 ----------
heading("一、总体情况说明")
para("本次软件工程综合实训中，我所在第22组完成了“就业管理系统”的设计与开发。"
     "系统面向高校学生和就业负责人，采用 B/S 架构，后端基于 Java 17 与 Spring Boot 3.5，"
     "持久层使用 MyBatis，前端采用 Thymeleaf 模板引擎，数据库使用 MySQL 8.0。"
     "系统实现学生端（岗位查询与申请、就业上报、进度查询）与负责人端（单位与岗位管理、申请审核、就业审核、查询统计）"
     "两大角色共十余项功能，覆盖从岗位发布到就业上报的完整业务闭环。")
para("组内 4 人分工明确：我担任组长，负责系统总体架构、登录权限与学生信息维护；"
     "杨丰隆负责学生端岗位查询申请、就业上报与进度查询；王海宁负责负责人端单位与岗位管理；"
     "张伟旗负责申请审核、就业审核与查询统计，并牵头测试。"
     "项目按照“需求分析→概要设计→数据库设计→详细设计→编码→测试”的流程推进，"
     "各阶段文档齐全，最终完成并通过验收。")

# ---------- 二、个人成果展示 ----------
heading("二、个人成果展示")
para("作为组长，我主要完成了以下几项工作：")
para("（1）系统总体架构设计：确定了“Controller—Service—Mapper”三层架构与统一的分包规范，"
     "抽取了通用异常处理、分页、文件存储等公共组件，为组员并行开发提供了清晰边界与复用基础。")
para("（2）登录认证与权限控制：实现了基于 Session 的用户登录、退出与密码校验，"
     "并通过拦截器统一鉴权，区分学生与负责人两类角色，保证不同角色只能访问各自授权范围内的页面与接口。")
para("（3）学生信息维护模块：完成了学生信息的录入、修改、删除、查询与分页展示，"
     "并与登录账号关联，为岗位申请、就业上报等业务提供了基础数据支撑。")
para("（4）数据库与接口设计：参与数据库表结构设计（用户表、学生表等）与接口约定，"
     "统一了字段命名与状态取值规范。")
para("（5）团队组织与进度管理：牵头制定开发计划与分工，组织需求评审、代码互查与问题同步，"
     "协调各模块接口约定与联调，保证项目按期完成。")

# ---------- 三、实训总结 ----------
heading("三、实训总结")
para("本次实训让我第一次完整地经历了一个软件项目从需求到交付的全过程，收获很大。"
     "作为组长，我不仅承担了核心模块的开发，更重要的是锻炼了架构设计能力和团队协调能力："
     "如何把一个业务需求拆解成清晰的模块与接口，如何让四个人的代码风格与接口约定保持一致，"
     "如何在联调阶段快速定位和解决集成问题。这些经验是课堂和单机编程中难以获得的。")
para("在技术层面，我对 Spring Boot、MyBatis、Thymeleaf 等框架的实际应用有了更深入的理解，"
     "尤其是拦截器鉴权、状态机建模、公共组件抽取等工程实践，让我深刻认识到“架构先行、职责分明”"
     "对多人协作的重要性。")
para("同时我也认识到自身的不足：一是项目初期对需求边界的把控还不够精准，"
     "导致部分字段和状态在开发中途有过调整；二是对前端模板的掌握不够熟练，"
     "联调时在 Thymeleaf 语法上花费了较多时间。今后我会加强需求分析与前端能力的学习。")
para("对课程的意见和建议：希望后续实训在保持项目完整性的同时，"
     "适当增加更贴近企业实际的环节（如代码评审、持续集成、接口文档自动化等），"
     "并尽早明确各阶段文档的模板与验收标准，以便同学们把更多精力投入到工程实现本身。")

doc.save(OUT)
print("saved:", OUT)