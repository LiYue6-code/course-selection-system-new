# -*- coding: utf-8 -*-
"""
生成测试数据 SQL：50 学生 / 20 单位 / 100 岗位
覆盖各状态枚举与边界值，供功能检查与边界处理验证。
执行：python sql/seed_data_50_100.py  ->  sql/seed_data_50_100.sql
导入：mysql -u root -p --default-character-set=utf8mb4 employment_db < sql/seed_data_50_100.sql
"""
from datetime import date

OUT = "sql/seed_data_50_100.sql"

# 密码均为 123456 的 BCrypt 哈希
PWD = "$2a$10$KIT2IpN6OBmUykPErYXbhOAqSNAqr/9boNg/0ZfP/ayEj/dmap.rK"

NAMES = [
    "张伟", "王芳", "李娜", "刘强", "陈静", "杨磊", "赵敏", "黄勇", "周婷", "吴昊",
    "徐丽", "孙浩", "马超", "朱琳", "胡军", "郭燕", "何平", "高翔", "林峰", "罗娟",
    "郑爽", "梁宇", "谢楠", "宋佳", "唐涛", "韩雪", "冯刚", "于洋", "董洁", "萧然",
    "程浩", "曹敏", "袁帅", "邓丽", "许飞", "傅琳", "沈强", "曾悦", "彭博", "欧阳娜娜",
    "慕容雪", "蒋欣", "蔡健", "潘婷", "杜明", "戴玉", "夏雨", "田甜", "任飞", "姜涛",
]

MAJORS = [
    "软件工程", "计算机科学与技术", "信息管理与信息系统", "数据科学与大数据技术",
    "网络工程", "物联网工程", "人工智能", "电子信息工程", "数字媒体技术", "信息安全",
]

COMPANIES = [
    ("某信息技术有限公司", "民营企业"),
    ("某网络科技有限公司", "民营企业"),
    ("某云计算科技有限公司", "民营企业"),
    ("某国有银行软件中心", "国有企业"),
    ("某创业孵化器有限公司", "民营企业"),
    ("某外资咨询公司", "外资企业"),
    ("大连海事大学", "事业单位"),
    ("某智能制造股份有限公司", "股份有限公司"),
    ("某医疗信息科技有限公司", "民营企业"),
    ("某跨境电商有限公司", "民营企业"),
    ("某通信运营商分公司", "国有企业"),
    ("某新能源汽车有限公司", "股份有限公司"),
    ("某互联网教育科技公司", "民营企业"),
    ("某生物医药有限公司", "合资企业"),
    ("某文化传媒有限公司", "民营企业"),
    ("某律师事务所", "其他"),
    ("某建筑设计研究院", "事业单位"),
    ("某物流供应链有限公司", "民营企业"),
    ("某人工智能研究院", "事业单位"),
    ("某证券股份有限公司", "股份有限公司"),
]

JOB_TITLES = [
    "Java 开发工程师", "Web 前端工程师", "软件测试工程师", "数据库运维工程师",
    "云平台开发工程师", "算法工程师", "数据分析工程师", "产品经理", "UI 设计师",
    "嵌入式软件工程师", "网络安全工程师", "系统实施工程师", "技术支持工程师",
    "运营专员", "销售顾问", "人力资源专员", "财务专员", "市场推广专员",
    "管理培训生", "运维开发工程师", "测试开发工程师", "Android 开发工程师",
    "iOS 开发工程师", "Golang 开发工程师", "Python 开发工程师",
]

def esc(s):
    if s is None:
        return "NULL"
    return "'" + str(s).replace("\\", "\\\\").replace("'", "''") + "'"

def build_students():
    rows = []
    for i in range(1, 51):
        no = f"2024{i:04d}"
        name = NAMES[i - 1]
        major = MAJORS[(i - 1) % len(MAJORS)]
        phone = f"139{i:08d}"
        email = f"{no}@example.com"
        status = "正常"
        failed = 0
        locked = None

        # ---- 边界/状态覆盖 ----
        if i == 40:
            name = "欧阳娜娜"  # 复姓姓名
        if i == 41:
            name = "慕容雪"    # 复姓姓名
        if i == 45:
            phone = None       # 手机号为空
            email = None       # 邮箱为空
        if i == 46:
            phone = ""         # 空串边界
            failed = 4         # 连续失败临界值（未锁定）
        if i == 47:
            email = ""         # 空串边界
            failed = 4
        if i == 48:
            failed = 5         # 已达锁定阈值
            locked = "2026-11-20 12:00:00"  # 锁定中（未来）
        if i == 49:
            status = "禁用"    # 禁用账号
        if i == 50:
            status = "禁用"
            failed = 2
            locked = "2026-10-01 00:00:00"  # 历史锁定（已过期）

        rows.append(
            f"({i}, {esc(no)}, {esc(PWD)}, {esc(name)}, {esc(major)}, "
            f"{esc(phone)}, {esc(email)}, {esc(status)}, {failed}, {esc(locked)})"
        )
    return ",\n".join(rows)

def build_companies():
    rows = []
    for i, (name, ctype) in enumerate(COMPANIES, start=1):
        contact = f"{NAMES[i - 1]}经理"
        phone = f"010-{10000000 + i}"
        address = f"某市某区某路 {i} 号"
        desc = f"专注于{ctype}相关业务。"
        qual_file = f"qual_{i}.pdf"
        qual_name = "营业执照.pdf"
        review = "通过"
        comment = None
        credit = "正常"

        # ---- 边界/状态覆盖 ----
        if i == 5:
            review = "待审核"
            qual_file = None
            qual_name = None
        if i == 6:
            review = "驳回"
            comment = "资质材料模糊，请重新上传"
            qual_file = None
            qual_name = None
        if i == 10:
            review = "待审核"
            qual_file = None
            qual_name = None
        if i == 15:
            review = "待审核"
        if i == 16:
            credit = "异常"     # 信用异常
        if i == 17:
            review = "驳回"
            comment = "经营范围与招聘岗位不符"
        if i == 20:
            credit = "异常"

        rows.append(
            f"({i}, {esc(name)}, {esc(ctype)}, {esc(contact)}, {esc(phone)}, "
            f"{esc(address)}, {esc(desc)}, {esc(qual_file)}, {esc(qual_name)}, "
            f"{esc(review)}, {esc(comment)}, {esc(credit)})"
        )
    return ",\n".join(rows)

def build_jobs():
    rows = []
    n = 100
    for i in range(1, n + 1):
        cid = (i - 1) % len(COMPANIES) + 1
        title = JOB_TITLES[(i - 1) % len(JOB_TITLES)] + (f"（{i}）" if (i - 1) % len(JOB_TITLES) == 0 and i > 1 else "")
        # 避免标题重复且保持可读：在循环第 2 轮后追加编号
        desc = f"负责{title}相关日常工作。"
        req = f"熟悉相关领域知识，具备良好的沟通与协作能力。"
        headcount = (i % 10) + 1
        salary = f"{6000 + (i % 10) * 1000}-{9000 + (i % 10) * 1000}"
        status = "招聘中"
        review = "通过"
        comment = None
        valid = "2027-06-30 23:59:59"
        publish = f"2026-{9 + (i % 3):02d}-{(i % 20) + 1:02d} 10:00:00"

        # ---- 边界/状态覆盖 ----
        if i % 7 == 6:
            status = "已截止"   # 约 14 个已截止
        if i % 10 == 3:
            review = "待审核"
        if i % 10 == 7:
            review = "驳回"
            comment = "岗位描述与单位经营范围不符"
        if i in (10, 50, 90):
            headcount = 0       # 已招满边界
        if i in (5, 25, 45, 65, 85):
            valid = "2026-10-15 23:59:59"  # 已过期边界
        if i in (15, 35, 55, 75, 95):
            valid = None        # 长期有效
        if i in (20, 60):
            salary = "面议"
        if i in (40, 80):
            salary = None       # 未填写
        if i == 30:
            desc = None         # 描述为空
        if i == 70:
            req = None          # 要求为空

        rows.append(
            f"({i}, {cid}, {esc(title)}, {esc(desc)}, {esc(req)}, {headcount}, "
            f"{esc(salary)}, {esc(status)}, {esc(review)}, {esc(comment)}, "
            f"{esc(valid)}, {esc(publish)})"
        )
    return ",\n".join(rows)

def main():
    sql = f"""-- =====================================================
-- 就业管理系统 测试数据（50 学生 / 20 单位 / 100 岗位）
-- 生成日期：{date.today().isoformat()}
-- 说明：可重复执行，会先清空业务表再重建。
--       密码明文统一为 123456（BCrypt 已加密）。
-- =====================================================
SET NAMES utf8mb4;
USE employment_db;

-- ---------- 0. 清空业务数据（保留 admin） ----------
DELETE FROM message;
DELETE FROM job_intention;
DELETE FROM resume;
DELETE FROM audit_log;
DELETE FROM employment_info;
DELETE FROM job_application;
DELETE FROM job;
DELETE FROM company;
DELETE FROM student;
ALTER TABLE student AUTO_INCREMENT = 1;
ALTER TABLE company AUTO_INCREMENT = 1;
ALTER TABLE job AUTO_INCREMENT = 1;
ALTER TABLE job_application AUTO_INCREMENT = 1;
ALTER TABLE employment_info AUTO_INCREMENT = 1;
ALTER TABLE resume AUTO_INCREMENT = 1;
ALTER TABLE job_intention AUTO_INCREMENT = 1;
ALTER TABLE message AUTO_INCREMENT = 1;

-- ---------- 1. 学生（50 条） ----------
INSERT INTO student (id, student_no, password, name, major, phone, email, status, failed_count, locked_until) VALUES
{build_students()};

-- ---------- 2. 招聘单位（20 家） ----------
INSERT INTO company (id, name, type, contact, phone, address, description, qualification_file, qualification_name, review_status, review_comment, credit_status) VALUES
{build_companies()};

-- ---------- 3. 岗位（100 条） ----------
INSERT INTO job (id, company_id, title, description, requirement, headcount, salary, status, review_status, review_comment, valid_until, publish_time) VALUES
{build_jobs()};

-- ---------- 4. 校正自增值 ----------
ALTER TABLE student AUTO_INCREMENT = 51;
ALTER TABLE company AUTO_INCREMENT = 21;
ALTER TABLE job AUTO_INCREMENT = 101;

SELECT '学生' AS 表, COUNT(*) AS 条数 FROM student
UNION ALL SELECT '单位', COUNT(*) FROM company
UNION ALL SELECT '岗位', COUNT(*) FROM job;
"""
    with open(OUT, "w", encoding="utf-8") as f:
        f.write(sql)
    print(f"已生成 {OUT}")

if __name__ == "__main__":
    main()