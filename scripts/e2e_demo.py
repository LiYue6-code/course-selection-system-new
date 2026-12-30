# -*- coding: utf-8 -*-
"""
端到端功能演示脚本（仅用 Python 标准库，无第三方依赖）。

流程：
  学生 20240001 登录 -> 创建简历 -> 投递 3 个岗位
  负责人 admin 登录 -> 对 3 条申请走不同状态分支
    申请1: 初审通过 -> 安排面试 -> 面试通过 -> 录用
    申请2: 初审不通过（驳回）
    申请4: 初审通过 -> 安排面试 -> 面试未通过
  学生端 -> 查看申请1 的完整处理进度
  最后从数据库核对各申请最终状态与审计日志条数。

运行前确保应用已在 http://localhost:8080 启动。
"""
import http.cookiejar
import re
import subprocess
import sys
import urllib.parse
import urllib.request

BASE = "http://localhost:8080"

# 让 Windows 控制台能输出中文
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass


def db(sql):
    """通过 mysql 客户端执行单条查询，返回第一列字符串（用于断言/取 id）。"""
    p = subprocess.run(
        ["mysql", "-u", "root", "-pLy123746.",
         "--default-character-set=utf8mb4", "-N", "-e", sql],
        capture_output=True, text=True, encoding="utf-8")
    return p.stdout.strip()


class Client:
    """带 cookie 与 CSRF token 的 HTTP 客户端。"""

    def __init__(self):
        cj = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(
            urllib.request.HTTPCookieProcessor(cj))
        self.token = None

    def _pick_csrf(self, html):
        m = re.search(r'name="_csrf"[^>]*value="([^"]+)"', html)
        if m:
            self.token = m.group(1)

    def get(self, path):
        resp = self.opener.open(BASE + path)
        html = resp.read().decode("utf-8")
        self._pick_csrf(html)
        return html, resp.geturl()

    def post(self, path, data):
        payload = dict(data)
        if self.token:
            payload["_csrf"] = self.token
        body = urllib.parse.urlencode(payload).encode("utf-8")
        req = urllib.request.Request(BASE + path, data=body, method="POST")
        req.add_header("Content-Type", "application/x-www-form-urlencoded")
        resp = self.opener.open(req)  # 跟随重定向
        html = resp.read().decode("utf-8")
        self._pick_csrf(html)
        return html, resp.geturl()


def step(name, ok):
    print(("PASS  " if ok else "FAIL  ") + name)


def app_id(job_id):
    return db(f"SELECT id FROM employment_db.job_application "
              f"WHERE job_id={job_id} AND student_id=1")


def main():
    # ============ 学生端 ============
    stu = Client()
    stu.get("/login")
    _, url = stu.post("/login", {
        "username": "20240001", "password": "123456", "role": "student"})
    step("学生登录", url.endswith("/jobs"))

    _, url = stu.post("/my/resume", {
        "title": "Java 开发工程师-默认简历",
        "education": "本科",
        "school": "大连海事大学",
        "major": "软件工程",
        "graduateYear": "2026",
        "experience": "2024 暑期在某信息技术有限公司实习，参与后端开发。",
        "skills": "Java,Spring Boot,MySQL,Redis",
        "selfEval": "认真负责，学习能力强。",
        "defaultFlag": "true",
    })
    step("学生创建简历", "/my/resume" in url)

    html, _ = stu.get("/my/resume")
    m = re.search(r'/my/resume/(\d+)/edit', html)
    resume_id = m.group(1) if m else None
    step("获取简历 id", resume_id is not None)

    for jid in (1, 2, 4):
        _, url = stu.post(f"/jobs/{jid}/apply", {"resumeId": resume_id})
        step(f"学生投递岗位 {jid}", "/my/applications" in url)

    # ============ 负责人端 ============
    adm = Client()
    adm.get("/login")
    _, url = adm.post("/login", {
        "username": "admin", "password": "123456", "role": "admin"})
    step("负责人登录", url.endswith("/admin/statistics"))

    a1, a2, a4 = app_id(1), app_id(2), app_id(4)
    step("查得申请 id", bool(a1 and a2 and a4))

    # 申请1：初审通过 -> 面试 -> 面试通过 -> 录用
    _, url = adm.post(f"/admin/applications/{a1}/approve", {"comment": "符合要求"})
    step("申请1 初审通过", f"/admin/applications/{a1}" in url)
    _, url = adm.post(f"/admin/applications/{a1}/schedule",
                      {"interviewTime": "2026-11-20 09:00", "place": "线上视频面试"})
    step("申请1 安排面试", f"/admin/applications/{a1}" in url)
    _, url = adm.post(f"/admin/applications/{a1}/interview",
                      {"passed": "true", "comment": "技术基础扎实"})
    step("申请1 面试通过", f"/admin/applications/{a1}" in url)
    _, url = adm.post(f"/admin/applications/{a1}/hire",
                      {"hired": "true", "comment": "同意录用"})
    step("申请1 登记录用", f"/admin/applications/{a1}" in url)

    # 申请2：初审不通过
    _, url = adm.post(f"/admin/applications/{a2}/reject",
                      {"reason": "专业方向与岗位要求不符"})
    step("申请2 初审不通过", f"/admin/applications/{a2}" in url)

    # 申请4：初审通过 -> 面试 -> 面试未通过
    _, url = adm.post(f"/admin/applications/{a4}/approve", {"comment": ""})
    step("申请4 初审通过", f"/admin/applications/{a4}" in url)
    _, url = adm.post(f"/admin/applications/{a4}/schedule",
                      {"interviewTime": "2026-11-21 14:30", "place": "公司现场"})
    step("申请4 安排面试", f"/admin/applications/{a4}" in url)
    _, url = adm.post(f"/admin/applications/{a4}/interview",
                      {"passed": "false", "comment": "综合评估未达标"})
    step("申请4 面试未通过", f"/admin/applications/{a4}" in url)

    # ============ 学生端查看进度 ============
    html, _ = stu.get(f"/my/applications/{a1}/progress")
    step("学生查看申请1 进度", "已录用" in html and "时间线" in html or "处理进度" in html)

    # ============ 数据库核对 ============
    print("\n---- 数据库最终状态 ----")
    rows = db("SELECT id, job_id, status, interview_result, hire_status "
              "FROM employment_db.job_application WHERE student_id=1 ORDER BY id")
    print(rows)
    print("审计日志条数:", db("SELECT COUNT(*) FROM employment_db.audit_log"))
    print("站内消息条数:", db("SELECT COUNT(*) FROM employment_db.message"))


if __name__ == "__main__":
    main()