# -*- coding: utf-8 -*-
"""生成《就业管理系统 编码规范》Word 文档。"""
from docx import Document
from docx.shared import Pt, Emu, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SONG = '宋体'
TNR = 'Times New Roman'
MONO = 'Consolas'
BLACK = RGBColor(0, 0, 0)


def set_rfonts(rpr, ascii_f, ea_f, hAnsi_f=None):
    """在 rPr 上设置中西文字体。"""
    hAnsi_f = hAnsi_f or ascii_f
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        rpr.insert(0, rfonts)
    rfonts.set(qn('w:ascii'), ascii_f)
    rfonts.set(qn('w:hAnsi'), hAnsi_f)
    rfonts.set(qn('w:eastAsia'), ea_f)


def style_font(st, name=TNR, ea=SONG, size=None, bold=None, color=None):
    """配置样式字体。"""
    rpr = st.element.get_or_add_rPr()
    set_rfonts(rpr, name, ea)
    f = st.font
    if size is not None:
        f.size = size
    if bold is not None:
        f.bold = bold
    if color is not None:
        f.color.rgb = color


def run_font(run, name=TNR, ea=SONG, size=None, bold=None, color=None):
    rpr = run._element.get_or_add_rPr()
    set_rfonts(rpr, name, ea)
    f = run.font
    if size is not None:
        f.size = size
    if bold is not None:
        f.bold = bold
    if color is not None:
        f.color.rgb = color


def shade(p, fill='F2F2F2'):
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    pPr.append(shd)


def repeat_header(row):
    """设置表格首行为跨页重复表头。"""
    trPr = row._tr.get_or_add_trPr()
    th = OxmlElement('w:tblHeader')
    th.set(qn('w:val'), 'true')
    trPr.append(th)


def set_cell_bg(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)


def no_space(p):
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


# ---------- 文档与样式 ----------
doc = Document()

sec = doc.sections[0]
sec.page_width = Emu(7560310)
sec.page_height = Emu(10692130)
sec.left_margin = Emu(1143000)
sec.right_margin = Emu(1143000)
sec.top_margin = Emu(914400)
sec.bottom_margin = Emu(914400)

normal = doc.styles['Normal']
style_font(normal, TNR, SONG, Pt(12))
normal.paragraph_format.line_spacing = 1.5

h1 = doc.styles['Heading 1']
style_font(h1, TNR, SONG, Pt(15), bold=True, color=BLACK)
h1.paragraph_format.line_spacing = 1.5
h1.paragraph_format.space_before = Pt(8)
h1.paragraph_format.space_after = Pt(8)

h2 = doc.styles['Heading 2']
style_font(h2, TNR, SONG, Pt(14), bold=True, color=BLACK)
h2.paragraph_format.line_spacing = 1.5

h3 = doc.styles['Heading 3']
style_font(h3, TNR, SONG, Pt(12), bold=True, color=BLACK)
h3.paragraph_format.line_spacing = 1.5

title = doc.styles['Title']
style_font(title, TNR, SONG, Pt(18), bold=True, color=BLACK)
title.paragraph_format.line_spacing = 1.5


def add_h1(text):
    p = doc.add_heading(text, level=1)
    for r in p.runs:
        run_font(r, TNR, SONG, Pt(15), bold=True, color=BLACK)
    return p


def add_h2(text):
    p = doc.add_heading(text, level=2)
    for r in p.runs:
        run_font(r, TNR, SONG, Pt(14), bold=True, color=BLACK)
    return p


def add_h3(text):
    p = doc.add_heading(text, level=3)
    for r in p.runs:
        run_font(r, TNR, SONG, Pt(12), bold=True, color=BLACK)
    return p


def add_body(text, align=None, indent=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    run_font(r, TNR, SONG, Pt(12))
    if align is not None:
        p.alignment = align
    if indent is not None:
        p.paragraph_format.left_indent = Pt(indent)
    return p


def add_code(lines):
    for ln in lines:
        p = doc.add_paragraph()
        r = p.add_run(ln)
        run_font(r, MONO, SONG, Pt(10.5))
        p.paragraph_format.left_indent = Pt(18)
        p.paragraph_format.line_spacing = 1.0
        no_space(p)
        shade(p)


def add_caption(text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    run_font(r, TNR, SONG, Pt(12), bold=True)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    return p


def add_table(header, rows, widths_cm=None, font_size=10.5):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0]
    repeat_header(hdr)
    for i, htext in enumerate(header):
        cell = hdr.cells[i]
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(htext)
        run_font(r, TNR, SONG, Pt(font_size), bold=True)
        set_cell_bg(cell, 'D9D9D9')
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cell = cells[i]
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(val)
            run_font(r, TNR, SONG, Pt(font_size))
    if widths_cm:
        t.autofit = False
        for i, w in enumerate(widths_cm):
            for row in t.rows:
                row.cells[i].width = Emu(int(w * 360000))
    return t


# =====================================================================
# 封面
# =====================================================================
for _ in range(2):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 2.0

def cover_title(text, size):
    p = doc.add_paragraph()
    r = p.add_run(text)
    run_font(r, SONG, SONG, Pt(size), bold=True)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 2.0
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(18)
    return p

cover_title('软件工程综合实训', 18)
cover_title('《就业管理系统》', 22)
cover_title('编码规范', 22)

for _ in range(5):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5

cover_info = [
    '组    号：             22',
    '班    级：        软件工程2班',
    '组    长：            李越',
    '小组成员：   杨丰隆  王海宁  张伟旗',
    '指导教师：           张德珍',
    '日    期：      2026年11月6日',
]
for line in cover_info:
    p = doc.add_paragraph()
    r = p.add_run(line)
    run_font(r, TNR, SONG, Pt(15))
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.first_line_indent = Pt(37.5)

for _ in range(4):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5

doc.add_page_break()

# =====================================================================
# 标题
# =====================================================================
p = doc.add_paragraph()
r = p.add_run('编码规范')
run_font(r, TNR, SONG, Pt(18), bold=True)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

# =====================================================================
# 1 目的
# =====================================================================
add_h1('1 目的')
for s in ['a. 用于指导开发组进行开发；',
          'b. 便于成员之间沟通交流；',
          'c. 有助于项目质量和稳定；',
          'd. 为后期维护提供支持。']:
    p = doc.add_paragraph()
    r = p.add_run(s)
    run_font(r, TNR, SONG, Pt(12))
    p.paragraph_format.left_indent = Pt(21)

add_body('本规范适用于《就业管理系统》（以下简称本系统）的全部 Java、SQL、页面模板及配置文件的编写，'
         '是项目组（第 22 组）共同遵守的编码约定。本系统基于 Java 17、Spring Boot 3.5、MyBatis、'
         'MySQL 8.0 与 Thymeleaf 开发，根包名为 com.employment。')

# =====================================================================
# 2 代码规范
# =====================================================================
add_h1('2 代码规范')
add_body('代码规范分为命名与注释两部分。命名遵循"见名知义、统一后缀、分层清晰"的原则，'
         '注释遵循"解释为什么、而非复述是什么"的原则。')

add_h2('2.1 有关命名')

add_h3('2.1.1 包命名')
add_body('统一使用项目根包 com.employment，并按分层划分子包，包名全部小写、不含数字与下划线：')
add_code([
    'com.employment.controller    // 控制器（页面跳转与参数接收）',
    'com.employment.service       // 业务逻辑（含状态机 XxxFlow）',
    'com.employment.mapper        // MyBatis 数据访问接口',
    'com.employment.entity        // 实体类',
    'com.employment.query         // 查询条件对象',
    'com.employment.common        // 通用组件（异常、分页、工具、拦截器）',
    'com.employment.config        // 配置类',
])

add_h3('2.1.2 类命名')
add_body('类名使用大驼峰（UpperCamelCase），见名知义，并按职责统一加后缀：')
add_code([
    'JobController          // 控制器，后缀 Controller',
    'JobService             // 业务逻辑，后缀 Service',
    'JobMapper              // 数据访问接口，后缀 Mapper',
    'ApplicationFlow        // 状态机，后缀 Flow',
    'JobQuery               // 查询条件对象，后缀 Query',
    'OverviewVo             // 视图对象，后缀 Vo',
    'PageResult<T>          // 通用结果对象，后缀 Result',
    'BizException           // 异常，后缀 Exception',
    'LoginInterceptor       // 拦截器，后缀 Interceptor',
    'GlobalExceptionHandler // 全局处理器，后缀 Handler',
])
add_body('工具类使用 final 修饰并私有化构造方法（如 DateTimes），禁止被实例化或继承。')

add_h3('2.1.3 方法命名')
add_body('方法名使用小驼峰（lowerCamelCase），动词开头，见名知义：')
add_code([
    'get(id) / findById(id)      // 查询单个',
    'listAll() / search(query)   // 查询列表 / 条件检索',
    'count(query)                // 统计数量',
    'create(job) / insert(job)   // 新增',
    'update(job)                 // 修改',
    'offline(id) / apply(id)     // 状态变更',
    'hasApplied(id, studentId)   // 布尔判断，is/has/can 开头',
])

add_h3('2.1.4 变量命名')
add_body('局部变量与成员变量使用小驼峰，见名知义，禁止使用无意义的单字母（循环变量 i、j 除外）。'
         '实体属性通过 MyBatis 的 map-underscore-to-camel-case 与数据库字段一一对应：')
add_code([
    'studentNo    ↔  student_no      // 学号',
    'companyId    ↔  company_id      // 单位 ID',
    'publishTime  ↔  publish_time    // 发布时间',
])

add_h3('2.1.5 常量命名')
add_body('常量使用 static final 修饰，全大写加下划线分隔（UPPER_SNAKE_CASE）。'
         '状态字段的中文固定取值统一在状态机类中以常量定义，禁止在业务代码中直接书写字符串：')
add_code([
    'ApplicationFlow.WAIT  = "待审核"',
    'ApplicationFlow.IV_WAIT = "待面试"',
    'ApplicationFlow.HIRED = "已录用"',
    'private static final int MAX_FAILED = 5;',
    'private static final long LOCK_MINUTES = 15;',
])

add_h3('2.1.6 资源文件命名')
add_body('静态资源与页面模板按类型分目录存放，文件名使用小写加连字符：')
add_code([
    'static/css/style.css            // 样式表',
    'templates/job-list.html         // 学生端页面',
    'templates/admin/job-list.html   // 负责人端页面（admin 子目录）',
    'mapper/JobMapper.xml            // Mapper XML，与接口同名',
    'application.yml                 // 全局配置，自定义前缀 app.upload-dir',
])

add_h3('2.1.7 其他命名')
add_body('枚举类使用大驼峰，成员使用全大写加下划线；测试类以 Test 结尾并与被测类同名：')
add_code([
    'ApplicationFlow.Action.APPROVE  // 枚举成员',
    'JobServiceTest                  // 测试类',
])

# 命名汇总表
add_caption('表 2.1 命名规范汇总')
add_table(
    ['对象', '命名规则', '示例'],
    [
        ['包', '全小写，分层点号分隔', 'com.employment.controller'],
        ['类', '大驼峰，按职责加后缀', 'JobController'],
        ['接口', '大驼峰，不加 I 前缀', 'JobMapper'],
        ['方法', '小驼峰，动词开头', 'search(query)'],
        ['变量', '小驼峰，见名知义', 'studentNo'],
        ['常量', '全大写 + 下划线', 'MAX_FAILED'],
        ['枚举', '类大驼峰，成员全大写', 'Action.APPROVE'],
        ['状态机', '后缀 Flow，纯逻辑', 'ApplicationFlow'],
        ['查询对象', '后缀 Query', 'JobQuery'],
        ['视图对象', '后缀 Vo', 'OverviewVo'],
        ['测试类', '后缀 Test', 'JobServiceTest'],
        ['页面/资源', '小写 + 连字符', 'job-list.html'],
    ],
    widths_cm=[2.8, 5.4, 6.0],
)

add_h2('2.2 有关注释')

add_h3('2.2.1 程序文件头注释')
add_body('每个类 / 接口文件顶部使用 Javadoc 说明其职责；SQL 脚本文件头使用注释块说明用途、执行方式与注意事项：')
add_code([
    '/**',
    ' * 岗位控制器：学生端查询/申请，负责人端发布/下架。',
    ' */',
    '@Controller',
    'public class JobController {',
    '',
    '-- =====================================================',
    '-- 就业管理系统 数据库初始化脚本',
    '-- 数据库：employment_db',
    '-- 执行方式：mysql -u root -p < schema.sql',
    '-- =====================================================',
])

add_h3('2.2.2 方法头注释')
add_body('对外提供的公开方法（尤其 Service、Controller）使用 Javadoc 说明功能，需要时写明 @param 与 @return：')
add_code([
    '/** 学生端岗位列表：按关键字（岗位/单位）与单位筛选，分页展示。 */',
    '@GetMapping("/jobs")',
    'public String list(...) { ... }',
])

add_h3('2.2.3 关键点注释')
add_body('对不易理解的业务判断、边界处理与复杂的 SQL 片段加行内注释或 XML 注释；'
         '数据库表与字段使用 COMMENT 说明含义：')
add_code([
    '// 空串统一归一为 null，避免 LIKE 匹配到空关键字',
    'private static String blankToNull(String value) { ... }',
    '',
    '<!-- 学生端只展示招聘中的岗位；关键字同时匹配岗位名称与单位名称 -->',
    '<sql id="studentWhere"> ... </sql>',
    '',
    'status VARCHAR(20) NOT NULL DEFAULT \'待审核\' COMMENT \'状态：待审核/通过/未通过\'',
])

# =====================================================================
# 3 格式规范
# =====================================================================
add_h1('3 格式规范')

add_h2('3.1 缩进')
add_body('统一使用 4 个空格缩进，禁止使用 Tab 字符；类、方法、控制块、匿名块逐层缩进 4 个空格。'
         '建议在 IDE 中将 Tab 键设置为自动插入 4 个空格。')

add_h2('3.2 换行')
add_body('单行代码长度建议不超过 120 个字符；过长的方法签名、SQL 语句、条件表达式在合适位置换行并对齐。'
         '方法之间、逻辑相关的语句组之间空一行，import 语句与类定义之间空一行。')

add_h2('3.3 对齐')
add_body('同一作用域内的变量声明、方法参数、注解尽量对齐；赋值运算符、比较运算符两端各加一个空格。'
         '左大括号与声明同行、右大括号独占一行，保持与 Java 社区惯例一致。')

# =====================================================================
# 4 数据库对象定义规范
# =====================================================================
add_h1('4 数据库对象定义规范')
add_body('数据库统一使用 MySQL 8.0，库名为 employment_db，字符集 utf8mb4，存储引擎 InnoDB。'
         '对象命名全部使用小写加下划线分隔（snake_case），见表名、字段名、索引名的规则如下。')

add_h2('4.1 表名命名规则')
add_body('表名使用小写加下划线分隔的英文单数名词，见名知义，不使用拼音与缩写。本项目全部数据表如下：')
add_caption('表 4.1 数据表命名')
add_table(
    ['表名', '含义', '存储内容'],
    [
        ['student', '学生', '学生账号与基本信息'],
        ['admin', '学校负责人', '负责人登录账号'],
        ['company', '招聘单位', '单位基本信息'],
        ['job', '岗位', '岗位信息'],
        ['job_application', '岗位申请', '申请/审核/面试/录用'],
        ['employment_info', '就业信息', '就业上报与审核'],
        ['audit_log', '审核操作日志', '处理进度/时间线'],
    ],
    widths_cm=[4.0, 4.0, 6.2],
)

add_h2('4.2 字段名命名规则')
add_body('字段名使用小写加下划线分隔，见名知义；主键统一为 id；关联字段使用"表名_id"；'
         '时间字段以 _time 结尾；状态字段取值为中文固定值。规则与示例如表 4.2 所示：')
add_caption('表 4.2 字段命名规则')
add_table(
    ['字段类别', '命名规则', '示例'],
    [
        ['主键', '统一命名为 id，BIGINT 自增', 'id'],
        ['外键关联', '关联表名 + _id', 'company_id、student_id、job_id'],
        ['名称', '直接使用含义单词', 'name、title、company_name'],
        ['账号/编号', '名称 + _no', 'student_no'],
        ['时间', '动作 + _time，或 created_at', 'apply_time、publish_time、review_time'],
        ['状态', 'status 或 名称 + _status/_result', 'status、interview_result、hire_status'],
        ['次数/计数', '名称 + _count', 'failed_count、resubmit_count、headcount'],
    ],
    widths_cm=[3.2, 6.0, 5.0],
)
add_caption('续表 4.2 字段命名规则')
add_table(
    ['字段类别', '命名规则', '示例'],
    [
        ['联系方式', 'phone、email、address', 'phone、email、address'],
        ['薪资待遇', 'salary', 'salary'],
        ['审核意见', '名称 + _comment', 'review_comment、remark、comment'],
        ['审核人', 'reviewer_id、reviewer_name、review_time', 'reviewer_id、reviewer_name'],
        ['证明材料', '名称 + _file/_name', 'proof_file、proof_name'],
        ['操作人', 'operator_id、operator_name、created_at', 'operator_id、created_at'],
        ['备注/描述', 'description、requirement', 'description、requirement'],
    ],
    widths_cm=[3.2, 6.0, 5.0],
)

add_h2('4.3 索引命名规则')
add_body('唯一索引以 uk_ 开头，普通索引以 idx_ 开头，后接字段名（复合索引依次列出各字段），如下表：')
add_caption('表 4.3 索引命名规则')
add_table(
    ['索引类型', '命名规则', '示例'],
    [
        ['唯一索引', 'uk_ + 字段名', 'uk_student_no、uk_job_student、uk_username'],
        ['普通索引', 'idx_ + 字段名', 'idx_company、idx_student、idx_status'],
        ['复合索引', 'idx_ + 各字段名', 'idx_biz（biz_type, biz_id）'],
    ],
    widths_cm=[3.2, 5.0, 6.0],
)

add_h2('4.4 主键、外键命名规则')
add_body('每张表以 id 作为主键，声明为 PRIMARY KEY (id)；关联关系在物理上不建 FOREIGN KEY 约束，'
         '而是通过"表名_id"字段加普通索引、由应用层校验保证一致性，以降低耦合、便于扩展。')
add_body('建表语句统一使用 ENGINE=InnoDB DEFAULT CHARSET=utf8mb4，并为表与字段添加 COMMENT 说明；'
         '所有表结构变更写入独立的增量迁移脚本 sql/migration_vN.sql，脚本必须注明"只能执行一次"并附回滚语句。')

# =====================================================================
# 5 其他约定
# =====================================================================
add_h1('5 其他约定')
add_body('除命名、注释与格式外，本项目还约定如下编码规范：')

add_body('（1）分层清晰：Controller 只做参数接收与页面跳转；业务判断放在 Service；SQL 放在 Mapper。'
         '复杂 SQL 写在 resources/mapper/*.xml 中，简单的单表增删改查使用注解，两者不得重复定义同一方法。')
add_body('（2）异常处理：业务错误统一抛出 BizException（携带可直接展示的中文提示），'
         '由 GlobalExceptionHandler 转换为错误页；不要在 Controller 中自行 try/catch 后返回 500。')
add_body('（3）分页与查询：分页统一使用 PageResult，查询条件使用 query/ 目录下的对象，'
         '不要给 Controller 塞十几个 @RequestParam。')
add_body('（4）时间与文件：时间字段统一使用 LocalDateTime，前端 datetime-local 提交的字符串用 DateTimes.parse() 解析；'
         '文件上传一律走 FileStorageService（UUID 重命名 + 扩展名白名单 + 大小限制）。')
add_body('（5）安全：密码使用 BCrypt 加密存储；连续登录失败 5 次锁定 15 分钟；写操作均有 CSRF 防护；退出登录需 POST。')
add_body('（6）状态机：岗位申请与就业上报的状态流转统一由 ApplicationFlow / EmploymentFlow 校验，'
         '禁止在 Controller 中自行编写 if 判断状态；状态字段取值使用中文固定值，不得自造新值。')
add_body('（7）提交规范：一次提交只做一件事，提交信息采用 type(scope): 中文描述 的格式，type 取值见下表：')

add_caption('表 5.1 提交信息 type 说明')
add_table(
    ['type', '用途', '示例'],
    [
        ['feat', '新功能', 'feat(review): 申请审核增加面试时间登记'],
        ['fix', '修 bug', 'fix(stats): 就业率分母为 0 时返回 0'],
        ['docs', '文档', 'docs: 补充数据库迁移执行顺序'],
        ['refactor', '重构（不改行为）', 'refactor: 抽取通用分页工具'],
        ['test', '测试', 'test: 补充状态机单元测试'],
        ['chore', '构建/配置', 'chore: 升级 Spring Boot 版本'],
    ],
    widths_cm=[2.6, 4.4, 7.2],
)

out = r'C:\Users\LEGION\Desktop\就业管理系统\22-李越-就业管理系统-编码规范.docx'
doc.save(out)
print('saved:', out)
