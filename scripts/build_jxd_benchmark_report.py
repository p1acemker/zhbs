from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = Path(r"F:\zhbs\output\金现代AI招采智能体对标报告.docx")

BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
INK = RGBColor(32, 32, 32)
MUTED = RGBColor(90, 90, 90)
LIGHT = "F2F4F7"
BLUE_LIGHT = "E8EEF5"
CALLOUT = "F4F6F9"


def set_east_asia_font(run, name="Microsoft YaHei"):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:ascii"), name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), name)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_width(cell, width_dxa):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(width_dxa))
    tc_w.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths):
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), "9360")
    tbl_w.set(qn("w:type"), "dxa")
    tbl_layout = OxmlElement("w:tblLayout")
    tbl_layout.set(qn("w:type"), "fixed")
    tbl_pr.append(tbl_layout)
    tbl_ind = OxmlElement("w:tblInd")
    tbl_ind.set(qn("w:w"), "120")
    tbl_ind.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_ind)

    grid = table._tbl.tblGrid
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        table._tbl.insert(0, grid)
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)

    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            set_cell_width(cell, widths[idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_after = Pt(2)
                for run in paragraph.runs:
                    set_east_asia_font(run)
                    run.font.size = Pt(9.5)


def set_cell_margins(table, top=80, start=120, bottom=80, end=120):
    tbl_pr = table._tbl.tblPr
    margins = tbl_pr.find(qn("w:tblCellMar"))
    if margins is None:
        margins = OxmlElement("w:tblCellMar")
        tbl_pr.append(margins)
    for side, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = margins.find(qn(f"w:{side}"))
        if node is None:
            node = OxmlElement(f"w:{side}")
            margins.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = tr_pr.find(qn("w:tblHeader"))
    if tbl_header is None:
        tbl_header = OxmlElement("w:tblHeader")
        tr_pr.append(tbl_header)
    tbl_header.set(qn("w:val"), "true")


def keep_row_together(row):
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = tr_pr.find(qn("w:cantSplit"))
    if cant_split is None:
        cant_split = OxmlElement("w:cantSplit")
        tr_pr.append(cant_split)
    cant_split.set(qn("w:val"), "true")


def add_para(doc, text="", style=None, bold=False, color=None, size=None, after=6, before=0, align=None):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.10
    if align is not None:
        p.alignment = align
    if text:
        r = p.add_run(text)
        set_east_asia_font(r)
        r.bold = bold
        if color:
            r.font.color.rgb = color
        if size:
            r.font.size = Pt(size)
    return p


def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.space_before = Pt(16 if level == 1 else 12)
    p.paragraph_format.space_after = Pt(8 if level == 1 else 6)
    for run in p.runs:
        set_east_asia_font(run)
        run.font.color.rgb = BLUE if level <= 2 else DARK_BLUE
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(item)
        set_east_asia_font(r)
        r.font.size = Pt(10.5)
        r.font.color.rgb = INK


def add_numbered(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(item)
        set_east_asia_font(r)
        r.font.size = Pt(10.5)
        r.font.color.rgb = INK


def add_callout(doc, title, body):
    table = doc.add_table(rows=1, cols=1)
    set_table_geometry(table, [9360])
    set_cell_margins(table, top=120, bottom=120, start=160, end=160)
    cell = table.cell(0, 0)
    set_cell_shading(cell, CALLOUT)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(title)
    set_east_asia_font(r)
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = DARK_BLUE
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    r2 = p2.add_run(body)
    set_east_asia_font(r2)
    r2.font.size = Pt(10.5)
    r2.font.color.rgb = INK
    add_para(doc, "", after=4)


def add_table(doc, headers, rows, widths, header_fill=LIGHT):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    set_table_geometry(table, widths)
    set_cell_margins(table)
    repeat_header(table.rows[0])
    keep_row_together(table.rows[0])
    hdr = table.rows[0].cells
    for idx, header in enumerate(headers):
        set_cell_shading(hdr[idx], header_fill)
        p = hdr[idx].paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(header)
        set_east_asia_font(r)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = DARK_BLUE
    for row in rows:
        row_obj = table.add_row()
        keep_row_together(row_obj)
        cells = row_obj.cells
        for idx, value in enumerate(row):
            p = cells[idx].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(value)
            set_east_asia_font(r)
            r.font.size = Pt(9.2)
            r.font.color.rgb = INK
    return table


def setup_doc():
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Microsoft YaHei"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = INK
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.10

    for name in ("Title", "Subtitle", "Heading 1", "Heading 2", "Heading 3", "List Bullet", "List Number"):
        style = styles[name]
        style.font.name = "Microsoft YaHei"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")

    styles["Title"].font.size = Pt(23)
    styles["Title"].font.color.rgb = RGBColor(0, 0, 0)
    styles["Heading 1"].font.size = Pt(16)
    styles["Heading 1"].font.color.rgb = BLUE
    styles["Heading 2"].font.size = Pt(13)
    styles["Heading 2"].font.color.rgb = BLUE
    styles["Heading 3"].font.size = Pt(12)
    styles["Heading 3"].font.color.rgb = DARK_BLUE
    return doc


def add_footer(section):
    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = header.add_run("金现代 AI 招采智能体对标报告")
    set_east_asia_font(r)
    r.font.size = Pt(9)
    r.font.color.rgb = MUTED
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = footer.add_run("内部参考 | 资料截至 2026-05-27")
    set_east_asia_font(r)
    r.font.size = Pt(9)
    r.font.color.rgb = MUTED


def build():
    doc = setup_doc()
    add_footer(doc.sections[0])

    add_para(doc, "产品对标报告", bold=True, color=MUTED, size=11, after=4)
    title = doc.add_paragraph(style="Title")
    title.paragraph_format.space_after = Pt(4)
    r = title.add_run("金现代 AI 招采智能体对标报告")
    set_east_asia_font(r)
    r.bold = True
    r.font.size = Pt(23)
    r.font.color.rgb = RGBColor(0, 0, 0)
    add_para(
        doc,
        "对标对象：金现代 AI 招采智能体 / 金现代智能文档处理平台（IDP） vs. 智慧标书智能服务",
        size=13,
        color=MUTED,
        after=12,
    )
    metadata = [
        ("编制日期", "2026-05-27"),
        ("资料来源", "用户提供 PDF、金现代官网公开资料、智慧标书工作区文档"),
        ("报告用途", "产品定位、能力差距、路线图与销售切入点参考"),
        ("结论级别", "内部产品规划参考，公开信息部分需在商务使用前复核"),
    ]
    add_table(doc, ["项目", "内容"], metadata, [1600, 7760], header_fill=BLUE_LIGHT)

    add_heading(doc, "一、结论摘要", 1)
    add_callout(
        doc,
        "核心判断",
        "金现代的 AI 招采智能体已经从单点文档解析上升为招标、投标、合同、履约的一体化场景方案；智慧标书当前优势在于招标/投标文件的结构化解析、评分标准抽取、可私有化 API/MCP 接入，但在生成、审查规则库、合同履约闭环和案例包装上仍需补齐。",
    )
    add_bullets(
        doc,
        [
            "金现代更像“招采流程智能化平台”：以 IDP、知识库、规则库和多智能体为底座，覆盖 7 个垂域场景，并强调与 ERP、采购、合同、财务等系统的轻量集成。",
            "智慧标书更像“标书解析与审核引擎”：当前已具备 PDF/DOCX 上传、异步任务、基础信息与评分标准提取、VL 模式、JSON/XLSX/DOCX 输出和 MCP/API 接入。",
            "短期不宜直接对标“全流程招采闭环”，应先打穿投标方高频刚需：评分标准深解析、资质/业绩匹配、响应矩阵生成、废标风险自检和证据可追溯。",
            "中期路线应从“解析工具”升级为“投标项目决策与标书质量控制智能体”，再向招标文件审查、合同条款抽取与履约节点管理延展。",
        ]
    )

    add_heading(doc, "二、对标对象画像", 1)
    add_heading(doc, "2.1 金现代 AI 招采智能体", 2)
    add_para(
        doc,
        "根据用户提供的《AI招采智能体》PDF及金现代官网公开信息，金现代将 AI 招采智能体定位为基于大语言模型、文档处理引擎和企业知识库构建的多智能体协同系统，覆盖招标、投标、合同、履约全过程。",
    )
    add_table(
        doc,
        ["场景", "能力描述", "对客户价值"],
        [
            ("招标文件生成", "对接 ERP 或采购计划，抽取采购核心数据，按招标类型匹配模板并生成初稿。", "减少手工拼凑、降低遗漏和格式风险。"),
            ("招标文件审查", "依据政策规范、行业标准和企业规则库核查条款合规性、数据准确性与表述严谨性。", "降低招标无效、投诉纠纷和法律风险。"),
            ("投标辅助编写", "解析招标文件核心要求，生成投标章节模板，辅助填充资质、业绩和技术响应。", "提升编写效率和响应完整度。"),
            ("投标文件审查", "招标端核验资质有效性、响应完整性、围串标痕迹；投标端自查响应要点。", "加速初筛并降低废标风险。"),
            ("合同起草", "从招投标文件抽取标的、价格、工期、质保等条款，一键生成合同初稿。", "减少抄录错误，提高合同起草质量。"),
            ("合同审核", "结合企业制度与法规核查权责、金额、条款风险和数据一致性。", "降低合同法律风险。"),
            ("履约跟踪", "同步项目交付、工期、付款、质量等数据，异常预警并留痕。", "实现履约可视、可控、可追溯。"),
        ],
        [1500, 5000, 2860],
        header_fill=BLUE_LIGHT,
    )

    add_heading(doc, "2.2 智慧标书智能服务", 2)
    add_para(
        doc,
        "从当前工作区 README、接口文档和技术路线看，智慧标书的核心定位是招标/投标文件智能解析与审核服务，目标是解决招标 PDF/DOCX 非结构化内容到策略表、评分细则、资质条款等结构化业务数据之间的转换问题。",
    )
    add_bullets(
        doc,
        [
            "已实现：PDF/DOCX 文件上传、异步解析任务、基础项目信息提取、评分标准提取、分值校验、VL 视觉模式、输出 JSON/XLSX/DOCX、任务文件下载。",
            "已有接口形态：HTTP API 与 MCP 服务，适合接入内部系统、Agent 工具链或自动化工作流。",
            "技术思路：文档分块、Map-Reduce 信息搜寻与冲突裁决、评分表格层级识别、资质要求与证书目录语义匹配。",
            "待实现/待产品化：标书审核接口、规则库配置、投标文件响应矩阵、资质/业绩库管理、审查报告与批注式交付。",
        ]
    )

    add_heading(doc, "三、能力矩阵对标", 1)
    add_table(
        doc,
        ["维度", "金现代能力", "智慧标书现状", "差距判断"],
        [
            ("产品覆盖", "招标、投标、合同、履约全流程 7 大场景。", "聚焦标书解析、评分标准提取与审核服务。", "金现代覆盖面领先；智慧标书需先做深投标侧。"),
            ("文档解析", "IDP 支持 PDF、Word、Excel、图片等多格式解析，含 OCR、表格、图片、查重对比。", "支持 PDF/DOCX，具备文本与 VL 模式，侧重评分标准和表格结构。", "多格式和查重能力需补齐；评分表深解析可做差异化。"),
            ("审查规则库", "强调多场景审查规则库，可配置规则并输出修改建议。", "已有审核接口规划和规范导入思路，规则库尚未成型。", "规则库是短期关键短板。"),
            ("投标辅助", "可生成章节模板并填充资质、业绩、技术响应。", "具备招标要求提取和资质匹配数据结构，尚未形成成稿流程。", "需建设“响应矩阵+素材库+生成器”。"),
            ("招标端", "招标文件生成、审查、评标初筛。", "当前主要解析招标文件，不负责招标文件生成。", "暂不建议优先硬追全招标端。"),
            ("合同端", "合同起草、审核、履约跟踪。", "当前无合同生命周期模块。", "中长期延展项。"),
            ("集成形态", "强调对接 ERP、采购、合同、财务等系统，轻量集成。", "已有 API/MCP，具备系统接入基础。", "工程接入有基础，业务对象模型仍需沉淀。"),
            ("可追溯性", "强调全流程数据留痕和风险定位。", "结构化输出含来源页码、候选值、置信度的设计方向。", "可把证据链做成我方亮点。"),
            ("客户案例", "披露中博通信、日照钢铁等招投标/采购审查案例。", "当前更多是项目原型和接口能力，案例包装不足。", "需尽快沉淀样板数据和效果指标。"),
        ],
        [1250, 3000, 3000, 2110],
        header_fill=BLUE_LIGHT,
    )

    add_heading(doc, "四、关键差距与成因", 1)
    add_numbered(
        doc,
        [
            "场景闭环差距：金现代围绕招采业务链条组织产品叙事，从文件生成、审查、评标、合同到履约形成闭环；智慧标书目前仍以解析服务为中心，缺少面向角色的工作台和业务闭环。",
            "规则库差距：招采审查的商业价值不只在“读懂文档”，还在“按政策、制度、模板和历史经验判定风险”。智慧标书需要把国内标书编制规范、企业审查清单、废标条款和评分异常规则产品化。",
            "素材库与生成差距：投标辅助编写需要企业资质、证书、业绩、技术方案、人员履历等素材库支撑。当前数据结构已有资质匹配雏形，但还缺少素材资产管理与章节生成链路。",
            "多文档比对差距：金现代在围串标、合同/中标通知书/技术协议一致性方面突出“多文档核对”。智慧标书当前更偏单文档提取，需要补齐跨文件一致性校验和相似度检测。",
            "商业化证据差距：金现代已有公开案例和价值描述。智慧标书需要以真实标书样本沉淀解析准确率、审核命中率、人工节省时间、废标风险拦截等指标。",
        ]
    )

    add_heading(doc, "五、我方可形成优势的切入点", 1)
    add_table(
        doc,
        ["切入点", "为什么值得做", "建议交付物"],
        [
            ("评分标准深解析", "投标决策高度依赖商务/技术/报价分值结构，且评分表格复杂、痛点具体。", "评分结构 JSON、Excel 策略表、分值校验报告、来源页码证据链。"),
            ("响应矩阵智能体", "把招标要求逐条映射到投标文件章节和素材，能直接降低漏响应和废标风险。", "招标要求清单、响应状态、缺口说明、责任人/截止时间建议。"),
            ("资质/业绩匹配", "企业证照和历史业绩是投标高频复用资产，适合形成私有知识库壁垒。", "资质匹配报告、缺证提醒、可复用素材推荐。"),
            ("投标文件自检", "比全流程招采更容易落地，客户愿意为“减少废标”付费。", "格式审查、关键条款响应审查、错别字/敏感词、页码目录一致性检查。"),
            ("证据可追溯审查报告", "LLM 审查结果若没有来源定位，客户很难信任。", "带页码、原文片段、问题等级、修改建议的 DOCX/PDF 审查报告。"),
        ],
        [1900, 3600, 3860],
        header_fill=BLUE_LIGHT,
    )

    add_heading(doc, "六、产品路线图建议", 1)
    add_table(
        doc,
        ["阶段", "目标", "关键功能", "验收指标"],
        [
            ("0-4 周", "把“解析服务”变成可演示的审核闭环。", "实现 /audit 接口；输出问题清单与审查报告；建立 30-50 条标书格式/响应规则；补齐来源页码和原文证据。", "5 份样本可稳定跑通；核心字段抽取准确率可量化；审查报告可直接给业务人员复核。"),
            ("1-3 个月", "形成投标方差异化产品：策略填表+响应矩阵+自检。", "评分策略分析、资质/业绩匹配、章节响应矩阵、缺口任务清单、素材库管理、DOCX 批注式审查。", "策略表填报时间下降 50%+；漏响应问题可被稳定识别；形成 1 个可销售 Demo。"),
            ("3-6 个月", "向招标端和合同端扩展，追赶金现代全链路叙事。", "招标文件审查智能体、招标模板生成、合同关键条款抽取、合同/中标通知书一致性核验、履约节点抽取。", "覆盖招标/投标/合同三类场景；可与企业采购或合同系统对接试点。"),
            ("6 个月以上", "沉淀行业规则库和案例指标，走向平台化。", "规则配置中心、知识库运营后台、审查模型评测集、多租户权限、项目看板。", "形成行业包、规则包和标杆案例，支持规模化交付。"),
        ],
        [1200, 2100, 3760, 2300],
        header_fill=BLUE_LIGHT,
    )

    add_heading(doc, "七、销售与产品表达建议", 1)
    add_callout(
        doc,
        "推荐定位语",
        "智慧标书不是泛泛的文档 AI，而是面向投标业务的“评分策略提取、响应完整性审核、资质业绩匹配与废标风险控制”智能体。",
    )
    add_bullets(
        doc,
        [
            "避免直接说“全面替代金现代全流程招采平台”，而是强调投标侧更深、更细、更可追溯。",
            "销售 Demo 不要只展示 JSON，应展示“招标文件上传 -> 评分策略表 -> 响应矩阵 -> 风险报告 -> 可下载审查文档”的完整链路。",
            "价值指标建议统一成四类：编制时间节省、审核问题命中率、废标风险拦截数、人工复核效率提升。",
            "行业包优先选择标书密集、合规要求强、评分表复杂的客户，如工程建设、设备采购、政府采购、能源/制造采购。",
        ]
    )

    add_heading(doc, "八、近期行动清单", 1)
    add_table(
        doc,
        ["优先级", "行动项", "负责人视角", "产出"],
        [
            ("P0", "实现标书审核接口并联通任务状态、结果下载。", "后端/算法", "可演示 API 与审查结果 JSON。"),
            ("P0", "建立首批审查规则：目录页码、资格响应、评分项响应、保证金/截止时间/签章等。", "业务专家/产品", "规则清单与规则命中样例。"),
            ("P0", "把输出从结构化 JSON 升级为业务报告。", "产品/前后端", "DOCX/PDF 审查报告模板。"),
            ("P1", "建设企业素材库：证书、资质、业绩、人员、技术方案片段。", "产品/数据", "素材管理表结构与检索接口。"),
            ("P1", "做 10 个真实样本评测集，建立准确率与耗时基线。", "算法/测试", "评测报告和演示数据包。"),
            ("P2", "探索合同关键条款抽取与中标通知书一致性核验。", "产品/算法", "合同核验 PoC。"),
        ],
        [950, 4200, 1800, 2410],
        header_fill=BLUE_LIGHT,
    )

    add_heading(doc, "资料来源", 1)
    add_bullets(
        doc,
        [
            "用户提供资料：《AI招采智能体》，金现代信息产业股份有限公司，PDF 文件，2026-05。",
            "金现代官网：《金现代AI招采智能体：7大垂域场景，让招采更省力更合规》，2026-05-11。",
            "金现代智能文档处理平台（IDP）官网产品页，访问日期：2026-05-27。",
            "当前工作区资料：README.md、技术路线.md、data_sturcture.md、docs/标书解析与审核接口文档.md、docs/mcp部署说明.md。",
        ]
    )

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
