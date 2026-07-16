#!/usr/bin/env python3
"""Generate M/M/1 Queueing Theory review Word document for final exam.

Uses pure Python (zipfile + xml.etree) — no external dependencies needed.
Output: 计算机系统工程-MM1排队论详解与习题.docx
"""

import zipfile
import os
from xml.etree.ElementTree import Element, SubElement, tostring, register_namespace

# ── OOXML namespaces ──────────────────────────────────────────
NSMAP = {
    'w':   'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r':   'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'mc':  'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
    'w16': 'http://schemas.microsoft.com/office/word/2018/wordml',
}
for prefix, uri in NSMAP.items():
    register_namespace(prefix, uri)

W = NSMAP['w']
R = NSMAP['r']

# ── Helper functions ──────────────────────────────────────────
def w_tag(tag):
    return f'{{{W}}}{tag}'

def r_tag(tag):
    return f'{{{R}}}{tag}'

def el(name, attrib=None, text=None):
    """Create an Element with optional attributes and text."""
    e = Element(name, attrib or {})
    if text is not None:
        e.text = text
    return e

def w_el(tag, attrib=None):
    """Create a wordprocessingml element."""
    return Element(w_tag(tag), attrib or {})

def add_run(paragraph, text, bold=False, size=None, font=None, color=None):
    """Add a run to a paragraph."""
    r = SubElement(paragraph, w_tag('r'))
    rPr = SubElement(r, w_tag('rPr'))
    if bold:
        SubElement(rPr, w_tag('b'))
    if size:
        sz = SubElement(rPr, w_tag('sz'))
        sz.set(w_tag('val'), str(size))
        szCs = SubElement(rPr, w_tag('szCs'))
        szCs.set(w_tag('val'), str(size))
    if font:
        rFonts = SubElement(rPr, w_tag('rFonts'))
        rFonts.set(w_tag('ascii'), font)
        rFonts.set(w_tag('hAnsi'), font)
        rFonts.set(w_tag('eastAsia'), font)
        rFonts.set(w_tag('cs'), font)
    if color:
        c = SubElement(rPr, w_tag('color'))
        c.set(w_tag('val'), color)
    t = SubElement(r, w_tag('t'))
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t.text = text
    return r

def add_paragraph(body, text='', bold=False, size=22, alignment=None, spacing_after=120, font='等线'):
    """Add a paragraph."""
    p = SubElement(body, w_tag('p'))
    pPr = SubElement(p, w_tag('pPr'))
    if alignment is not None:
        jc = SubElement(pPr, w_tag('jc'))
        jc.set(w_tag('val'), alignment)
    if spacing_after:
        sp = SubElement(pPr, w_tag('spacing'))
        sp.set(w_tag('after'), str(spacing_after))
        sp.set(w_tag('line'), '360')
        sp.set(w_tag('lineRule'), 'auto')
    if text:
        add_run(p, text, bold=bold, size=size, font=font)
    return p

def add_heading(body, text, level=1, size=None):
    """Add a heading paragraph."""
    sizes = {0: 36, 1: 32, 2: 28, 3: 26}
    sz = size or sizes.get(level, 24)
    p = add_paragraph(body, text, bold=True, size=sz, spacing_after=80, alignment=None)
    pPr = p.find(w_tag('pPr'))
    pStyle = SubElement(pPr, w_tag('pStyle'))
    pStyle.set(w_tag('val'), f'{level}')
    # Add heading style
    outlineLvl = SubElement(pPr, w_tag('outlineLvl'))
    outlineLvl.set(w_tag('val'), str(level - 1))
    return p

def add_bullet(body, text, level=0, size=22):
    """Add a bullet point paragraph."""
    p = SubElement(body, w_tag('p'))
    pPr = SubElement(p, w_tag('pPr'))
    pStyle = SubElement(pPr, w_tag('pStyle'))
    pStyle.set(w_tag('val'), 'ListParagraph')
    numPr = SubElement(pPr, w_tag('numPr'))
    ilvl = SubElement(numPr, w_tag('ilvl'))
    ilvl.set(w_tag('val'), str(level))
    numId = SubElement(numPr, w_tag('numId'))
    numId.set(w_tag('val'), '1')
    sp = SubElement(pPr, w_tag('spacing'))
    sp.set(w_tag('after'), '60')
    sp.set(w_tag('line'), '340')
    sp.set(w_tag('lineRule'), 'auto')
    # Parse text for bold markers
    if '**' in text:
        parts = text.split('**')
        for i, part in enumerate(parts):
            if part:
                add_run(p, part, bold=(i % 2 == 1), size=size, font='等线')
    else:
        add_run(p, text, size=size, font='等线')
    return p

def add_formula_paragraph(body, formula_text, size=22):
    """Add a centered formula paragraph."""
    p = add_paragraph(body, '', size=size, spacing_after=80, alignment='center')
    # Remove default empty run
    for r in p.findall(w_tag('r')):
        p.remove(r)
    add_run(p, formula_text, size=size, font='Times New Roman')
    return p

def add_table(body, headers, rows, col_widths=None):
    """Add a simple table."""
    tbl = SubElement(body, w_tag('tbl'))
    tblPr = SubElement(tbl, w_tag('tblPr'))
    tblStyle = SubElement(tblPr, w_tag('tblStyle'))
    tblStyle.set(w_tag('val'), 'TableGrid')
    tblW = SubElement(tblPr, w_tag('tblW'))
    tblW.set(w_tag('w'), '5000')
    tblW.set(w_tag('type'), 'pct')
    # Borders
    tblBorders = SubElement(tblPr, w_tag('tblBorders'))
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = SubElement(tblBorders, w_tag(border_name))
        border.set(w_tag('val'), 'single')
        border.set(w_tag('sz'), '4')
        border.set(w_tag('space'), '0')
        border.set(w_tag('color'), '000000')

    # Header row
    tr = SubElement(tbl, w_tag('tr'))
    for h in headers:
        tc = SubElement(tr, w_tag('tc'))
        tcPr = SubElement(tc, w_tag('tcPr'))
        # Header background
        shd = SubElement(tcPr, w_tag('shd'))
        shd.set(w_tag('val'), 'clear')
        shd.set(w_tag('color'), 'auto')
        shd.set(w_tag('fill'), '2F5496')
        p = SubElement(tc, w_tag('p'))
        pPr = SubElement(p, w_tag('pPr'))
        jc = SubElement(pPr, w_tag('jc'))
        jc.set(w_tag('val'), 'center')
        add_run(p, h, bold=True, size=20, font='等线', color='FFFFFF')

    # Data rows
    for i, row in enumerate(rows):
        tr = SubElement(tbl, w_tag('tr'))
        for cell_text in row:
            tc = SubElement(tr, w_tag('tc'))
            tcPr = SubElement(tc, w_tag('tcPr'))
            if i % 2 == 1:
                shd = SubElement(tcPr, w_tag('shd'))
                shd.set(w_tag('val'), 'clear')
                shd.set(w_tag('color'), 'auto')
                shd.set(w_tag('fill'), 'D6E4F0')
            p = SubElement(tc, w_tag('p'))
            pPr = SubElement(p, w_tag('pPr'))
            jc = SubElement(pPr, w_tag('jc'))
            jc.set(w_tag('val'), 'center')
            add_run(p, str(cell_text), size=20, font='等线')

    # Space after table
    add_paragraph(body, '', size=12, spacing_after=60)
    return tbl


# ── XML template for a minimal docx ───────────────────────────
def make_content_types_xml():
    """[Content_Types].xml"""
    root = Element('{http://schemas.openxmlformats.org/package/2006/content-types}Types')
    root.set('xmlns', 'http://schemas.openxmlformats.org/package/2006/content-types')
    # Defaults
    for ext, ct in [('rels', 'application/vnd.openxmlformats-package.relationships+xml'),
                    ('xml', 'application/xml')]:
        d = SubElement(root, 'Default')
        d.set('Extension', ext)
        d.set('ContentType', ct)
    # Override for document.xml
    ov = SubElement(root, 'Override')
    ov.set('PartName', '/word/document.xml')
    ov.set('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
    # Override for styles.xml
    ov2 = SubElement(root, 'Override')
    ov2.set('PartName', '/word/styles.xml')
    ov2.set('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml')
    return tostring(root, encoding='utf-8', xml_declaration=True)

def make_rels_xml():
    """_rels/.rels"""
    root = Element('{http://schemas.openxmlformats.org/package/2006/relationships}Relationships')
    root.set('xmlns', 'http://schemas.openxmlformats.org/package/2006/relationships')
    rel = SubElement(root, 'Relationship')
    rel.set('Id', 'rId1')
    rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument')
    rel.set('Target', 'word/document.xml')
    return tostring(root, encoding='utf-8', xml_declaration=True)

def make_doc_rels_xml():
    """word/_rels/document.xml.rels"""
    root = Element('{http://schemas.openxmlformats.org/package/2006/relationships}Relationships')
    root.set('xmlns', 'http://schemas.openxmlformats.org/package/2006/relationships')
    rel = SubElement(root, 'Relationship')
    rel.set('Id', 'rId1')
    rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles')
    rel.set('Target', 'styles.xml')
    return tostring(root, encoding='utf-8', xml_declaration=True)

def make_styles_xml():
    """word/styles.xml with minimal styles for headings."""
    root = Element(w_tag('styles'))

    # Default paragraph style
    docDefaults = SubElement(root, w_tag('docDefaults'))
    rPrDefault = SubElement(docDefaults, w_tag('rPrDefault'))
    rPr = SubElement(rPrDefault, w_tag('rPr'))
    sz = SubElement(rPr, w_tag('sz'))
    sz.set(w_tag('val'), '22')
    szCs = SubElement(rPr, w_tag('szCs'))
    szCs.set(w_tag('val'), '22')
    rFonts = SubElement(rPr, w_tag('rFonts'))
    rFonts.set(w_tag('ascii'), '等线')
    rFonts.set(w_tag('hAnsi'), '等线')
    rFonts.set(w_tag('eastAsia'), '等线')
    rFonts.set(w_tag('cs'), '等线')
    pPrDefault = SubElement(docDefaults, w_tag('pPrDefault'))
    pPr = SubElement(pPrDefault, w_tag('pPr'))
    sp = SubElement(pPr, w_tag('spacing'))
    sp.set(w_tag('after'), '120')
    sp.set(w_tag('line'), '360')
    sp.set(w_tag('lineRule'), 'auto')

    # Style: List Paragraph
    lp = SubElement(root, w_tag('style'))
    lp.set(w_tag('type'), 'paragraph')
    lp.set(w_tag('styleId'), 'ListParagraph')
    lpName = SubElement(lp, w_tag('name'))
    lpName.set(w_tag('val'), 'List Paragraph')
    lpPPr = SubElement(lp, w_tag('pPr'))
    lpInd = SubElement(lpPPr, w_tag('ind'))
    lpInd.set(w_tag('left'), '720')

    # Style: TableGrid
    tg = SubElement(root, w_tag('style'))
    tg.set(w_tag('type'), 'table')
    tg.set(w_tag('styleId'), 'TableGrid')
    tgName = SubElement(tg, w_tag('name'))
    tgName.set(w_tag('val'), 'Table Grid')

    return tostring(root, encoding='utf-8', xml_declaration=True)


def make_document_xml():
    """Build the full document body XML."""
    root = Element(w_tag('document'))

    body = SubElement(root, w_tag('body'))

    # ═══════════════════════════════════════════════════════════
    # TITLE
    # ═══════════════════════════════════════════════════════════
    add_paragraph(body, '', size=12, spacing_after=60)
    add_paragraph(body, '计算机系统工程 — 期末复习专题', bold=True, size=36,
                  alignment='center', spacing_after=60)
    add_paragraph(body, 'M/M/1 排队论模型详解与考试题型分析', bold=True, size=30,
                  alignment='center', spacing_after=120)
    add_paragraph(body, '基于第13章（网络系统总体）及第14-15章（性能）课件内容整理', size=20,
                  alignment='center', spacing_after=60)
    add_paragraph(body, '2026年7月', size=20, alignment='center', spacing_after=200)

    # Divider
    add_paragraph(body, '━' * 50, size=16, alignment='center', spacing_after=200)

    # ═══════════════════════════════════════════════════════════
    # SECTION 1: M/M/1 基础概念
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '一、排队论与M/M/1模型产生的背景', level=1, size=32)

    add_paragraph(body, '1.1 为什么需要排队论？', bold=True, size=26, spacing_after=60)
    add_paragraph(body, '在计算机系统中，资源（CPU、内存、网络带宽、磁盘I/O等）是有限的，而请求是随机的、不可预测的。当多个请求同时到达、请求速率超过服务速率时，就必须"排队"。排队论（Queueing Theory）正是研究这种"请求—服务"系统中排队现象的数学工具。')
    add_paragraph(body, '在课程第13章（作为总体的网络系统）中，排队论被用来分析网络拥塞问题：当数据包到达路由器的速率超过路由器转发速率时，数据包在缓冲区中排队。在第14-15章（性能）中，排队论进一步被用来分析通用计算机系统的性能瓶颈。')

    add_paragraph(body, '1.2 M/M/1 模型的基本假设', bold=True, size=26, spacing_after=60)
    add_paragraph(body, 'M/M/1 是排队论中最基础、最重要的模型。其名称含义如下：')

    # Table: M/M/1 name meaning
    add_table(body,
              ['符号', '含义', '数学描述'],
              [
                  ['第一个 M', '到达过程 (Arrival Process)', 'Poisson过程（Markovian），到达间隔服从指数分布'],
                  ['第二个 M', '服务时间 (Service Time)', '指数分布（Markovian/无记忆性）'],
                  ['1', '服务器数量', '单服务器（1个服务台）'],
              ])

    add_paragraph(body, 'M/M/1 模型的基本假设包括：', bold=True, size=22, spacing_after=40)
    add_bullet(body, '请求到达过程为 Poisson 过程，参数为 λ（平均到达率，单位时间到达的请求数）')
    add_bullet(body, '到达间隔时间服从参数为 λ 的指数分布，概率密度函数 f(t) = λ·e^(-λt)')
    add_bullet(body, '服务时间服从参数为 μ 的指数分布（平均服务率，单位时间可服务的请求数）')
    add_bullet(body, '单个服务器（Single Server），服务策略为 FCFS（先来先服务）')
    add_bullet(body, '队列容量无限大（Infinite Buffer），即请求不会因队列满而被丢弃')
    add_bullet(body, '请求源无限大（Infinite Population），到达率 λ 不随已在系统中的请求数变化')
    add_bullet(body, '到达过程与服务过程相互独立')

    add_paragraph(body, '1.3 核心参数定义', bold=True, size=26, spacing_after=60)
    add_table(body,
              ['参数', '符号', '定义', '单位'],
              [
                  ['到达率', 'λ (lambda)', '单位时间内新到达的请求平均数', '个/秒, 个/分钟'],
                  ['服务率', 'μ (mu)', '单位时间内服务器能完成的请求平均数', '个/秒, 个/分钟'],
                  ['利用率', 'ρ = λ/μ', '服务器处于"忙"状态的时间比例', '无量纲，0~1之间'],
                  ['平均队列长度', 'L̄ (或 L)', '系统中平均的请求数（含正在服务的）', '个'],
                  ['平均排队长度', 'L̄q', '队列中平均等待的请求数（不含正在服务的）', '个'],
                  ['平均逗留时间', 'W (或 T)', '一个请求在系统中的平均总时间', '秒, 分钟'],
                  ['平均等待时间', 'Wq', '一个请求在队列中的平均等待时间', '秒, 分钟'],
              ])

    # ═══════════════════════════════════════════════════════════
    # SECTION 2: 核心公式与数学推导
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '二、M/M/1 核心公式与数学推导', level=1, size=32)

    add_paragraph(body, '2.1 利用率公式', bold=True, size=26, spacing_after=60)
    add_formula_paragraph(body, 'ρ = λ / μ')
    add_paragraph(body, '利用率（Utilization）是最核心的参数。它表示服务器的繁忙程度：', size=22)
    add_bullet(body, 'ρ = 0：服务器完全空闲')
    add_bullet(body, 'ρ = 0.5：服务器50%的时间在工作')
    add_bullet(body, 'ρ → 1：服务器接近100%忙碌')
    add_bullet(body, 'ρ ≥ 1：系统不稳定，队列无限增长！（λ ≥ μ 时，请求到达速度快于或等于处理速度）')

    add_paragraph(body, '稳定性条件（Stability Condition）：ρ < 1，即 λ < μ。这是M/M/1系统能够正常运行的充要条件。', bold=True, size=22, spacing_after=100)

    add_paragraph(body, '2.2 系统状态概率分布（与等比数列的联系！）', bold=True, size=26, spacing_after=60)
    add_paragraph(body, '设 Pn = P(系统中有 n 个请求)，利用生灭过程（Birth-Death Process）的稳态方程可以推导出：')
    add_formula_paragraph(body, 'Pₙ = (1 − ρ) · ρⁿ    (n = 0, 1, 2, ...)')
    add_paragraph(body, '这就是一个几何分布（Geometric Distribution）！它是去年考试中"排队论 + 等比数列"综合题的理论基础。', bold=True, size=22, spacing_after=80)

    add_paragraph(body, '关键性质：', bold=True, size=22, spacing_after=40)
    add_bullet(body, 'P₀ = 1 − ρ → 系统空闲的概率')
    add_bullet(body, 'Pₙ = (1−ρ)ρⁿ → 系统中有 n 个请求的概率')
    add_bullet(body, 'P(N > k) = ρ^(k+1) → 系统中有超过 k 个请求的概率（等比数列求和后简化）')
    add_bullet(body, '所有 Pn 之和 = (1−ρ) · Σρⁿ = (1−ρ) · 1/(1−ρ) = 1 ✓（等比数列求和验证概率归一化）')

    add_paragraph(body, '2.3 平均队列长度 L̄ 的推导（重点！）', bold=True, size=26, spacing_after=60)
    add_paragraph(body, '利用数学期望的定义和等比数列求和公式：')
    add_formula_paragraph(body, 'L̄ = E[N] = Σ n·Pₙ = Σ n·(1−ρ)·ρⁿ')
    add_formula_paragraph(body, '= (1−ρ) · Σ n·ρⁿ')
    add_formula_paragraph(body, '= (1−ρ) · ρ/(1−ρ)²   （利用 Σ n·xⁿ = x/(1−x)² for |x|<1）')
    add_formula_paragraph(body, '= ρ / (1−ρ)')

    add_paragraph(body, '这就是我们反复使用的核心公式：', size=22, spacing_after=40)
    add_formula_paragraph(body, 'L̄ = ρ / (1 − ρ)')
    add_paragraph(body, '这个公式揭示了一个极其重要的非线性关系：当利用率 ρ 接近 1 时，队列长度急剧增长。', bold=True, size=22, spacing_after=100)

    add_paragraph(body, '数值示例：', bold=True, size=22, spacing_after=40)
    add_table(body,
              ['利用率 ρ', '0%', '10%', '30%', '50%', '70%', '80%', '90%', '95%', '99%'],
              [
                  ['平均队长 L̄', '0', '0.11', '0.43', '1.0', '2.33', '4.0', '9.0', '19.0', '99.0'],
                  ['说明', '空闲', '很轻松', '轻松', '一般', '较忙', '繁忙', '非常忙', '极度繁忙', '接近崩溃'],
              ])

    add_paragraph(body, '2.4 Little\'s Law（利特尔法则）', bold=True, size=26, spacing_after=60)
    add_formula_paragraph(body, 'L̄ = λ · W')
    add_paragraph(body, 'Little\'s Law 是排队论中适用范围最广的公式，对任何稳定的排队系统都成立（不限于M/M/1！）。它表示系统中平均请求数 = 到达率 × 平均逗留时间。', size=22)

    add_paragraph(body, '由此可以推导出：', size=22, spacing_after=40)
    add_formula_paragraph(body, 'W = L̄ / λ = [ρ/(1−ρ)] / λ = 1/(μ − λ)')
    add_formula_paragraph(body, 'Wq = W − 1/μ = ρ/(μ − λ) = ρ/(1−ρ) · 1/μ')
    add_formula_paragraph(body, 'L̄q = λ · Wq = ρ²/(1−ρ)')

    add_paragraph(body, '2.5 完整公式汇总', bold=True, size=26, spacing_after=60)
    add_table(body,
              ['指标', '公式', '备注'],
              [
                  ['利用率', 'ρ = λ/μ', '必须 ρ < 1'],
                  ['平均系统内请求数 (L)', 'L = ρ/(1−ρ)', '含正在服务的'],
                  ['平均队列长度 (Lq)', 'Lq = ρ²/(1−ρ)', '不含正在服务的'],
                  ['平均逗留时间 (W)', 'W = 1/(μ−λ)', '排队+服务总时间'],
                  ['平均等待时间 (Wq)', 'Wq = ρ/(μ−λ)', '仅排队时间'],
                  ['平均服务时间', '1/μ', '指数分布均值'],
                  ['系统空闲概率', 'P₀ = 1−ρ', '—'],
                  ['有n个请求的概率', 'Pn = (1−ρ)·ρⁿ', '几何分布'],
                  ['超过k个请求的概率', 'P(N>k) = ρ^(k+1)', '几何分布尾概率'],
              ])

    # ═══════════════════════════════════════════════════════════
    # SECTION 3: 深入理解
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '三、关键理解与易错辨析', level=1, size=32)

    add_paragraph(body, '3.1 "平均队列长度有限" ≠ "队列长度有界"', bold=True, size=26, spacing_after=60)
    add_paragraph(body, '这是一个非常重要的判断题考点（PPT课堂原题）：')
    add_paragraph(body, '"只要资源的利用率不是100%，那么队列的长度就存在上限"——这句话是错误的！', bold=True, size=22, spacing_after=60)
    add_paragraph(body, '正确理解：', size=22)
    add_bullet(body, '当 ρ < 1 时，系统的平均队列长度 L̄ = ρ/(1−ρ) 是有限的（系统是稳定的），但队列长度本身是无界的。')
    add_bullet(body, '任意时刻的队列长度服从几何分布 P(N = n) = (1−ρ)ρⁿ，理论上 n 可以取任意大的非负整数（只是概率以指数速度衰减）。')
    add_bullet(body, '在非均匀（non-uniform）访问模式下，可能瞬间出现远远超过平均值的队列长度。')
    add_bullet(body, '设计者必须理解非平衡模式带来的问题——即使平均利用率合理，突发流量也可能导致严重的排队时延。')

    add_paragraph(body, '3.2 利用率为什么不能达到100%？', bold=True, size=26, spacing_after=60)
    add_bullet(body, '当 ρ → 1 时，L̄ → ∞，W → ∞。系统虽然没有"崩溃"，但队列长度和延迟都趋向无穷大。')
    add_bullet(body, '实际工程中，通常保持利用率在 70%~80% 以下，为突发流量保留缓冲空间。')
    add_bullet(body, '这体现了拥塞控制的目标：防止长时间排队，尽快恢复到"容量 > 负载"的状态。')
    add_bullet(body, '如果 λ ≥ μ（即 ρ ≥ 1），系统不稳定，队列将无限增长。')

    add_paragraph(body, '3.3 M/M/1 与网络拥塞控制的关系', bold=True, size=26, spacing_after=60)
    add_paragraph(body, 'M/M/1 模型为理解TCP拥塞控制提供了理论基础：', size=22)
    add_bullet(body, '排队产生的根本原因：请求超过服务容量（λ 接近或超过 μ）')
    add_bullet(body, '瓶颈（Bottleneck）：系统中吞吐率最低的模块过载运行')
    add_bullet(body, 'TCP的目标：通过减少负载（减小 λ）来控制排队，而非仅依赖排队缓冲区')
    add_bullet(body, 'AIMD（加法增加、乘法减少）：通过动态调整发送速率来控制 λ < μ')
    add_bullet(body, '如果仅依赖排队（即仅增加缓冲区），会导致Bufferbloat问题——延迟大幅增加')

    add_paragraph(body, '3.4 M/M/1 的适用范围与局限性', bold=True, size=26, spacing_after=60)
    add_bullet(body, '适用范围：分析简单排队系统的稳态行为；评估利用率对延迟的影响；性能瓶颈的初步分析')
    add_bullet(body, '局限性：实际到达过程可能不是Poisson分布（如 bursty traffic）；服务时间可能不是指数分布（如固定大小的包）；实际系统有有限的缓冲区（队列满时会丢包）；实际系统有多服务器（M/M/c模型更合适）')

    # ═══════════════════════════════════════════════════════════
    # SECTION 4: 考试题型分析
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '四、考试可能出现的题型分析', level=1, size=32)

    add_paragraph(body, '4.1 选择题/填空题', bold=True, size=26, spacing_after=60)

    add_paragraph(body, '【题型1：基本概念】', bold=True, size=22, spacing_after=40)
    add_bullet(body, 'M/M/1中两个M分别代表什么？（Markovian到达 / Markovian服务）')
    add_bullet(body, '利用率 ρ 的定义是什么？（λ/μ）')
    add_bullet(body, '系统稳定运行的条件是什么？（ρ < 1，即 λ < μ）')
    add_bullet(body, '如果 λ > μ，系统会怎样？（队列无限增长，系统不稳定）')

    add_paragraph(body, '【题型2：公式应用选择】', bold=True, size=22, spacing_after=40)
    add_bullet(body, '给出 λ 和 μ，计算 ρ 和 L̄')
    add_bullet(body, '判断"利用率不到100%时，队列长度存在上限"的对错（错误！平均长度有限但队列无界）')
    add_bullet(body, '排队时延的特点判断（与请求数量有关、随时间变化）')

    add_paragraph(body, '4.2 计算题', bold=True, size=26, spacing_after=60)

    add_paragraph(body, '【题型3：直接计算】', bold=True, size=22, spacing_after=40)
    add_paragraph(body, '给 λ 和 μ 的具体数值，要求计算：ρ, L̄, L̄q, W, Wq, P₀, P₃ 等。')
    add_paragraph(body, '这是最基础的题型，直接套公式即可。关键在于理解每个符号的含义，不要混淆。')

    add_paragraph(body, '【题型4：等比数列综合题】（去年考过！）', bold=True, size=22, spacing_after=60)
    add_paragraph(body, '这是将M/M/1的几何分布特性与等比数列知识结合的题型。核心是利用 Pn = (1−ρ)ρⁿ 和等比数列求和公式来解答。详见第五部分的模拟题。', size=22)

    add_paragraph(body, '【题型5：多服务器/复杂系统分析】', bold=True, size=22, spacing_after=40)
    add_paragraph(body, '如原课件中的"Toaster-25 烤面包机"系列题目，将排队论、死锁、性能分析等多个知识点组合在一起考察。')

    add_paragraph(body, '4.3 简答题/论述题', bold=True, size=26, spacing_after=60)

    add_paragraph(body, '【题型6：原理解释】', bold=True, size=22, spacing_after=40)
    add_bullet(body, '简述M/M/1排队模型的基本假设')
    add_bullet(body, '解释Little\'s Law的含义和应用条件')
    add_bullet(body, '为什么ρ接近1时系统性能急剧恶化？从公式和直觉两个角度解释')
    add_bullet(body, 'NFS拥塞崩溃与排队论的关系（超时→重传→λ增大→ρ接近1→崩溃）')

    add_paragraph(body, '【题型7：判断题】', bold=True, size=22, spacing_after=40)
    add_bullet(body, '"交叠（流水线）可以减少每个单独请求的时延" —— 错误，交叠隐藏时延但不减少单个请求的时延')
    add_bullet(body, '"只要利用率不到100%，队列长度就存在有界上限" —— 错误（重要考点！）')
    add_bullet(body, '"交叠可以减少批量请求的总时延" —— 正确')
    add_bullet(body, '"排队时延与请求数量有关且随时间变化" —— 正确')

    # ═══════════════════════════════════════════════════════════
    # SECTION 5: 等比数列综合题 (去年真题模拟)
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '五、等比数列 + M/M/1 综合题（模拟去年真题）', level=1, size=32)

    add_paragraph(body, '这是去年考试中出现的综合题型，将M/M/1排队模型的几何分布特性与高中数学的等比数列知识结合在一起。以下为模拟题：', size=22, spacing_after=100)

    # ── 模拟题1 ──
    add_paragraph(body, '【模拟题1】（15分）等比数列基础 + 排队论', bold=True, size=26, spacing_after=60)
    add_paragraph(body, '某网络路由器的数据包到达服从Poisson过程，平均到达率 λ = 30 包/秒，路由器的平均处理率 μ = 50 包/秒。假设该路由器可建模为M/M/1排队系统。请回答以下问题：', size=22, spacing_after=80)

    add_paragraph(body, '(1)（3分）求路由器的利用率 ρ。系统是否稳定？为什么？', bold=True, size=22, spacing_after=40)
    add_paragraph(body, '(2)（4分）求系统中有恰好 0, 1, 2, 3, 4, 5 个数据包的概率。这些概率值构成什么数列？请写出该数列的通项公式。', bold=True, size=22, spacing_after=40)
    add_paragraph(body, '(3)（4分）求系统中有不超过 3 个数据包的概率 P(N ≤ 3)。（提示：利用等比数列前 n 项和公式）', bold=True, size=22, spacing_after=40)
    add_paragraph(body, '(4)（4分）求系统中有超过 5 个数据包的概率 P(N > 5)。（提示：利用等比数列无穷级数求和或尾概率公式）', bold=True, size=22, spacing_after=200)

    add_paragraph(body, '【参考答案与解析】', bold=True, size=24, spacing_after=60)

    add_paragraph(body, '(1) 利用率 ρ = λ/μ = 30/50 = 0.6。因为 ρ = 0.6 < 1，所以系统稳定。当 ρ < 1 时，队列不会无限增长，系统可以达到稳态。', size=22, spacing_after=60)

    add_paragraph(body, '(2) 利用公式 Pn = (1−ρ)·ρⁿ：', size=22, spacing_after=40)
    add_formula_paragraph(body, 'P₀ = (1−0.6) × 0.6⁰ = 0.4 × 1 = 0.4')
    add_formula_paragraph(body, 'P₁ = 0.4 × 0.6¹ = 0.4 × 0.6 = 0.24')
    add_formula_paragraph(body, 'P₂ = 0.4 × 0.6² = 0.4 × 0.36 = 0.144')
    add_formula_paragraph(body, 'P₃ = 0.4 × 0.6³ = 0.4 × 0.216 = 0.0864')
    add_formula_paragraph(body, 'P₄ = 0.4 × 0.6⁴ = 0.4 × 0.1296 = 0.05184')
    add_formula_paragraph(body, 'P₅ = 0.4 × 0.6⁵ = 0.4 × 0.07776 = 0.031104')
    add_paragraph(body, '这些概率值构成一个几何数列（等比数列），首项 a = P₀ = 0.4，公比 q = ρ = 0.6。', size=22)
    add_paragraph(body, '通项公式：Pn = 0.4 × 0.6ⁿ (n = 0, 1, 2, ...)，即 Pn = (1−ρ)·ρⁿ。', size=22, spacing_after=60)

    add_paragraph(body, '(3) 利用等比数列前 n 项和公式 Sn = a(1−qⁿ)/(1−q)：', size=22, spacing_after=40)
    add_formula_paragraph(body, 'P(N ≤ 3) = P₀ + P₁ + P₂ + P₃ = (1−ρ)(1 + ρ + ρ² + ρ³)')
    add_formula_paragraph(body, '= (1−ρ) × (1−ρ⁴)/(1−ρ) = 1 − ρ⁴')
    add_formula_paragraph(body, '= 1 − 0.6⁴ = 1 − 0.1296 = 0.8704')
    add_paragraph(body, '验证：0.4 + 0.24 + 0.144 + 0.0864 = 0.8704 ✓', size=22, spacing_after=60)

    add_paragraph(body, '(4) 方法一（利用尾概率公式）：', size=22, spacing_after=40)
    add_formula_paragraph(body, 'P(N > 5) = ρ^(5+1) = ρ⁶ = 0.6⁶ = 0.046656')
    add_paragraph(body, '方法二（利用倒数公式）：P(N > 5) = 1 − P(N ≤ 5) = 1 − (1−ρ⁶) = ρ⁶ = 0.046656', size=22)
    add_paragraph(body, '方法三（无穷等比级数）：P(N > 5) = P₆ + P₇ + ... = (1−ρ)(ρ⁶ + ρ⁷ + ...) = (1−ρ)·ρ⁶/(1−ρ) = ρ⁶', size=22)
    add_paragraph(body, '三种方法结果一致，揭示了等比数列在M/M/1模型中的优美性质。', size=22, spacing_after=200)

    # ── 模拟题2 ──
    add_paragraph(body, '【模拟题2】（10分）变参数分析 + 等比数列', bold=True, size=26, spacing_after=60)
    add_paragraph(body, '某Web服务器可建模为M/M/1排队系统。当前服务率 μ = 100 请求/秒。', size=22, spacing_after=80)

    add_paragraph(body, '(1)（3分）若到达率 λ₁ = 60 请求/秒，求平均队列长度 L̄₁。若到达率翻倍为 λ₂ = 90 请求/秒，求平均队列长度 L̄₂。队列长度增长了多少倍？', bold=True, size=22, spacing_after=40)
    add_paragraph(body, '(2)（3分）假设现在 λ = 80 请求/秒。工程师优化服务器使 μ 提升到 200 请求/秒。平均队列长度从多少变成多少？你对性能提升有何评价？', bold=True, size=22, spacing_after=40)
    add_paragraph(body, '(3)（4分）假设 λ = 60，μ = 100。如果队列长度观测到恰好为 n 的概率构成数列 {Pn}。请证明 {Pn} 是一个等比数列，并说明首项和公比的物理含义。', bold=True, size=22, spacing_after=200)

    add_paragraph(body, '【参考答案与解析】', bold=True, size=24, spacing_after=60)

    add_paragraph(body, '(1) ρ₁ = 60/100 = 0.6，L̄₁ = 0.6/(1−0.6) = 0.6/0.4 = 1.5 个请求', size=22)
    add_paragraph(body, '    ρ₂ = 90/100 = 0.9，L̄₂ = 0.9/(1−0.9) = 0.9/0.1 = 9.0 个请求', size=22)
    add_paragraph(body, '    到达率增长 90/60 = 1.5倍，但队列长度增长 9.0/1.5 = 6倍！', size=22)
    add_paragraph(body, '    这说明M/M/1系统具有强烈的非线性——利用率越高，对负载变化越敏感。这也是为什么实际的服务器通常在利用率达到70-80%时就需要扩容。', size=22, spacing_after=60)

    add_paragraph(body, '(2) 优化前：ρ_before = 80/100 = 0.8，L_before = 0.8/0.2 = 4.0 个请求', size=22)
    add_paragraph(body, '    优化后：ρ_after = 80/200 = 0.4，L_after = 0.4/0.6 ≈ 0.67 个请求', size=22)
    add_paragraph(body, '    队列长度从 4.0 降至 0.67，减少了约 83%。提升 μ（增加服务能力）是非常有效的优化手段。', size=22)
    add_paragraph(body, '    这个例子也说明了第14-15章中"性能优化"的价值——有时只需提升瓶颈模块的能力（此处为服务器CPU/带宽），即可带来显著的性能提升。', size=22, spacing_after=60)

    add_paragraph(body, '(3) 证明：Pn = (1−ρ)ρⁿ，P(n+1)/Pn = (1−ρ)ρ^(n+1) / [(1−ρ)ρⁿ] = ρ（常量）', size=22)
    add_paragraph(body, '    因此 {Pn} 是首项为 P₀ = 1−ρ = 0.4、公比为 q = ρ = 0.6 的等比数列。', size=22)
    add_paragraph(body, '    **物理含义**：首项 P₀ = 1−ρ = 空闲概率；公比 q = ρ = 利用率（忙的概率）。每个新到达的请求使系统人数增加1的概率恰好等于利用率 ρ。', size=22)
    add_paragraph(body, '    这正是M/M/1模型被称为"生灭过程"的原因——状态只能向其相邻状态（n→n+1或n→n−1）转移。', size=22, spacing_after=200)

    # ── 模拟题3 ──
    add_paragraph(body, '【模拟题3】（10分）判断题 + 概念综合', bold=True, size=26, spacing_after=60)
    add_paragraph(body, '判断以下陈述的正误，并简要说明理由：', size=22, spacing_after=80)

    add_paragraph(body, '(1) "因为 M/M/1 队列的平均长度为 L̄ = ρ/(1−ρ)，所以当 ρ = 0.8 时，队列中最多有 4 个请求。"', bold=True, size=22, spacing_after=40)
    add_paragraph(body, '【答案】错误。L̄ = 4 是平均值，不表示"最多"。由于 Pn 服从几何分布，队列长度可以取任意非负整数值（只是概率很小）。例如 P(N = 10) = 0.2 × 0.8¹⁰ ≈ 0.021 = 2.1%，虽然概率不大但并非不可能。', size=22, spacing_after=80)

    add_paragraph(body, '(2) "λ 和 μ 同时翻倍，M/M/1 系统的平均队列长度不变。"', bold=True, size=22, spacing_after=40)
    add_paragraph(body, '【答案】正确。因为 ρ = λ/μ，如果两者同时翻倍，ρ 不变，因此 L̄ = ρ/(1−ρ) 也不变。但平均逗留时间 W = 1/(μ−λ) 会减少一半（因为分母也翻倍了）。这说明虽然队伍一样长，但处理速度更快了。', size=22, spacing_after=80)

    add_paragraph(body, '(3) "M/M/1 模型中的概率分布 Pn = (1−ρ)ρⁿ 是等比数列，因此 Pn 的计算可以用等比数列求和与求积公式简化。"', bold=True, size=22, spacing_after=40)
    add_paragraph(body, '【答案】正确。这是M/M/1模型与等比数列最直接的联系：', size=22)
    add_bullet(body, 'P(N ≤ k) = 1 − ρ^(k+1)（前 k+1 项等比数列求和）')
    add_bullet(body, 'P(N > k) = ρ^(k+1)（等比数列尾概率）')
    add_bullet(body, 'L̄ = ρ/(1−ρ)（无穷等比级数加权求和）')

    # ═══════════════════════════════════════════════════════════
    # SECTION 6: 综合练习
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '六、M/M/1 综合练习题（含解析）', level=1, size=32)

    # Q1
    add_paragraph(body, '练习1（基础计算）', bold=True, size=24, spacing_after=40)
    add_paragraph(body, '某打印服务器平均每分钟收到 4 个打印请求，平均每个请求需要 12 秒的处理时间。求：(a) 利用率 ρ；(b) 平均队列长度 L̄；(c) 平均等待时间 Wq；(d) 系统空闲概率。', size=22, spacing_after=60)
    add_paragraph(body, '【解析】λ = 4个/分 = 1/15 个/秒，μ = 1/12 个/秒，ρ = (1/15)/(1/12) = 12/15 = 0.8。', size=22, spacing_after=20)
    add_paragraph(body, 'L̄ = 0.8/(1−0.8) = 4 个；W = 1/(1/12 − 1/15) = 1/(0.0167) = 60秒；Wq = 60−12 = 48秒；P₀ = 1−0.8 = 0.2。', size=22, spacing_after=100)

    # Q2
    add_paragraph(body, '练习2（概率计算）', bold=True, size=24, spacing_after=40)
    add_paragraph(body, '在上题条件下，求：(a) 恰好有 2 个请求在系统中的概率；(b) 至少有 5 个请求在系统中的概率；(c) 队列中等待的请求超过 3 个的概率。', size=22, spacing_after=60)
    add_paragraph(body, '【解析】(a) P₂ = (1−0.8)×0.8² = 0.2×0.64 = 0.128 = 12.8%。', size=22)
    add_paragraph(body, '(b) P(N ≥ 5) = 0.8⁵ = 0.32768 ≈ 32.8%（注意：≥5不包括第5个状态，此处直接用 ρ⁵）。', size=22)
    add_paragraph(body, '(c) 队列中等待的是指 N−1 个（除去正在服务的），P(N−1 > 3) = P(N > 4) = 0.8⁵ = 0.32768。', size=22, spacing_after=100)

    # Q3
    add_paragraph(body, '练习3（等比数列综合）', bold=True, size=24, spacing_after=40)
    add_paragraph(body, '某 M/M/1 系统 ρ = 0.5。求：(a) 概率分布 {Pn} 是等比数列吗？如是，首项和公比是多少？(b) P(N ≤ 2) 是多少？（用等比数列求和公式）(c) 验证 Σ(n=0→∞) Pn = 1。', size=22, spacing_after=60)
    add_paragraph(body, '【解析】(a) 是等比数列。首项 P₀ = 0.5，公比 q = 0.5。', size=22)
    add_paragraph(body, '(b) P(N ≤ 2) = P₀ + P₁ + P₂ = 0.5×(1+0.5+0.25) = 0.5×1.75 = 0.875。或用公式：1 − 0.5³ = 1 − 0.125 = 0.875。', size=22)
    add_paragraph(body, '(c) ΣPn = 0.5 × Σ(0.5ⁿ) = 0.5 × 1/(1−0.5) = 0.5 × 2 = 1 ✓。这是无穷递缩等比数列求和公式 a/(1−q) 的直接应用。', size=22, spacing_after=100)

    # Q4
    add_paragraph(body, '练习4（应用分析）', bold=True, size=24, spacing_after=40)
    add_paragraph(body, '某网络链路带宽为 100 Mbps，平均包大小为 1000 bytes（8000 bits），包的到达速率为平均每秒 10000 个包。请用 M/M/1 模型分析：(a) 链路的利用率；(b) 如果流量增长 50%，系统还能维持稳定吗？(c) 作为网络管理员，你会建议什么时候扩容？', size=22, spacing_after=60)
    add_paragraph(body, '【解析】(a) μ = 100×10⁶/8000 = 12500 包/秒，λ = 10000 包/秒，ρ = 10000/12500 = 0.8，L̄ = 4 个包，W ≈ 0.4 ms。', size=22)
    add_paragraph(body, '(b) 新 λ = 15000，新 ρ = 15000/12500 = 1.2 > 1，系统不稳定！队列将无限增长。', size=22)
    add_paragraph(body, '(c) 当 ρ 超过 0.7~0.8 时应考虑扩容。在本题中 ρ=0.8 虽然稳定，但已经偏高（L̄=4）。如果流量继续增长（如增长50%到15000包/秒），系统直接崩溃。建议配置监控告警，在 ρ > 0.7 时预警。', size=22, spacing_after=200)

    # ═══════════════════════════════════════════════════════════
    # SECTION 7: 考试答题技巧
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '七、M/M/1 相关考试答题技巧', level=1, size=32)

    add_bullet(body, '仔细审题——注意 λ 和 μ 的单位是否一致！（题目可能用"每分钟"给 λ，用"秒"给 μ，需要统一单位）')
    add_bullet(body, '先算 ρ——几乎所有的M/M/1计算都需要先求出利用率。如果 ρ ≥ 1，直接回答系统不稳定，无需继续计算。')
    add_bullet(body, '记住关键简化公式——P(N ≤ k) = 1 − ρ^(k+1) 和 P(N > k) = ρ^(k+1) 是最常用的速算公式，省去逐项求和的麻烦。')
    add_bullet(body, '"平均"不等于"上限"——这是一个常见陷阱。L̄ = 4 不意味着队列中最多有4个请求，只是平均值。')
    add_bullet(body, '与性能章节的知识点联动——M/M/1 的分析结果直接支持"瓶颈"、"过载"、"拥塞控制"等概念。在简答题中要能将这些概念串联起来。')
    add_bullet(body, '等比数列题型——识别出 Pn = (1−ρ)ρⁿ 是几何分布，所有等比数列公式（前n项和、无穷级数、中项性质等）都可直接使用。')
    add_bullet(body, '易混淆公式对照——L = ρ/(1−ρ)（含服务）、Lq = ρ²/(1−ρ)（不含服务）；W = 1/(μ−λ)（含服务）、Wq = ρ/(μ−λ)（不含服务）。看清题目要求哪个！')

    # ═══════════════════════════════════════════════════════════
    # SECTION 8: 与课程其他内容的关联
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '八、M/M/1 与课程其他知识点的关联', level=1, size=32)

    add_table(body,
              ['相关章节', '知识点', '与 M/M/1 的关联'],
              [
                  ['第13章', '拥塞控制', 'λ > μ → 拥塞 → 需要拥塞控制减少负载'],
                  ['第13章', '四种时延', '排队时延（Queuing Delay）可由M/M/1模型计算'],
                  ['第14-15章', '利用率', 'ρ = λ/μ 是整个性能分析的核心参数'],
                  ['第14-15章', '瓶颈', 'M/M/1中服务率为 μ 的模块就是瓶颈'],
                  ['第14-15章', '吞吐率与时延', 'M/M/1揭示了两者的非线性关系'],
                  ['第14-15章', '批处理/等待', '通过改变到达模式（摊平峰值λ）来缓解排队'],
                  ['第14-15章', '过载应对', '短时间过载→排队；长时间过载→提高μ或降低λ'],
                  ['第16章', '可靠性公式', '同样使用了指数分布的无记忆性假设'],
              ])

    # ═══════════════════════════════════════════════════════════
    # END
    # ═══════════════════════════════════════════════════════════
    add_paragraph(body, '', size=12, spacing_after=60)
    add_paragraph(body, '━' * 50, size=16, alignment='center', spacing_after=120)
    add_paragraph(body, '祝考试顺利！', bold=True, size=28, alignment='center', spacing_after=120)
    add_paragraph(body, '本文档基于计算机系统工程课程第13-15章课件内容整理，重点讲解M/M/1排队论模型的理论、公式、考试题型和解题技巧。所有模拟题均参考课件中的习题风格命制。', size=20, alignment='center', spacing_after=200)

    # Page break before sections for clean printing
    # Add section properties
    sectPr = SubElement(body, w_tag('sectPr'))
    pgSz = SubElement(sectPr, w_tag('pgSz'))
    pgSz.set(w_tag('w'), '11906')  # A4 width
    pgSz.set(w_tag('h'), '16838')  # A4 height
    pgMar = SubElement(sectPr, w_tag('pgMar'))
    pgMar.set(w_tag('top'), '1440')     # 1 inch
    pgMar.set(w_tag('right'), '1440')
    pgMar.set(w_tag('bottom'), '1440')
    pgMar.set(w_tag('left'), '1440')
    pgMar.set(w_tag('header'), '720')
    pgMar.set(w_tag('footer'), '720')

    return tostring(root, encoding='utf-8', xml_declaration=True)


# ── Build docx ────────────────────────────────────────────────
def build_docx(output_path):
    """Create the docx file as a ZIP archive."""
    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('[Content_Types].xml', make_content_types_xml())
        zf.writestr('_rels/.rels', make_rels_xml())
        zf.writestr('word/_rels/document.xml.rels', make_doc_rels_xml())
        zf.writestr('word/styles.xml', make_styles_xml())
        zf.writestr('word/document.xml', make_document_xml())


if __name__ == '__main__':
    base = r'd:\计算机系统工程'
    output_path = os.path.join(base, '计算机系统工程-MM1排队论详解与习题.docx')
    print('Building M/M/1 Word document...')
    build_docx(output_path)
    print(f'Done! Output: {output_path}')
