#!/usr/bin/env python3
"""Generate exam review Word document covering:
1. Heap memory optimization design (设计方案提升堆内存)
2. Distributed consistency problems (分布式一致性问题)
3. MTTF airplane & reliability (MTTF飞机问题)

Uses pure Python (zipfile + xml.etree) — no external dependencies.
"""

import zipfile, os
from xml.etree.ElementTree import Element, SubElement, tostring, register_namespace

NSMAP = {
    'w':   'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r':   'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'mc':  'http://schemas.openxmlformats.org/markup-compatibility/2006',
}
for prefix, uri in NSMAP.items():
    register_namespace(prefix, uri)
W = NSMAP['w']

def w_tag(tag):
    return f'{{{W}}}{tag}'

# ── XML builders (same pattern as M/M/1 doc) ──────────────────
def make_content_types_xml():
    root = Element('{http://schemas.openxmlformats.org/package/2006/content-types}Types')
    for ext, ct in [('rels','application/vnd.openxmlformats-package.relationships+xml'),('xml','application/xml')]:
        d = SubElement(root, 'Default'); d.set('Extension',ext); d.set('ContentType',ct)
    ov = SubElement(root, 'Override'); ov.set('PartName','/word/document.xml')
    ov.set('ContentType','application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
    ov2 = SubElement(root, 'Override'); ov2.set('PartName','/word/styles.xml')
    ov2.set('ContentType','application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml')
    return tostring(root, encoding='utf-8', xml_declaration=True)

def make_rels_xml():
    root = Element('{http://schemas.openxmlformats.org/package/2006/relationships}Relationships')
    rel = SubElement(root, 'Relationship'); rel.set('Id','rId1')
    rel.set('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument')
    rel.set('Target','word/document.xml')
    return tostring(root, encoding='utf-8', xml_declaration=True)

def make_doc_rels_xml():
    root = Element('{http://schemas.openxmlformats.org/package/2006/relationships}Relationships')
    rel = SubElement(root, 'Relationship'); rel.set('Id','rId1')
    rel.set('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles')
    rel.set('Target','styles.xml')
    return tostring(root, encoding='utf-8', xml_declaration=True)

def make_styles_xml():
    root = Element(w_tag('styles'))
    docDefaults = SubElement(root, w_tag('docDefaults'))
    rPrDefault = SubElement(docDefaults, w_tag('rPrDefault'))
    rPr = SubElement(rPrDefault, w_tag('rPr'))
    for tn, tv in [('sz','22'),('szCs','22')]:
        e = SubElement(rPr, w_tag(tn)); e.set(w_tag('val'), tv)
    rFonts = SubElement(rPr, w_tag('rFonts'))
    for a in ['ascii','hAnsi','eastAsia','cs']:
        rFonts.set(w_tag(a), '等线')
    pPrDefault = SubElement(docDefaults, w_tag('pPrDefault'))
    pPr = SubElement(pPrDefault, w_tag('pPr'))
    sp = SubElement(pPr, w_tag('spacing'))
    for a, v in [('after','120'),('line','360'),('lineRule','auto')]:
        sp.set(w_tag(a), v)
    # ListParagraph style
    lp = SubElement(root, w_tag('style')); lp.set(w_tag('type'),'paragraph'); lp.set(w_tag('styleId'),'ListParagraph')
    lpName = SubElement(lp, w_tag('name')); lpName.set(w_tag('val'),'List Paragraph')
    lpPPr = SubElement(lp, w_tag('pPr')); lpInd = SubElement(lpPPr, w_tag('ind')); lpInd.set(w_tag('left'),'720')
    # TableGrid style
    tg = SubElement(root, w_tag('style')); tg.set(w_tag('type'),'table'); tg.set(w_tag('styleId'),'TableGrid')
    tgName = SubElement(tg, w_tag('name')); tgName.set(w_tag('val'),'Table Grid')
    return tostring(root, encoding='utf-8', xml_declaration=True)

# ── Document content helpers ──────────────────────────────────
def add_run(p, text, bold=False, size=None, font=None, color=None):
    r = SubElement(p, w_tag('r'))
    rPr = SubElement(r, w_tag('rPr'))
    if bold: SubElement(rPr, w_tag('b'))
    if size:
        for tn in ['sz','szCs']:
            e = SubElement(rPr, w_tag(tn)); e.set(w_tag('val'), str(size))
    if font:
        rf = SubElement(rPr, w_tag('rFonts'))
        for a in ['ascii','hAnsi','eastAsia','cs']: rf.set(w_tag(a), font)
    if color:
        c = SubElement(rPr, w_tag('color')); c.set(w_tag('val'), color)
    t = SubElement(r, w_tag('t'))
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t.text = text
    return r

def add_para(body, text='', bold=False, size=22, align=None, after=120, font='等线'):
    p = SubElement(body, w_tag('p'))
    pPr = SubElement(p, w_tag('pPr'))
    if align:
        jc = SubElement(pPr, w_tag('jc')); jc.set(w_tag('val'), align)
    sp = SubElement(pPr, w_tag('spacing'))
    for a, v in [('after',str(after)),('line','360'),('lineRule','auto')]:
        sp.set(w_tag(a), v)
    if text:
        add_run(p, text, bold=bold, size=size, font=font)
    return p

def add_heading(body, text, level=1, size=None):
    sizes = {1: 32, 2: 28, 3: 26}
    p = add_para(body, text, bold=True, size=size or sizes.get(level, 24), after=80)
    pPr = p.find(w_tag('pPr'))
    ol = SubElement(pPr, w_tag('outlineLvl')); ol.set(w_tag('val'), str(level-1))
    return p

def add_bullet(body, text, size=22):
    p = SubElement(body, w_tag('p'))
    pPr = SubElement(p, w_tag('pPr'))
    pStyle = SubElement(pPr, w_tag('pStyle')); pStyle.set(w_tag('val'), 'ListParagraph')
    numPr = SubElement(pPr, w_tag('numPr'))
    ilvl = SubElement(numPr, w_tag('ilvl')); ilvl.set(w_tag('val'), '0')
    numId = SubElement(numPr, w_tag('numId')); numId.set(w_tag('val'), '1')
    sp = SubElement(pPr, w_tag('spacing'))
    for a, v in [('after','60'),('line','340'),('lineRule','auto')]:
        sp.set(w_tag(a), v)
    if '**' in text:
        parts = text.split('**')
        for i, part in enumerate(parts):
            if part: add_run(p, part, bold=(i%2==1), size=size, font='等线')
    else:
        add_run(p, text, size=size, font='等线')
    return p

def add_formula(body, text, size=22):
    p = add_para(body, '', size=size, after=80, align='center')
    for r in p.findall(w_tag('r')): p.remove(r)
    add_run(p, text, size=size, font='Times New Roman')
    return p

def add_table(body, headers, rows):
    tbl = SubElement(body, w_tag('tbl'))
    tblPr = SubElement(tbl, w_tag('tblPr'))
    tblStyle = SubElement(tblPr, w_tag('tblStyle')); tblStyle.set(w_tag('val'), 'TableGrid')
    tblW = SubElement(tblPr, w_tag('tblW')); tblW.set(w_tag('w'),'5000'); tblW.set(w_tag('type'),'pct')
    tblBorders = SubElement(tblPr, w_tag('tblBorders'))
    for bn in ['top','left','bottom','right','insideH','insideV']:
        b = SubElement(tblBorders, w_tag(bn))
        for a, v in [('val','single'),('sz','4'),('space','0'),('color','000000')]:
            b.set(w_tag(a), v)
    # Header
    tr = SubElement(tbl, w_tag('tr'))
    for h in headers:
        tc = SubElement(tr, w_tag('tc'))
        tcPr = SubElement(tc, w_tag('tcPr'))
        shd = SubElement(tcPr, w_tag('shd'))
        for a, v in [('val','clear'),('color','auto'),('fill','2F5496')]:
            shd.set(w_tag(a), v)
        p = SubElement(tc, w_tag('p'))
        pPr = SubElement(p, w_tag('pPr'))
        jc = SubElement(pPr, w_tag('jc')); jc.set(w_tag('val'),'center')
        add_run(p, h, bold=True, size=20, color='FFFFFF')
    # Data rows
    for i, row in enumerate(rows):
        tr = SubElement(tbl, w_tag('tr'))
        for cell_text in row:
            tc = SubElement(tr, w_tag('tc'))
            tcPr = SubElement(tc, w_tag('tcPr'))
            if i % 2 == 1:
                shd = SubElement(tcPr, w_tag('shd'))
                for a, v in [('val','clear'),('color','auto'),('fill','D6E4F0')]:
                    shd.set(w_tag(a), v)
            p = SubElement(tc, w_tag('p'))
            pPr = SubElement(p, w_tag('pPr'))
            jc = SubElement(pPr, w_tag('jc')); jc.set(w_tag('val'),'center')
            add_run(p, str(cell_text), size=20)
    add_para(body, '', size=12, after=60)
    return tbl

def add_divider(body):
    add_para(body, '━' * 50, size=16, align='center', after=100)

def add_answer_block(body, text, size=22):
    """Highlighted answer paragraph."""
    p = SubElement(body, w_tag('p'))
    pPr = SubElement(p, w_tag('pPr'))
    sp = SubElement(pPr, w_tag('spacing'))
    for a, v in [('after','80'),('line','360'),('lineRule','auto')]:
        sp.set(w_tag(a), v)
    shd = SubElement(pPr, w_tag('shd'))
    for a, v in [('val','clear'),('color','auto'),('fill','FFF2CC')]:
        shd.set(w_tag(a), v)
    add_run(p, text, size=size, font='等线')
    return p


# ═══════════════════════════════════════════════════════════════
# MAIN DOCUMENT BUILDING
# ═══════════════════════════════════════════════════════════════
def make_document_xml():
    root = Element(w_tag('document'))
    body = SubElement(root, w_tag('body'))

    # ── TITLE ──
    add_para(body, '', size=12, after=60)
    add_para(body, '计算机系统工程 — 期末重点专项复习', bold=True, size=36, align='center', after=60)
    add_para(body, '堆内存优化 · 分布式一致性 · MTTF可靠性', bold=True, size=28, align='center', after=120)
    add_para(body, '基于课件第14-20章（性能、容错与可靠性、分布式系统）', size=20, align='center', after=60)
    add_para(body, '2026年7月', size=20, align='center', after=200)
    add_divider(body)

    # ╔══════════════════════════════════════════════════════════╗
    # ║  PART 1: 堆内存优化设计方案                              ║
    # ╚══════════════════════════════════════════════════════════╝
    add_heading(body, '第一部分：设计方案提升堆内存', level=1, size=36)
    add_para(body, '（第14-15章：性能 | 四大设计经验 + 结构优化 + 策略优化）', size=20, after=200)

    # ── 1.1 ──
    add_heading(body, '1.1 堆内存问题的根源', level=2)
    add_para(body, '在理解如何优化堆内存之前，首先需要理解堆内存为什么成为性能瓶颈。堆内存问题可以追溯到操作系统虚拟内存机制与程序内存访问模式之间的"阻抗不匹配"。')

    add_table(body,
        ['问题', '根本原因', '性能影响'],
        [
            ['缺页(Page Fault)', '虚拟内存按需调页，首次访问堆页面触发缺页中断，需从磁盘载入', '毫秒级延迟，比CPU慢10⁶倍'],
            ['碎片化(Fragmentation)', '频繁malloc/free导致堆中出现大量不可用的小空隙', '大块连续分配失败；TLB miss增多'],
            ['多线程锁竞争', '传统malloc使用全局锁保护分配器数据结构', '多核场景下线程串行化等待'],
            ['TLB miss', '页表项有限(通常64-1024条)，覆盖不了分散的大堆空间', '每次TLB miss需访问内存页表(+100ns)'],
            ['Cache miss', '分配器元数据与用户数据交错存储，污染Cache line', '频繁的cache eviction和reload'],
            ['虚假共享(False Sharing)', '不同线程的变量落在同一Cache line', '本不共享的数据被当作共享处理，反复失效'],
    ])

    # ── 1.2 ──
    add_heading(body, '1.2 优化方案全景图', level=2)
    add_para(body, '以下方案按照课程的设计经验框架（迟疑时诉诸暴力、优化高频用例、隐藏时延、分离实现与策略）组织：')

    add_table(body,
        ['方案', '设计经验', '核心原理', '收益', '代价'],
        [
            ['内存池(Memory Pool)', '优化高频用例', '预分配大块内存，应用层管理小块分配，减少系统调用', '消除malloc/free开销；减少碎片', '需预知使用模式；编程复杂度↑'],
            ['TCMalloc / jemalloc', '优化高频用例 + 分离策略', '线程本地缓存(Thread Cache) + 大小类(Size Class)分配', '无锁的小对象分配；碎片率极低', '额外内存开销(~1-5%)'],
            ['大页(Huge Pages)', '隐藏时延', '使用2MB/1GB页代替默认4KB页', '大幅减少TLB miss(覆盖范围×512+)', '内部碎片(页未用满)；需要应用适配'],
            ['Bump Allocator', '迟疑时诉诸暴力', '仅维护一个指针，分配时移动指针，不维护free逻辑', '极速分配(2-3条指令)', '无法单独释放；仅适用于特定场景'],
            ['Slab Allocator', '优化高频用例', '为固定大小的对象预创建cache，复用已释放对象', '避免反复构造/析构；减少碎片', '仅适用于固定大小对象'],
            ['NUMA感知分配', '分离实现与策略', '优先从当前CPU的本地内存节点分配', '避免跨NUMA节点访存(+50%延迟)', '实现复杂度高；需要知道NUMA拓扑'],
            ['预分配+对象复用', '优化高频用例', '应用启动时预分配对象池，运行时复用', '消除运行期分配/释放开销', '可能浪费内存；需估算最大用量'],
    ])

    # ── 1.3 ──
    add_heading(body, '1.3 TCMalloc 深度解析（课程核心案例）', level=2)
    add_para(body, 'TCMalloc (Thread-Caching Malloc) 是Google开发的堆内存分配器，是课程中"分离实现与策略"和"优化高频用例"设计经验的典型应用。')

    add_para(body, 'TCMalloc 的三层架构：', bold=True, size=24, after=60)
    add_bullet(body, '**第一层：Thread Cache（线程本地缓存）**——每个线程独立的小对象缓存，无锁分配。绝大多数分配（<32KB）在此完成。')
    add_bullet(body, '**第二层：Central Cache（中央缓存）**——所有线程共享，负责在Thread Cache不足时批量补充对象。使用自旋锁(spinlock)。')
    add_bullet(body, '**第三层：Page Heap（页堆）**——管理从OS获取的大块内存，服务于Central Cache的大块请求和超大对象(>32KB)的直接分配。')

    add_para(body, '大小类（Size Class）设计：', bold=True, size=24, after=60)
    add_bullet(body, '将对象按大小分组：小对象(≤32KB)按约12.5%增量分为约85个大小类')
    add_bullet(body, '每个大小类有独立的自由链表(free list)，分配时从对应链表取，释放时挂回')
    add_bullet(body, '好处：同一大小类的对象复用同一块内存，消除外部碎片')

    add_para(body, '关键设计决策与课程概念的对应：', bold=True, size=24, after=60)
    add_table(body,
        ['设计决策', '课程概念', '说明'],
        [
            ['Thread Cache无锁', '优化高频用例', '大多数分配是线程局部的小对象→快速路径无锁化'],
            ['Central Cache补充', '慢路径', '低频操作，可以承受锁开销'],
            ['大小类设计', '快路径/慢路径', '按对象大小分发：小对象快路径，大对象慢路径'],
            ['malloc接口不变', '分离实现与策略', '应用层调用malloc/free无需修改，底层分配器可替换'],
            ['批量从Central取/还', '批处理(Batching)', '减少跨线程交互次数，摊销锁开销'],
            ['先尝试Thread Cache', '推测(Speculation)', '假设对象在线程本地可获得（大多数情况正确）'],
    ])

    # ── 1.4 ──
    add_heading(body, '1.4 大页（Huge Pages）与 TLB 优化', level=2)
    add_para(body, '大页机制直接体现了课程中"隐藏时延"的设计经验——面对光速/物理限制("You cannot bribe God")，我们通过减少TLB miss来隐藏访存时延。')

    add_para(body, '数值对比：', bold=True, size=24, after=60)
    add_table(body,
        ['参数', '4KB 标准页', '2MB 大页', '1GB 超大页'],
        [
            ['单个TLB条目覆盖', '4 KB', '2 MB (×512)', '1 GB (×262,144)'],
            ['覆盖1GB需TLB条目', '262,144条', '512条', '1条'],
            ['典型TLB条目数', '64-1024', '64-1024', '64-1024'],
            ['覆盖范围(64条)', '256 KB', '128 MB', '64 GB'],
            ['TLB miss代价', '~100ns', '更少的miss', '几乎无miss'],
        ])

    add_para(body, '适用场景与限制：', size=22, after=40)
    add_bullet(body, '适用：大内存数据库、JVM堆（-XX:+UseLargePages）、虚拟化环境')
    add_bullet(body, '限制：内部碎片（分配512KB但占2MB页，其余1.5MB浪费）；需要应用显式适配；透明大页(THP)有defragmentation开销')

    # ── 1.5 ──
    add_heading(body, '1.5 设计方案的"三段式"分析方法', level=2)
    add_para(body, '在考试中遇到"设计方案提升XXX性能"类题目时，建议采用以下三段式框架进行回答：', size=22)
    add_para(body, '第一步：问题诊断 — 这个模块为什么慢？（瓶颈分析）。使用M/M/1排队论、性能指标（容量/利用率/时延/吞吐率）来定量描述问题。', size=22, after=40)
    add_para(body, '第二步：方案设计 — 用什么方法优化？（选择设计经验）。从四大设计经验出发选择最合适的优化策略，说明为什么这个策略适合当前场景。', size=22, after=40)
    add_para(body, '第三步：代价评估 — 方案有什么副作用？（trade-off分析）。每个优化都有代价（复杂性↑、脆弱性↑、成本↑），需要展示权衡意识。', size=22, after=100)

    # ── 1.6 模拟题 ──
    add_heading(body, '1.6 堆内存优化模拟题', level=2)

    add_para(body, '【模拟题1】（12分）性能分析与设计方案', bold=True, size=24, after=60)
    add_para(body, '某高性能Web服务器在并发连接数达到10,000时，CPU利用率仅30%但吞吐率不再增长。经profile分析，发现约40%的CPU时间消耗在malloc/free上，且存在严重的TLB miss（DTLB miss rate ≈ 15%）。请回答：', size=22, after=80)
    add_para(body, '(1) (3分) 使用课程的性能指标体系分析当前系统的瓶颈在哪里。为什么CPU利用率只有30%但吞吐率不再增长？', bold=True, size=22, after=40)
    add_para(body, '(2) (5分) 请设计至少两个堆内存优化方案，明确说明每个方案使用了课程中的哪个设计经验，以及方案的具体实现思路。', bold=True, size=22, after=40)
    add_para(body, '(3) (4分) 评估你提出的方案的代价和潜在风险。', bold=True, size=22, after=120)

    add_para(body, '【参考答案】', bold=True, size=24, after=60)
    add_answer_block(body, '(1) 瓶颈不在CPU本身而在内存子系统。CPU利用率低是因为大量时间在"等待"内存分配完成（spinlock竞争+TBL miss+缺页），即CPU被内存瓶颈阻塞。吞吐率不再增长是因为进入了M/M/1模型的拐点区域——虽然CPU利用率看似不高，但内存子系统的利用率已接近饱和，形成了"瓶颈"。这体现了课程的重要概念：瓶颈是系统中最慢的环节，瓶颈不一定CPU利用率最高。')
    add_answer_block(body, '(2) 方案一：使用TCMalloc替换默认malloc。TCMalloc的Thread Cache为每个线程提供无锁分配（优化高频用例——大多数分配是小对象），批量从Central Cache补充（批处理策略），大小类设计消除碎片。方案二：启用大页(Huge Pages)。将JVM/应用堆分配在2MB大页上，大幅减少TLB条目需求（64条TLB覆盖128MB vs 256KB），有效降低TLB miss率（隐藏时延）。')
    add_answer_block(body, '(3) TCMalloc代价：额外1-5%内存开销；需要链接新的库（但接口不变=分离实现与策略）。大页代价：内部碎片（如果大部分对象是小对象，2MB页浪费严重）；需要OS配置透明大页或应用显式调用mmap；大页的swap和迁移支持不如4KB页成熟。两者结合可以实现互补（TCMalloc减少锁竞争+碎片，大页减少TLB miss）。')
    add_divider(body)

    # ── 1.7 Toastac-25 综合 ──
    add_heading(body, '1.7 烤面包机(Toastac-25) — 性能综合案例分析', level=2)
    add_para(body, 'Toastac-25系列题是课程中跨度最广的综合案例，覆盖死锁(原子性/隔离)、上下文切换开销(性能)、批处理(策略优化)、以及性能-可靠性trade-off。以下是完整分析：', size=22, after=80)

    add_table(body,
        ['子问题', '考察点', '答案', '与课程概念的关联'],
        [
            ['问题1: 系统停止工作', '死锁诊断', 'A. 死锁(循环等待)', '原子性/隔离：锁的四个必要条件'],
            ['问题2: 性能严重下降', '上下文切换开销', 'A. 线程过多→thrashing', '性能：瓶颈不一定是锁'],
            ['问题3: RPC→异步', '批处理的收益', '突发请求变快，稀疏请求不变', '策略优化：批处理需要请求密集'],
            ['问题4: 可靠性权衡', 'Trade-off分析', '异步协议用可靠性换性能', '设计哲学：每个优化都有代价'],
    ])

    add_para(body, '【模拟题2】（8分）Toastac-25 深度分析', bold=True, size=24, after=60)
    add_para(body, '在Toastac-25问题3中，从RPC切换到异步协议后（2ms窗口内分组批量发送），请从以下角度分析：', size=22, after=60)
    add_para(body, '(1) (3分) 为什么异步协议本质上是一种"批处理(Batching)"优化？它利用了哪个设计经验？', bold=True, size=22, after=40)
    add_para(body, '(2) (3分) 如果请求是完全均匀分布的（每10ms一个请求），异步协议还有收益吗？为什么？', bold=True, size=22, after=40)
    add_para(body, '(3) (2分) "故障54"的存在说明这种优化带来了什么新问题？这体现了哪条设计原则？', bold=True, size=22, after=120)

    add_answer_block(body, '(1) RPC模式下每个请求一次网络往返（f + v）。异步协议在2ms窗口内收集多个请求，打包一次发送（f + n×v）。这正是批处理：通过合并操作减少固定开销f的摊销次数。利用了"优化高频用例"和"批处理(Batching)"策略优化。公式：批处理前总时延=n(f+v)；批处理后=f+n·v。固定开销f被摊销到了n个请求上。')
    add_answer_block(body, '(2) 没有收益。如果每10ms一个请求，每个请求都等不到"2ms内下一个请求"，无法形成批处理。每个请求仍需等待完整的RTT。这说明批处理优化的前提是负载存在"突发性(burstiness)"——均匀分布的工作负载无法受益于批处理。这验证了课程的重要判断：分布规律决定是否适用。')
    add_answer_block(body, '(3) "故障54"(网络故障导致消息丢失)说明异步协议引入了**脆弱性(fragility)**。同步RPC天然有请求-响应匹配，失败立即感知；异步协议需要额外的消息ID匹配和超时重传逻辑。这体现了课程的核心洞察："批处理、等待、推测都有代价——引入脆弱性，增加复杂性。"这也是性能与可靠性trade-off的典型案例。')

    # ╔══════════════════════════════════════════════════════════╗
    # ║  PART 2: 分布式一致性问题                               ║
    # ╚══════════════════════════════════════════════════════════╝
    add_para(body, '', size=12, after=200)
    add_divider(body)
    add_heading(body, '第二部分：分布式一致性问题', level=1, size=36)
    add_para(body, '（第19-20章：分布式原子性与一致性 | 含Paxos、2PC/3PC、CAP、FLP、区块链共识）', size=20, after=200)

    # ── 2.1 ──
    add_heading(body, '2.1 一致性问题为什么难？', level=2)
    add_para(body, '分布式一致性是计算机科学中最具挑战性的问题之一。其根本难度源自分布式系统的四个固有特性：', size=22, after=40)
    add_bullet(body, '**并发(Concurrency)**：多个节点同时操作，无全局顺序')
    add_bullet(body, '**无全局时钟(No Global Clock)**：各节点时钟不同步，无法用物理时间确定事件顺序')
    add_bullet(body, '**故障独立(Independent Failure)**：任何节点都可能在任何时刻单独故障（crash-stop或byzantine）')
    add_bullet(body, '**通信不可靠**：消息可能丢失、延迟、重复、乱序')
    add_para(body, '这四个特性使得"让多个节点对某个值达成一致"这个看似简单的问题变得极其困难。Lamport(2013年图灵奖)定义了分布式系统中的核心矛盾：', size=22, after=40)
    add_formula(body, '安全性(Safety) + 活性(Liveness) + 容错(Fault Tolerance) → 不可兼得')
    add_para(body, '安全 = "不会做错事"(如不会选出两个不同的leader)；活性 = "最终会做某事"(如最终一定会选出leader)。FLP不可能定理证明了在异步模型中，这三者无法同时保证。', size=22, after=100)

    # ── 2.2 ──
    add_heading(body, '2.2 一致性与共识的概念辨析（重要！）', level=2)
    add_table(body,
        ['概念', '英文', '定义', '关注点', '类比'],
        [
            ['一致性', 'Consistency', '多个副本对外呈现的数据状态相同', '结果状态', '所有地图显示同一版本的边界线'],
            ['共识', 'Consensus', '多个节点就某个值/行动达成一致的过程', '实现手段', '将军们就用哪个作战计划进行表决'],
    ])
    add_para(body, '关键理解：达成共识(如通过Paxos选出一个值) ≠ 保证了一致性(如所有副本都更新到这个值)。共识是实现一致性的手段之一，但还需要额外的机制（如复制日志）才能在副本间传播和持久化。', bold=True, size=22, after=100)

    # ── 2.3 ──
    add_heading(body, '2.3 一致性层级体系（从强到弱）', level=2)
    add_table(body,
        ['层级', '一致性级别', '定义', '提出者', '实例'],
        [
            ['最强', '线性一致性(Linearizability)', '每次读返回最近一次写的值(按全局实时时钟)', 'Herlihy & Wing 1990', '理想状态，极难实现'],
            ['强', '顺序一致性(Sequential)', '全局读写序与每节点的程序执行序一致', 'Lamport 1979', '多核CPU的cache coherence'],
            ['中', '因果一致性(Causal)', '仅保持因果关系(偏序)的先后顺序', 'Lamport 1978', '社交网络评论系统'],
            ['中', '强一致性(Strong)', '每次读总是看到最近一次更新', '—', '2PC提交后'],
            ['弱', '最终一致性(Eventual)', '排除并发写后副本最终达到一致', '—', 'DNS、CDN'],
            ['最弱', '弱一致性(Weak)', '不保证读到的值是最新的', '—', '纯Best-effort系统'],
    ])

    # ── 2.4 ──
    add_heading(body, '2.4 CAP定理详解', level=2)
    add_para(body, 'CAP定理（Eric Brewer, 2000）是分布式系统设计最基本的约束：', size=22)
    add_formula(body, '一致性(Consistency) + 可用性(Availability) + 分区容错(Partition Tolerance) → 三者不可兼得')

    add_para(body, 'CAP定理的关键理解点：', bold=True, size=24, after=60)
    add_bullet(body, '**P不是可选的**：网络分区是现实——网络总是可能出故障。所以必须在C和A之间选择。')
    add_bullet(body, '**CAP不是二元选择**：不意味着"100%C + 0%A"或"0%C + 100%A"。可以在不同子系统间折中。')
    add_bullet(body, '**无分区时CAP不适用**：网络正常时，可以同时满足C和A。CAP仅在网络分区时生效。')
    add_bullet(body, '**AP系统举例**：电商网站——北方和南方机房各自保持服务，可能看到不同库存，但事后补偿(红包/退款)即可。')
    add_bullet(body, '**CP系统举例**：航空公司订票——宁可显示"请稍后重试"，也不能卖同一座位给两个人。')

    # ── 2.5 ──
    add_heading(body, '2.5 2PC → 3PC → Paxos 演进路线', level=2)
    add_para(body, '课程中分布式提交和共识机制的演进体现了"发现问题→改进→发现新问题→再改进"的迭代设计思路：', size=22, after=60)

    add_table(body,
        ['协议', '保证', '问题', '改进点', '新引入的问题'],
        [
            ['2PC', 'Safe(正确)：所有参与者一致决定提交或中止', 'Blocking(阻塞)：协调器崩溃后参与者无限等待', '—', '—'],
            ['3PC', 'Live(活性)：引入超时，不会永久阻塞', 'Not Safe：网络分区时可能部分提交部分中止', '增加Pre-Commit阶段', '正确性被牺牲'],
            ['Paxos', 'Safe：只要多数派存活且通信恢复，最终达到一致', '不保证有限时间终止（理论上可能无限循环）', 'Quorum(多数派)+Proposal Number', '理解复杂度高'],
    ])

    add_para(body, '核心洞察：从2PC到3PC再到Paxos，没有一个方案能同时做到Safe + Live + 容错 — 这正是FLP定理的现实体现。', bold=True, size=22, after=100)

    # ── 2.6 Paxos 精讲 ──
    add_heading(body, '2.6 Paxos 共识算法精讲（考试重点）', level=2)
    add_para(body, 'Paxos是Leslie Lamport设计的分布式共识算法，以希腊Paxos岛的古代民主政治命名。其核心思想可以浓缩为：', size=22, after=60)
    add_para(body, '"多数派承诺 + 附带已接受值 = 一致性"', bold=True, size=24, align='center', after=80)

    add_para(body, 'Paxos 的两阶段协议：', bold=True, size=24, after=60)
    add_table(body,
        ['阶段', '消息', '发送方→接收方', '关键内容', '目的'],
        [
            ['Phase 1a', 'Prepare(n)', 'Proposer → Acceptors', '提案号n（单调递增）', '问：你们愿意接受编号n的提案吗？'],
            ['Phase 1b', 'Promise(n, v_prev)', 'Acceptors → Proposer', '承诺不接受<n的提案 + 附带已接受的最高编号提案值', '答：我承诺不接受<n的提案，但我已接受过值v(如果有)'],
            ['Phase 2a', 'Accept(n, v)', 'Proposer → Acceptors', '提案号n + 选择的值v', '按法定多数意见，我提议接受值v作为最终值'],
            ['Phase 2b', 'Accepted(n, v)', 'Acceptors → Learners', '接受确认', '我接受提案(n,v)'],
    ])

    add_para(body, 'Paxos 的三个核心设计：', bold=True, size=24, after=60)
    add_bullet(body, '**Quorum(法定多数)**：每个阶段都需要多数派的参与。任何两轮多数派必然有交集 → 后一轮必然了解到前一轮已接受的值 → 保证一致性')
    add_bullet(body, '**Proposal Number(提案号)**：全序的、唯一的编号。Acceptor只接受编号更大的提案 → 避免了"先来后到"的歧义')
    add_bullet(body, '**值选择规则**：Phase 2a中，Proposer必须选择Promise回复中"已接受提案号最大的值"，如果没有则用自己的值 → 保证"一旦值被选定，后续选定的值不变"')

    add_para(body, 'Paxos 课堂习题回顾（必考！）：', bold=True, size=24, after=60)
    add_para(body, '场景：A、B是Proposer也是Acceptor，C是Acceptor。', size=22, after=40)
    add_bullet(body, '步骤1：A发送Prepare(1)，收到A、B、C的Promise回复')
    add_bullet(body, '步骤2：A发送Accept(1, "foo")给A和C，获得两个Accept回复后A崩溃')
    add_bullet(body, '步骤3：B发送Prepare(2)，收到B和C的Promise回复')
    add_bullet(body, '步骤4：B准备发送Accept(2, "bar")给B和C')
    add_para(body, '问题：B应该发送Accept(2, "bar")还是Accept(2, "foo")？为什么？', bold=True, size=22, after=60)
    add_answer_block(body, '答案：B必须发送Accept(2, "foo")。原因：在步骤3中，C的Promise回复会附带它已接受的(1, "foo")。B收到C的Promise后，发现有已接受的值"foo"，根据Paxos的值选择规则，B必须使用已接受的最高编号提案的值"foo"，而不是自己原本想用的"bar"。如果B无视规则发送(2, "bar")，则可能被多数派接受，违反了一致性——同一个Paxos实例选出了两个不同的值！')

    # ── 2.7 ──
    add_heading(body, '2.7 FLP 不可能定理', level=2)
    add_para(body, 'FLP定理（Fischer, Lynch, Paterson, JACM 1985, 2001 Dijkstra奖）是分布式计算领域最重要的理论结果之一：', size=22, after=60)
    add_para(body, '"在完全异步的分布式系统中，即使只有一个节点可能发生crash故障，也不存在一个确定性的算法能够保证在有限时间内解决共识问题。"', bold=True, size=22, after=80)
    add_para(body, '这意味着——没有任何共识算法能够保证每次都终止！Paxos在极端情况下可能无限循环（两个Proposer交替提案，谁也无法获得多数），尽管实际概率极低。', size=22, after=60)
    add_para(body, '课程中的"不可能定理"汇总：', bold=True, size=24, after=60)
    add_table(body,
        ['定理', '矛盾双方', '适用领域'],
        [
            ['哥德尔不完备性定理', '完备性 vs 一致性', '数理逻辑'],
            ['图灵停机问题', '可判定性 vs 通用性', '计算理论'],
            ['CAP定理', 'C vs A vs P (三选二)', '分布式系统'],
            ['FLP不可能定理', 'Safe vs Live vs 容错', '分布式共识'],
            ['两将军问题', '双方一致 vs 不可靠信道', '通信协议'],
    ])

    # ── 2.8 模拟题 ──
    add_heading(body, '2.8 分布式一致性模拟题', level=2)

    add_para(body, '【模拟题3】（15分）CAP定理与系统设计', bold=True, size=24, after=60)
    add_para(body, '某互联网公司设计一个跨三地(北京、上海、广州)的分布式用户账户系统，支持余额查询和转账操作。请回答：', size=22, after=80)
    add_para(body, '(1) (4分) 如果上海-广州之间的网络链路中断(分区)，北京-上海和北京-广州的网络正常。从北京的用户视角看，整个系统是否处于"网络分区"状态？为什么？', bold=True, size=22, after=40)
    add_para(body, '(2) (5分) 对于"余额查询"操作和"转账"操作，你会分别在AP和CP之间如何选择？请为每种操作单独分析，并说明理由。', bold=True, size=22, after=40)
    add_para(body, '(3) (6分) 有人提议"使用2PC保证所有转账操作的原子性"。请从CAP/FLP/性能三个角度分析这个提议的可行性。你会做怎样的改进？', bold=True, size=22, after=120)

    add_answer_block(body, '(1) 从北京用户的视角，系统整体并非对所有用户都处于分区状态。但CAP定理适用于每个操作：对于需要访问上海数据且需要与广州同步的操作，存在"上海↔广州"的分区。这意味着即使系统整体"大部分正常"，局部分区仍会触发CAP权衡——这正是CAP定理在实践中微妙而重要的地方。')
    add_answer_block(body, '(2) 余额查询：选择AP（牺牲一致性）。不同地区的用户可能短暂看到不同余额（如转账后广州用户看到旧余额），但这对查询来说是可以接受的——下次查询就能看到更新后的值。转账：选择CP（牺牲可用性）。如果发生分区，宁可让转账失败（返回"请稍后重试"），也不能出现"扣了A的钱但没加到B的账上"的情况。转账的一致性远比可用性重要。这体现了课程的设计原则：根据操作的关键程度选择不同的CAP折中点。')
    add_answer_block(body, '(3) 2PC分析：从CAP角度，2PC是CP系统——网络分区时协调器无法联系所有参与者，系统阻塞（不可用），这是CP的代价；从FLP角度，2PC可能永久阻塞（协调器故障时参与者不知道要commit还是abort），验证了FLP定理；从性能角度，2PC要求100%参与者都准备好才能提交，跨三地的网络延迟(北京-广州≈40ms RTT)导致每次提交至少2轮消息。改进建议：使用Paxos-based方案(如Google Spanner的TrueTime)，将副本限制在同一个Paxos组内，跨地域使用异步复制。或者：转账在单个数据中心内用2PC完成，跨地域用异步消息队列最终同步——这就是"AP+CP折中"的实践。')

    add_divider(body)

    add_para(body, '【模拟题4】（10分）Paxos 综合', bold=True, size=24, after=60)
    add_para(body, '在一个由5个节点(S1-S5)组成的Paxos系统中，法定多数Quorum为3。请回答：', size=22, after=80)
    add_para(body, '(1) (3分) 为什么Quorum大小恰好设置为⌈(n+1)/2⌉ = 3，而不是更小的2或更大的4？请用数学证明：任意两个Quorum必然有交集。', bold=True, size=22, after=40)
    add_para(body, '(2) (3分) 如果S1、S2、S3在Phase 1中已经Promise了Proposal Number=5，但尚未收到Accept请求。此时一个新的Proposer发送Prepare(10)，S2和S3回复Promise(10, 无已接受值)，S4和S5也回复了Promise(10, 无已接受值)。新的Proposer获得了4个Promise。它能提出自己的值吗？', bold=True, size=22, after=40)
    add_para(body, '(3) (4分) 在上述场景中，如果S1在回复Promise前崩溃了。新的Proposer发出了Accept(10, "value_B")。S2和S3能否接受这个Accept？如果能，S1恢复后应该学到什么值？', bold=True, size=22, after=120)

    add_answer_block(body, '(1) 证明：设两个Quorum Q₁和Q₂，大小均为3（多数）。假设它们无交集，则Q₁∪Q₂ ≥ 3+3 = 6 > 5(总节点数)，矛盾。因此Q₁∩Q₂ ≠ ∅。这个交集保证了：前一轮已获多数接受的值必然被后一轮的多数派中至少一个节点"记住"，从而传递给后一轮的Proposer。如果Quorum=2，两个Quorum可以不交（{S1,S2}和{S3,S4}无交集），一轮接受的值可能在下一轮丢失→可能选出两个不同的值→一致性被破坏。如果Quorum=4，每个操作需要4个节点响应，可用性更差（任意2个节点故障则无法达成Quorum）。3就是n=5时的最优平衡点。')
    add_answer_block(body, '(2) 可以提出自己的值。原因是：S2和S3虽然之前Promise过5，但尚未Accept任何值。它们的Promise(10)回复中"已接受值"为空。其他回复也为空。Proposer收到的所有Promise中都没有已接受值，因此可以使用自己的值。⚠ 注意：如果S2或S3中任何一个已经Accept了值(5, v)，则回复会包含v，Proposer必须使用v！')
    add_answer_block(body, '(3) S2和S3可以接受Accept(10, "value_B")，因为10 > 它们之前Promise过的任何提案号（10 > 5）。获得S2、S3、S4、S5中的多数(≥3)接受后，"value_B"被选定。S1恢复后作为Learner，从其他节点学习到已选定的值"value_B"。Paxos保证了即使部分节点崩溃，只要多数派存活就能继续达成共识。S1的崩溃不影响安全性——这正是Paxos优于2PC的关键（2PC中协调器崩溃导致阻塞）。')

    # ╔══════════════════════════════════════════════════════════╗
    # ║  PART 3: MTTF 与可靠性计算                             ║
    # ╚══════════════════════════════════════════════════════════╝
    add_para(body, '', size=12, after=200)
    add_divider(body)
    add_heading(body, '第三部分：MTTF飞机问题与可靠性计算', level=1, size=36)
    add_para(body, '（第16章：容错与可靠性 | 含MTTF/MTTR/MTBF/Availability + RAID + NMR + 菊花链/全连接）', size=20, after=200)

    # ── 3.1 ──
    add_heading(body, '3.1 故障链条：Fault → Error → Failure', level=2)
    add_table(body,
        ['概念', '英文', '定义', '性质', '举例'],
        [
            ['故障', 'Fault', '可能导致问题的底层缺陷', '潜在原因，不一定暴露', '代码中的整数溢出漏洞'],
            ['错误', 'Error', '违反设计规范中不变量的状态或数据值', '可观察、可测量、可弥补', '变量取了一个异常大的值'],
            ['失效', 'Failure', '模块接口上未产生预期结果', '对该模块不可弥补', '服务返回了错误结果或崩溃'],
    ])
    add_para(body, '核心闭环关系：一个组件的失效 = 另一个(上层)组件的故障。这就是为什么需要分层容错——每层都要处理下层可能传来的错误。', bold=True, size=22, after=100)

    # ── 3.2 ──
    add_heading(body, '3.2 可靠性核心公式', level=2)
    add_para(body, '所有可靠性计算的基础——这些公式必须熟记：', size=22, after=60)

    add_formula(body, 'MTTF = (1/N) · Σᵢ₌₁ᴺ TTFᵢ            （平均失效时间）')
    add_formula(body, 'MTTR = (1/N) · Σᵢ₌₁ᴺ TTRᵢ            （平均修复时间）')
    add_formula(body, 'MTBF = MTTF + MTTR                        （平均故障间隔时间）')
    add_formula(body, 'Availability = MTTF / MTBF = MTTF / (MTTF + MTTR)')
    add_formula(body, 'R(t) = e^(-t/MTTF) = e^(-tλ)            （指数分布可靠性函数，λ = 1/MTTF）')

    add_para(body, 'N-nines 可用性速查：', bold=True, size=24, after=60)
    add_table(body,
        ['可用性等级', '每年故障时间', '每天故障时间', '典型应用'],
        [
            ['99% (2-nines)', '3.65 天', '14.4 分钟', '个人博客'],
            ['99.9% (3-nines)', '8.76 小时', '1.44 分钟', '企业内网服务'],
            ['99.99% (4-nines)', '52.56 分钟', '8.64 秒', '电商网站'],
            ['99.999% (5-nines)', '5.26 分钟', '0.86 秒', '电信级服务'],
            ['99.99999% (7-nines)', '3.15 秒', '0.0086 秒', '航天/军事系统'],
    ])

    # ── 3.3 飞机引擎 ──
    add_heading(body, '3.3 飞机引擎MTTF问题（必考计算题）', level=2)

    add_para(body, '【原题】', bold=True, size=24, after=60)
    add_para(body, '一架3引擎飞机需要至少2个引擎同时正常工作才能安全飞行。另一种方案是使用单引擎飞机。已知每个引擎的MTTF为6000小时（故障独立，服从指数分布）。请计算3引擎飞机的MTTF，并判断选择哪种飞机。', size=22, after=120)

    add_para(body, '【标准解析】', bold=True, size=24, after=60)
    add_para(body, '这个问题的关键在于理解"系统MTTF ≠ 组件MTTF"以及"冗余不一定提高可靠性"。详细计算如下：', size=22, after=80)

    add_para(body, '第一步：3引擎都正常运转 → 任一引擎首次故障', bold=True, size=22, after=40)
    add_para(body, '此时3个引擎同时运转，每个引擎的故障率为 λ = 1/6000 每小时。', size=22)
    add_para(body, '3个独立同分布指数随机变量的最小值的期望：', size=22)
    add_formula(body, 'E[min(T₁, T₂, T₃)] = 1/(3λ) = MTTF/3 = 6000/3 = 2000 小时')
    add_para(body, '解释：3个引擎"竞争谁先坏"，平均每2000小时就有一个引擎出故障。', size=22, after=60)

    add_para(body, '第二步：第1个引擎故障后 → 第2个引擎故障', bold=True, size=22, after=40)
    add_para(body, '此时剩余2个引擎，飞机依靠这2个引擎继续飞行。任何1个再故障，飞机就失效了。', size=22)
    add_para(body, '2个独立同分布指数随机变量的最小值的期望：', size=22)
    add_formula(body, 'E[min(Tᵢ, Tⱼ)] = 1/(2λ) = MTTF/2 = 6000/2 = 3000 小时')
    add_para(body, '注意：指数分布的无记忆性( memoryless property )保证了"已经运转了2000小时的引擎，剩余寿命的分布与全新引擎相同"——这是故障独立+指数分布假设的关键推论！', size=22, after=60)

    add_para(body, '第三步：3引擎飞机的总MTTF', bold=True, size=22, after=40)
    add_formula(body, 'MTTF₃ = MTTF₁ + MTTF₂ = 2000 + 3000 = 5000 小时')
    add_para(body, '第四步：与单引擎飞机比较', bold=True, size=22, after=40)
    add_formula(body, 'MTTF₁ = 6000 小时 > MTTF₃ = 5000 小时')

    add_answer_block(body, '结论：3引擎飞机的MTTF (5000小时) 低于单引擎飞机 (6000小时)。选择单引擎飞机！（只要单个引擎能维持飞行。）这揭示了一个反直觉的事实：增加冗余不一定提升系统可靠性——因为更多组件意味着更多的潜在故障点，第一次故障来得更早。')

    add_para(body, '更一般的分析（NMR, N-Modular Redundancy）：', bold=True, size=24, after=60)
    add_table(body,
        ['方案', '要求', 'MTTF', '是否优于单引擎'],
        [
            ['1引擎', '1/1 正常', '6000', '基准'],
            ['2引擎', '2/2 正常', '6000/2 = 3000', '✗ 更差'],
            ['3引擎', '2/3 正常', '6000/3 + 6000/2 = 5000', '✗ 更差'],
            ['4引擎', '3/4 正常', '6000/4 + 6000/3 + 6000/2 = 6500', '✓ 更好！'],
            ['4引擎', '2/4 正常', '6000/4 + 6000/3 + 6000/2 = 6500', '✓ 更好！'],
    ])
    add_para(body, '只有当n足够大且所需正常数比例合理时，NMR才能超过单一组件。对于3引擎需2正常的配置(2-of-3)，增加的一个引擎带来的"多一个故障点"的负面效应恰好超过了"多一个容错"的正面效应。工程启示：冗余需要定量分析，不能凭直觉。', size=22, after=120)

    # ── 3.4 ──
    add_heading(body, '3.4 菊花链 vs 全连接网络（可靠性拓扑计算）', level=2)

    add_para(body, '这是课程作业/考试中出现的经典计算题型，考察不同拓扑结构对系统可靠性的影响。', size=22, after=60)

    add_para(body, '【通用公式】', bold=True, size=24, after=60)
    add_para(body, '设每条链路独立的故障概率为 p，正常概率为 (1-p)。', size=22, after=40)
    add_formula(body, '菊花链(n个节点, n−1条链路):  P_连通 = (1−p)^(n−1)')
    add_formula(body, '全连接(3个节点, 3条链路):  P_连通 = 1 − [3(1−p)p² + p³] = (1−p)²(1+2p)')

    add_para(body, '【数值对比案例】', bold=True, size=24, after=60)
    add_para(body, '政府预算有限，需在以下方案中选择：', size=22, after=40)
    add_bullet(body, '方案A：菊花链，p = 0.000001（高质量链路，但只有2条）')
    add_bullet(body, '方案B：全连接，p = 0.0001（普通质量链路，但有3条冗余）')

    add_para(body, '计算：', size=22, after=40)
    add_formula(body, 'P_A = (1 − 0.000001)² = 0.999999² ≈ 0.999998000001')
    add_formula(body, 'P_B = (1 − 0.0001)² × (1 + 2×0.0001) = 0.9999² × 1.0002 ≈ 0.99999999')
    add_answer_block(body, '方案B(全连接)的连通概率(≈0.99999999) > 方案A(菊花链)(≈0.999998)。尽管全连接每条链路的故障概率是菊花链的100倍(0.0001 vs 0.000001)，但全连接拓扑的冗余性(三角形中任意2条边即可连通所有节点)弥补了链路质量的劣势。这完美说明了拓扑结构在可靠性设计中的重要性——冗余拓扑比高质量组件更有效。')

    # ── 3.5 ──
    add_heading(body, '3.5 超级二极管习题（并联故障模型）', level=2)
    add_para(body, '4个二极管组成"超级二极管"。每个二极管在Δt内发生短路的概率为0.01%(=0.0001)，且故障相互独立。', size=22, after=60)
    add_para(body, '分析：短路是并联故障模式——任何一个二极管短路，等效于整体短路（因为电流会走短路路径）。所以超级二极管在Δt内短路 = 至少一个二极管短路。', size=22, after=40)
    add_formula(body, 'P(短路) = 1 − P(全部正常) = 1 − (1−0.0001)⁴')
    add_formula(body, '≈ 1 − 0.9999⁴ ≈ 1 − 0.99960006 = 0.00039994 ≈ 0.04%')
    add_formula(body, '小概率近似：P ≈ 4 × 0.0001 = 0.04% （当p很小时，1−(1−p)ⁿ ≈ np）')
    add_para(body, '如果Δt翻倍为2Δt：单个二极管P₂ ≈ 2×0.0001 = 0.0002；超级二极管P₂ ≈ 4×0.0002 = 0.08%。', size=22, after=80)
    add_para(body, '故障模式对比：', bold=True, size=24, after=60)
    add_table(body,
        ['故障模式', '系统失效条件', 'P(系统失效) ≈ n×p', '例题'],
        [
            ['短路型(并联失效)', '任一组件短路→整体短路', 'n×p (近似)', '超级二极管'],
            ['断路型(串联失效)', '所有组件都通路才正常', '1−(1−p)ⁿ ≈ n×p (近似)', '菊花链网络'],
            ['k-of-n型(NMR)', '至少k个组件正常', '需分阶段计算', '飞机引擎(2-of-3)'],
    ])

    # ── 3.6 RAID ──
    add_heading(body, '3.6 RAID 可靠性分析（磁盘容错的分层设计）', level=2)

    add_para(body, 'RAID作为"磁盘容错分层设计"的经典案例，在考试中可能结合以下角度考察：', size=22, after=60)

    add_table(body,
        ['RAID级别', '容错能力', '可用容量', '数据丢失条件', '恢复方式'],
        [
            ['RAID 0', '无', '100%', '任一盘坏→全丢', '无法恢复'],
            ['RAID 1', '1盘', '50%', '所有镜像盘同时坏', '从镜像盘复制'],
            ['RAID 5', '1盘', '(n−1)/n', '同时坏≥2盘', 'XOR恢复: Dₓ=P⊕D₁⊕...⊕Dₓ₋₁⊕Dₓ₊₁⊕...⊕Dₙ'],
            ['RAID 6', '2盘', '(n−2)/n', '同时坏≥3盘', 'P+Q双校验联立方程恢复'],
    ])

    add_para(body, 'RAID 4 vs RAID 5 的写瓶颈分析：', bold=True, size=24, after=60)
    add_para(body, 'RAID 4使用专用校验盘，每次写操作都必须更新校验盘。如果有10块数据盘，每写入1个数据块需要：', size=22, after=40)
    add_bullet(body, '1次读数据盘的旧数据 + 1次读校验盘的旧校验 + 1次写新数据 + 1次写新校验 = 4次I/O')
    add_bullet(body, '校验盘需处理所有写操作的更新 → 校验盘成为写瓶颈（每次写请求都在同一块盘上排队）')
    add_para(body, 'RAID 5将校验信息分散到所有磁盘上，写请求均匀分布在多块磁盘，消除了校验盘的写瓶颈。', size=22, after=80)

    add_para(body, 'RAID不能解决的问题（考试重点）：', bold=True, size=24, after=60)
    add_bullet(body, '不能应对OS崩溃导致的不完整写入（需要日志/事务机制保证原子性）')
    add_bullet(body, '不能应对所有副本同时损坏（需要异地容灾/备份）')
    add_bullet(body, '不能应对写操作的原子性问题（多块盘的部分写入在崩溃后处于不确定状态）')

    # ── 3.7 综合模拟 ──
    add_heading(body, '3.7 MTTF与可靠性综合模拟题', level=2)

    add_para(body, '【模拟题5】（12分）MTTF综合计算', bold=True, size=24, after=60)
    add_para(body, '某数据中心有1000台服务器，每台服务器的MTTF为50000小时(约5.7年)，MTTR为4小时。故障相互独立且服从指数分布。请回答：', size=22, after=80)
    add_para(body, '(1) (3分) 单台服务器的可用性是多少？达到几-nines？', bold=True, size=22, after=40)
    add_para(body, '(2) (3分) 整个数据中心在任意时刻至少有1台服务器处于故障状态的概率是多少？', bold=True, size=22, after=40)
    add_para(body, '(3) (3分) 假设每台服务器故障导致每天损失1000元。数据中心管理员在考虑两种方案：A)将MTTR从4小时缩短到1小时(需要增加运维人员，年成本50万)；B)将MTTF从50000小时提升到60000小时(需要购买更高质量的服务器，年成本200万)。哪种方案从可靠性+经济角度更合理？', bold=True, size=22, after=40)
    add_para(body, '(4) (3分) 如果要求数据中心整体可用性达到5-nines (99.999%)，最多能容忍MTTR为多少小时？（假设MTTF不变的条件下）', bold=True, size=22, after=120)

    add_answer_block(body, '(1) Availability = MTTF/(MTTF+MTTR) = 50000/50004 ≈ 99.992%。介于4-nines(99.99%)和5-nines(99.999%)之间，约4.08个nines。每年故障时间 ≈ 8760×(1−0.99992) ≈ 0.70小时 ≈ 42分钟。')
    add_answer_block(body, '(2) P(某台服务器故障) = MTTR/(MTTF+MTTR) = 4/50004 ≈ 8×10⁻⁵。P(至少1台故障) = 1 − P(全部正常) = 1 − (1−8×10⁻⁵)¹⁰⁰⁰ ≈ 1 − e^(−1000×8×10⁻⁵) = 1 − e^(−0.08) ≈ 1 − 0.923 = 7.68%。平均每时每刻约80台服务器在故障状态。')
    add_answer_block(body, '(3) 方案A：可用性从99.992%提升到50000/50001≈99.998%，故障时间从42分钟/年降到5.3分钟/年，减少损失约37分钟×1000元×1000台/60≈62万元/年，年成本50万，ROI约24%——可行。方案B：可用性提升到60000/60004≈99.9933%，仅从4.08个nines提升到4.17，故障时间从42分钟降到35分钟，减少损失约7×1000×1000/60≈12万元/年，但年成本200万——ROI极低。方案A更合理，因为缩短修复时间(MTTR)比延长无故障时间(MTTF)更有性价比。这体现了课程的重要工程判断：并非一味追求最长MTTF，而是在MTTF和MTTR之间找到最优的可用性/成本平衡点。')
    add_answer_block(body, '(4) 5-nines = 99.999% → MTBF = MTTF/0.99999 = 50000/0.99999 ≈ 50000.5小时 → MTTR = MTBF − MTTF = 0.5小时 = 30分钟。即每台服务器的修复时间必须控制在30分钟以内。实际上对于1000台服务器的规模，这个要求极为严苛——需要高度自动化的故障检测和恢复机制。')

    add_divider(body)

    add_para(body, '【模拟题6】（8分）菊花链与全连接 + 超级二极管', bold=True, size=24, after=60)
    add_para(body, '(1) (4分) 5个建筑物以菊花链连接，每条链路故障概率p=0.01且独立。求所有建筑物连通的概率。如果改为"每对相邻建筑之间有2条并行冗余链路"(单链路p=0.01)，连通概率变为多少？', bold=True, size=22, after=40)
    add_para(body, '(2) (4分) 某系统由5个串联组件组成，每个组件的可靠性R=0.99。为提高系统可靠性，工程师建议在每个组件上并联一个相同的备用组件（并联意味着同一位置2个组件至少1个正常即为该位置正常）。求：(a)原系统的可靠性；(b)增加并联后的系统可靠性；(c)并联方案将可靠性从多少提到了多少？', bold=True, size=22, after=120)

    add_answer_block(body, '(1) 菊花链(n=5, 4条链路)：P = (1−0.01)⁴ = 0.99⁴ ≈ 0.9606。并行冗余(每组2条并行链路, 4组)：每组连通的概率 = 1 − 0.01² = 0.9999。4组串联：P = 0.9999⁴ ≈ 0.9996。从96.06%提升到99.96%！')
    add_answer_block(body, '(2a) 原系统(5串联)：P = 0.99⁵ ≈ 0.9510。(2b) 并联后每个位置可靠性 = 1−(1−0.99)² = 1−0.0001 = 0.9999。系统可靠性 = 0.9999⁵ ≈ 0.9995。(2c) 从95.10%提升到99.95%。失效概率从~5%降到~0.05%，降低了约100倍！这体现了并联冗余对串联系统可靠性的巨大提升——每增加一个并联备用，该位置的失效概率从p变成p²。')

    # ── Appendix ──
    add_para(body, '', size=12, after=200)
    add_divider(body)
    add_heading(body, '附录：三部分核心公式速查', level=1, size=32)

    add_table(body,
        ['部分', '公式', '含义'],
        [
            ['堆内存', 'T_avg = h·T_fast + (1−h)·T_slow', '缓存: 快/慢路径平均时延'],
            ['堆内存', '批处理: n(f+v) → f+n·v', '批处理收益: 摊销固定开销f'],
            ['堆内存', '串行吞吐率 = 1/时延', '串行处理下吞吐率上限'],
            ['分布式', 'n(2PC) ≥ 1 (100%)', '2PC需要100%参与者同意'],
            ['分布式', 'n(Paxos) > 2f (Quorum)', 'Paxos需要多数派(n/2+1)同意'],
            ['分布式', 'OM(m): n ≥ 3m+1', '拜占庭口头消息需3m+1个将军'],
            ['分布式', 'SM(m): n ≥ m+2', '拜占庭签名消息只需m+2个将军'],
            ['可靠性', 'MTBF = MTTF + MTTR', '平均故障间隔'],
            ['可靠性', 'A = MTTF/(MTTF+MTTR)', '可用性'],
            ['可靠性', 'R(t) = e^(−t/MTTF)', '指数可靠性函数'],
            ['可靠性', 'P_菊花链 = (1−p)^(n−1)', 'n节点菊花链连通概率'],
            ['可靠性', 'P_全连接 = (1−p)²(1+2p)', '3节点全连接连通概率'],
            ['可靠性', 'M-of-N 需逐阶段计算MTTF', 'NMR: 不能直接套用单组件MTTF'],
    ])

    # ── END ──
    add_para(body, '', size=12, after=100)
    add_divider(body)
    add_para(body, '祝考试顺利！', bold=True, size=28, align='center', after=120)
    add_para(body, '本文档覆盖：堆内存优化设计方案(第14-15章)、分布式一致性问题(第19-20章)、MTTF与可靠性计算(第16章)。所有模拟题均参考了课件习题风格、课程核心概念和课堂讨论重点。', size=20, align='center', after=200)

    # Section properties
    sectPr = SubElement(body, w_tag('sectPr'))
    pgSz = SubElement(sectPr, w_tag('pgSz'))
    pgSz.set(w_tag('w'), '11906'); pgSz.set(w_tag('h'), '16838')
    pgMar = SubElement(sectPr, w_tag('pgMar'))
    for a, v in [('top','1440'),('right','1440'),('bottom','1440'),('left','1440'),('header','720'),('footer','720')]:
        pgMar.set(w_tag(a), v)

    return tostring(root, encoding='utf-8', xml_declaration=True)


# ── Build ─────────────────────────────────────────────────────
def build_docx(output_path):
    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('[Content_Types].xml', make_content_types_xml())
        zf.writestr('_rels/.rels', make_rels_xml())
        zf.writestr('word/_rels/document.xml.rels', make_doc_rels_xml())
        zf.writestr('word/styles.xml', make_styles_xml())
        zf.writestr('word/document.xml', make_document_xml())

if __name__ == '__main__':
    base = r'd:\计算机系统工程'
    output_path = os.path.join(base, '计算机系统工程-堆内存优化+分布式一致性+MTTF.docx')
    print('Building comprehensive topics document...')
    build_docx(output_path)
    print(f'Done! Output: {output_path}')
