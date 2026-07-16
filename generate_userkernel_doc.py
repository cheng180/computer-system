#!/usr/bin/env python3
"""Generate exam review Word document: 用户态/内核态 考题设计专题
Covers: privilege levels, system calls, context switching, page faults,
        KPTI/Spectre, micro vs monolithic kernel, x86 read-modify-write problem.
"""

import zipfile, os
from xml.etree.ElementTree import Element, SubElement, tostring, register_namespace

NSMAP = {
    'w':  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r':  'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
for prefix, uri in NSMAP.items():
    register_namespace(prefix, uri)
W = NSMAP['w']

def w_tag(tag):
    return f'{{{W}}}{tag}'

# ── XML infrastructure ────────────────────────────────────────
def make_content_types_xml():
    root = Element('{http://schemas.openxmlformats.org/package/2006/content-types}Types')
    for ext, ct in [('rels','application/vnd.openxmlformats-package.relationships+xml'),('xml','application/xml')]:
        d=SubElement(root,'Default'); d.set('Extension',ext); d.set('ContentType',ct)
    ov=SubElement(root,'Override'); ov.set('PartName','/word/document.xml')
    ov.set('ContentType','application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
    ov2=SubElement(root,'Override'); ov2.set('PartName','/word/styles.xml')
    ov2.set('ContentType','application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml')
    return tostring(root, encoding='utf-8', xml_declaration=True)

def make_rels_xml():
    root = Element('{http://schemas.openxmlformats.org/package/2006/relationships}Relationships')
    rel=SubElement(root,'Relationship'); rel.set('Id','rId1')
    rel.set('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument')
    rel.set('Target','word/document.xml')
    return tostring(root, encoding='utf-8', xml_declaration=True)

def make_doc_rels_xml():
    root = Element('{http://schemas.openxmlformats.org/package/2006/relationships}Relationships')
    rel=SubElement(root,'Relationship'); rel.set('Id','rId1')
    rel.set('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles')
    rel.set('Target','styles.xml')
    return tostring(root, encoding='utf-8', xml_declaration=True)

def make_styles_xml():
    root = Element(w_tag('styles'))
    dd=SubElement(root,w_tag('docDefaults'))
    rpd=SubElement(dd,w_tag('rPrDefault')); rp=SubElement(rpd,w_tag('rPr'))
    for tn,tv in [('sz','22'),('szCs','22')]:
        e=SubElement(rp,w_tag(tn)); e.set(w_tag('val'),tv)
    rf=SubElement(rp,w_tag('rFonts'))
    for a in ['ascii','hAnsi','eastAsia','cs']: rf.set(w_tag(a),'等线')
    ppd=SubElement(dd,w_tag('pPrDefault')); pp=SubElement(ppd,w_tag('pPr'))
    sp=SubElement(pp,w_tag('spacing'))
    for a,v in [('after','120'),('line','360'),('lineRule','auto')]: sp.set(w_tag(a),v)
    lp=SubElement(root,w_tag('style')); lp.set(w_tag('type'),'paragraph'); lp.set(w_tag('styleId'),'ListParagraph')
    lpn=SubElement(lp,w_tag('name')); lpn.set(w_tag('val'),'List Paragraph')
    lpp=SubElement(lp,w_tag('pPr')); lpi=SubElement(lpp,w_tag('ind')); lpi.set(w_tag('left'),'720')
    tg=SubElement(root,w_tag('style')); tg.set(w_tag('type'),'table'); tg.set(w_tag('styleId'),'TableGrid')
    tgn=SubElement(tg,w_tag('name')); tgn.set(w_tag('val'),'Table Grid')
    return tostring(root, encoding='utf-8', xml_declaration=True)

# ── Content helpers ───────────────────────────────────────────
def add_run(p, text, bold=False, size=None, font=None, color=None):
    r=SubElement(p,w_tag('r')); rPr=SubElement(r,w_tag('rPr'))
    if bold: SubElement(rPr,w_tag('b'))
    if size:
        for tn in ['sz','szCs']:
            e=SubElement(rPr,w_tag(tn)); e.set(w_tag('val'),str(size))
    if font:
        rf=SubElement(rPr,w_tag('rFonts'))
        for a in ['ascii','hAnsi','eastAsia','cs']: rf.set(w_tag(a),font)
    if color:
        c=SubElement(rPr,w_tag('color')); c.set(w_tag('val'),color)
    t=SubElement(r,w_tag('t'))
    t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
    t.text=text
    return r

def add_para(body, text='', bold=False, size=22, align=None, after=120, font='等线'):
    p=SubElement(body,w_tag('p'))
    pPr=SubElement(p,w_tag('pPr'))
    if align:
        jc=SubElement(pPr,w_tag('jc')); jc.set(w_tag('val'),align)
    sp=SubElement(pPr,w_tag('spacing'))
    for a,v in [('after',str(after)),('line','360'),('lineRule','auto')]: sp.set(w_tag(a),v)
    if text: add_run(p, text, bold=bold, size=size, font=font)
    return p

def add_heading(body, text, level=1, size=None):
    sizes={1:32,2:28,3:26}
    p=add_para(body, text, bold=True, size=size or sizes.get(level,24), after=80)
    pPr=p.find(w_tag('pPr'))
    ol=SubElement(pPr,w_tag('outlineLvl')); ol.set(w_tag('val'),str(level-1))
    return p

def add_bullet(body, text, size=22):
    p=SubElement(body,w_tag('p'))
    pPr=SubElement(p,w_tag('pPr'))
    ps=SubElement(pPr,w_tag('pStyle')); ps.set(w_tag('val'),'ListParagraph')
    np=SubElement(pPr,w_tag('numPr'))
    il=SubElement(np,w_tag('ilvl')); il.set(w_tag('val'),'0')
    ni=SubElement(np,w_tag('numId')); ni.set(w_tag('val'),'1')
    sp=SubElement(pPr,w_tag('spacing'))
    for a,v in [('after','60'),('line','340'),('lineRule','auto')]: sp.set(w_tag(a),v)
    if '**' in text:
        parts=text.split('**')
        for i,part in enumerate(parts):
            if part: add_run(p, part, bold=(i%2==1), size=size, font='等线')
    else:
        add_run(p, text, size=size, font='等线')
    return p

def add_formula(body, text, size=22):
    p=add_para(body,'',size=size,after=80,align='center',font='Times New Roman')
    for r in p.findall(w_tag('r')): p.remove(r)
    add_run(p, text, size=size, font='Times New Roman')
    return p

def add_table(body, headers, rows):
    tbl=SubElement(body,w_tag('tbl'))
    tblPr=SubElement(tbl,w_tag('tblPr'))
    ts=SubElement(tblPr,w_tag('tblStyle')); ts.set(w_tag('val'),'TableGrid')
    tw=SubElement(tblPr,w_tag('tblW')); tw.set(w_tag('w'),'5000'); tw.set(w_tag('type'),'pct')
    tb=SubElement(tblPr,w_tag('tblBorders'))
    for bn in ['top','left','bottom','right','insideH','insideV']:
        b=SubElement(tb,w_tag(bn))
        for a,v in [('val','single'),('sz','4'),('space','0'),('color','000000')]: b.set(w_tag(a),v)
    tr=SubElement(tbl,w_tag('tr'))
    for h in headers:
        tc=SubElement(tr,w_tag('tc')); tcp=SubElement(tc,w_tag('tcPr'))
        sh=SubElement(tcp,w_tag('shd'))
        for a,v in [('val','clear'),('color','auto'),('fill','2F5496')]: sh.set(w_tag(a),v)
        p=SubElement(tc,w_tag('p')); pp=SubElement(p,w_tag('pPr'))
        jc=SubElement(pp,w_tag('jc')); jc.set(w_tag('val'),'center')
        add_run(p,h,bold=True,size=20,color='FFFFFF')
    for i,row in enumerate(rows):
        tr=SubElement(tbl,w_tag('tr'))
        for ct in row:
            tc=SubElement(tr,w_tag('tc')); tcp=SubElement(tc,w_tag('tcPr'))
            if i%2==1:
                sh=SubElement(tcp,w_tag('shd'))
                for a,v in [('val','clear'),('color','auto'),('fill','D6E4F0')]: sh.set(w_tag(a),v)
            p=SubElement(tc,w_tag('p')); pp=SubElement(p,w_tag('pPr'))
            jc=SubElement(pp,w_tag('jc')); jc.set(w_tag('val'),'center')
            add_run(p,str(ct),size=20)
    add_para(body,'',size=12,after=60)
    return tbl

def add_divider(body):
    add_para(body,'━'*50,size=16,align='center',after=100)

def add_answer(body, text, size=22):
    p=SubElement(body,w_tag('p'))
    pPr=SubElement(p,w_tag('pPr'))
    sp=SubElement(pPr,w_tag('spacing'))
    for a,v in [('after','80'),('line','360'),('lineRule','auto')]: sp.set(w_tag(a),v)
    sh=SubElement(pPr,w_tag('shd'))
    for a,v in [('val','clear'),('color','auto'),('fill','FFF2CC')]: sh.set(w_tag(a),v)
    add_run(p, text, size=size, font='等线')
    return p


# ═══════════════════════════════════════════════════════════════
# MAIN DOCUMENT
# ═══════════════════════════════════════════════════════════════
def make_document_xml():
    root = Element(w_tag('document'))
    body = SubElement(root, w_tag('body'))

    # ── TITLE ──
    add_para(body,'',size=12,after=60)
    add_para(body,'计算机系统工程 — 期末考题设计专题',bold=True,size=36,align='center',after=60)
    add_para(body,'用户态/内核态 —— 考题出题思路与全题型覆盖',bold=True,size=28,align='center',after=120)
    add_para(body,'基于课件第7-10章（虚拟化、虚拟内存、虚拟处理器）及第21-22章（安全）',size=20,align='center',after=60)
    add_para(body,'2026年7月',size=20,align='center',after=200)
    add_divider(body)

    # ═══════════════════════════════════════════════════════════
    # SECTION 1: 知识体系全景图
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '一、用户态/内核态知识体系全景图', level=1, size=36)
    add_para(body, '在计算机系统工程课程中，"用户态/内核态"不是孤立的一个知识点，而是贯穿虚拟化、性能、安全、原子性等多个章节的核心概念。理解它需要建立以下知识网络：',size=22,after=100)

    add_table(body,
        ['知识层次', '核心概念', '关联章节', '考试角色'],
        [
            ['基础层：特权分级', '内核态(高特权级) vs 用户态(低特权级)；CPU特权级(Ring 0-3)；段寄存器访问权限', '第7章 虚拟化', '概念题、填空题'],
            ['机制层：切换与陷入', '系统调用(SVC)；门(Gate)机制；中断/异常/trap区别；SVC时禁止中断保证原子性', '第9章 虚拟内存', '简答题、机制描述题'],
            ['设计层：内核架构', '宏内核 vs 微内核；IPC通信；模块化与隔离；间接层设计', '第7章 虚拟化', '论述题、设计分析题'],
            ['性能层：上下文切换', '线程切换(yield)：保存SP/PC/PMAR→调度→派发；TLB flush；Cache pollution', '第10章 虚拟处理器', '计算题、性能分析题'],
            ['故障层：缺页处理', 'Page Fault→从磁盘载入→指令重启动；x86 Read-Modify-Write问题；精确异常', '第9章 虚拟内存', '综合题、案例分析题'],
            ['安全层：隔离突破', 'Meltdown/Spectre跨特权级攻击；KPTI页表隔离；ROP利用syscall gadget', '第21-22章 安全', '论述题、安全分析题'],
    ])

    # ═══════════════════════════════════════════════════════════
    # SECTION 2: 基础知识
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '二、核心知识点梳理', level=1, size=36)

    add_heading(body, '2.1 特权级架构', level=2)
    add_para(body, '现代CPU通过特权级（Privilege Level / Ring）实现硬件强制隔离。x86架构定义了4个特权级（Ring 0-3），但大多数操作系统只使用Ring 0（内核态）和Ring 3（用户态）。',size=22,after=80)

    add_table(body,
        ['维度', '内核态 (Kernel Mode)', '用户态 (User Mode)'],
        [
            ['CPU Ring级别', 'Ring 0', 'Ring 3'],
            ['内存访问', '可访问所有内存（包括内核空间和用户空间）', '只能访问用户空间（通过页表U/S位限制）'],
            ['特权指令', '可执行所有指令（如HLT, IN/OUT, 写CR3等）', '禁止执行特权指令（触发General Protection Fault）'],
            ['段寄存器', '可以访问内存段寄存器', '只能访问其他通用寄存器'],
            ['页表访问', '可修改页表（CR3寄存器）', '不可直接修改页表'],
            ['I/O访问', '可直接访问I/O端口', '需要通过系统调用请求内核代理'],
    ])

    add_heading(body, '2.2 系统调用（SVC）—— 用户到内核的唯一合法通道', level=2)
    add_para(body, '系统调用是用户态程序请求内核服务的唯一合法机制。它不是普通的函数调用——它是一次受控的特权级提升。',size=22,after=60)

    add_para(body, '系统调用完整流程（以x86-64 Linux为例）：',bold=True,size=24,after=60)
    add_bullet(body, '**Step 1: 参数准备** — 用户程序将系统调用号放入RAX寄存器，参数放入RDI/RSI/RDX等寄存器')
    add_bullet(body, '**Step 2: 触发陷入** — 执行`syscall`指令（x86-64）或`int 0x80`（x86-32），CPU硬件自动完成：')
    add_bullet(body, '    → 从MSR寄存器加载内核栈指针(RSP)和入口地址(RIP)')
    add_bullet(body, '    → 保存用户态RIP、RFLAGS到内核栈')
    add_bullet(body, '    → 切换到Ring 0（内核态）')
    add_bullet(body, '**Step 3: 内核处理** — 入口函数根据RAX中的系统调用号查表(sys_call_table)，跳转到对应处理函数')
    add_bullet(body, '**Step 4: 执行服务** — 内核验证参数合法性，执行实际服务（如read/write/open）')
    add_bullet(body, '**Step 5: 返回用户态** — 执行`sysret`指令，CPU自动恢复用户态RIP和RFLAGS，切换回Ring 3')

    add_para(body, '关键原子性保证（课程核心概念）：',bold=True,size=24,after=60)
    add_answer(body, 'SVC执行期间CPU自动禁止可屏蔽中断。这保证了系统调用的入口和出口是原子的（All-or-Nothing），即Before-or-After语义——其他代码要么看到系统调用完全未开始的状态，要么看到完全完成的状态，不会看到"执行了一半"的中间状态。这是课程中"原子性(Atomicity)"概念在硬件层面的体现。')

    add_heading(body, '2.3 宏内核 vs 微内核 —— 设计哲学之争', level=2)
    add_table(body,
        ['对比维度', '宏内核 (Monolithic)', '微内核 (Microkernel)'],
        [
            ['内核包含', '文件系统、设备驱动、网络协议栈等全部在内核态', '仅最少功能：IPC、调度、地址空间管理'],
            ['通信方式', '函数调用（同一地址空间，快）', 'IPC消息传递（跨地址空间，慢）'],
            ['用户态服务', '几乎没有', '文件系统、设备驱动等都作为用户态服务进程'],
            ['收益', '高性能（无IPC开销）', '简单、形式化可证明安全；模块化更好'],
            ['代价', '不够灵活；一个驱动崩溃可能拖垮整个系统', 'IPC是最大开销；性能通常不如宏内核'],
            ['代表性OS', 'Linux, Windows (混合), BSD', 'MINIX, QNX, seL4, GNU Hurd'],
    ])
    add_para(body,'课程关联：微内核的设计体现了"模块化+强隔离"和"Keep It Simple"的设计原则。将尽可能多的功能移出内核——从内核态变为用户态——减少了Trusted Computing Base(TCB)，提高了安全性和可验证性。代价是IPC性能开销，这恰恰是"每个设计决策都有trade-off"的体现。',size=22,after=100)

    add_heading(body, '2.4 上下文切换 —— 性能瓶颈的重要来源', level=2)
    add_para(body, '线程切换（yield）的三步流程（从线程层进入处理器层）：',size=22,after=60)
    add_bullet(body, '**① 保存(Save)**：保存当前线程的ID、SP(栈指针)、PC(程序计数器)、PMAR(页表基址寄存器)到线程表')
    add_bullet(body, '**② 调度(Schedule)**：调度器在线程表中选择下一个runnable状态的线程')
    add_bullet(body, '**③ 派发(Dispatch)**：从线程表载入新线程的状态到CPU寄存器')

    add_para(body,'上下文切换的真实成本（考试计算题素材）：',bold=True,size=24,after=60)
    add_table(body,
        ['开销项', '大致耗时', '说明'],
        [
            ['保存/恢复寄存器', '~50-100 cycles', '通用寄存器+RFLAGS+段寄存器'],
            ['切换页表(写CR3)', '~100-200 cycles', '如果使用PCID可减少TLB flush'],
            ['TLB flush', '~数百到数千cycles', '每次CR3写入导致TLB全部失效，后续访存需重新填充'],
            ['Cache pollution', '~微妙到毫秒级', '新线程的数据/指令替换原线程的L1/L2/L3 cache内容'],
            ['调度器开销', '~数百cycles', '查找下一个可运行线程的算法开销'],
            ['总计', '~1-5 μs (用户线程)', '如果涉及内核切换，加上syscall开销，可能更长'],
    ])
    add_para(body,'这直接联系到Toastac-25问题2——线程数过多时，上下文切换开销超过实际计算时间，导致"thrashing(抖动)"：系统将大量时间花在切换本身上，利用率虽高但吞吐率为零。',size=22,after=100)

    add_heading(body, '2.5 KPTI — 当安全需求打破性能假设', level=2)
    add_para(body, 'KPTI (Kernel Page-Table Isolation) 是Meltdown/Spectre漏洞的核心缓解措施，也是"性能vs安全"trade-off的经典案例。',size=22,after=60)

    add_para(body,'传统设计 vs KPTI：',bold=True,size=24,after=60)
    add_table(body,
        ['', '传统设计（优化性能）', 'KPTI设计（保障安全）'],
        [
            ['内核映射', '用户页表中包含完整内核空间映射', '用户页表中仅保留最少的内核入口代码'],
            ['syscall切换', '仅切换Ring级别，不切换页表', '切换Ring级别+切换页表（写CR3→TLB全部flush）'],
            ['TLB使用', '用户态和内核态共享TLB条目', '用户态和内核态的TLB被隔离开'],
            ['性能影响', '基准(0%)', 'syscall-heavy负载下降5-30%'],
            ['安全效果', 'Meltdown可读取任意内核内存', 'Meltdown无法读取内核内存'],
    ])
    add_para(body,'Spectre绕过用户态/内核态隔离的本质：CPU的推测执行不检查特权级——推测路径可以读取内核内存，并在回退前通过缓存侧信道泄露信息。这说明硬件层面的隔离是"架构级"的而非"微架构级"的。KPTI通过在软件层面额外隔离页表来弥补这一硬件缺陷。',size=22,after=100)

    # ═══════════════════════════════════════════════════════════
    # SECTION 3: 考题设计
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '三、考题设计：七种题型及完整示例', level=1, size=36)
    add_para(body,'以下每道题均按照课件风格设计，标注了分值、考察知识点、难度，并提供完整参考答案。',size=22,after=100)

    # ── 3.1 选择题 ──
    add_heading(body, '题型一：单选题（概念辨析）', level=2)

    add_para(body,'【例题1】(2分) 关于用户态和内核态，以下说法正确的是？',bold=True,size=22,after=60)
    add_para(body,'A. 用户态程序可以通过函数调用直接进入内核态',size=22,after=20)
    add_para(body,'B. 内核态代码可以访问任意内存地址，包括用户空间的地址',size=22,after=20)
    add_para(body,'C. 系统调用过程中CPU处于用户态',size=22,after=20)
    add_para(body,'D. 内核态和用户态的切换不涉及页表的切换',size=22,after=80)
    add_answer(body,'正确答案：B。解析：A错误——用户态必须通过系统调用(SVC/syscall)或异常/中断才能进入内核态，不能直接函数调用。B正确——内核态拥有最高特权级，可以访问包括用户空间在内的所有内存（这也是copy_from_user/copy_to_user存在的原因）。C错误——系统调用执行期间CPU处于内核态(Ring 0)。D错误——如果使用了KPTI或不同的进程上下文，页表可能需要切换。')

    add_para(body,'【例题2】(2分) 系统调用(SVC)执行时，CPU自动禁止中断。这保证了什么？',bold=True,size=22,after=60)
    add_para(body,'A. 隔离性 (Isolation)',size=22,after=20)
    add_para(body,'B. 持久性 (Durability)',size=22,after=20)
    add_para(body,'C. 原子性 (Atomicity) —— Before-or-After语义',size=22,after=20)
    add_para(body,'D. 一致性 (Consistency)',size=22,after=80)
    add_answer(body,'正确答案：C。解析：SVC禁止中断保证了系统调用的入口操作是不可分割的——你看到的状态要么是SVC之前（用户态），要么是SVC之后（内核态正确设置了上下文），不会看到中间状态。这实现了"All-or-Nothing"的原子性语义。')

    # ── 3.2 填空题 ──
    add_heading(body, '题型二：填空题（关键术语和流程）', level=2)

    add_para(body,'【例题3】(4分，每空1分) 完成以下关于系统调用流程的描述：',bold=True,size=22,after=80)
    add_para(body,'用户程序将系统调用号放入 (1)______ 寄存器，参数放入通用寄存器。执行 (2)______ 指令后，CPU自动切换到 (3)______ 态，并跳转到内核入口函数。内核根据系统调用号查表分发到对应的处理函数。执行完成后通过 (4)______ 指令返回用户态。',size=22,after=100)
    add_answer(body,'答案：(1) RAX (或 EAX)； (2) syscall (x86-64) / int 0x80 (x86-32) / SVC； (3) 内核； (4) sysret (x86-64) / iret (x86-32)。考察点：系统调用的基本机制和关键寄存器/指令的记忆。')

    add_para(body,'【例题4】(3分，每空1分) 线程切换的三步流程：(1)______ → 调度 → (2)______。线程表记录的关键字段包括 (3)______、SP、PC 和 PMAR。',bold=True,size=22,after=100)
    add_answer(body,'答案：(1) 保存(Save)； (2) 派发(Dispatch)； (3) 线程ID (或 状态Status)。考察点：虚拟处理器章节的线程切换机制。')

    # ── 3.3 判断题 ──
    add_heading(body, '题型三：判断题（精细语义辨析）', level=2)

    add_para(body,'【例题5】(3×1分) 判断以下陈述的正误：',bold=True,size=22,after=80)
    add_para(body,'(1) "系统调用和普通的函数调用一样，都是通过CALL指令实现的。"',bold=True,size=22,after=40)
    add_answer(body,'错误。系统调用通过syscall/SVC/int指令触发，涉及特权级切换和CPU模式变更。普通函数调用只是同一特权级内的IP跳转。两者有本质区别。')
    add_para(body,'(2) "微内核架构中，文件系统驱动运行在内核态。"',bold=True,size=22,after=40)
    add_answer(body,'错误。微内核将文件系统、设备驱动等移出内核，作为用户态服务进程运行。这是微内核区别于宏内核的核心特征。')
    add_para(body,'(3) "KPTI通过在用户态页表中保留完整的内核映射来提升性能。"',bold=True,size=22,after=40)
    add_answer(body,'错误。恰恰相反。传统设计在用户页表中保留完整内核映射是为性能优化（避免syscall时切换页表）。KPTI正是取消了这个映射，以性能代价换取安全——防止Meltdown/Spectre通过缓存侧信道泄露内核数据。')

    # ── 3.4 简答题 —— 最核心的题型 ──
    add_heading(body, '题型四：简答题 —— 机制描述与原理阐述', level=2)

    add_para(body,'【例题6】(8分) 请从"隔离"和"原子性"两个角度，详细描述用户态到内核态的切换过程。',bold=True,size=22,after=80)
    add_para(body,'参考答案：',bold=True,size=22,after=40)
    add_answer(body,'【隔离角度】① 硬件强制：CPU通过特权级(Ring 0/3)和页表U/S位确保用户态代码无法直接访问内核内存或执行特权指令。② 受控入口：用户态只能通过syscall指令进入内核，入口地址由内核预先设置在MSR寄存器中，用户无法修改。③ 参数验证：内核使用copy_from_user等函数验证用户传入的指针，防止用户传入内核地址进行非法访问。④ 返回检查：返回用户态前，内核清除可能在用户态泄露内核信息的寄存器。\n\n【原子性角度】① SVC原子性：syscall指令执行时CPU自动禁止可屏蔽中断——整个特权级切换过程是不可分割的。② Before-or-After语义：其他代码要么看到系统调用完全未开始（用户态+用户寄存器），要么完全完成（内核态执行完毕+结果返回）。③ 精确异常：如果内核处理过程中发生缺页等异常，CPU必须能精确定位到发生异常的指令并正确重启动，不能出现"执行了一半"的状态。\n\n两者结合使得系统调用成为一个安全的、原子性的"跨特权级门"。')

    add_para(body,'【例题7】(6分) 简述x86的Read-Modify-Write指令（如INC [mem]）为什么在虚拟内存出现后被淘汰。',bold=True,size=22,after=80)
    add_answer(body,'x86曾有一类指令，在一条指令中既读内存又写内存（如INC [mem]先读内存操作数→加1→写回内存）。虚拟内存出现后，这类指令带来了严重问题：\n\n① 部分完成的困境：指令执行了读操作后，写操作前触发了缺页（目标页面不在物理内存）。缺页中断处理后需要重新执行指令——但读操作的中间结果已经影响了寄存器状态。\n\n② 指令重启动问题：普通指令（如MOV）触发缺页时，只需重新执行整条指令——它没有副作用（幂等性）。但读-改-写指令的部分副作用已经发生，重启动变得极其复杂。\n\n③ 精确异常模型不兼容：现代CPU要求"发生异常时，前面的指令完全完成，当前指令要么完全完成要么完全未做"。读-改-写指令打破了这一模型——指令执行到一半触发缺页，到底是"完成了"还是"未完成"？\n\n④ 解决方案：将这些复杂指令拆分为独立的读、计算、写指令（RISC设计哲学），每条指令只做简单操作，缺页处理和重启动变得简单。这体现了课程的设计原则——Simple is Better (Keep It Simple)。')

    # ── 3.5 论述/设计分析题 ──
    add_heading(body, '题型五：论述题 —— 设计分析与Trade-off论证', level=2)

    add_para(body,'【例题8】(10分) 宏内核 vs 微内核之争是操作系统设计的经典辩题。请你从"模块化"、"性能"、"安全性"、"可靠性"四个维度，分析两者各自的优劣。如果你的团队要设计一个新的嵌入式实时操作系统，你会选择哪种架构？为什么？',bold=True,size=22,after=80)
    add_answer(body,'【四个维度分析】\n\n① 模块化：微内核更优。所有非核心服务都作为独立用户态进程，天然支持模块化开发、独立升级和替换。宏内核所有模块编译在一起，模块边界模糊。\n\n② 性能：宏内核更优。所有服务在同一地址空间，函数调用无IPC开销。微内核的IPC是最大瓶颈——每次服务请求都涉及至少两次上下文切换（用户→内核→用户服务→内核→用户）。\n\n③ 安全性：微内核更优。更小的TCB(Trusted Computing Base)意味着更少的可被攻击代码；服务进程在用户态运行，一个服务被攻破不会导致整个系统沦陷。宏内核中一个驱动漏洞即可获取Ring 0权限。\n\n④ 可靠性：微内核更优。服务进程崩溃可被监控并重启，不影响内核和其他服务。宏内核中驱动崩溃往往导致整个系统panic。\n\n【嵌入式实时系统选择】选择微内核架构。理由：(a)嵌入式系统代码量小，微内核可做到形式化验证(如seL4已通过形式化证明)，提供数学上的安全保证；(b)实时性可通过优先级IPC和确定性调度来保证(如QNX的实践)；(c)可靠性对嵌入式系统至关重要——一个服务崩溃不应导致整个设备不可用；(d)虽然微内核有IPC开销，但在资源受限的嵌入式场景中，可以通过优化IPC路径和共享内存来减少损失。\n\n【Trade-off意识】承认微内核在通用计算场景下可能不如宏内核(如Linux)通用和成熟。这不是说微内核"一定更好"，而是说"对于这个特定场景，微内核的收益大于代价"。')

    add_para(body,'【例题9】(8分) Meltdown/Spectre漏洞揭示了"用户态/内核态隔离"的什么问题？KPTI是如何缓解这个问题的？它带来了什么trade-off？',bold=True,size=22,after=80)
    add_answer(body,'① 揭示的问题：传统的用户态/内核态隔离仅存在于"架构层面"（Architectural Level）——CPU保证用户态代码不能通过正常指令访问内核内存。但推测执行在"微架构层面"（Micro-architectural Level）不检查特权级——错误预测路径上的指令可以读取内核内存，利用缓存时间差异这一侧信道将数据泄露出来。简言之：架构隔离 ≠ 微架构隔离。\n\n② KPTI的缓解：在用户态页表中移除绝大部分内核映射，仅保留必要的入口代码（如syscall入口、中断入口）。当CPU运行在用户态时，即使推测执行越界访问，页表中也没有内核地址映射→无法读取内核数据。\n\n③ Trade-off：(a) 性能代价：每次syscall需要切换页表+TLB flush，syscall-heavy负载下降5-30%；(b) 安全收益：有效阻止了Meltdown类攻击；(c) 这是CAP定理中C与P、性能vs安全的又一次体现——你无法同时拥有"最高性能的内核映射"和"最强的跨特权级隔离"，必须在两者之间折中。')

    # ── 3.6 计算/分析题 ──
    add_heading(body, '题型六：计算分析题 —— 性能定量分析', level=2)

    add_para(body,'【例题10】(8分) 某Web服务器处理一个HTTP请求需要在用户态执行500ns的计算，并通过一次read()系统调用读取文件（涉及2次上下文切换：用户→内核→用户）。已知：',bold=True,size=22,after=60)
    add_bullet(body,'每次syscall/sysret指令开销：100ns')
    add_bullet(body,'内核处理read()的时间：300ns')
    add_bullet(body,'每次上下文切换的额外代价（保存/恢复寄存器+TLB flush）：200ns')
    add_bullet(body,'如果启用了KPTI，每次用户↔内核切换额外增加 400ns（页表切换+TLB reload开销）')
    add_para(body,'请计算：(1)(3分) 无KPTI时，处理一个请求的总时延。(2)(3分) 启用KPTI后，处理一个请求的总时延。(3)(2分) 如果服务器需要达到100万请求/秒的吞吐率，KPTI带来的开销是否可接受？',bold=True,size=22,after=100)
    add_answer(body,'(1) 无KPTI：\n一次请求 = 用户态计算(500) + syscall(100) + 内核read(300) + sysret(100) + 两次上下文切换(200×2=400) = 500+100+300+100+400 = 1400ns。\n\n(2) 启用KPTI：\n一次请求 = 500 + syscall(100+400) + 300 + sysret(100+400) + 两次上下文切换(200×2=400) = 500+500+300+500+400 = 2200ns。\n\n(3) 100万请求/秒 → 每个请求预算1000ns。无KPTI时1400ns > 1000ns已经不够。启用KPTI后2200ns差距更大。结论：KPTI的57%开销(1400→2200)在极限吞吐率场景下不可接受。实际的缓解方案：使用PCID(Process-Context Identifier)减少TLB flush的范围；使用syscall批处理合并多次请求；在CPU硬件层面修复漏洞(如Intel Cascade Lake及之后的硬件mitigation)以避免KPTI。这体现了性能工程的经典方法：先找到瓶颈(KPTI)，再寻求优化(硬件修复/批处理)。')

    # ── 3.7 综合题 ──
    add_heading(body, '题型七：综合题 —— 跨章节知识融合', level=2)

    add_para(body,'【例题11】(12分) — "用户态/内核态 + 原子性/隔离 + 分布式"跨章节综合',bold=True,size=22,after=80)
    add_para(body,'背景：某分布式数据库系统在每个节点上运行一个用户态进程"DataServer"。DataServer通过mmap直接映射一个共享内存区域与内核模块通信，以避免系统调用开销。某天，系统运维发现一个罕见Bug：当DataServer写入mmap区域的同时恰好发生了缺页异常，写入的8字节数据中前4字节被持久化而后4字节丢失。',size=22,after=80)
    add_para(body,'(1) (3分) DataServer通过mmap共享内存绕过系统调用与内核通信。从"特权级隔离"的角度看，这种设计消除了什么、牺牲了什么？',bold=True,size=22,after=40)
    add_para(body,'(2) (3分) 分析Bug的根因：为什么一次8字节的写入会"只持久化了一半"？这与x86 Read-Modify-Write问题和缺页处理有什么关系？',bold=True,size=22,after=40)
    add_para(body,'(3) (3分) 从"原子性(Atomicity)"的角度，这个Bug违反了哪种原子性？数据库系统中的什么机制可以弥补这种原子性缺失？',bold=True,size=22,after=40)
    add_para(body,'(4) (3分) 如果将同样的DataServer部署在3个节点上并使用Paxos共识协议复制数据。节点1的DataServer触发了上述Bug导致数据不一致。Paxos能否检测或修复这种不一致？为什么？',bold=True,size=22,after=120)

    add_answer(body,'(1) 消除的是系统调用开销（从~1400ns降到~100ns的纯内存访问）。牺牲的是隔离性——内核和用户态共享同一物理内存页，打破了硬件强制的页表隔离。内核必须信任DataServer不会在共享区域写入恶意数据（如伪造的内核指针）。这是性能与安全trade-off的经典案例——用"强隔离"换"高性能"。\n\n(2) 根因分析：DataServer写入的8字节跨越了页边界或触发了Copy-on-Write。当写入前4字节完成后，目标物理页面被标记为dirty，但写后4字节时触发了缺页（因为下一页不在物理内存中或缺页处理改变了页面映射）。缺页处理完成后，指令重启动——但x86的REP MOVSB等指令在缺页后无法精确恢复中间进度，导致前4字节已写入物理页面而后4字节被丢弃。这直接体现了"Read-Modify-Write + 虚拟内存 + 缺页重启动"的不兼容问题。\n\n(3) 违反了All-or-Nothing原子性——8字节写入变成了"写了一半"。这是硬件/OS层面无法保证的（x86只保证对齐的单次内存访问是原子的，不保证跨页的写入）。数据库系统使用WAL(Write-Ahead Logging)来弥补：在修改实际数据前，先将完整的8字节变更记录到日志中。崩溃恢复时，通过UNDO/REDO日志恢复到一致状态——实现"逻辑上的原子性"来弥补"物理上的非原子性"。\n\n(4) Paxos无法检测这种不一致。Paxos保证的是"各节点对提交的顺序达成共识"，但不保证"每个节点写入的数据内容是正确的"。如果节点1执行了相同的指令序列但因为局部硬件/OS Bug产生了不同的结果，Paxos不会发现——它只看到节点1"成功提交了一个值"，但无法验证这个值是否正确。真正的防护需要：端到端校验和（应用层验证写入内容）、多副本比对（比较不同节点的写入结果）、或使用拜占庭容错协议(BFT)来容忍节点产生任意错误。')

    # ═══════════════════════════════════════════════════════════
    # SECTION 4: 出题规律与备考建议
    # ═══════════════════════════════════════════════════════════
    add_heading(body, '四、出题规律总结与备考建议', level=1, size=36)

    add_heading(body, '4.1 用户态/内核态相关考题的常见切入点', level=2)
    add_table(body,
        ['切入点', '关联概念', '典型考法', '难度'],
        [
            ['系统调用机制', '原子性、特权级切换、中断屏蔽', '简答/填空：描述syscall流程', '★★☆'],
            ['上下文切换代价', '性能、吞吐率、thrashing', '计算：给定参数求总时延', '★★★'],
            ['宏内核 vs 微内核', '模块化、IPC、TCB', '论述：选型分析+理由', '★★★'],
            ['x86 R-M-W问题', '虚拟内存、缺页、精确异常', '案例分析：解释为什么淘汰', '★★★★'],
            ['Meltdown/Spectre', '推测执行、KPTI、侧信道', '论述：为什么隔离被突破', '★★★★'],
            ['KPTI性能影响', '性能vs安全、TLB、syscall', '计算：定量分析开销', '★★★★'],
            ['跨章节综合', '原子性+分布式+Paxos', '综合题：Bug根因+修复方案', '★★★★★'],
    ])

    add_heading(body, '4.2 答题框架建议', level=2)
    add_para(body,'面对用户态/内核态相关的设计分析题，推荐使用以下"三层分析框架"：',bold=True,size=22,after=60)
    add_bullet(body,'**第一层：机制层面** — 发生了什么？（系统调用？中断？缺页？上下文切换？描述具体的硬件/OS步骤）')
    add_bullet(body,'**第二层：设计层面** — 为什么这样设计？（体现了哪个设计原则？有什么trade-off？对比其他设计方案？）')
    add_bullet(body,'**第三层：系统层面** — 对其他模块有什么影响？（对性能的影响？对安全的影响？对原子性/隔离性的影响？能否与其他知识串联？）')

    add_divider(body)
    add_para(body,'祝考试顺利！',bold=True,size=28,align='center',after=120)
    add_para(body,'本文档梳理了用户态/内核态相关的完整知识体系，设计了7种题型共11道模拟题，覆盖概念辨析、机制描述、设计分析、定量计算和跨章节综合。所有题目均参考了课件原题风格和课程核心概念。',size=20,align='center',after=200)

    # Section properties
    sectPr=SubElement(body,w_tag('sectPr'))
    pgSz=SubElement(sectPr,w_tag('pgSz'))
    pgSz.set(w_tag('w'),'11906'); pgSz.set(w_tag('h'),'16838')
    pgMar=SubElement(sectPr,w_tag('pgMar'))
    for a,v in [('top','1440'),('right','1440'),('bottom','1440'),('left','1440'),('header','720'),('footer','720')]:
        pgMar.set(w_tag(a),v)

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
    output_path = os.path.join(base, '计算机系统工程-用户态内核态考题设计.docx')
    print('Building user/kernel mode exam doc...')
    build_docx(output_path)
    print(f'Done! Output: {output_path}')
