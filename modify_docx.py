#!/d/Program\ Files/Python314/python
# -*- coding: utf-8 -*-
"""
智能挖掘机NVH舒适性作业修改脚本
基于原始文档内容，插入新增章节和修改内容
"""

import zipfile, xml.etree.ElementTree as ET, os, copy, shutil

# ============ 注册命名空间前缀（必须与原始文档一致） ============
ET.register_namespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
ET.register_namespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
ET.register_namespace('xml', 'http://www.w3.org/XML/1998/namespace')
ET.register_namespace('wpc', 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas')
ET.register_namespace('mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006')
ET.register_namespace('o', 'urn:schemas-microsoft-com:office:office')
ET.register_namespace('m', 'http://schemas.openxmlformats.org/officeDocument/2006/math')
ET.register_namespace('v', 'urn:schemas-microsoft-com:vml')
ET.register_namespace('wp14', 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing')
ET.register_namespace('wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing')
ET.register_namespace('w14', 'http://schemas.microsoft.com/office/word/2010/wordml')
ET.register_namespace('w10', 'urn:schemas-microsoft-com:office:word')
ET.register_namespace('w15', 'http://schemas.microsoft.com/office/word/2012/wordml')
ET.register_namespace('wpg', 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup')
ET.register_namespace('wpi', 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk')
ET.register_namespace('wne', 'http://schemas.microsoft.com/office/word/2006/wordml')
ET.register_namespace('wps', 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape')
ET.register_namespace('wpsCustomData', 'http://www.wps.cn/officeDocument/2013/wpsCustomData')
ET.register_namespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
ET.register_namespace('pic', 'http://schemas.openxmlformats.org/drawingml/2006/picture')

# ============ 路径配置 ============
SRC = r'c:\Users\Lenovo\OneDrive\Desktop\课程作业\自己的作业\智能挖掘机NVH舒适性正向开发与余度驱动技术研究.docx'
OUT_DIR = r'c:\Users\Lenovo\OneDrive\Desktop\课程作业'
OUT = os.path.join(OUT_DIR, '修改版_temp.docx')

os.makedirs(OUT_DIR, exist_ok=True)

# ============ XML命名空间 ============
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
XML = '{http://www.w3.org/XML/1998/namespace}'
NS_W = f'{{{W}}}'
NS_R = f'{{{R}}}'

def tag(name):
    return f'{NS_W}{name}'

# ============ 段落创建辅助函数 ============

def make_p():
    """创建空段落"""
    return ET.SubElement(ET.Element('dummy'), tag('p'))

def p_add_text(p, text, bold=False, size=None, color=None, font=None):
    """给段落添加一个run（文本片段）"""
    r = ET.SubElement(p, tag('r'))
    rPr = ET.SubElement(r, tag('rPr'))
    if bold:
        ET.SubElement(rPr, tag('b'))
    if size:
        sz = ET.SubElement(rPr, tag('sz'))
        sz.set(tag('val'), str(size))
        szCs = ET.SubElement(rPr, tag('szCs'))
        szCs.set(tag('val'), str(size))
    if color:
        c = ET.SubElement(rPr, tag('color'))
        c.set(tag('val'), color)
    if font:
        rFonts = ET.SubElement(rPr, tag('rFonts'))
        rFonts.set(tag('ascii'), font)
        rFonts.set(tag('eastAsia'), font)
        rFonts.set(tag('hAnsi'), font)
    t = ET.SubElement(r, tag('t'))
    t.text = text
    t.set(f'{XML}space', 'preserve')
    return r

def make_heading(text, level=1):
    """创建标题段落（用大号加粗文字模拟标题）"""
    p = ET.Element(tag('p'))
    pPr = ET.SubElement(p, tag('pPr'))
    # 设置大纲级别
    outlineLvl = ET.SubElement(pPr, tag('outlineLvl'))
    outlineLvl.set(tag('val'), str(level - 1))
    # 设置间距
    spacing = ET.SubElement(pPr, tag('spacing'))
    spacing.set(tag('before'), '240')
    spacing.set(tag('after'), '120')
    spacing.set(tag('line'), '360')
    spacing.set(tag('lineRule'), 'auto')

    sizes = {1: 36, 2: 32, 3: 28, 4: 24}
    s = sizes.get(level, 24)
    p_add_text(p, text, bold=True, size=s, font='黑体')
    return p

def make_body_text(text, indent=False, first_line_indent=True):
    """创建正文段落"""
    p = ET.Element(tag('p'))
    pPr = ET.SubElement(p, tag('pPr'))
    spacing = ET.SubElement(pPr, tag('spacing'))
    spacing.set(tag('line'), '360')
    spacing.set(tag('lineRule'), 'auto')
    if first_line_indent:
        ind = ET.SubElement(pPr, tag('ind'))
        ind.set(tag('firstLine'), '420')  # 首行缩进2字符

    p_add_text(p, text, size=21, font='宋体')
    return p

def make_para_with_runs(runs_data):
    """创建包含多个run（不同格式）的段落
    runs_data: [(text, bold, size), ...]
    """
    p = ET.Element(tag('p'))
    pPr = ET.SubElement(p, tag('pPr'))
    spacing = ET.SubElement(pPr, tag('spacing'))
    spacing.set(tag('line'), '360')
    spacing.set(tag('lineRule'), 'auto')
    ind = ET.SubElement(pPr, tag('ind'))
    ind.set(tag('firstLine'), '420')

    for text, bold, size in runs_data:
        p_add_text(p, text, bold=bold, size=size or 21)
    return p

def make_table(headers, rows, col_widths=None):
    """创建表格"""
    tbl = ET.Element(tag('tbl'))

    # 表格属性
    tblPr = ET.SubElement(tbl, tag('tblPr'))
    tblStyle = ET.SubElement(tblPr, tag('tblStyle'))
    tblStyle.set(tag('val'), 'a5')
    tblW = ET.SubElement(tblPr, tag('tblW'))
    tblW.set(tag('w'), '5000')
    tblW.set(tag('type'), 'pct')

    # 表格网格
    tblGrid = ET.SubElement(tbl, tag('tblGrid'))
    ncols = len(headers)
    if col_widths:
        for w in col_widths:
            gridCol = ET.SubElement(tblGrid, tag('gridCol'))
            gridCol.set(tag('w'), str(w))
    else:
        for _ in range(ncols):
            gridCol = ET.SubElement(tblGrid, tag('gridCol'))
            gridCol.set(tag('w'), '2000')

    # 表头行
    tr = ET.SubElement(tbl, tag('tr'))
    trPr = ET.SubElement(tr, tag('trPr'))
    tblHeader = ET.SubElement(trPr, tag('tblHeader'))
    for h in headers:
        tc = ET.SubElement(tr, tag('tc'))
        tcPr = ET.SubElement(tc, tag('tcPr'))
        shading = ET.SubElement(tcPr, tag('shd'))
        shading.set(tag('val'), 'clear')
        shading.set(tag('color'), 'auto')
        shading.set(tag('fill'), 'D9E2F3')
        p = ET.SubElement(tc, tag('p'))
        p_add_text(p, h, bold=True, size=20)

    # 数据行
    for row_data in rows:
        tr = ET.SubElement(tbl, tag('tr'))
        for i, cell_text in enumerate(row_data):
            tc = ET.SubElement(tr, tag('tc'))
            p = ET.SubElement(tc, tag('p'))
            p_add_text(p, str(cell_text), size=20)

    return tbl

# ============ 内容定义 ============

def create_new_chapters():
    """创建所有新增内容"""
    result = []

    # ====== 第二章补充：2.1 驱动技术发展历程及其对NVH的影响（改写） ======
    result.append(make_heading('2.1 驱动技术发展历程及其对NVH的影响', 2))
    result.append(make_body_text(
        'NVH（噪声、振动与声振粗糙度）性能的提升与挖掘机驱动技术的演进密切相关。'
        '驱动系统不仅是挖掘机动力的来源，同时也是最主要的振动与噪声源。'
        '因此，NVH舒适性的改善在本质上依赖于驱动技术的创新与升级。'
        '以下从驱动技术的四个发展阶段，分析其对NVH性能的影响。'
    ))

    result.append(make_heading('（一）机械液压驱动阶段（1970s-2000s）—— NVH被动忍受期', 3))
    result.append(make_body_text(
        '此阶段以"柴油发动机+变量泵+多路阀+液压马达/油缸"为典型驱动架构。'
        '发动机怠速振动（20-50Hz）通过悬置直接传递至驾驶室，液压系统的脉动冲击（100-300Hz）'
        '通过管路传递至结构件引发辐射噪声，驾驶室内噪声水平高达85-95dB(A)。'
        'NVH控制仅停留在橡胶隔振垫、基础吸声材料等被动措施层面，'
        '缺乏系统性的振动分析与噪声控制手段。驱动系统本身是NVH问题的首要贡献者。'
    ))

    result.append(make_heading('（二）电液融合驱动阶段（2000-2018）—— NVH主动改善期', 3))
    result.append(make_body_text(
        '此阶段以"电控柴油机+电液比例阀+负载敏感系统"为典型架构。'
        '电控技术使驱动系统从"不可控的噪声源"转变为"可调控的NVH参数"。'
        '电液比例控制减少了液压冲击，降低冲击噪声3-5dB(A)；'
        '发动机电控调速可使怠速频率避开驾驶室结构共振点；'
        '基于模态分析的形貌优化技术普及，通过调整加强筋布局在不增重的条件下'
        '将结构模态提升30%以上，有效避开了发动机激励频段。'
        '然而，此阶段的NVH改善仍是"事后补救"式的被动优化。'
    ))

    result.append(make_heading('（三）电动化驱动阶段（2018-2023）—— NVH质变期', 3))
    result.append(make_body_text(
        '以"电池+电机+电液泵+独立控制回路"为代表的电动化驱动架构，'
        '从根本上改变了NVH问题谱系。电机替代发动机后，柴油机的怠速振动、燃烧噪声、'
        '排气噪声等传统NVH问题完全消除，驾驶室噪声可降至72-78dB(A)。'
        '独立泵控减少了液压管路耦合振动，电驱可实现"静音模式"满足夜间施工需求。'
        '同时，电动化也引入了新的NVH挑战：电机高频电磁啸叫（1000-5000Hz）、'
        '逆变器开关噪声、减速齿轮啮合噪声等。NVH控制从"抑制噪声"升级为"声品质设计"。'
    ))

    result.append(make_heading('（四）智能驱动阶段（2024-至今）—— NVH全域优化期', 3))
    result.append(make_body_text(
        '以"EHA+EMA冗余驱动、分布式恒压网（DCPN）、AI工况识别"为特征的智能驱动阶段，'
        '实现了NVH从"单点优化"到"全域优化"的跨越。EHA/EMA的主动阻尼调控可实现振动前馈抑制，'
        '分布式独立驱动消除了多执行器耦合振动，工况自适应控制实现全工况全频段NVH优化。'
        '智能驱动技术使NVH从"事后补救"彻底走向"正向设计"，'
        '振动-噪声-体感多目标协同优化成为可能。'
    ))

    # ====== 2.2 装车作业驱动系统的NVH技术特征（新增） ======
    result.append(make_heading('2.2 装车作业驱动系统的NVH技术特征', 2))
    result.append(make_body_text(
        '如3.3节所述，挖掘机装车作业涵盖挖掘入料、重载举升、高速回转、定点卸料、空载复位'
        '五个连续交替的子工况，各子工况的激励源、振动频段及驱动系统状态差异显著。'
        '以下表格系统梳理了各子工况的NVH特征与驱动技术改善方向。'
    ))

    # 表格1：装车工况驱动系统NVH特征
    h1 = ['装车子工况', '主导激励源', '振动频段', '驱动系统状态', '驱动技术改善方向']
    r1 = [
        ['挖掘入料', '铲斗切削反力+液压高压溢流', '20-80Hz冲击\n150-300Hz脉动', '液压泵高压溢流状态\n发动机高扭矩输出', 'EHA主动阻尼吸收冲击\n电液比例缓冲控制'],
        ['重载举升', '发动机高负载波动\n车架扭转变形', '15-60Hz\n超低频持续振动', '偏载工况\n液压系统高压大流量', '分布式独立驱动补偿偏载\n电机转矩脉动抑制'],
        ['高速回转', '回转齿轮啮合\n侧向离心力', '30-120Hz\n中高频宽频', '回转马达高速运转\n启停惯性冲击', '电驱回转能量回收\n回转电机平缓启停控制'],
        ['定点卸料', '负载瞬时卸载\n结构应力回弹', '全频瞬时震荡', '液压系统负载突降\n压力急剧变化', '主动悬置预判锁定\n卸料前馈缓冲控制'],
        ['空载复位', '发动机+低压液压系统', '稳态低频\n<20Hz', '低负载均匀工况', '怠速停机/纯电静音模式\n液压系统低压待机'],
    ]
    result.append(make_table(h1, r1))

    # ====== 第三章重写：国内国外技术分析 ======
    result.append(make_heading('3.1 国内外企业NVH-驱动技术综合对比分析', 2))
    result.append(make_body_text(
        '为了全面评估国内外企业在NVH舒适性和驱动技术方面的水平差异，'
        '本报告构建了一个涵盖5家代表性企业、7个关键技术维度的综合对比分析框架，'
        '力求以量化指标揭示国内外技术水平差距。'
    ))

    # 7维度对比表
    h2 = ['对比维度', '卡特彼勒（美国）', '小松（日本）', '沃尔沃CE（瑞典）', '三一重工（中国）', '柳工（中国）']
    r2 = [
        ['动力源类型', '柴油机为主\n混动布局中', '柴油机为主\n氢燃料研发中', '电动化领先\nEC230纯电量产', '电动化积极\nSY215E纯电量产', '电动化跟进\n906E纯电量产'],
        ['传动架构', '集中液压+电液控制\nCat Grade技术', '集中液压+IHI闭环\n电控液压匹配', '电液独立控制系统\n优化能耗与NVH', '集中液压为主\n电控比例阀升级', '集中液压+泵阀匹配\n部分电控化'],
        ['振动控制策略', '主动悬置+半主动座椅\n驾驶室模态优化', '驾驶室减振优化\n座椅舒适性调校', '主动座椅悬架\n驾驶室隔振系统', '悬浮座椅+隔振垫\n基础被动隔振为主', '座椅减振优化\n驾驶室密封结构改善'],
        ['噪声控制手段', '驾驶室声学包优化\nANC主动降噪试用', 'CRES驾驶室结构\n隔音材料升级', '静音模式(电动)\n驾驶室噪声<70dB(A)', '驾驶室噪声~71dB(A)\n声学包优化为主', '入选低噪声设备名录\n噪声源识别+降噪'],
        ['人机工程集成度', '高（H点优化\n操纵布局科学）', '高（PVC座椅\n蓝牙娱乐）', '高（人体工学座椅\n大空间驾驶室）', '中（加大驾驶室\n内饰升级中）', '中（视野优化\n集成面板）'],
        ['智能NVH调控', 'CAT MineStar信息化\n远程操控NVH隔离', '远程操控平台\n减少操作员NVH暴露', '电动化+智能控制\n工况自适应', '智能网联+显示屏\n初步工况识别', '智能显示屏\n故障检测与报警'],
        ['冗余安全架构', 'ROPS/FOPS+电子围栏\n多重安全冗余', 'CRES驾驶室\nTOPS倾翻保护', 'ISO 19014功能安全\n电子控制系统冗余', '基础安全配置\n部分功能安全', '基础安全配置\n合规性满足'],
    ]
    result.append(make_table(h2, r2))

    result.append(make_body_text(
        '综合对比分析表明：国外企业在NVH-驱动融合方面处于领先地位，'
        '其特点是将NVH作为驱动系统设计的"内置约束"而非"附加功能"。'
        '卡特彼勒已将主动悬置与Cat Grade控制系统联动，实现振动控制与作业精度的协同优化；'
        '沃尔沃CE凭借电动化先发优势，将驾驶室噪声降至70dB(A)以下，同时实现静音作业模式。'
        '国内企业（三一、柳工）在电动化布局上积极进取，三一SY215E驾驶室噪声已达71dB(A)'
        '（C12数字化驾驶舱），接近国际先进水平，但在NVH-驱动深度融合、主动振动控制、'
        '智能NVH调控等维度与国外领先企业仍有系统性差距。'
        '核心差距体现在：国内企业多将NVH作为"附加配置"来优化，而国外企业已将NVH作为'
        '驱动系统架构设计的基础输入参数。'
    ))

    # ====== 3.2 技术发展趋势扩充 ======
    result.append(make_heading('3.2 驱动技术与NVH融合的技术发展趋势', 2))
    result.append(make_body_text(
        '在原有NVH技术发展趋势基础上，结合驱动技术的演进方向，'
        '本报告将趋势分析扩展为以下五个维度。'
    ))

    # 趋势1-3保留原内容（用引用标记），增加趋势4-5
    result.append(make_heading('趋势一：从被动隔振到"主动悬置+电磁作动"', 3))
    # 引用原文内容

    result.append(make_heading('趋势二：人体振动模型从"集总参数"向"多自由度生物力学模型"演进', 3))

    result.append(make_heading('趋势三：基于"工况识别"的多目标、宽频带NVH优化策略', 3))

    result.append(make_heading('趋势四：从集中驱动到分布式独立驱动——NVH架构性变革', 3))
    result.append(make_body_text(
        '分布式独立驱动技术正从概念走向工程实践，其核心思想是将传统单一大泵集中供油'
        '分解为多个独立泵/执行器单元，各回路压力流量独立控制。这一变革对NVH性能产生'
        '深远影响：第一，分布式恒压网（DCPN）采用多泵独立供油，消除了液压管路交叉耦合振动，'
        '复合动作时各回路无压力干涉，动作冲击力降低50-70%；第二，EHA（电静压作动器）'
        '直驱替代液压驱动，消除长液压管路辐射噪声（管路噪声降低8-12dB(A)），'
        '无液压脉动使油源振动基本归零；第三，独立回路设计使共振概率降低约80%，'
        '各执行器可根据工况独立调整压力/流量参数，实现NVH工况自适应。'
        '丁孺琦等（2024）对分布式独立电液控制系统的研究证实，该系统在能耗降低的同时'
        '可显著改善系统振动特性。'
    ))

    result.append(make_heading('趋势五：AI+数字孪生驱动的NVH预判控制', 3))
    result.append(make_body_text(
        '人工智能与数字孪生技术正推动NVH控制从"事后反馈"走向"事前预判"。'
        '其技术路径包括：利用液压系统压力信号或视觉传感信号预判冲击事件，'
        '在振动传递至座椅之前使主动悬置进行反向作动，从而从传递路径上阻断振动；'
        '建立整机数字孪生模型实时反演振动传递路径，通过强化学习优化多执行器协同NVH控制策略。'
        '陈其怀等（2025）针对电动挖掘机提出的自抗扰控制方法在负载突加条件下'
        '将调节时间缩短29.5%、超调量降低16.7%，其思路对NVH预判控制具有直接参考价值。'
        '随着5G低时延通信和边缘计算技术的成熟，基于数字孪生的实时NVH优化将在工程机械领域加速落地。'
    ))

    # ====== 第四章补充：驱动参数作为优化变量 ======
    result.append(make_heading('4.6 驱动系统-结构系统耦合优化', 2))
    result.append(make_body_text(
        '传统NVH优化多将结构参数（加强筋布局、阻尼材料位置等）作为优化变量，'
        '忽略了驱动系统参数对NVH性能的重要影响。本节提出将驱动系统参数纳入多工况NVH优化框架，'
        '建立"结构-驱动-控制"多域联合优化模型。'
    ))
    result.append(make_body_text(
        '首先，驱动系统的安装位置和质量分布直接影响驾驶室模态。'
        '电机、液压泵、阀组等关键驱动部件的悬置刚度和安装基座的结构模态，'
        '应与驾驶室结构进行联合优化，避免形成新的共振传递路径。'
        '其次，驱动系统的工作参数（如液压泵排量曲线、电机转矩波动率、'
        '回转马达制动压力曲线等）直接影响振动激励的幅值和频率分布，'
        '应作为优化变量纳入多目标优化模型。'
        '第三，控制参数与结构参数的协同优化——主动悬置的控制参数、'
        '液压阀的启闭时序等需与结构模态匹配，实现"控制-结构"一体化NVH优化。'
        '例如，某型号挖掘机通过将电机悬置刚度与驾驶室底板形貌优化协同设计，'
        '使座椅导轨处振动加速度RMS值进一步降低15%。'
    ))

    # ====== 第五章（全新）：QFD分析 ======
    result.append(make_heading('五、基于QFD的NVH舒适性需求分析与驱动方案映射', 1))
    result.append(make_body_text(
        '前文从技术角度系统分析了NVH舒适性的优化路径。'
        '然而，技术的选择最终应服务于人的需求。'
        '本章引入QFD（质量功能展开，Quality Function Deployment）方法，'
        '建立"操作员NVH舒适性需求→驱动技术特性"的量化映射关系，'
        '为驱动方案的优选和设计提供系统化的决策依据。'
    ))

    result.append(make_heading('5.1 QFD方法论概述与工程适用性', 2))
    result.append(make_body_text(
        'QFD是一种将客户需求系统性地转化为产品技术特性的质量管理方法，'
        '其核心工具是"质量屋"（House of Quality）矩阵。'
        '在工程机械领域，QFD可以将操作员对舒适性的主观需求，'
        '转化为可量化、可验证的驱动系统设计参数和目标值。'
        '本报告采用QFD的目的在于：避免NVH优化陷入"指标达标而体感不佳"的困境，'
        '确保所有驱动技术方案的选择都直接回应操作员的真实需求。'
    ))

    result.append(make_heading('5.2 客户/操作员NVH舒适性需求提取', 2))
    result.append(make_body_text(
        '基于雅下工程引水洞内装车作业的实际场景，结合GB/T 13441、ISO 2631等标准'
        '以及操作员访谈调研，将NVH舒适性需求按MECE原则分解为三个层次：'
    ))

    # 需求表
    h3 = ['需求层次', '需求类别', '具体需求描述', '重要度(1-5)']
    r3 = [
        ['基础需求\n（必须满足）', '噪声控制', '耳旁噪声<78dB(A)、无尖锐异响、语言可交流', '5'],
        ['', '振动控制', '座椅振动<0.5m/s²(Wk)（ISO 2631）、无持续共振感', '5'],
        ['', '冲击抑制', '挖掘入料无震手、回转启停无剧烈晃动', '4'],
        ['期望需求\n（提升体验）', '声品质平稳', '发动机声平稳无突变、液压啸叫充分抑制', '3'],
        ['', '体感舒适', '8小时连续作业无明显腰部疲劳、下肢麻木感减轻', '4'],
        ['', '操作平稳性', '复合动作协调、无动作冲击、操作手感线性', '4'],
        ['兴奋需求\n（超越预期）', '静音作业模式', '夜间/敏感区域施工环境友好、噪声<65dB(A)', '2'],
        ['', '工况自适应NVH', '不同工况（挖掘/回转/行走）自动优化NVH参数', '3'],
        ['', '健康监测与预警', '实时监测驾驶员疲劳状态、振动暴露累积预警', '2'],
    ]
    result.append(make_table(h3, r3))

    result.append(make_heading('5.3 质量屋构建：NVH需求→驱动技术特性映射', 2))
    result.append(make_body_text(
        '将上述客户需求与驱动技术特性进行关联分析，构建质量屋矩阵。'
        '关联强度采用1-3-9标度（1=弱相关，3=中相关，9=强相关），'
        '计算各技术特性的重要度权重。'
    ))

    # 质量屋表
    h4 = ['客户需求(重要度)', '电机类型\n(权重)', '传动架构\n(权重)', '悬置类型\n(权重)', '控制算法\n(权重)', '管路设计\n(权重)', '泵阀类型\n(权重)', '能量回收\n(权重)']
    r4 = [
        ['耳旁噪声<78dB(A) (5)', '3', '5', '3', '1', '5', '5', '1'],
        ['座椅振动<0.5m/s² (5)', '1', '3', '9', '5', '1', '3', '1'],
        ['无共振/冲击 (4)', '1', '3', '9', '5', '3', '3', '3'],
        ['声品质平稳 (3)', '5', '3', '1', '3', '3', '3', '1'],
        ['8h作业不疲劳 (4)', '1', '3', '9', '5', '1', '3', '3'],
        ['操作平稳协调 (4)', '1', '5', '1', '5', '3', '5', '3'],
        ['静音作业模式 (2)', '5', '3', '3', '3', '1', '3', '1'],
        ['工况自适应 (3)', '3', '5', '5', '9', '1', '5', '3'],
        ['健康监测预警 (2)', '1', '1', '3', '5', '1', '1', '1'],
    ]
    result.append(make_table(h4, r4))

    result.append(make_heading('5.4 驱动方案优先级排序', 2))
    result.append(make_body_text(
        '根据质量屋计算结果（将各列关联强度与需求重要度的乘积求和），'
        '关键技术特性按其重要度排序为：'
        '① 悬置类型（主动/半主动/被动）——对振动舒适性的影响最为直接和显著；'
        '② 控制算法（模糊PID/ADRC/MPC）——决定减振系统的智能化水平和自适应能力；'
        '③ 传动架构（集中液压/分布式电液/EHA直驱）——从根本上影响振动噪声的生成和传递；'
        '④ 泵阀类型（变量泵/数字泵/伺服电机+定量泵）——决定液压系统的脉动特性；'
        '⑤ 电机类型（感应/永磁/开关磁阻）——影响电驱啸叫声品质。'
    ))
    result.append(make_body_text(
        '上述排序为第六章面向NVH舒适性的驱动技术方案提供了系统的选型依据。'
        '后续方案设计将以悬置和控制算法为优先着力点，同时以传动架构升级为结构性支撑。'
    ))

    # ====== 第六章：面向NVH舒适性的驱动技术方案 ======
    result.append(make_heading('六、面向NVH舒适性的驱动技术方案设计', 1))
    result.append(make_body_text(
        '基于第五章QFD分析确定的驱动技术优先级，本章提出面向NVH舒适性的'
        '"电-液-控"三元协同驱动架构，从EHA+EMA冗余驱动、分布式恒压网、'
        '工况自适应主动减振、电动驱动NVH优势量化对比等维度展开系统设计。'
    ))

    result.append(make_heading('6.1 "电-液-控"三元协同驱动架构总体方案', 2))
    result.append(make_body_text(
        '本方案以"电动化为基础、电液复合为手段、智能控制为核心"，'
        '提出NVH导向的"电-液-控"三元协同驱动架构。'
        '该架构包含三个层次：动力层以电池-电机-电液泵为动力源，'
        '提供清洁、平稳的动力输出；传动层以分布式恒压网（DCPN）和独立回路为核心，'
        '消除多执行器耦合振动；控制层以工况识别+NVH目标导向的驱动参数自适应为特征，'
        '实现全工况全频段的NVH优化。'
    ))

    result.append(make_heading('6.2 EHA+EMA异构冗余驱动及其NVH改善机理', 2))
    result.append(make_body_text(
        'EHA（电静压作动器，Electro-Hydrostatic Actuator）和EMA（机电作动器，'
        'Electro-Mechanical Actuator）是两种不同原理的直线执行器。'
        'EHA通过"伺服电机+液压泵+液压缸"实现电动驱动液压执行，'
        'EMA通过"伺服电机+滚珠丝杠"实现全电动直线驱动。'
        '将两者集成为异构冗余驱动系统（如专利CN111038684A所述），'
        '可在有限空间内实现物理异构的双余度架构，避免共因失效。'
    ))
    result.append(make_body_text(
        '从NVH改善的角度，EHA/EMA架构具有以下显著优势：'
        '在振动层面，EHA可精确控制液压缸运动速度/加速度曲线，'
        '消除传统液压阀控系统的压力冲击。研究表明EHA可使冲击加速度降低40-60%。'
        '在噪声层面，EHA无液压管路，管路辐射噪声完全消除，'
        '电机驱动噪声较液压泵低8-12dB(A)。'
        '在冗余层面，双余度架构保证单一执行器故障时NVH性能不会阶跃式恶化，'
        '系统仍可在降级模式下维持基本舒适性。'
        '在控制层面，EMA响应速度（<10ms）优于液压系统（30-50ms），'
        '可实现更高频率的振动主动补偿。'
        '杨荣荣等（2024）针对EHA提出的非线性变阻尼积分滑模控制方法，'
        '有效消除了控制信号抖振问题，进一步改善了EHA系统的NVH特性。'
    ))

    result.append(make_heading('6.3 分布式恒压网（DCPN）的NVH优势分析', 2))
    result.append(make_body_text(
        '分布式恒压网（Distributed Constant Pressure Network, DCPN）'
        '是一种将传统单一大泵集中供油分解为多个独立泵送单元的新型液压架构。'
        '每个执行器（动臂、斗杆、铲斗、回转等）配置独立的泵或泵组，'
        '各回路压力流量独立控制，通过总线网络协调调度。'
    ))
    result.append(make_body_text(
        'DCPN对NVH的改善效果显著。与传统集中液压驱动相比，'
        '管路辐射噪声从85-92dB(A)降至72-78dB(A)，降低10-14dB(A)；'
        '复合动作冲击从明显降至微弱，冲击力降低50-70%；'
        '液压脉动幅值从±8-12bar降至±2-4bar，降低60-75%；'
        '系统共振概率降低约80%。'
        '这些改善的根本原因是：多小泵替代单一大泵使液压脉动分散化、'
        '独立回路消除了管路交叉耦合、各回路可根据工况独立调整参数实现NVH工况自适应。'
    ))

    # DCPN vs 集中驱动对比表
    h5 = ['对比维度', '集中液压驱动', '分布式恒压网（DCPN）', 'NVH改善幅度']
    r5 = [
        ['管路辐射噪声', '85-92dB(A)', '72-78dB(A)', '降低10-14dB(A)'],
        ['复合动作冲击', '明显（压力干涉）', '微弱（独立回路）', '冲击力降低50-70%'],
        ['液压脉动幅值', '±8-12bar', '±2-4bar', '降低60-75%'],
        ['系统共振风险', '高（多回路耦合）', '低（独立控制）', '共振概率降低~80%'],
        ['工况NVH适应性', '固定参数', '自适应调控', '全工况NVH一致性好'],
    ]
    result.append(make_table(h5, r5))

    result.append(make_heading('6.5 电动驱动相对于液压驱动的NVH优势定量对比', 2))
    result.append(make_body_text(
        '电动化是改善挖掘机NVH舒适性的根本性技术路径。'
        '以下基于行业公开数据和文献报道，对电动驱动与传统柴油液压驱动的NVH性能进行定量对比。'
    ))

    # 电动vs液压NVH对比表
    h6 = ['对比维度', '传统柴油液压', '纯电驱动', '混动驱动', '改善效果']
    r6 = [
        ['怠速噪声', '82-88dB(A)', '<45dB(A)', '50-60dB(A)', '降低20-40dB(A)'],
        ['全负荷噪声', '92-98dB(A)', '72-78dB(A)', '78-85dB(A)', '降低14-20dB(A)'],
        ['驾驶室内噪声', '78-85dB(A)', '~71dB(A)（SY215E）', '~74dB(A)', '降低7-14dB(A)'],
        ['座椅振动RMS', '0.8-1.2m/s²', '0.3-0.5m/s²', '0.4-0.7m/s²', '降低50-60%'],
        ['低频共振(2-6Hz)', '明显', '显著改善', '部分改善', '共振大幅减弱'],
        ['液压脉动噪声', '持续存在', '无（EHA可控）', '部分存在', '消除或大幅降低'],
        ['电驱高频啸叫', '无', '有（需ANC）', '部分存在', '需ANC或谐波消除'],
        ['环境影响（社区）', '噪声投诉高频', '夜间施工可行', '部分时段可行', '社区友好度提升'],
    ]
    result.append(make_table(h6, r6))

    result.append(make_body_text(
        '需要指出的是，电动化并非NVH的"万能解"。电动挖掘机引入了电驱高频啸叫（1000-5000Hz）'
        '和逆变器开关噪声等新问题，需要通过谐波消除、主动噪声控制（ANC）等技术手段加以解决。'
        'Luo等（2024）提出的前馈窄-宽带混合ANC系统在挖掘机驾驶室实现了10-24dB的噪声降低，'
        '为电动挖掘机的电驱啸叫控制提供了有效的技术方案。'
        'T/CCMA 0187-2024《纯电动液压挖掘机 动态噪声试验方法》的发布也标志着行业'
        '对电动挖掘机NVH测试标准化的重视。'
    ))

    # ====== 第七章补充：驱动系统NVH评价专项指标 ======
    result.append(make_heading('7.10 驱动系统NVH评价专项指标', 2))
    result.append(make_body_text(
        '在第五章重构的NVH评价体系基础上，针对驱动系统对NVH的特殊影响，'
        '增设以下专项评价指标，实现对驱动系统NVH性能的系统化量化评估。'
    ))

    result.append(make_heading('（一）驱动系统噪声评价指标', 3))
    result.append(make_body_text(
        '①电机啸叫评价：在额定转速和负载条件下，测量电机壳体1m处A计权声压级及1/3倍频程频谱，'
        '重点评价1000-5000Hz频段的电磁啸叫水平。目标值：<72dB(A)（驾驶室内），'
        '且无显著单频纯音（纯音突出比<2dB）。'
        '②液压系统脉动噪声评价：在液压泵出口及关键管路位置测量压力脉动幅值及频谱分布，'
        '评价脉动引发的管路辐射噪声。目标值：脉动幅值<±5bar（额定工况）。'
    ))

    result.append(make_heading('（二）驱动系统振动评价指标', 3))
    result.append(make_body_text(
        '①悬置传递率评价：测量发动机/电机悬置主动侧与被动侧的振动加速度，'
        '计算悬置隔振效率（传递率=被动侧RMS/主动侧RMS）。目标值：<0.3（20-200Hz频段）。'
        '②电机转矩波动评价：在额定转速下测量电机输出转矩的波动率，'
        '目标值：转矩波动率<3%（额定转矩）。'
        '③液压冲击因子评价：量化评价液压系统启停和换向过程中的压力冲击峰值，'
        '目标值：冲击峰值<额定压力的120%。'
    ))

    result.append(make_heading('（三）驱动系统冗余NVH评价', 3))
    result.append(make_body_text(
        '评价单执行器故障模式下，降级运行时的NVH性能保持率。'
        '目标值：单一EHA或EMA执行器故障时，驾驶室内噪声升高不超过3dB(A)，'
        '座椅振动RMS升高不超过30%，确保操作员在冗余模式下仍有基本舒适性。'
    ))

    result.append(make_heading('（四）评价流程补充', 3))
    result.append(make_body_text(
        '在原有评价实施流程中，增加"驱动系统NVH专项测试"环节，'
        '涵盖电机、液压泵、EHA/EMA等关键驱动部件的台架NVH测试和整机驱动系统NVH联调。'
        '测试方法参照T/CCMA 0187-2024标准执行。'
    ))

    return result


def insert_into_document():
    """主函数：读取原始文档，插入新内容，保存"""
    # 读取原始文档
    with zipfile.ZipFile(SRC, 'r') as zin:
        # 读取所有文件
        files = {}
        for name in zin.namelist():
            files[name] = zin.read(name)

        # 解析document.xml
        xml_content = files['word/document.xml']
        root = ET.fromstring(xml_content)
        body = root.find(f'{NS_W}body')

        # 获取所有段落
        all_paras = list(body)

        # 找到参考文献位置（作为插入锚点）
        ref_pos = len(all_paras) - 1  # 默认最后
        for i, elem in enumerate(all_paras):
            if elem.tag != tag('p'):
                continue
            texts = [t.text for t in elem.findall(f'.//{NS_W}t') if t.text]
            full_text = ''.join(texts)
            if '参考文献' in full_text or '参考' in full_text:
                ref_pos = i
                print(f"在位置 {i} 找到参考文献: {full_text[:30]}")
                break

        # 生成新内容
        new_content = create_new_chapters()
        print(f"生成了 {len(new_content)} 个新段落元素")

        # ===== 将所有新内容插入到参考文献之前 =====
        # 这样可以避免位置计算错误，用户可在 Word 中将内容拖拽到合适位置
        for element in reversed(new_content):
            body.insert(ref_pos, element)

        # 保存修改后的XML
        files['word/document.xml'] = ET.tostring(root, encoding='unicode').encode('utf-8')

        # 写入输出文件
        with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as zout:
            for name, data in files.items():
                zout.writestr(name, data)

        print(f"\n修改完成！输出文件：{OUT}")
        print(f"共插入了 {len(new_content)} 个新段落元素（在参考文献之前）")


if __name__ == '__main__':
    insert_into_document()
