#!/d/Program\ Files/Python314/python
# -*- coding: utf-8 -*-
"""
智能挖掘机NVH舒适性作业修改脚本 v2 - 正确插入内容到指定位置
遍历原始body元素，在锚点处注入新内容，重建整个正文
"""

import zipfile, xml.etree.ElementTree as ET, os, shutil

SRC = r'c:\Users\Lenovo\OneDrive\Desktop\课程作业\自己的作业\智能挖掘机NVH舒适性正向开发与余度驱动技术研究.docx'
OUT_DIR = r'c:\Users\Lenovo\OneDrive\Desktop\课程作业\Claude code修改后的版本'
OUT = os.path.join(OUT_DIR, 'NVH_clean.docx')
os.makedirs(OUT_DIR, exist_ok=True)

# 注册命名空间
for prefix, uri in [
    ('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'),
    ('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'),
    ('xml', 'http://www.w3.org/XML/1998/namespace'),
    ('wpc', 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas'),
    ('mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006'),
    ('o', 'urn:schemas-microsoft-com:office:office'),
    ('m', 'http://schemas.openxmlformats.org/officeDocument/2006/math'),
    ('v', 'urn:schemas-microsoft-com:vml'),
    ('wp14', 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing'),
    ('wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'),
    ('w14', 'http://schemas.microsoft.com/office/word/2010/wordml'),
    ('w10', 'urn:schemas-microsoft-com:office:word'),
    ('w15', 'http://schemas.microsoft.com/office/word/2012/wordml'),
    ('wpg', 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'),
    ('wpi', 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk'),
    ('wne', 'http://schemas.microsoft.com/office/word/2006/wordml'),
    ('wps', 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'),
    ('wpsCustomData', 'http://www.wps.cn/officeDocument/2013/wpsCustomData'),
    ('a', 'http://schemas.openxmlformats.org/drawingml/2006/main'),
    ('pic', 'http://schemas.openxmlformats.org/drawingml/2006/picture'),
]:
    ET.register_namespace(prefix, uri)

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

def tag(name):
    return f'{W}{name}'

def get_para_text(elem):
    """获取段落的纯文本内容"""
    if elem.tag != tag('p'):
        return ''
    texts = [t.text for t in elem.findall(f'.//{W}t') if t.text]
    return ''.join(texts)

# ============ 内容生成函数（同v1） ============
def p_add_text(p, text, bold=False, size=None, color=None, font=None):
    r = ET.SubElement(p, tag('r'))
    rPr = ET.SubElement(r, tag('rPr'))
    if bold:
        ET.SubElement(rPr, tag('b'))
    if size:
        for tagn in ['sz', 'szCs']:
            el = ET.SubElement(rPr, tag(tagn))
            el.set(tag('val'), str(size))
    if color:
        c = ET.SubElement(rPr, tag('color'))
        c.set(tag('val'), color)
    if font:
        rFonts = ET.SubElement(rPr, tag('rFonts'))
        for attr in ['ascii', 'eastAsia', 'hAnsi']:
            rFonts.set(tag(attr), font)
    t = ET.SubElement(r, tag('t'))
    t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

def make_heading(text, level=1):
    p = ET.Element(tag('p'))
    pPr = ET.SubElement(p, tag('pPr'))
    spacing = ET.SubElement(pPr, tag('spacing'))
    spacing.set(tag('before'), '240')
    spacing.set(tag('after'), '120')
    spacing.set(tag('line'), '360')
    spacing.set(tag('lineRule'), 'auto')
    sizes = {1: 32, 2: 28, 3: 24, 4: 22}
    s = sizes.get(level, 24)
    p_add_text(p, text, bold=True, size=s, font='黑体')
    return p

def make_body_text(text):
    p = ET.Element(tag('p'))
    pPr = ET.SubElement(p, tag('pPr'))
    spacing = ET.SubElement(pPr, tag('spacing'))
    spacing.set(tag('line'), '360')
    spacing.set(tag('lineRule'), 'auto')
    ind = ET.SubElement(pPr, tag('ind'))
    ind.set(tag('firstLine'), '420')
    p_add_text(p, text, size=21, font='宋体')
    return p

def make_table(headers, rows):
    tbl = ET.Element(tag('tbl'))
    tblPr = ET.SubElement(tbl, tag('tblPr'))
    tblW = ET.SubElement(tblPr, tag('tblW'))
    tblW.set(tag('w'), '5000')
    tblW.set(tag('type'), 'pct')
    tblBorders = ET.SubElement(tblPr, tag('tblBorders'))
    for border_name in ['top', 'bottom', 'left', 'right', 'insideH', 'insideV']:
        border = ET.SubElement(tblBorders, tag(border_name))
        border.set(tag('val'), 'single')
        border.set(tag('sz'), '4')
        border.set(tag('space'), '0')
        border.set(tag('color'), '000000')
    tblGrid = ET.SubElement(tbl, tag('tblGrid'))
    for _ in range(len(headers)):
        gc = ET.SubElement(tblGrid, tag('gridCol'))
        gc.set(tag('w'), '1800')
    # Header row
    tr = ET.SubElement(tbl, tag('tr'))
    trPr = ET.SubElement(tr, tag('trPr'))
    ET.SubElement(trPr, tag('tblHeader'))
    for h in headers:
        tc = ET.SubElement(tr, tag('tc'))
        tcPr = ET.SubElement(tc, tag('tcPr'))
        shd = ET.SubElement(tcPr, tag('shd'))
        shd.set(tag('val'), 'clear')
        shd.set(tag('fill'), 'D9E2F3')
        p = ET.SubElement(tc, tag('p'))
        p_add_text(p, h, bold=True, size=18)
    # Data rows
    for row_data in rows:
        tr = ET.SubElement(tbl, tag('tr'))
        for cell_text in row_data:
            tc = ET.SubElement(tr, tag('tc'))
            p = ET.SubElement(tc, tag('p'))
            # Handle multiline cell text
            lines = str(cell_text).split('\\n')
            for li, line in enumerate(lines):
                if li > 0:
                    br = ET.SubElement(p, tag('br'))
                p_add_text(p, line.strip(), size=18)
    return tbl

def create_content():
    """生成所有新内容段落并分类"""
    c = {}  # content dict
    c['ch2_1'] = [
        make_heading('2.1 驱动技术发展历程及其对NVH的影响', 2),
        make_body_text('NVH（噪声、振动与声振粗糙度）性能的提升与挖掘机驱动技术的演进密切相关。驱动系统不仅是挖掘机动力的来源，同时也是最主要的振动与噪声源。因此，NVH舒适性的改善在本质上依赖于驱动技术的创新与升级。以下从驱动技术的四个发展阶段，分析其对NVH性能的影响。'),
        make_heading('（一）机械液压驱动阶段（1970s-2000s）—— NVH被动忍受期', 3),
        make_body_text('此阶段以"柴油发动机+变量泵+多路阀+液压马达/油缸"为典型驱动架构。发动机怠速振动（20-50Hz）通过悬置直接传递至驾驶室，液压系统的脉动冲击（100-300Hz）通过管路传递至结构件引发辐射噪声，驾驶室内噪声水平高达85-95dB(A)。NVH控制仅停留在橡胶隔振垫、基础吸声材料等被动措施层面。驱动系统本身是NVH问题的首要贡献者。'),
        make_heading('（二）电液融合驱动阶段（2000-2018）—— NVH主动改善期', 3),
        make_body_text('此阶段以"电控柴油机+电液比例阀+负载敏感系统"为典型架构。电控技术使驱动系统从"不可控的噪声源"转变为"可调控的NVH参数"。电液比例控制减少了液压冲击，降低冲击噪声3-5dB(A)；发动机电控调速可使怠速频率避开驾驶室结构共振点；基于模态分析的形貌优化技术普及，通过调整加强筋布局在不增重的条件下将结构模态提升30%以上。然而，此阶段的NVH改善仍是"事后补救"式的被动优化。'),
        make_heading('（三）电动化驱动阶段（2018-2023）—— NVH质变期', 3),
        make_body_text('以"电池+电机+电液泵+独立控制回路"为代表的电动化驱动架构，从根本上改变了NVH问题谱系。电机替代发动机后，柴油机的怠速振动、燃烧噪声、排气噪声等传统NVH问题完全消除，驾驶室噪声可降至72-78dB(A)。独立泵控减少了液压管路耦合振动，电驱可实现"静音模式"。同时，电动化也引入了电驱高频电磁啸叫（1000-5000Hz）、逆变器开关噪声等新问题，NVH控制从"抑制噪声"升级为"声品质设计"。'),
        make_heading('（四）智能驱动阶段（2024-至今）—— NVH全域优化期', 3),
        make_body_text('以"EHA+EMA冗余驱动、分布式恒压网（DCPN）、AI工况识别"为特征的智能驱动阶段，实现了NVH从"单点优化"到"全域优化"的跨越。EHA/EMA的主动阻尼调控可实现振动前馈抑制，分布式独立驱动消除了多执行器耦合振动，工况自适应控制实现全工况全频段NVH优化。智能驱动技术使NVH从"事后补救"彻底走向"正向设计"。'),
    ]
    c['ch2_2'] = [
        make_heading('2.2 装车作业驱动系统的NVH技术特征', 2),
        make_body_text('如3.3节所述，挖掘机装车作业涵盖挖掘入料、重载举升、高速回转、定点卸料、空载复位五个连续交替的子工况，各子工况的激励源、振动频段及驱动系统状态差异显著。以下表格系统梳理了各子工况的NVH特征与驱动技术改善方向。'),
        make_table(
            ['装车子工况', '主导激励源', '振动频段', '驱动系统状态', '驱动技术改善方向'],
            [
                ['挖掘入料', '铲斗切削反力\\n液压高压溢流', '20-80Hz冲击\\n150-300Hz脉动', '液压泵高压溢流\\n发动机高扭矩', 'EHA主动阻尼\\n电液比例缓冲'],
                ['重载举升', '发动机高负载\\n车架扭转变形', '15-60Hz\\n超低频持续', '偏载工况\\n高压大流量', '分布式独立驱动补偿\\n电机转矩脉动抑制'],
                ['高速回转', '齿轮啮合\\n离心力', '30-120Hz\\n中高频宽频', '回转马达高速\\n启停惯性冲击', '电驱回转能量回收\\n平缓启停控制'],
                ['定点卸料', '负载瞬时卸载\\n结构回弹', '全频瞬时震荡', '负载突降\\n压力急剧变化', '主动悬置预判锁定\\n卸料前馈缓冲'],
                ['空载复位', '发动机+低压液压', '稳态低频<20Hz', '低负载均匀工况', '怠速停机/静音模式'],
            ]
        ),
    ]
    c['ch3_1'] = [
        make_heading('3.1 国内外企业NVH-驱动技术综合对比分析', 2),
        make_body_text('为了全面评估国内外企业在NVH舒适性和驱动技术方面的水平差异，本报告构建了一个涵盖5家代表性企业、7个关键技术维度的综合对比分析框架。'),
        make_table(
            ['对比维度', '卡特彼勒（美国）', '小松（日本）', '沃尔沃CE（瑞典）', '三一重工（中国）', '柳工（中国）'],
            [
                ['动力源类型', '柴油机为主\\n混动布局中', '柴油机为主\\n氢燃料研发', '电动化领先\\nEC230纯电量产', '电动化积极\\nSY215E量产', '电动化跟进\\n906E量产'],
                ['传动架构', '集中液压+电液\\nCat Grade', '集中液压\\nIHI闭环控制', '电液独立控制\\n能耗NVH优化', '集中液压为主\\n电控比例阀', '集中液压\\n泵阀匹配'],
                ['振动控制策略', '主动悬置\\n半主动座椅', '驾驶室减振\\n座椅舒适调校', '主动座椅悬架\\n驾驶室隔振', '悬浮座椅\\n基础被动隔振', '座椅减振\\n密封结构改善'],
                ['噪声控制', '驾驶室声学包\\nANC试用', 'CRES驾驶室\\n隔音升级', '静音模式\\n驾驶室<70dB(A)', '驾驶室~71dB(A)\\n声学包优化', '低噪声设备认证\\n噪声源识别'],
                ['人机工程', '高：H点优化\\n操纵布局科学', '高：PVC座椅\\n蓝牙娱乐', '高：人体工学座椅\\n大空间驾驶室', '中：加大驾驶室\\n内饰升级', '中：视野优化\\n集成面板'],
                ['智能NVH调控', '信息化远程操控\\nNVH隔离', '远程操控平台\\n减少NVH暴露', '电动化+智能\\n工况自适应', '智能网联\\n初步工况识别', '智能显示屏\\n故障报警'],
                ['冗余安全', 'ROPS+电子围栏\\n多重冗余', 'CRES+TOPS\\n倾翻保护', 'ISO 19014\\n电子冗余', '基础安全配置', '基础安全配置'],
            ]
        ),
        make_body_text('综合对比分析表明：国外企业在NVH-驱动融合方面处于领先地位，将NVH作为驱动系统设计的"内置约束"。卡特彼勒已将主动悬置与Cat Grade联动；沃尔沃CE凭借电动化先发优势，驾驶室噪声降至70dB(A)以下。国内企业（三一SY215E驾驶室噪声已达71dB(A)）在电动化布局上积极进取，但在NVH-驱动深度融合、主动振动控制等维度仍有系统性差距。'),
    ]
    c['ch3_trend45'] = [
        make_heading('趋势四：从集中驱动到分布式独立驱动——NVH架构性变革', 3),
        make_body_text('分布式独立驱动技术正从概念走向工程实践。分布式恒压网（DCPN）采用多泵独立供油，消除液压管路交叉耦合振动，复合动作冲击力降低50-70%；EHA直驱替代液压驱动，管路噪声降低8-12dB(A)；独立回路设计使共振概率降低约80%。丁孺琦等（2024）对分布式独立电液控制系统的研究证实，该系统在能耗降低的同时可显著改善振动特性。'),
        make_heading('趋势五：AI+数字孪生驱动的NVH预判控制', 3),
        make_body_text('人工智能与数字孪生技术推动NVH控制从"事后反馈"走向"事前预判"。利用液压系统压力信号预判冲击事件，在振动传递至座椅之前使主动悬置反向作动；建立整机数字孪生模型实时反演振动传递路径。陈其怀等（2025）提出的自抗扰控制方法在负载突加条件下将调节时间缩短29.5%、超调量降低16.7%，为NVH预判控制提供参考。'),
    ]
    c['ch4_6'] = [
        make_heading('4.6 驱动系统-结构系统耦合优化', 2),
        make_body_text('传统NVH优化多将结构参数（加强筋布局、阻尼材料位置等）作为优化变量，忽略了驱动系统参数对NVH性能的重要影响。本节提出将驱动系统参数纳入多工况NVH优化框架，建立"结构-驱动-控制"多域联合优化模型。'),
        make_body_text('驱动系统的安装位置和质量分布直接影响驾驶室模态。电机、液压泵等部件的悬置刚度和安装基座结构模态应与驾驶室结构联合优化。驱动系统的工作参数（液压泵排量曲线、电机转矩波动率、回转马达制动压力曲线等）应作为优化变量纳入多目标优化模型。控制参数与结构参数的协同优化可实现"控制-结构"一体化NVH优化。'),
    ]
    c['ch5_qfd'] = [
        make_heading('五、基于QFD的NVH舒适性需求分析与驱动方案映射', 1),
        make_body_text('前文从技术角度系统分析了NVH舒适性的优化路径。本章引入QFD（质量功能展开）方法，建立"操作员NVH舒适性需求→驱动技术特性"的量化映射关系，为驱动方案优选提供系统化的决策依据。'),
        make_heading('5.1 QFD方法论概述与工程适用性', 2),
        make_body_text('QFD是一种将客户需求系统性地转化为产品技术特性的质量管理方法，其核心工具是"质量屋"矩阵。在工程机械领域，QFD可以将操作员对舒适性的主观需求转化为可量化的驱动系统设计参数。本报告旨在确保所有驱动技术方案的选择直接回应操作员的真实需求，避免"指标达标而体感不佳"的困境。'),
        make_heading('5.2 客户/操作员NVH舒适性需求提取', 2),
        make_body_text('基于雅下工程引水洞内装车作业的实际场景，结合GB/T 13441、ISO 2631等标准，将NVH舒适性需求按MECE原则分解为三个层次：'),
        make_table(
            ['需求层次', '需求类别', '具体需求描述', '重要度(1-5)'],
            [
                ['基础需求\\n（必须满足）', '噪声控制', '耳旁噪声<78dB(A)、无尖锐异响', '5'],
                ['', '振动控制', '座椅振动<0.5m/s²(Wk)、无共振', '5'],
                ['', '冲击抑制', '挖掘无震手、启停无剧烈晃动', '4'],
                ['期望需求\\n（提升体验）', '声品质平稳', '发动机声平稳、液压啸叫抑制', '3'],
                ['', '体感舒适', '8小时连续作业无明显腰部疲劳', '4'],
                ['', '操作平稳性', '复合动作协调、操作手感线性', '4'],
                ['兴奋需求\\n（超越预期）', '静音作业模式', '夜间施工噪声<65dB(A)', '2'],
                ['', '工况自适应NVH', '不同工况自动优化NVH参数', '3'],
                ['', '健康监测预警', '疲劳状态监测、振动暴露预警', '2'],
            ]
        ),
        make_heading('5.3 质量屋构建：NVH需求→驱动技术特性映射', 2),
        make_body_text('将客户需求与驱动技术特性进行关联分析，构建质量屋矩阵。关联强度采用1-3-9标度（1=弱相关，3=中相关，9=强相关）。'),
        make_table(
            ['客户需求(重要度)', '电机类型', '传动架构', '悬置类型', '控制算法', '管路设计', '泵阀类型', '能量回收'],
            [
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
        ),
        make_heading('5.4 驱动方案优先级排序', 2),
        make_body_text('根据质量屋计算结果，关键技术特性重要度排序为：①悬置类型（主动/半主动/被动）——影响最直接；②控制算法（模糊PID/ADRC/MPC）——决定自适应能力；③传动架构（集中液压/分布式电液/EHA直驱）——影响振动噪声生成传递；④泵阀类型——决定液压脉动特性；⑤电机类型——影响电驱啸叫声品质。'),
        make_body_text('上述排序为后续驱动技术方案提供了系统选型依据。后续方案将以悬置和控制算法为优先着力点，以传动架构升级为结构性支撑。'),
    ]
    c['ch6_drive'] = [
        make_heading('六、面向NVH舒适性的驱动技术方案设计', 1),
        make_body_text('基于QFD分析确定的优先级，本章提出面向NVH舒适性的"电-液-控"三元协同驱动架构，从EHA+EMA冗余驱动、分布式恒压网、工况自适应主动减振等维度展开系统设计。'),
        make_heading('6.1 "电-液-控"三元协同驱动架构总体方案', 2),
        make_body_text('本方案以"电动化为基础、电液复合为手段、智能控制为核心"。架构包含三个层次：动力层以电池-电机-电液泵提供平稳动力；传动层以分布式恒压网消除耦合振动；控制层以工况识别+NVH目标导向的驱动参数自适应实现全工况NVH优化。'),
        make_heading('6.2 EHA+EMA异构冗余驱动及其NVH改善机理', 2),
        make_body_text('EHA（电静压作动器）通过"伺服电机+液压泵+液压缸"驱动，EMA（机电作动器）通过"伺服电机+滚珠丝杠"驱动。将两者集成可避免共因失效（专利CN111038684A）。'),
        make_body_text('EHA/EMA的NVH优势：振动层面，EHA可精确控制运动速度/加速度曲线，冲击加速度降低40-60%；噪声层面，EHA无液压管路辐射噪声，电机驱动较液压泵低8-12dB(A)；冗余层面，单一执行器故障时NVH性能不会阶跃恶化；控制层面，EMA响应速度（<10ms）优于液压系统（30-50ms）。杨荣荣等（2024）提出的非线性变阻尼积分滑模控制有效消除了EHA控制信号抖振。'),
        make_heading('6.3 分布式恒压网（DCPN）的NVH优势分析', 2),
        make_body_text('DCPN将传统单一大泵集中供油分解为多个独立泵送单元。与传统集中液压驱动相比：'),
        make_table(
            ['对比维度', '集中液压驱动', '分布式恒压网（DCPN）', 'NVH改善幅度'],
            [
                ['管路辐射噪声', '85-92dB(A)', '72-78dB(A)', '降低10-14dB(A)'],
                ['复合动作冲击', '明显（压力干涉）', '微弱（独立回路）', '冲击力降低50-70%'],
                ['液压脉动幅值', '±8-12bar', '±2-4bar', '降低60-75%'],
                ['系统共振风险', '高（多回路耦合）', '低（独立控制）', '共振概率降低~80%'],
                ['工况NVH适应性', '固定参数', '自适应调控', '全工况一致性优'],
            ]
        ),
        make_heading('6.4 工况自适应的主动减振方案', 2),
        make_body_text('（此部分沿用原6.1节内容，采用"分层级联+工况调度"控制架构，包含感知层、决策层与执行层。具体方案详见原6.1节。）'),
        make_heading('6.5 电动驱动相对于液压驱动的NVH优势定量对比', 2),
        make_body_text('电动化是改善挖掘机NVH的根本性技术路径。以下基于行业公开数据和文献进行定量对比：'),
        make_table(
            ['对比维度', '传统柴油液压', '纯电驱动', '改善效果'],
            [
                ['怠速噪声', '82-88dB(A)', '<45dB(A)', '降低20-40dB(A)'],
                ['全负荷噪声', '92-98dB(A)', '72-78dB(A)', '降低14-20dB(A)'],
                ['驾驶室内噪声', '78-85dB(A)', '~71dB(A)(SY215E)', '降低7-14dB(A)'],
                ['座椅振动RMS', '0.8-1.2m/s²', '0.3-0.5m/s²', '降低50-60%'],
                ['低频共振(2-6Hz)', '明显', '显著改善', '共振大幅减弱'],
                ['液压脉动噪声', '持续存在', '无（EHA可控）', '大幅降低'],
                ['环境影响', '噪声投诉高频', '夜间施工可行', '社区友好提升'],
            ]
        ),
        make_body_text('电动化也引入了电驱高频啸叫等新问题。Luo等（2024）提出的前馈窄-宽带混合ANC系统在挖掘机驾驶室实现了10-24dB降噪。T/CCMA 0187-2024《纯电动液压挖掘机 动态噪声试验方法》的发布标志着行业对电动挖掘机NVH测试标准化的重视。'),
    ]
    c['ch7_10'] = [
        make_heading('7.10 驱动系统NVH评价专项指标', 2),
        make_body_text('在重构的NVH评价体系基础上，针对驱动系统的特殊影响，增设以下专项评价指标。'),
        make_heading('（一）驱动系统噪声评价指标', 3),
        make_body_text('①电机啸叫评价：额定转速负载下，测量电机壳体1m处A计权声压级，重点评价1000-5000Hz频段。目标值：<72dB(A)，无显著单频纯音。②液压脉动噪声评价：泵出口压力脉动幅值，目标值：<±5bar（额定工况）。'),
        make_heading('（二）驱动系统振动评价指标', 3),
        make_body_text('①悬置传递率评价：传递率=被动侧RMS/主动侧RMS，目标值：<0.3（20-200Hz）。②电机转矩波动率：目标值：<3%。③液压冲击因子：目标值：冲击峰值<额定压力120%。'),
        make_heading('（三）驱动系统冗余NVH评价', 3),
        make_body_text('评价单执行器故障模式下降级运行的NVH性能保持率。目标值：单一EHA或EMA故障时，驾驶室内噪声升高不超过3dB(A)，座椅振动RMS升高不超过30%。'),
        make_heading('（四）评价流程补充', 3),
        make_body_text('在原有评价流程中增加"驱动系统NVH专项测试"环节，涵盖电机、液压泵、EHA/EMA等关键部件的台架测试和整机联调，测试方法参照T/CCMA 0187-2024。'),
    ]
    return c

def insert_all():
    """主函数：流式重建body"""
    with zipfile.ZipFile(SRC, 'r') as zin:
        files = {name: zin.read(name) for name in zin.namelist()}
        xml_content = files['word/document.xml']
        root = ET.fromstring(xml_content)
        body = root.find(f'{W}body')
        orig_children = list(body)

        # 生成所有新内容
        C = create_content()
        all_new = {
            '2.1': C['ch2_1'],   # 0-9 elements
            '2.2': C['ch2_2'],   # 10-12 elements
            '3.1': C['ch3_1'],   # 13-16 elements
            't45': C['ch3_trend45'],  # 17-19 elements
            '4.6': C['ch4_6'],   # 20-22 elements
            'QFD': C['ch5_qfd'], # 23-30 elements
            'DRI': C['ch6_drive'], # 31-40 elements
            '7.10': C['ch7_10'], # 41-46 elements
        }

        # 先找到实际内容起点（跳过目录ToC）
        # 目录通常以"目录"开头，以"七、参考文献及专利"结尾
        # 实际内容以"选题背景及意义"开始
        toc_end = 0
        content_start = 0
        for i, elem in enumerate(orig_children):
            text = get_para_text(elem)
            if not text:
                continue
            # 找到目录的最后一项（参考文献）
            if text.strip() == '七、参考文献及专利':
                toc_end = i
            # 实际内容中"选题背景及意义"前没有带页码的数字
            if text.strip() == '选题背景及意义' and i > toc_end:
                content_start = i
                break
        if content_start == 0:
            # 容错：直接找"2.2 NVH技术发展历程"作为内容起点
            for i, elem in enumerate(orig_children):
                text = get_para_text(elem)
                if 'NVH技术发展历程' in text:
                    content_start = max(0, i - 5)
                    break

        print(f"目录结束于索引 {toc_end}，实际内容始于索引 {content_start}")

        # 确认锚点位置（在内容区域搜索，跳过目录）
        anchors_found = {}
        for i, elem in enumerate(orig_children):
            if i < content_start:
                continue
            text = get_para_text(elem)
            if not text:
                continue
            t = text.strip()
            # 实际内容中的标题文本（不含章节编号如"二、""2.1"等）
            if t == 'NVH技术发展历程':
                anchors_found['2.2'] = i
            if t == '1.国内外技术优劣势深度分析对比':
                anchors_found['3.1'] = i
            if t == '2.NVH技术发展趋势深度分析':
                anchors_found['3.2'] = i
            if t == '3.装车工况NVH特殊性分析' or t.startswith('3.装车工况NVH特殊性分析（'):                anchors_found['3.3'] = i
            if t == '五、舒适性NVH评价体系的重构建':
                anchors_found['ch5_old'] = i
            if t.startswith('主动减振方案（含前馈预判逻辑）'):
                anchors_found['ch6_old'] = i
            if t == '参考文献：' or t == '参考文献':
                anchors_found['ch7_ref'] = i

        print("找到的锚点:")
        for k, v in sorted(anchors_found.items(), key=lambda x: x[1]):
            print(f"  {k}: 索引 {v} (内容: {get_para_text(orig_children[v])[:50]})")

        # ===== 开始流式构建新body =====
        # 策略：遍历原元素，在锚点处插入新内容
        # 使用一个哨兵：在遍历过程中，遇到锚点时标记插入

        new_children = []
        insertion_state = {
            'inserted_2.1': False,
            'inserted_2.2': False,
            'inserted_3.1': False,
            'inserted_t45': False,
            'inserted_4.6': False,
            'inserted_QFD': False,
            'inserted_DRI': False,
            'inserted_7.10': False,
        }

        # 找到原3.1节末尾（即"3.2 NVH技术发展趋势深度分析"之前）
        # 和原3.2节中3个趋势的末尾（即"3.3装车工况"之前）
        sec3_1_before = anchors_found.get('3.2', 0)  # 在3.2之前插入3.1表
        sec3_2_before = anchors_found.get('3.3', 0)  # 在3.3之前插入趋势4-5

        for i, elem in enumerate(orig_children):
            if i < content_start:
                new_children.append(elem)
                continue

            text = get_para_text(elem)
            t = text.strip() if text else ''

            # === 插入点1: 在"NVH技术发展历程"之后插入2.1+2.2 ===
            if t == 'NVH技术发展历程' and not insertion_state['inserted_2.1']:
                new_children.append(elem)
                new_children.extend(C['ch2_1'])
                new_children.extend(C['ch2_2'])
                insertion_state['inserted_2.1'] = True
                insertion_state['inserted_2.2'] = True
                print(f"  在2.2之后插入了2.1+2.2（{len(C['ch2_1'])+len(C['ch2_2'])}个元素）")
                continue

            # === 插入点2: 在3.1末尾（2.NVH技术发展趋势深度分析之前）插入7维度对比表 ===
            if t == '2.NVH技术发展趋势深度分析' and not insertion_state['inserted_3.1']:
                new_children.extend(C['ch3_1'])
                insertion_state['inserted_3.1'] = True
                print(f"  在3.1节插入了7维度对比表（{len(C['ch3_1'])}个元素）")
                new_children.append(elem)
                continue

            # === 插入点3: 在3.2末尾（3.装车工况之前）插入趋势4-5 ===
            if (t == '3.装车工况NVH特殊性分析' or t.startswith('3.装车工况NVH特殊性分析（')) and not insertion_state['inserted_t45']:
                new_children.extend(C['ch3_trend45'])
                insertion_state['inserted_t45'] = True
                print(f"  在3.3之前插入了趋势4-5（{len(C['ch3_trend45'])}个元素）")
                new_children.append(elem)
                continue

            # === 插入点4: 在4.5末尾（五之前）插入4.6 ===
            # 判断：在ch4范围内且遇到"五、舒适性NVH评价体系"
            if t == '五、舒适性NVH评价体系的重构建' and not insertion_state['inserted_4.6']:
                # 先插入4.6
                new_children.extend(C['ch4_6'])
                insertion_state['inserted_4.6'] = True
                print(f"  在第4章末尾插入了4.6（{len(C['ch4_6'])}个元素）")
                # 再插入QFD（第五章）
                new_children.extend(C['ch5_qfd'])
                insertion_state['inserted_QFD'] = True
                print(f"  在第4章之后插入了QFD第五章（{len(C['ch5_qfd'])}个元素）")
                # 最后插入原第五章标题
                new_children.append(elem)
                continue

            # === 插入点5: 在6（原六）之前插入驱动技术方案第六章 ===
            if t.startswith('主动减振方案（含前馈预判逻辑）') and not insertion_state['inserted_DRI']:
                new_children.extend(C['ch6_drive'])
                insertion_state['inserted_DRI'] = True
                print(f"  在第5章（原六）之前插入了驱动方案第六章（{len(C['ch6_drive'])}个元素）")
                new_children.append(elem)
                continue

            # === 插入点6: 在参考文献之前插入7.10（追加到原第五章末尾）===
            if (t == '参考文献：' or t == '参考文献') and not insertion_state['inserted_7.10']:
                new_children.extend(C['ch7_10'])
                insertion_state['inserted_7.10'] = True
                print(f"  在参考文献之前插入了7.10（{len(C['ch7_10'])}个元素）")
                new_children.append(elem)
                continue

            # 其他元素按原样保留
            new_children.append(elem)

        # 检查是否所有内容都已插入
        for key, state in insertion_state.items():
            if not state:
                print(f"  警告：{key} 未插入！")

        # 清空body并填入新内容
        for child in list(body):
            body.remove(child)
        for child in new_children:
            body.append(child)

        # 保存
        files['word/document.xml'] = ET.tostring(root, encoding='unicode').encode('utf-8')
        with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as zout:
            for name, data in files.items():
                zout.writestr(name, data)

        print(f"\n完成！输出: {OUT}")
        print(f"原body元素: {len(orig_children)} → 新body元素: {len(new_children)}")

if __name__ == '__main__':
    insert_all()
