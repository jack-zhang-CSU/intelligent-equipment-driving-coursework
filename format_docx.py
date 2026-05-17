#!/d/Program\ Files/Python314/python
# -*- coding: utf-8 -*-
"""格式化脚本：更新目录、章节编号、字体大小"""

import zipfile, xml.etree.ElementTree as ET, os, copy

SRC = r'c:\Users\Lenovo\OneDrive\Desktop\课程作业\Claude code修改后的版本\NVH_修改版_final.docx'
OUT = r'c:\Users\Lenovo\OneDrive\Desktop\课程作业\Claude code修改后的版本\NVH_修改版_格式化.docx'

# 注册命名空间
for prefix, uri in [
    ('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'),
    ('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'),
    ('xml', 'http://www.w3.org/XML/1998/namespace'),
    ('mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006'),
    ('w14', 'http://schemas.microsoft.com/office/word/2010/wordml'),
    ('a', 'http://schemas.openxmlformats.org/drawingml/2006/main'),
    ('pic', 'http://schemas.openxmlformats.org/drawingml/2006/picture'),
    ('wps', 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'),
]:
    ET.register_namespace(prefix, uri)

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

def tag(name): return f'{W}{name}'

def get_p_text(elem):
    if elem.tag != tag('p'): return ''
    texts = [t.text for t in elem.findall(f'.//{W}t') if t.text]
    return ''.join(texts).strip()

def make_simple_para(text, size=22, bold=False, font='宋体'):
    """创建格式简单的段落"""
    p = ET.Element(tag('p'))
    pPr = ET.SubElement(p, tag('pPr'))
    spacing = ET.SubElement(pPr, tag('spacing'))
    spacing.set(tag('line'), '360')
    spacing.set(tag('lineRule'), 'auto')
    # 设置大纲级别使TOC可识别
    outlineLvl = ET.SubElement(pPr, tag('outlineLvl'))
    if bold:
        outlineLvl.set(tag('val'), '0')  # 1级大纲

    r = ET.SubElement(p, tag('r'))
    rPr = ET.SubElement(r, tag('rPr'))
    if bold:
        ET.SubElement(rPr, tag('b'))
    sz_el = ET.SubElement(rPr, tag('sz'))
    sz_el.set(tag('val'), str(size))
    szCs = ET.SubElement(rPr, tag('szCs'))
    szCs.set(tag('val'), str(size))
    rFonts = ET.SubElement(rPr, tag('rFonts'))
    rFonts.set(tag('ascii'), font)
    rFonts.set(tag('eastAsia'), font)
    rFonts.set(tag('hAnsi'), font)
    t = ET.SubElement(r, tag('t'))
    t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return p

def fix_all():
    with zipfile.ZipFile(SRC, 'r') as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
        root = ET.fromstring(files['word/document.xml'])
        body = root.find(f'{W}body')
        children = list(body)

        # ========== 1. 构建新目录文本 ==========
        # 需要包含所有章节的新编号
        new_toc_entries = [
            ('目录', True, 28),  # title
            ('一、选题背景及意义', False, 22),
            ('  1.智能挖掘机行业发展历程梳理', False, 22),
            ('  2.挖掘机装车作业典型事故案例收集', False, 22),
            ('  3.NVH的工程意义阐述', False, 22),
            ('  4.安全技术演进（被动→主动→智能）', False, 22),
            ('二、发展历程及主要技术特征', False, 22),
            ('  2.1 驱动技术发展历程及其对NVH的影响', False, 22),
            ('  2.2 装车作业驱动系统的NVH技术特征', False, 22),
            ('三、国内、国外技术分析和技术发展趋势', False, 22),
            ('  3.1 国内外企业NVH-驱动技术综合对比分析', False, 22),
            ('  3.2 驱动技术与NVH融合的技术发展趋势', False, 22),
            ('  3.3 装车工况NVH特殊性分析', False, 22),
            ('四、舒适性NVH与人机工程优化', False, 22),
            ('  4.1-4.5 舒适性NVH与人机工程优化', False, 22),
            ('  4.6 驱动系统-结构系统耦合优化', False, 22),
            ('五、基于QFD的NVH舒适性需求分析与驱动方案映射', False, 22),
            ('六、舒适性NVH评价体系的重构建', False, 22),
            ('  6.10 驱动系统NVH评价专项指标', False, 22),
            ('七、面向NVH舒适性的驱动技术方案设计', False, 22),
            ('  7.1 "电-液-控"三元协同驱动架构', False, 22),
            ('  7.2 EHA+EMA异构冗余驱动', False, 22),
            ('  7.3 分布式恒压网（DCPN）', False, 22),
            ('  7.4 工况自适应的主动减振方案', False, 22),
            ('  7.5 电动驱动相对于液压驱动的NVH优势对比', False, 22),
            ('八、主动减振方案、多工况NVH联合优化及可行性分析', False, 22),
            ('九、参考文献及专利', False, 22),
        ]

        # 生成新目录段落
        new_toc_paras = []
        for text, bold, size in new_toc_entries:
            new_toc_paras.append(make_simple_para(text, size=size, bold=bold, font='宋体'))

        # ========== 2. 定位并替换TOC区域 ==========
        # TOC区域：从"目录"（索引15）到"七、参考文献及专利"ToC项（索引40）
        toc_start = -1
        toc_end = -1
        for i, elem in enumerate(children):
            text = get_p_text(elem)
            if text == '目录':
                toc_start = i
            # ToC结束：找到TOC中最后的参考文献条目，下一个就是实际内容
            if text == '七、参考文献及专利' and toc_start >= 0 and i > toc_start:
                toc_end = i
                break

        if toc_start < 0 or toc_end < 0:
            print(f'未找到目录区域(toc_start={toc_start}, toc_end={toc_end})')
            # 容错
            toc_start = 15
            toc_end = 40

        print(f'目录区域: 索引 {toc_start} ~ {toc_end}，替换为 {len(new_toc_paras)} 条新目录项')

        # ========== 3. 重编号章节 ==========
        # 扫描内容区域，替换章节编号
        replace_rules = []
        for i in range(toc_end + 1, len(children)):
            text = get_p_text(children[i])
            if not text:
                continue

            # 原五→六 (第一个出现的"五、"是QFD，保留；第二个是评价体系，改六)
            if text == '五、舒适性NVH评价体系的重构建':
                replace_rules.append((i, '六、舒适性NVH评价体系的重构建'))
            # 新六→七
            if text == '六、面向NVH舒适性的驱动技术方案设计':
                replace_rules.append((i, '七、面向NVH舒适性的驱动技术方案设计'))
            # 原六→八（注意：原六没有"六、"前缀，只有"主动减振方案..."）
            if text.startswith('主动减振方案（含前馈预判逻辑）'):
                replace_rules.append((i, '八、主动减振方案、多工况NVH联合优化及可行性分析'))
            # 原七→九
            if text == '七、参考文献及专利':
                replace_rules.append((i, '九、参考文献及专利'))
            # 7.10 → 6.10（评价体系新增子节）
            if text == '7.10 驱动系统NVH评价专项指标':
                replace_rules.append((i, '6.10 驱动系统NVH评价专项指标'))
            # 新6.2中的"七、" → 在旧七改九后不用改，但新七（驱动方案）中的"6."要改成"7."
            # 新内容中的"6.1" "6.2"等驱动方案章节号
            if text.startswith('6.') and i > toc_end:
                # 只在驱动方案章节范围内的6.x要改
                pass  # 下面单独处理

        # 处理驱动方案章节的6.x → 7.x
        found_drive_chapter = False
        for i in range(toc_end + 1, len(children)):
            text = get_p_text(children[i])
            if not text:
                continue
            if text == '六、面向NVH舒适性的驱动技术方案设计':
                found_drive_chapter = True
                continue
            if text.startswith('八、') or text.startswith('主动减振方案'):
                found_drive_chapter = False
                continue

            if found_drive_chapter:
                # 替换6.x → 7.x
                import re
                new_text = re.sub(r'^6\.(\d+)', r'7.\1', text)
                if new_text != text:
                    replace_rules.append((i, new_text))

        print(f'章节重编号: {len(replace_rules)} 处修改')

        # ========== 4. 执行替换 ==========
        # 先替换TOC区域
        before_toc = children[:toc_start]  # 目录标题之前的元素
        after_toc = children[toc_end + 1:]  # TOC之后的内容

        # 新body构建：保留"目录"标题，替换TOC条目
        new_body_order = list(before_toc)  # 包括"目录"标题
        # 修改"目录"的outlineLvl，使其不被TOC索引
        for elem in new_body_order:
            for pPr in elem.findall(f'.//{W}pPr'):
                for ol in pPr.findall(f'{W}outlineLvl'):
                    pPr.remove(ol)

        new_body_order.extend(new_toc_paras)  # 新目录条目
        new_body_order.extend(after_toc)      # 之后的内容

        # 应用文本替换
        replace_map = {idx: text for idx, text in replace_rules}
        for i, elem in enumerate(new_body_order):
            if i in replace_map:
                new_text = replace_map[i]
                # 找到段落中的第一个t元素，替换其文本
                t_elements = elem.findall(f'.//{W}t')
                if t_elements:
                    # 清除原有文本
                    for t in t_elements:
                        t.text = ''
                    # 设置新文本到第一个t
                    t_elements[0].text = new_text
                    t_elements[0].set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

        # ========== 5. 修复新内容的字体大小 ==========
        # 扫描新内容段落，统一字体大小
        for i, elem in enumerate(new_body_order):
            if elem.tag != tag('p'):
                continue
            text = get_p_text(elem)
            if not text:
                continue

            # 判断标题级别并设置对应的字体大小
            is_chapter = any(text.startswith(p) for p in ['一、', '二、', '三、', '四、', '五、', '六、', '七、', '八、', '九、'])
            is_sub_heading = any(text.startswith(p) for p in ['2.1', '2.2', '3.1', '3.2', '3.3', '4.1', '4.2', '4.3', '4.4', '4.5', '4.6', '5.1', '5.2', '5.3', '5.4', '6.1', '6.2', '6.3', '6.4', '6.5', '6.10', '7.1', '7.2', '7.3', '7.4', '7.5'])
            is_sub_sub = text.startswith('（') or text.startswith('①') or text.startswith('②') or text.startswith('③')
            is_trend = text.startswith('趋势')
            is_4stage = any(text.startswith(p) for p in ['（一）机械', '（二）电液', '（三）电动', '（四）智能'])

            # 只有新内容需要修复字体（ToC之前的旧内容不动）
            # 检测是否为我们的新内容
            is_new = any(text.startswith(p) for p in [
                '2.1', '2.2', '3.1 国内', '趋势', '4.6', '五、基于QFD', '5.1', '5.2', '5.3', '5.4',
                '六、舒适性NVH评价体系', '6.10', '七、面向NVH', '7.1', '7.2', '7.3', '7.4', '7.5',
                '八、主动减振', '九、参考文献',
                '（一）机械', '（二）电液', '（三）电动', '（四）智能',
                'NVH（噪声', '此阶段以', '以"电池', '以"EHA', '如3.3节', '为了全面评估',
                'EHA/EMA的', 'DCPN对', '电动化是', '在重构的NVH', '①电机啸叫', '①悬置传递率',
                '评价单执行器', '在原有评价', '传统NVH优化', '驱动系统的安装',
                '前文从技术', 'QFD是一种', '基于雅下工程', '将上述客户', '根据质量屋',
                '上述排序为', '基于QFD分析', '本方案以', 'EHA（电静压', '从NVH改善',
                '电动化也引入', '（一）驱动系统噪声', '（二）驱动系统振动', '（三）驱动系统冗余', '（四）评价流程补充',
            ])
            if not is_new and i < len(before_toc):
                continue
            if not is_new and not is_chapter and not is_sub_heading:
                continue

            # 设置字体大小
            target_size = 21  # default body
            target_bold = False
            target_font = '宋体'

            if is_chapter:
                target_size = 24
                target_bold = True
            elif is_sub_heading:
                target_size = 22
                target_bold = True
            elif is_sub_sub:
                target_size = 22
                target_bold = False
            elif is_trend:
                target_size = 22
                target_bold = True
            elif is_4stage:
                target_size = 22
                target_bold = False
            elif is_new:
                # 正文保持不动（size=21）
                continue

            # 应用字体设置到段落的所有run
            for r in elem.findall(f'.//{W}r'):
                rPr = r.find(f'{W}rPr')
                if rPr is None:
                    rPr = ET.SubElement(r, tag('rPr'))

                # 设置字号
                for sz_tag in ['sz', 'szCs']:
                    sz_el = rPr.find(tag(sz_tag))
                    if sz_el is None:
                        sz_el = ET.SubElement(rPr, tag(sz_tag))
                    sz_el.set(tag('val'), str(target_size))

                # 设置加粗
                b_el = rPr.find(tag('b'))
                if target_bold:
                    if b_el is None:
                        ET.SubElement(rPr, tag('b'))
                else:
                    if b_el is not None:
                        rPr.remove(b_el)

                # 设置字体
                rFonts = rPr.find(tag('rFonts'))
                if rFonts is None:
                    rFonts = ET.SubElement(rPr, tag('rFonts'))
                rFonts.set(tag('ascii'), target_font)
                rFonts.set(tag('eastAsia'), target_font)
                rFonts.set(tag('hAnsi'), target_font)

        # ========== 6. 清理body并写入 ==========
        for child in list(body):
            body.remove(child)
        for child in new_body_order:
            body.append(child)

        files['word/document.xml'] = ET.tostring(root, encoding='unicode').encode('utf-8')
        with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as zout:
            for name, data in files.items():
                zout.writestr(name, data)

        print(f'\n格式化完成！输出: {OUT}')
        print(f'元素数: {len(children)} → {len(new_body_order)}')

        # 验证关键修改
        with zipfile.ZipFile(OUT) as z:
            r2 = ET.fromstring(z.read('word/document.xml'))
            b2 = r2.find(f'{W}body')
            for i, child in enumerate(b2):
                if child.tag != tag('p'):
                    continue
                t = get_p_text(child)
                if t in ['六、舒适性NVH评价体系的重构建', '七、面向NVH舒适性的驱动技术方案设计',
                         '八、主动减振方案、多工况NVH联合优化及可行性分析',
                         '九、参考文献及专利', '6.10 驱动系统NVH评价专项指标']:
                    # Check size
                    sz = child.find(f'.//{W}sz')
                    sz_val = sz.get(tag('val')) if sz is not None else '?'
                    print(f'  ✓ 索引{i}: "{t}" size={sz_val}')

if __name__ == '__main__':
    fix_all()
