#!/d/Program\ Files/Python314/python
# -*- coding: utf-8 -*-
"""格式化脚本v2：基于文本匹配的章节重编号+TOC重建+字体调整"""

import zipfile, xml.etree.ElementTree as ET, os, re

SRC = r'c:\Users\Lenovo\OneDrive\Desktop\课程作业\Claude code修改后的版本\NVH_修改版_final.docx'
OUT = r'c:\Users\Lenovo\OneDrive\Desktop\课程作业\Claude code修改后的版本\NVH_修改版_格式化.docx'

for prefix, uri in [
    ('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'),
    ('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'),
    ('xml', 'http://www.w3.org/XML/1998/namespace'),
    ('mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006'),
    ('w14', 'http://schemas.microsoft.com/office/word/2010/wordml'),
    ('a', 'http://schemas.openxmlformats.org/drawingml/2006/main'),
    ('pic', 'http://schemas.openxmlformats.org/drawingml/2006/picture'),
]: ET.register_namespace(prefix, uri)

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
def tag(n): return f'{W}{n}'
def p_text(elem):
    if elem.tag != tag('p'): return ''
    return ''.join(t.text for t in elem.findall(f'.//{W}t') if t.text).strip()

def make_p(text, size=22, bold=False, font='宋体'):
    p = ET.Element(tag('p'))
    pPr = ET.SubElement(p, tag('pPr'))
    s = ET.SubElement(pPr, tag('spacing'))
    s.set(tag('line'), '360'); s.set(tag('lineRule'), 'auto')
    r = ET.SubElement(p, tag('r'))
    rPr = ET.SubElement(r, tag('rPr'))
    if bold: ET.SubElement(rPr, tag('b'))
    for tname in ['sz', 'szCs']:
        sz = ET.SubElement(rPr, tag(tname))
        sz.set(tag('val'), str(size))
    rf = ET.SubElement(rPr, tag('rFonts'))
    for a in ['ascii', 'eastAsia', 'hAnsi']: rf.set(tag(a), font)
    t = ET.SubElement(r, tag('t'))
    t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return p

def set_run_font(run, size=21, bold=False, font='宋体'):
    rPr = run.find(tag('rPr'))
    if rPr is None:
        rPr = ET.SubElement(run, tag('rPr'))
    for tname in ['sz', 'szCs']:
        sz = rPr.find(tag(tname))
        if sz is None: sz = ET.SubElement(rPr, tag(tname))
        sz.set(tag('val'), str(size))
    b = rPr.find(tag('b'))
    if bold and b is None: ET.SubElement(rPr, tag('b'))
    if not bold and b is not None: rPr.remove(b)
    rf = rPr.find(tag('rFonts'))
    if rf is None: rf = ET.SubElement(rPr, tag('rFonts'))
    for a in ['ascii', 'eastAsia', 'hAnsi']: rf.set(tag(a), font)

def fix():
    with zipfile.ZipFile(SRC, 'r') as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
        root = ET.fromstring(files['word/document.xml'])
        body = root.find(f'{W}body')
        children = list(body)

        # ===== 1. 构建新目录 =====
        toc_items = [
            ('目录', 28, True),
            ('一、选题背景及意义', 22, False),
            ('二、发展历程及主要技术特征', 22, False),
            ('  2.1 驱动技术发展历程及其对NVH的影响', 22, False),
            ('  2.2 装车作业驱动系统的NVH技术特征', 22, False),
            ('三、国内、国外技术分析和技术发展趋势', 22, False),
            ('  3.1 国内外企业NVH-驱动技术综合对比分析', 22, False),
            ('  3.2 驱动技术与NVH融合的技术发展趋势', 22, False),
            ('  3.3 装车工况NVH特殊性分析', 22, False),
            ('四、舒适性NVH与人机工程优化', 22, False),
            ('  4.1-4.5 舒适性NVH与人机工程优化', 22, False),
            ('  4.6 驱动系统-结构系统耦合优化', 22, False),
            ('五、基于QFD的NVH舒适性需求分析与驱动方案映射', 22, False),
            ('六、舒适性NVH评价体系的重构建', 22, False),
            ('  6.10 驱动系统NVH评价专项指标', 22, False),
            ('七、面向NVH舒适性的驱动技术方案设计', 22, False),
            ('  7.1 "电-液-控"三元协同驱动架构', 22, False),
            ('  7.2 EHA+EMA异构冗余驱动', 22, False),
            ('  7.3 分布式恒压网（DCPN）', 22, False),
            ('  7.4 工况自适应的主动减振方案', 22, False),
            ('  7.5 电动驱动相对于液压驱动的NVH优势对比', 22, False),
            ('八、主动减振方案、多工况NVH联合优化及可行性分析', 22, False),
            ('九、参考文献及专利', 22, False),
        ]
        new_toc = [make_p(text, size, bold) for text, size, bold in toc_items]

        # ===== 2. 找到TOC区域 =====
        toc_start = 0
        for i, e in enumerate(children):
            if p_text(e) == '目录':
                toc_start = i
                break

        # TOC结束：找到ToC的最后一个条目（"七、参考文献及专利"）
        toc_end = toc_start + 1
        for i in range(toc_start, min(toc_start + 30, len(children))):
            t = p_text(children[i])
            # ToC field entries contain HYPERLINK
            has_fld = len(children[i].findall(f'.//{W}fldChar')) > 0 or len(children[i].findall(f'.//{W}instrText')) > 0
            if t == '七、参考文献及专利' and has_fld:
                toc_end = i
                break

        # 后移直到不在TOC区域
        for i in range(toc_end + 1, min(toc_end + 10, len(children))):
            t = p_text(children[i])
            has_fld = len(children[i].findall(f'.//{W}fldChar')) > 0 or len(children[i].findall(f'.//{W}instrText')) > 0
            if not has_fld and t:
                toc_end = i - 1
                break

        print(f'TOC区域: 索引 {toc_start} ~ {toc_end}')

        # ===== 3. 构建新body =====
        before = list(children[:toc_start])       # 目录标题之前
        after = list(children[toc_end + 1:])      # TOC之后的内容

        new_body = before + new_toc + after

        # ===== 4. 文本替换（基于内容匹配，不依赖索引）=====
        replacements = [
            # (search_pattern, replace_func)
            ('五、舒适性NVH评价体系的重构建', lambda m: '六、舒适性NVH评价体系的重构建'),
            ('六、面向NVH舒适性的驱动技术方案设计', lambda m: '七、面向NVH舒适性的驱动技术方案设计'),
            ('7.10 驱动系统NVH评价专项指标', lambda m: '6.10 驱动系统NVH评价专项指标'),
            ('七、参考文献及专利', lambda m: '九、参考文献及专利'),
        ]
        # 原六无章节号前缀，需要特殊处理
        # "主动减振方案（含前馈预判逻辑）" → "八、主动减振方案..."
        orig_ch6 = '主动减振方案（含前馈预判逻辑）'
        ch6_replacement = '八、主动减振方案、多工况NVH联合优化及可行性分析'

        # 6.x → 7.x in the drive technology chapter
        in_drive_ch = False
        replace_count = 0

        for elem in new_body:
            if elem.tag != tag('p'):
                continue
            text = p_text(elem)
            if not text:
                continue

            # 找到驱动方案章节范围
            if text == '六、面向NVH舒适性的驱动技术方案设计' or text == '七、面向NVH舒适性的驱动技术方案设计':
                in_drive_ch = True
                continue
            if '八、' in text or '主动减振方案' in text:
                in_drive_ch = False

            # 替换原六章节标题
            if text.startswith(orig_ch6):
                _replace_text(elem, ch6_replacement)
                replace_count += 1
                print(f'  替换原六: "{text[:30]}..." → "{ch6_replacement[:30]}..."')

            # 替换其他匹配项
            for pattern, replacer in replacements:
                if pattern == text or text.startswith(pattern):
                    new = replacer(pattern)
                    _replace_text(elem, new)
                    replace_count += 1
                    print(f'  替换: "{text[:40]}" → "{new[:40]}"')
                    break

            # 驱动方案章节内的6.x → 7.x
            if in_drive_ch:
                m = re.match(r'^6\.(\d+)', text)
                if m:
                    new_text = f'7.{m.group(1)}{text[m.end():]}'
                    _replace_text(elem, new_text)
                    replace_count += 1
                    print(f'  替换: "{text[:30]}" → "{new_text[:30]}"')

        print(f'文本替换: {replace_count} 处')

        # ===== 5. 统一字体大小 =====
        font_fixes = 0
        for elem in new_body:
            if elem.tag != tag('p'):
                continue
            text = p_text(elem)
            if not text:
                continue

            # 检测标题等级
            if any(text.startswith(p) for p in ['一、', '二、', '三、', '四、', '五、', '六、', '七、', '八、', '九、']):
                size, bold = 24, True
            elif re.match(r'^\d+\.\d+', text) or text.startswith('趋势'):
                size, bold = 22, True
            elif text.startswith('（'):
                size, bold = 22, False
            else:
                continue  # 正文不改

            # 应用到段落的所有run
            for run in elem.findall(f'.//{W}r'):
                set_run_font(run, size, bold)
                font_fixes += 1

        print(f'字体调整: {font_fixes} 个run')

        # ===== 6. 保存 =====
        for child in list(body):
            body.remove(child)
        for child in new_body:
            body.append(child)

        files['word/document.xml'] = ET.tostring(root, encoding='unicode').encode('utf-8')
        with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as zout:
            for name, data in files.items():
                zout.writestr(name, data)

        # ===== 7. 验证 =====
        print(f'\n验证输出文档:')
        with zipfile.ZipFile(OUT) as z:
            r2 = ET.fromstring(z.read('word/document.xml'))
            b2 = r2.find(f'{W}body')
            verify_targets = ['六、舒适性NVH评价体系', '七、面向NVH舒适性', '八、主动减振方案',
                            '九、参考文献', '6.10 驱动系统NVH']
            for i, child in enumerate(b2):
                t = p_text(child)
                for vt in verify_targets:
                    if vt in t:
                        sz = child.find(f'.//{W}sz')
                        sz_v = sz.get(tag('val')) if sz is not None else '?'
                        print(f'  ✓ [{i}] {t[:45]} (size={sz_v})')
                        break

        print(f'\n完成! {OUT}')

def _replace_text(elem, new_text):
    """替换段落文本（保留第一个run，清空其他run）"""
    runs = elem.findall(f'.//{W}r')
    if not runs:
        return
    # 清空第一个run的文本，删除其他run
    for idx, run in enumerate(runs):
        t_elements = run.findall(f'.//{W}t')
        if idx == 0:
            for t in t_elements:
                t.text = ''
            if t_elements:
                t_elements[0].text = new_text
                t_elements[0].set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            else:
                t = ET.SubElement(run, tag('t'))
                t.text = new_text
                t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        else:
            # 删除多余的run
            pass  # 保留原有run结构

if __name__ == '__main__':
    fix()
