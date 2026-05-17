#!/d/Program\ Files/Python314/python
# -*- coding: utf-8 -*-
"""最终格式化：修复章节编号、目录、字体、重复文本"""

import zipfile, xml.etree.ElementTree as ET, os, re

SRC = r'c:\Users\Lenovo\OneDrive\Desktop\课程作业\Claude code修改后的版本\NVH_clean.docx'
OUT = r'c:\Users\Lenovo\OneDrive\Desktop\课程作业\Claude code修改后的版本\NVH舒适性作业_最终版.docx'

for prefix, uri in [
    ('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'),
    ('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'),
    ('xml', 'http://www.w3.org/XML/1998/namespace'),
]: ET.register_namespace(prefix, uri)

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
WA = W + 'val'  # Clark name for w:val attribute

def text_of(elem):
    if elem.tag != W + 'p': return ''
    return ''.join(t.text for t in elem.findall(f'.//{W}t') if t.text).strip()

def make_p(text, size=22, bold=False):
    p = ET.Element(W + 'p')
    pPr = ET.SubElement(p, W + 'pPr')
    s = ET.SubElement(pPr, W + 'spacing')
    s.set(WA, '360')
    r = ET.SubElement(p, W + 'r')
    rPr = ET.SubElement(r, W + 'rPr')
    if bold: ET.SubElement(rPr, W + 'b')
    for tn in [W + 'sz', W + 'szCs']:
        sz = ET.SubElement(rPr, tn)
        sz.set(WA, str(size))
    rf = ET.SubElement(rPr, W + 'rFonts')
    for a in [W + 'ascii', W + 'eastAsia', W + 'hAnsi']: rf.set(a, '宋体')
    t = ET.SubElement(r, W + 't')
    t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return p

def set_font(elem, size, bold):
    for r in elem.findall(f'.//{W}r'):
        rPr = r.find(W + 'rPr')
        if rPr is None:
            rPr = ET.SubElement(r, W + 'rPr')
        for tn in [W + 'sz', W + 'szCs']:
            sz = rPr.find(tn)
            if sz is None: sz = ET.SubElement(rPr, tn)
            sz.set(WA, str(size))
        b = rPr.find(W + 'b')
        if bold and b is None: ET.SubElement(rPr, W + 'b')
        if not bold and b is not None: rPr.remove(b)
        rf = rPr.find(W + 'rFonts')
        if rf is None: rf = ET.SubElement(rPr, W + 'rFonts')
        for a in [W + 'ascii', W + 'eastAsia', W + 'hAnsi']: rf.set(a, '宋体')

def replace_heading_text(elem, new_text):
    """替换标题文本，清除多余的run"""
    runs = elem.findall(f'.//{W}r')
    first_run = True
    for run in runs:
        ts = run.findall(f'.//{W}t')
        if first_run:
            for t in ts: t.text = ''
            if ts:
                ts[0].text = new_text
                ts[0].set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            first_run = False
        else:
            # 清除后续run的文本
            for t in ts: t.text = ''

def fix():
    with zipfile.ZipFile(SRC, 'r') as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
        root = ET.fromstring(files['word/document.xml'])
        body = root.find(f'{W}body')
        children = list(body)

        # ===== 1. 构建新目录 =====
        toc = [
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
        new_toc = [make_p(t, s, b) for t, s, b in toc]

        # ===== 2. 替换TOC =====
        toc_start = next(i for i, e in enumerate(children) if text_of(e) == '目录')
        # 找到TOC结尾：查找有field codes的最后一个章节条目
        toc_end = toc_start + 1
        for i in range(toc_start, min(toc_start + 40, len(children))):
            e = children[i]
            has_fld = bool(e.findall(f'.//{W}fldChar') or e.findall(f'.//{W}instrText'))
            t = text_of(e)
            if has_fld and ('参考文献' in t or '专利' in t):
                toc_end = i
        # 跳过TOC后的空行
        for i in range(toc_end + 1, min(toc_end + 10, len(children))):
            has_fld = bool(children[i].findall(f'.//{W}fldChar') or children[i].findall(f'.//{W}instrText'))
            if not has_fld and text_of(children[i]):
                toc_end = i - 1
                break

        before = list(children[:toc_start])
        after = list(children[toc_end + 1:])
        new_body = before + new_toc + after
        print(f'TOC替换: {toc_start}~{toc_end}, 共{len(toc)}条')

        # ===== 3. 文本替换（匹配内容文本） =====
        rename_map = {
            '五、舒适性NVH评价体系的重构建': '六、舒适性NVH评价体系的重构建',
            '六、面向NVH舒适性的驱动技术方案设计': '七、面向NVH舒适性的驱动技术方案设计',
        }
        rename_startswith = {
            '主动减振方案（含前馈预判逻辑）': '八、主动减振方案、多工况NVH联合优化及可行性分析',
        }

        replace_count = 0
        in_drive_ch = False
        for elem in new_body:
            if elem.tag != W + 'p': continue
            text = text_of(elem)
            if not text: continue

            # 跟踪当前章节（在rename之后处理，避免continue跳过替换）
            if text == '六、面向NVH舒适性的驱动技术方案设计' or text == '七、面向NVH舒适性的驱动技术方案设计':
                in_drive_ch = True
            if text.startswith('八、') or text.startswith('主动减振方案'):
                in_drive_ch = False

            # 精确匹配替换
            if text in rename_map:
                replace_heading_text(elem, rename_map[text])
                print(f'  替换: "{text}" → "{rename_map[text]}"')
                replace_count += 1

            # startswith匹配
            for pat, repl in rename_startswith.items():
                if text.startswith(pat):
                    replace_heading_text(elem, repl)
                    print(f'  替换: "{text[:40]}..." → "{repl[:40]}..."')
                    replace_count += 1

            # 7.10 → 6.10
            if text == '7.10 驱动系统NVH评价专项指标':
                replace_heading_text(elem, '6.10 驱动系统NVH评价专项指标')
                print(f'  替换: 7.10 → 6.10')
                replace_count += 1

            # 七→九
            if text == '七、参考文献及专利':
                replace_heading_text(elem, '九、参考文献及专利')
                print(f'  替换: 七→九')
                replace_count += 1

            # 驱动方案内6.x → 7.x
            if in_drive_ch:
                m = re.match(r'^6\.(\d+)', text)
                if m:
                    new = f'7.{m.group(1)}{text[m.end():]}'
                    replace_heading_text(elem, new)
                    print(f'  替换: "{text[:30]}" → "{new[:30]}"')
                    replace_count += 1

        print(f'文本替换: {replace_count}处')

        # ===== 4. 统一字体 =====
        font_fixes = 0
        for elem in new_body:
            if elem.tag != W + 'p': continue
            text = text_of(elem)
            if not text: continue
            if any(text.startswith(p) for p in ['一、', '二、', '三、', '四、', '五、', '六、', '七、', '八、', '九、']):
                set_font(elem, 24, True); font_fixes += 1
            elif re.match(r'^\d+\.\d+', text) and any(c.isdigit() for c in text[:4]):
                set_font(elem, 22, True); font_fixes += 1
            elif text.startswith('趋势'):
                set_font(elem, 22, True); font_fixes += 1

        print(f'字体调整: {font_fixes}段')

        # ===== 5. 应用新body =====
        for child in list(body): body.remove(child)
        for child in new_body: body.append(child)

        files['word/document.xml'] = ET.tostring(root, encoding='unicode').encode('utf-8')
        with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as zout:
            for name, data in files.items(): zout.writestr(name, data)

        # ===== 6. 验证 =====
        with zipfile.ZipFile(OUT) as z:
            r2 = ET.fromstring(z.read('word/document.xml'))
            for i, child in enumerate(r2.find(f'{W}body')):
                if child.tag != W + 'p': continue
                t = text_of(child)
                for kw in ['六、舒适性NVH', '七、面向NVH', '八、主动', '九、参考', '6.10 驱动',
                          '7.1 ', '7.2 ', '7.3 ', '7.4 ', '7.5 ']:
                    if t.startswith(kw):
                        sz = child.find(f'.//{W}sz')
                        sv = sz.get(WA) if sz is not None else '?'
                        print(f'  ✓ [{i}] size={sv} {t[:50]}')
                        break

        print(f'\n✅ 完成! {OUT}')

if __name__ == '__main__':
    fix()
