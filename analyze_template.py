#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""提取 Word 模版的完整样式规范，输出 JSON 配置文件。"""
import json
import re
import zipfile
from pathlib import Path
from lxml import etree
import docx
from docx import Document
from docx.oxml.ns import qn

TEMPLATE = r"C:\KK\BaiduSyncdisk\2026年心理委员与朋辈辅导技能展示活动第二轮通知(1).docx"
NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
}

def get_style_xml(styles_root, style_id):
    for st in styles_root.findall(qn('w:style')):
        if st.get(qn('w:styleId')) == style_id:
            return st
    return None

def rpr_info(rpr):
    """从 rPr 提取字体/字号等信息。"""
    info = {}
    if rpr is None:
        return info
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is not None:
        info['ascii'] = rfonts.get(qn('w:ascii'))
        info['hAnsi'] = rfonts.get(qn('w:hAnsi'))
        info['eastAsia'] = rfonts.get(qn('w:eastAsia'))
        info['cs'] = rfonts.get(qn('w:cs'))
    sz = rpr.find(qn('w:sz'))
    if sz is not None:
        info['size'] = int(sz.get(qn('w:val'))) / 2  # half-points -> pt
    szcs = rpr.find(qn('w:szCs'))
    if szcs is not None:
        info['sizeCs'] = int(szcs.get(qn('w:val'))) / 2
    color = rpr.find(qn('w:color'))
    if color is not None:
        info['color'] = color.get(qn('w:val'))
    b = rpr.find(qn('w:b'))
    if b is not None:
        info['bold'] = (b.get(qn('w:val')) in (None, 'true', '1', 'on'))
    i = rpr.find(qn('w:i'))
    if i is not None:
        info['italic'] = (i.get(qn('w:val')) in (None, 'true', '1', 'on'))
    return info

def ppr_info(ppr):
    info = {}
    if ppr is None:
        return info
    jc = ppr.find(qn('w:jc'))
    if jc is not None:
        info['alignment'] = jc.get(qn('w:val'))
    spacing = ppr.find(qn('w:spacing'))
    if spacing is not None:
        sp = {}
        for attr in ('w:before', 'w:after', 'w:line', 'w:lineRule', 'w:beforeLines', 'w:afterLines'):
            v = spacing.get(qn(attr))
            if v is not None:
                sp[attr.split(':')[1]] = v
        if sp:
            info['spacing'] = sp
    ind = ppr.find(qn('w:ind'))
    if ind is not None:
        indd = {}
        for attr in ('w:left', 'w:right', 'w:firstLine', 'w:hanging',
                     'w:leftChars', 'w:rightChars', 'w:firstLineChars'):
            v = ind.get(qn(attr))
            if v is not None:
                indd[attr.split(':')[1]] = v
        if indd:
            info['indent'] = indd
    outline = ppr.find(qn('w:outlineLvl'))
    if outline is not None:
        info['outlineLvl'] = int(outline.get(qn('w:val')))
    return info

def main():
    doc = Document(TEMPLATE)
    # 解压读取 xml
    z = zipfile.ZipFile(TEMPLATE)
    styles_xml = etree.fromstring(z.read('word/styles.xml'))
    doc_xml = etree.fromstring(z.read('word/document.xml'))

    spec = {'template': TEMPLATE, 'styles': {}, 'page': {}, 'used_styles': {}}

    # 默认 Normal 样式
    normal = get_style_xml(styles_xml, 'Normal') or get_style_xml(styles_xml, 'DocDefault')
    if normal is not None:
        spec['styles']['Normal'] = {
            'rpr': rpr_info(normal.find(qn('w:rPr'))),
            'ppr': ppr_info(normal.find(qn('w:pPr'))),
        }

    # 提取文档中实际用到的样式（按出现频率）
    style_count = {}
    for p in doc_xml.iter(qn('w:p')):
        ppr = p.find(qn('w:pPr'))
        if ppr is not None:
            pstyle = ppr.find(qn('w:pStyle'))
            if pstyle is not None:
                sid = pstyle.get(qn('w:val'))
                style_count[sid] = style_count.get(sid, 0) + 1
    # 也看直接 rPr 的默认
    spec['used_styles'] = dict(sorted(style_count.items(), key=lambda x: -x[1]))

    # 对每个用到的样式，提取规范
    all_styles = set(style_count.keys())
    # 额外纳入常见标题/正文样式
    for sid in list(all_styles):
        st = get_style_xml(styles_xml, sid)
        if st is None:
            spec['styles'][sid] = {'missing': True}
            continue
        name_el = st.find(qn('w:name'))
        name = name_el.get(qn('w:val')) if name_el is not None else sid
        based = st.get(qn('w:basedOn'))
        spec['styles'][sid] = {
            'name': name,
            'basedOn': based,
            'rpr': rpr_info(st.find(qn('w:rPr'))),
            'ppr': ppr_info(st.find(qn('w:pPr'))),
        }

    # 页面设置：读取第一节
    sec = doc.sections[0]
    spec['page'] = {
        'page_width_cm': round(sec.page_width.cm, 2),
        'page_height_cm': round(sec.page_height.cm, 2),
        'left_margin_cm': round(sec.left_margin.cm, 2),
        'right_margin_cm': round(sec.right_margin.cm, 2),
        'top_margin_cm': round(sec.top_margin.cm, 2),
        'bottom_margin_cm': round(sec.bottom_margin.cm, 2),
        'header_distance_cm': round(sec.header_distance.cm, 2) if sec.header_distance else None,
        'footer_distance_cm': round(sec.footer_distance.cm, 2) if sec.footer_distance else None,
        'gutter_cm': round(sec.gutter.cm, 2) if sec.gutter else 0,
    }

    # 文档大体结构：列出前若干段落的文本与所用样式，帮助理解语义
    structure = []
    for i, p in enumerate(doc.paragraphs[:60]):
        if not p.text.strip():
            continue
        structure.append({
            'idx': i,
            'style': p.style.name if p.style else None,
            'style_id': p.style.style_id if p.style else None,
            'align': p.alignment,
            'text': p.text[:60],
        })
    spec['structure_sample'] = structure

    out = Path('template_spec.json')
    out.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding='utf-8')
    print('已写出', out, '大小', out.stat().st_size)
    # 打印摘要
    print('\n=== 页面 ===')
    print(json.dumps(spec['page'], ensure_ascii=False))
    print('\n=== Normal 样式 ===')
    print(json.dumps(spec['styles'].get('Normal'), ensure_ascii=False, indent=2))
    print('\n=== 用到的样式(频率) ===')
    for k, v in spec['used_styles'].items():
        print(f'  {k}: {v}')

if __name__ == '__main__':
    main()
