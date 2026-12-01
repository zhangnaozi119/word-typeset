#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""逐段提取直接格式，按格式特征聚类出排版类型规则。"""
import json
import zipfile
from collections import defaultdict
from lxml import etree
from docx import Document
from docx.oxml.ns import qn

TEMPLATE = r"C:\KK\BaiduSyncdisk\2026年心理委员与朋辈辅导技能展示活动第二轮通知(1).docx"

def run_rpr(r):
    rpr = r.find(qn('w:rPr'))
    info = {}
    if rpr is None:
        return info, None
    rf = rpr.find(qn('w:rFonts'))
    if rf is not None:
        info['ea'] = rf.get(qn('w:eastAsia'))
        info['ascii'] = rf.get(qn('w:ascii'))
        info['hAnsi'] = rf.get(qn('w:hAnsi'))
    sz = rpr.find(qn('w:sz'))
    if sz is not None:
        info['sz'] = int(sz.get(qn('w:val'))) / 2
    b = rpr.find(qn('w:b'))
    if b is not None:
        info['b'] = b.get(qn('w:val')) in (None, 'true', '1', 'on')
    color = rpr.find(qn('w:color'))
    if color is not None:
        info['color'] = color.get(qn('w:val'))
    return info, r.text

def para_direct(p):
    ppr = p.find(qn('w:pPr'))
    info = {'align': None, 'before': None, 'after': None, 'line': None,
            'lineRule': None, 'firstLine': None, 'left': None, 'right': None}
    if ppr is not None:
        jc = ppr.find(qn('w:jc'))
        if jc is not None:
            info['align'] = jc.get(qn('w:val'))
        sp = ppr.find(qn('w:spacing'))
        if sp is not None:
            info['before'] = sp.get(qn('w:before'))
            info['after'] = sp.get(qn('w:after'))
            info['line'] = sp.get(qn('w:line'))
            info['lineRule'] = sp.get(qn('w:lineRule'))
        ind = ppr.find(qn('w:ind'))
        if ind is not None:
            info['firstLine'] = ind.get(qn('w:firstLine'))
            info['left'] = ind.get(qn('w:left'))
            info['right'] = ind.get(qn('w:right'))
    # 取第一个非空 run 的格式作为代表
    runs = []
    for r in p.findall(qn('w:r')):
        ri, txt = run_rpr(r)
        if txt is None:
            txt = ''
        runs.append((ri, txt))
    rep = runs[0][0] if runs else {}
    info['run'] = rep
    info['n_runs'] = len(runs)
    return info, runs

def main():
    z = zipfile.ZipFile(TEMPLATE)
    doc_xml = etree.fromstring(z.read('word/document.xml'))
    doc = Document(TEMPLATE)

    rows = []
    for i, (p, pdoc) in enumerate(zip(doc_xml.iter(qn('w:p')), doc.paragraphs)):
        info, runs = para_direct(p)
        text = pdoc.text or ''
        if not text.strip():
            continue
        rows.append({'idx': i, 'text': text[:40], **info})

    # 聚类：以 (align, sz, b, firstLine, before, after) 作为特征键
    groups = defaultdict(list)
    for r in rows:
        run = r['run']
        key = (
            r['align'],
            run.get('sz'),
            run.get('b'),
            r['firstLine'],
            r['before'],
            r['after'],
            r['line'],
        )
        groups[key].append(r)

    print(f"共 {len(rows)} 个非空段落, {len(groups)} 种格式特征\n")
    for ki, (key, items) in enumerate(sorted(groups.items(), key=lambda x: -len(x[1]))):
        print(f"--- 类型 {ki+1} (出现 {len(items)} 次) ---")
        print(f"  align={key[0]} sz={key[1]} bold={key[2]} firstLine={key[3]} "
              f"before={key[4]} after={key[5]} line={key[6]}")
        run0 = items[0]['run']
        print(f"  字体: ea={run0.get('ea')} ascii={run0.get('ascii')} color={run0.get('color')}")
        for it in items[:4]:
            print(f"    [{it['idx']}] {it['text']}")
        print()

if __name__ == '__main__':
    main()
