#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""验证：用模版造一份'去格式副本'，跑 typeset，断言关键段落样式达标。"""
import sys
import tempfile
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

import typeset

TEMPLATE = r"C:\KK\BaiduSyncdisk\2026年心理委员与朋辈辅导技能展示活动第二轮通知(1).docx"


def strip_formatting(src, dst):
    """移除所有直接格式，模拟杂乱原文。"""
    doc = Document(src)
    for p in doc.paragraphs:
        # 清段落格式
        ppr = p._p.find(qn("w:pPr"))
        if ppr is not None:
            for tag in ("w:jc", "w:spacing", "w:ind", "w:outlineLvl"):
                el = ppr.find(qn(tag))
                if el is not None:
                    ppr.remove(el)
        for r in p.runs:
            rpr = r._element.find(qn("w:rPr"))
            if rpr is not None:
                rpr.getparent().remove(rpr)
            r.font.bold = False
    doc.save(dst)


def check(paras, expect):
    """expect: list of (精确文本, 期望role断言)。返回结果列表。"""
    results = []
    for sub, role_key, checks in expect:
        target = None
        for p in paras:
            if (p.text or "").strip() == sub:
                target = p
                break
        if target is None:
            results.append((sub, role_key, False, "未找到段落"))
            continue
        ok, msg = checks(target)
        results.append((sub, role_key, ok, msg))
    return results


def assert_title(p):
    ok = (p.alignment == WD_ALIGN_PARAGRAPH.CENTER)
    r = p.runs[0]
    sz = r.font.size.pt if r.font.size else None
    bold = r.font.bold
    ea = r._element.rPr.rFonts.get(qn("w:eastAsia")) if r._element.rPr is not None and r._element.rPr.rFonts is not None else None
    ok = ok and (sz == 16) and (bold is True) and (ea == "宋体")
    return ok, f"center={p.alignment==WD_ALIGN_PARAGRAPH.CENTER} sz={sz} bold={bold} ea={ea}"


def assert_h1(p):
    r = p.runs[0]
    ea = r._element.rPr.rFonts.get(qn("w:eastAsia")) if r._element.rPr.rFonts is not None else None
    sz = r.font.size.pt if r.font.size else None
    ok = (p.alignment == WD_ALIGN_PARAGRAPH.LEFT) and (ea == "黑体") and (sz == 14)
    return ok, f"align={p.alignment} ea={ea} sz={sz}"


def assert_body(p):
    r = p.runs[0]
    ea = r._element.rPr.rFonts.get(qn("w:eastAsia")) if r._element.rPr.rFonts is not None else None
    sz = r.font.size.pt if r.font.size else None
    ind = p.paragraph_format.first_line_indent
    ok = (ea == "宋体") and (sz == 12) and (ind is not None)
    return ok, f"ea={ea} sz={sz} first_line_indent={ind}"


def assert_attachment(p):
    r = p.runs[0]
    ea = r._element.rPr.rFonts.get(qn("w:eastAsia")) if r._element.rPr.rFonts is not None else None
    sz = r.font.size.pt if r.font.size else None
    ind = p.paragraph_format.first_line_indent
    align = p.alignment
    ok = (ea == "宋体") and (sz == 12) and (ind is None) and (align == WD_ALIGN_PARAGRAPH.LEFT)
    return ok, f"ea={ea} sz={sz} indent={ind} align={align}"


def assert_signature(p):
    r = p.runs[0]
    ea = r._element.rPr.rFonts.get(qn("w:eastAsia")) if r._element.rPr.rFonts is not None else None
    ok = (p.alignment == WD_ALIGN_PARAGRAPH.RIGHT) and (ea == "宋体")
    return ok, f"align={p.alignment} ea={ea}"


def main():
    cfg = typeset.load_config(typeset.DEFAULT_CONFIG)
    tmp = Path(tempfile.gettempdir()) / "raw_notify.docx"
    out = Path(tempfile.gettempdir()) / "raw_notify_已排版.docx"
    strip_formatting(TEMPLATE, tmp)
    typeset.typeset_doc(tmp, out, cfg)

    doc = Document(str(out))
    paras = doc.paragraphs
    expect = [
        ("2026年心理委员与朋辈辅导技能展示活动\n第二轮通知", "title", assert_title),
        ("一、活动主题", "h1", assert_h1),
        ("自2004年天津大学首倡在全校范围建立以心理委员为基础的危机干预快速反应机制以来，此机制迅速得到了全国各高校的积极响应与推进。心理委员与朋辈辅导队伍已成为中国高校学生心理危机预防与干预的重要力量。为了高效发挥心理委员与朋辈辅导的作用，提升心理委员与朋辈的综合技能，中国心理学会心理危机干预工作委员会将于2026年7月18日在江苏省南京市举办2026年心理委员与朋辈辅导技能展示活动。届时来自各高校的心理委员或朋辈志愿者（朋辈辅导员、朋辈咨询员等）齐聚南京工业大学。", "body", assert_body),
        ("中国心理学会心理危机干预工作委员会", "signature", assert_signature),
        ("附件：2026年心理委员与朋辈辅导技能展示活动日程安排", "attachment", assert_attachment),
    ]
    print(f"输出: {out}\n")
    all_ok = True
    for sub, role, ok, msg in check(paras, expect):
        status = "PASS" if ok else "FAIL"
        if not ok:
            all_ok = False
        print(f"[{status}] {role:<10} | {sub:<20} | {msg}")
    print("\n结论:", "全部通过 ✅" if all_ok else "存在失败 ❌")
    sys.exit(0 if all_ok else 1)


if __name__ == "__main__":
    main()
