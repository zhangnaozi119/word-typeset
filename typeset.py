#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""中国心理学会 Word 自动排版引擎（多模板）。

把任意 Word(.docx / .doc) 丢进来，按所选模板的规范自动套用
字体 / 字号 / 加粗 / 对齐 / 段距 / 首行缩进 / 行距，并清除原文杂乱直接格式。

依赖:
  - python-docx        排版核心
  - pywin32 (仅 .doc 转换时需要，调用本机 WPS/Word COM)

用法:
  python typeset.py 输入.docx                      # 默认模板，输出 输入_已排版.docx
  python typeset.py 输入.docx -t gov_notice        # 指定模板
  python typeset.py 输入.docx -o 输出.docx
  python typeset.py --list-templates               # 列出可用模板
  python typeset.py 输入.docx --show-plan          # 仅预览段落判定
  python typeset.py --watch ./inbox                # 监视文件夹，丢入即排
"""
import argparse
import json
import os
import re
import sys
import tempfile
import time
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.shared import Pt, Cm

HERE = Path(__file__).resolve().parent
DEFAULT_CONFIG = HERE / "typeset_config.json"

ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
ALIGN_REV = {v: k for k, v in ALIGN_MAP.items()}


# ----------------------------------------------------------------------------
# 配置
# ----------------------------------------------------------------------------
def load_config(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def list_templates(cfg):
    return [{"key": k, "name": v.get("name", k), "desc": v.get("desc", "")}
            for k, v in cfg.get("templates", {}).items()]


def _resolve_template(cfg, name, _seen=None):
    """递归解析模板，支持 `inherits` 继承（子模板只需写差异项）。"""
    templates = cfg.get("templates", {})
    if name not in templates:
        raise KeyError(f"未知模板: {name}（可用: {', '.join(templates)}）")
    _seen = _seen or set()
    if name in _seen:
        raise KeyError(f"模板 inherits 成环: {name}")
    _seen.add(name)
    tpl = templates[name]
    base = tpl.get("inherits")
    if base:
        b_roles, b_rules, b_page = _resolve_template(cfg, base, _seen)
    else:
        b_roles, b_rules, b_page = {}, {}, {}
    roles = dict(b_roles)
    roles.update(tpl.get("roles") or {})
    rules = dict(b_rules)
    rules.update(tpl.get("rules") or {})
    page = dict(b_page)
    page.update(tpl.get("page") or {})
    return roles, rules, page


def get_template(cfg, name):
    """返回 (roles, rules, page)。page 由全局与模板页合并。"""
    roles, rules, tpl_page = _resolve_template(cfg, name)
    page = dict(cfg.get("page", {}))
    page.update(tpl_page)
    return roles, rules, page


# ----------------------------------------------------------------------------
# 底层格式写入
# ----------------------------------------------------------------------------
def _set_run_font(run, font, size_pt, bold):
    """设置 run 的字体（含中文 eastAsia）、字号、加粗，并清掉颜色覆盖。"""
    run.font.name = font
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(attr), font)
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    color = rpr.find(qn("w:color"))
    if color is not None:
        rpr.remove(color)


def _clear_pPr_format(p):
    """清除段落的 jc / spacing / ind / outlineLvl（保留 numPr 编号）。"""
    ppr = p._p.get_or_add_pPr()
    for tag in ("w:jc", "w:spacing", "w:ind", "w:outlineLvl"):
        el = ppr.find(qn(tag))
        if el is not None:
            ppr.remove(el)


def _apply_role_format(p, role_cfg):
    _clear_pPr_format(p)
    pf = p.paragraph_format
    pf.alignment = ALIGN_MAP.get(role_cfg.get("align", "left"), WD_ALIGN_PARAGRAPH.LEFT)
    size = role_cfg.get("size_pt", 12)
    chars = role_cfg.get("first_line_indent_chars", 0)
    left = role_cfg.get("left_indent_chars", 0)
    right = role_cfg.get("right_indent_chars", 0)
    hanging = role_cfg.get("hanging_chars", 0)
    if hanging:
        # 悬挂缩进：整体左缩进 N 字符、首行回退 N 字符（参考文献用）
        pf.left_indent = Pt(size * hanging)
        pf.first_line_indent = Pt(-size * hanging)
    else:
        pf.left_indent = Pt(size * left) if left else None
        if chars and chars > 0:
            pf.first_line_indent = Pt(size * chars)
        else:
            pf.first_line_indent = None
    pf.right_indent = Pt(size * right) if right else None
    # 行距：优先“固定值”（公文用，如固定值 28 磅），否则按倍数
    lsp_pt = role_cfg.get("line_spacing_pt")
    if lsp_pt:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(lsp_pt)
    else:
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = role_cfg.get("line_spacing", 1.5)
    sb = role_cfg.get("space_before_pt", 0)
    sa = role_cfg.get("space_after_pt", 0)
    pf.space_before = Pt(sb) if sb else None
    pf.space_after = Pt(sa) if sa else None


def _get_align_str(p):
    a = p.alignment
    return ALIGN_REV.get(a, "left")


# ----------------------------------------------------------------------------
# 自动编号（序号）字体统一 —— Word 自动编号的序号默认跟随编号级别/段落标记，
# 这里统一改成与正文一致的字体字号。
# ----------------------------------------------------------------------------
def _apply_font_to_rpr(rpr, font, size_pt):
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(attr), font)
    half = str(int(round(size_pt * 2)))
    sz = rpr.find(qn("w:sz"))
    if sz is None:
        sz = OxmlElement("w:sz")
        rpr.append(sz)
    sz.set(qn("w:val"), half)
    szcs = rpr.find(qn("w:szCs"))
    if szcs is None:
        szcs = OxmlElement("w:szCs")
        rpr.append(szcs)
    szcs.set(qn("w:val"), half)


def _get_numbering_part(doc):
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    try:
        return doc.part.part_related_by(RT.NUMBERING)
    except Exception:
        return None


def _has_numbering(p):
    ppr = p._p.find(qn("w:pPr"))
    return ppr is not None and ppr.find(qn("w:numPr")) is not None


def _set_mark_font(p, font, size_pt):
    """设置段落标记(paragraph mark)的字符格式——自动编号在级别未定义字体时继承它。

    注意：python-docx 的 CT_PPr 没有 get_or_add_rPr()，必须手动创建；
    且 w:rPr 在 w:pPr 内有固定 schema 位置（须排在 w:sectPr 之前）。
    """
    ppr = p._p.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p._p.insert(0, ppr)
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        sect_pr = ppr.find(qn("w:sectPr"))
        if sect_pr is not None:
            sect_pr.addprevious(rpr)
        else:
            ppr.append(rpr)
    _apply_font_to_rpr(rpr, font, size_pt)


def _normalize_numbering_font(doc, font, size_pt):
    """把所有自动编号级别的字体字号统一为指定值，返回修改的级别数。"""
    part = _get_numbering_part(doc)
    if part is None:
        return 0
    n = 0
    for lvl in part.element.iter(qn("w:lvl")):
        # 跳过项目符号级别（bullet 是符号、不是序号，改字体可能影响符号显示）
        nf = lvl.find(qn("w:numFmt"))
        if nf is not None and nf.get(qn("w:val")) in ("bullet", "none"):
            continue
        rpr = lvl.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            lvl.append(rpr)
        _apply_font_to_rpr(rpr, font, size_pt)
        n += 1
    return n


# ----------------------------------------------------------------------------
# 角色判定
# ----------------------------------------------------------------------------
def _is_toc_entry(s, rules):
    """目录条目：带制表符页码，或用连续点/省略号引导页码。"""
    if re.match(rules.get("toc_regex", "^$"), s):
        return True
    if re.search(r"[.·…]{3,}\s*\d+\s*$", s):
        return True
    return False


def _toc_level(s, rules):
    """目录条目分级：toc3 → toc2 → toc1（由细到粗，避免粗层抢先匹配）。"""
    if re.match(rules.get("toc3_regex", "^$"), s):
        return "toc3"
    if re.match(rules.get("toc2_regex", "^$"), s):
        return "toc2"
    if re.match(rules.get("toc1_regex", "^$"), s):
        return "toc1"
    return "toc"


# 角色缺省时的回退链（模板未定义细粒度角色时自动降级）
_ROLE_FALLBACK = {
    "toc3": ("toc2", "toc1", "toc", "body"),
    "toc2": ("toc1", "toc", "body"),
    "toc1": ("toc", "body"),
    "toc": ("body",),
    "toc_title": ("h1", "body"),
    "h4": ("h3", "h2", "h1", "body"),
    "h3": ("h2", "h1", "body"),
    "caption_fig": ("caption", "body"),
    "caption": ("body",),
    "abstract": ("body",),
    "affiliation": ("body",),
    "author": ("body",),
    "ref": ("body",),
}


def _fallback_role(role, roles):
    if role in roles:
        return role
    for alt in _ROLE_FALLBACK.get(role, ()):
        if alt in roles:
            return alt
    return "body" if "body" in roles else next(iter(roles))


def classify(text, align, is_first_nonempty, rules, is_first_centered=False,
             in_front_matter=False):
    s = text.strip()
    if not s:
        return None
    # 1) 文档标题优先级最高（避免题名被“作者/单位”等前置部分正则吃掉）
    if is_first_nonempty and rules.get("title_mode") == "first_nonempty":
        return "title"
    if is_first_centered and rules.get("title_mode") == "first_centered":
        return "title"
    # 2) 固定前缀类
    if s.startswith(rules.get("attachment_prefix", "附件")):
        return "attachment"
    if s.startswith(rules.get("note_prefix", "注：")):
        return "note"
    rec_re = rules.get("recipient_regex")
    if rec_re and re.match(rec_re, s):
        return "recipient"
    # 3) 摘要 / 关键词（学术论文）
    if re.match(rules.get("abstract_regex", "^$"), s):
        return "abstract"
    # 4) 目录 / 图表题注 / 参考文献
    if re.match(rules.get("toc_title_regex", "^$"), s):
        return "toc_title"
    if re.match(rules.get("caption_regex", "^$"), s):
        return "caption"
    if re.match(rules.get("caption_fig_regex", "^$"), s):
        return "caption_fig"
    if re.match(rules.get("ref_regex", "^$"), s):
        return "ref"
    if re.match(rules.get("toc_regex", "^$"), s):
        return "toc"
    # 5) 多级标题（h1 章 → h2/h3/h4 节）
    if re.match(rules.get("h1_regex", "^$"), s):
        return "h1"
    if re.match(rules.get("h2_regex", "^$"), s):
        return "h2"
    if re.match(rules.get("h3_regex", "^$"), s):
        return "h3"
    if re.match(rules.get("h4_regex", "^$"), s):
        return "h4"
    # 6) 前置部分（题名之后、正文之前）：作者 / 单位
    if in_front_matter:
        if re.match(rules.get("affiliation_regex", "^$"), s):
            return "affiliation"
        if re.match(rules.get("author_regex", "^$"), s):
            return "author"
    # 7) 带标签条目（主办单位：…）
    if re.match(rules.get("lead_label_regex", "^$"), s):
        return "body_bold"
    # 8) 落款：右对齐 / 纯日期 / 纯机构名（不带冒号）
    if rules.get("signature_align_right") and align == "right":
        return "signature"
    if re.search(rules.get("signature_date_regex", "^$"), s):
        return "signature"
    org_re = rules.get("signature_org_regex")
    if org_re and re.match(org_re, s) and "：" not in s:
        return "signature"
    return "body"


# ----------------------------------------------------------------------------
# .doc -> .docx 转换（调用本机 WPS/Word COM）
# ----------------------------------------------------------------------------
def convert_doc_to_docx(src_path):
    """把旧版 .doc 转成临时 .docx，返回临时文件路径。失败抛异常。"""
    import win32com.client
    src = str(src_path)
    out = tempfile.mktemp(suffix=".docx")
    if os.path.exists(out):
        os.remove(out)
    last_err = None
    for pid in ["KWPS.Application", "wps.Application", "Kwps.Application", "Word.Application"]:
        try:
            app = win32com.client.Dispatch(pid)
            app.Visible = False
            doc = app.Documents.Open(src)
            doc.SaveAs(out, 16)  # 16 = wdFormatDocumentDefault (.docx)
            doc.Close()
            app.Quit()
            if os.path.exists(out) and os.path.getsize(out) > 0:
                return out
        except Exception as e:
            last_err = e
            continue
    raise RuntimeError(f"无法通过 COM 转换 .doc（请确认已安装 WPS/Word）。最后错误: {last_err}")


# ----------------------------------------------------------------------------
# 核心排版
# ----------------------------------------------------------------------------
def typeset_doc(input_path, output_path, roles, rules, page, apply_tables=True):
    doc = Document(str(input_path))

    if page:
        for section in doc.sections:
            if page.get("page_width_cm"):
                section.page_width = Cm(page["page_width_cm"])
            if page.get("page_height_cm"):
                section.page_height = Cm(page["page_height_cm"])
            if page.get("margin_left_cm"):
                section.left_margin = Cm(page["margin_left_cm"])
            if page.get("margin_right_cm"):
                section.right_margin = Cm(page["margin_right_cm"])
            if page.get("margin_top_cm"):
                section.top_margin = Cm(page["margin_top_cm"])
            if page.get("margin_bottom_cm"):
                section.bottom_margin = Cm(page["margin_bottom_cm"])
            if page.get("header_distance_cm"):
                section.header_distance = Cm(page["header_distance_cm"])
            if page.get("footer_distance_cm"):
                section.footer_distance = Cm(page["footer_distance_cm"])

    report = []
    seen_first = False
    seen_centered = False
    # 论文/报告类模板：封面等前置部分原样保留，从"第一个章节级标题"起才开始排版
    skip_mode = rules.get("skip_before_first_heading", False)
    h1_re = rules.get("h1_regex", r"^$")
    toc_title_re = rules.get("toc_title_regex", "^$")
    ref_title_re = rules.get("ref_title_regex", "^$")
    front_mode = rules.get("front_matter_until_h1", False)

    def _is_h1(t):
        # 目录条目（带页码）形如 "1　引言\t1" / "1.2 概述……10"，不算章节标题
        return bool(re.match(h1_re, t)) and not _is_toc_entry(t, rules)

    has_h1 = any(_is_h1(p.text.strip())
                 for p in doc.paragraphs if p.text.strip())
    started = (not skip_mode) or (not has_h1)  # 无章节标题则不跳过，全文处理
    total_paras = sum(1 for p in doc.paragraphs if p.text.strip())

    toc_mode = False   # 正在排"目录"区
    ref_mode = False   # 正在排"参考文献"区
    seen_h1 = False    # 是否已进入正文（用于前置部分判定）
    leading_no = 0     # 文档开头的非空段计数（用于版头/红头判定）

    for p in doc.paragraphs:
        text = p.text
        if not text.strip():
            continue
        s = text.strip()
        align = _get_align_str(p)

        # 版头/红头区（发文机关标志、发文字号等）：原样保留，不参与排版
        leading_no += 1
        sl_re = rules.get("skip_leading_regex")
        if (sl_re and leading_no <= rules.get("skip_leading_limit", 10)
                and re.match(sl_re, s)):
            report.append(("(版头保留)", "-", 0.0, False, "-", s[:30]))
            continue

        is_first = not seen_first
        is_first_centered = (not seen_centered) and (align == "center")
        is_heading = _is_h1(s)
        if not started and not is_heading:
            # 封面等前置区间：保持原样
            continue
        started = True
        seen_first = True
        seen_centered = seen_centered or (align == "center")

        role = None
        if re.match(toc_title_re, s):
            toc_mode, ref_mode = True, False
            role = "toc_title"
        elif toc_mode and not is_heading:
            role = _toc_level(s, rules)
        else:
            if is_heading:
                toc_mode = False
                ref_mode = bool(re.match(ref_title_re, s))
                seen_h1 = True
            role = classify(text, align, is_first, rules, is_first_centered,
                            in_front_matter=(front_mode and not seen_h1))
            if ref_mode and role not in ("h1", "toc_title"):
                role = "ref"

        role = _fallback_role(role or "body", roles)
        cfg = roles[role]
        _apply_role_format(p, cfg)
        for r in p.runs:
            _set_run_font(r, cfg["font"], cfg["size_pt"], cfg.get("bold", False))
        report.append((role, cfg["font"], cfg["size_pt"], cfg.get("bold", False),
                       cfg.get("align"), s[:30]))

    # 自动编号（序号）统一为正文的字体字号
    if apply_tables and rules.get("numbering_follow_body", True):
        body_cfg = roles.get("body", {})
        nfont = body_cfg.get("font", "宋体")
        nsize = body_cfg.get("size_pt", 12)
        _normalize_numbering_font(doc, nfont, nsize)
        for p in doc.paragraphs:
            if p.text.strip() and _has_numbering(p):
                _set_mark_font(p, nfont, nsize)

    if apply_tables:
        # 表格内文字：模板可单列 table 样式（论文表格常用五号），否则沿用正文
        tcfg = roles.get("table") or roles.get("body", {})
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        if not p.text.strip():
                            continue
                        for r in p.runs:
                            _set_run_font(r, tcfg.get("font", "宋体"),
                                          tcfg.get("size_pt", 12),
                                          tcfg.get("bold", False))

    doc.save(str(output_path))
    return report, total_paras


def ts_file(input_path, output_path, roles, rules, page, show_plan=False):
    """对外入口：处理 .doc 转换 + 排版。返回 (report, total)。"""
    input_path = Path(input_path)
    if not input_path.exists():
        raise FileNotFoundError(f"找不到文件: {input_path}")
    # .doc 先转 .docx
    tmp = None
    work = input_path
    if input_path.suffix.lower() == ".doc":
        tmp = convert_doc_to_docx(input_path)
        work = Path(tmp)
    try:
        report, total = typeset_doc(work, output_path, roles, rules, page,
                                    apply_tables=not show_plan)
    finally:
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    return report, total


# ----------------------------------------------------------------------------
# 入口
# ----------------------------------------------------------------------------
def run_single(input_path, output_path, roles, rules, page, show_plan=False):
    input_path = Path(input_path)
    if output_path is None:
        output_path = input_path.with_name(input_path.stem + "_已排版.docx")
    if show_plan:
        report, total = ts_file(input_path, output_path, roles, rules, page, show_plan=True)
        print(f"【判定预览】{input_path.name}  共 {total} 个段落  （未写文件）")
        for role, font, sz, bold, align, t in report:
            print(f"  [{role:<10}] {font} {sz}pt {'B' if bold else ' '} {align:<6} {t}")
        return 0
    report, total = ts_file(input_path, output_path, roles, rules, page)
    print(f"[完成] {input_path.name} → {Path(output_path).name}  ({total} 段已排版)")
    from collections import Counter
    c = Counter(r[0] for r in report)
    print("  角色分布: " + ", ".join(f"{k}×{v}" for k, v in c.items()))
    return 0


def run_gui(roles, rules, page):
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
    except Exception as e:
        print(f"[错误] 无法启动 GUI: {e}")
        return 1
    root = tk.Tk()
    root.withdraw()
    files = filedialog.askopenfilenames(
        title="选择要排版的 Word 文档（可多选）",
        filetypes=[("Word 文档", "*.docx *.doc"), ("所有文件", "*.*")])
    if not files:
        print("未选择文件。")
        return 0
    for f in files:
        out = Path(f).with_name(Path(f).stem + "_已排版.docx")
        run_single(f, str(out), roles, rules, page)
    messagebox.showinfo("完成", f"已排版 {len(files)} 个文件（*_已排版.docx）")
    return 0


def run_watch(folder, roles, rules, page):
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    print(f"[监视] 文件夹: {folder}  （丢入 .docx/.doc 即自动排版，Ctrl+C 退出）")
    seen = {}
    try:
        while True:
            for f in list(folder.glob("*.docx")) + list(folder.glob("*.doc")):
                if f.name.endswith("_已排版.docx"):
                    continue
                try:
                    mtime = f.stat().st_mtime
                    size1 = f.stat().st_size
                    time.sleep(1)
                    size2 = f.stat().st_size
                    if size1 != size2:
                        continue
                    if seen.get(f.name) == mtime:
                        continue
                except FileNotFoundError:
                    continue
                out = f.with_name(f.stem + "_已排版.docx")
                try:
                    run_single(f, str(out), roles, rules, page)
                except Exception as e:
                    print(f"[失败] {f.name}: {e}")
                seen[f.name] = mtime
            time.sleep(2)
    except KeyboardInterrupt:
        print("\n[退出] 监视已停止。")
    return 0


def main():
    ap = argparse.ArgumentParser(description="中国心理学会 Word 自动排版引擎")
    ap.add_argument("input", nargs="?", help="输入 .docx / .doc 文件")
    ap.add_argument("-o", "--output", help="输出路径（默认 输入_已排版.docx）")
    ap.add_argument("-t", "--template", help="排版模板 key")
    ap.add_argument("-c", "--config", default=str(DEFAULT_CONFIG), help="配置文件")
    ap.add_argument("--list-templates", action="store_true", help="列出可用模板")
    ap.add_argument("--gui", action="store_true", help="弹窗选文件")
    ap.add_argument("--watch", metavar="DIR", help="监视文件夹，丢入即排")
    ap.add_argument("--show-plan", action="store_true", help="只预览段落判定，不写文件")
    args = ap.parse_args()

    cfg = load_config(args.config)

    if args.list_templates:
        print("可用排版模板:")
        for t in list_templates(cfg):
            print(f"  {t['key']:<12} {t['name']}  - {t['desc']}")
        return 0

    template_name = args.template or cfg.get("default_template", "long_notice")
    try:
        roles, rules, page = get_template(cfg, template_name)
    except KeyError as e:
        print(f"[错误] {e}")
        return 1

    if args.watch:
        return run_watch(args.watch, roles, rules, page)
    if args.gui or (args.input is None and not args.show_plan):
        return run_gui(roles, rules, page)
    if args.input is None:
        ap.print_help()
        return 1
    return run_single(args.input, args.output, roles, rules, page, show_plan=args.show_plan)


if __name__ == "__main__":
    sys.exit(main())
