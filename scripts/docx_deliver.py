#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
cn-patent-review-pro · Word/WPS 原生修订（Track Changes）+ 原生批注 + 文末检索报告交付引擎

核心能力：
1. 零破坏复制原 .docx（保留原有排版、样式、页眉页脚、缩进、字体、公式、图片与表格）。
2. 原生 Word/WPS 修订模式（Track Changes: <w:del> 删除气泡 + <w:ins> 红色下划线新增）：
   - 支持 replace（删旧增新）、delete（仅删除）、insert_after（锚点后新增）、insert_before（锚点前新增）；
   - 自动克隆原 Run 的 w:rPr（中文字体/西文字体/字号/下标等），撰稿人在 Word/WPS 中可逐条一键「接受 / 拒绝」；
   - 可选在同一修订处自动附带批注说明修改法条与保护范围影响。
3. 原生 Word/WPS 词句级批注（Comments）：
   - 四类固定审阅人（审核-A级硬伤 / 审核-B级建议 / 审核-C级待确认 / 审核-新创性风险），便于右侧审阅窗格按作者筛选。
4. 在原申请文件末尾插入分页符，追加《附录一：专利核稿综合总览》与《附录二：Google Patents 检索分析报告》（含可点击超链接）。

用法：
  python docx_deliver.py --input <原稿.docx> --payload <delivery_payload.json> --output <输出.docx>
"""
from __future__ import annotations

import argparse
import copy
import json
import re
import shutil
import sys
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph
from docx.text.run import Run

DEFAULT_AUTHOR = "专利审核"
DEFAULT_INITIALS = "审"

COLOR_NAVY = RGBColor(0x1B, 0x36, 0x5D)
COLOR_SUBTITLE = RGBColor(0x2B, 0x54, 0x7E)
COLOR_ORANGE = RGBColor(0xB4, 0x53, 0x09)
COLOR_GRAY = RGBColor(0x55, 0x55, 0x55)


def setup_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


# ------------------------------------------------------------------ XML 底层与修订 ID 管理

class _IdGenerator:
    """扫描文档中已有 w:id，保证新生成的 w:ins / w:del ID 全局唯一不冲突。"""

    def __init__(self, doc: Document) -> None:
        max_id = 100
        for elem in doc.element.body.iter():
            val = elem.get(qn("w:id"))
            if val and val.isdigit():
                max_id = max(max_id, int(val))
        self._cur = max_id

    def next_id(self) -> str:
        self._cur += 1
        return str(self._cur)


def _enable_track_revisions(doc: Document) -> None:
    """在 word/settings.xml 中写入 <w:trackRevisions/>，并移除隐藏标记的 <w:revisionView>，确保 Word/WPS 打开即显示全部修订与批注。"""
    settings = doc.settings.element
    if settings.find(qn("w:trackRevisions")) is None:
        tr = OxmlElement("w:trackRevisions")
        settings.insert(0, tr)
    for rv in list(settings.findall(qn("w:revisionView"))):
        settings.remove(rv)


def _set_run_text_clean(r_elem: Any, text: str) -> None:
    """保留 w:rPr，将 w:r 内的文本替换为 text（不丢失 xml:space='preserve'）。"""
    for child in list(r_elem):
        if child.tag in (qn("w:t"), qn("w:delText"), qn("w:tab"), qn("w:br")):
            r_elem.remove(child)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r_elem.append(t)


def _convert_run_to_del_run(r_elem: Any) -> Any:
    """将 w:r 内部所有 <w:t> 转为 <w:delText>，保留原始 w:rPr 样式。"""
    cloned = copy.deepcopy(r_elem)
    for tag in (qn("w:commentReference"),):
        for elem in list(cloned.findall(tag)):
            cloned.remove(elem)
    for t_elem in list(cloned.findall(qn("w:t"))):
        dt = OxmlElement("w:delText")
        dt.set(qn("xml:space"), "preserve")
        dt.text = t_elem.text or ""
        t_elem.addnext(dt)
        cloned.remove(t_elem)
    return cloned


def _build_ins_run(template_r_elem: Any, new_text: str) -> Any:
    """克隆 template_r_elem 的 w:rPr，构造插入文本的新 <w:r>。"""
    new_r = OxmlElement("w:r")
    rPr = template_r_elem.find(qn("w:rPr"))
    if rPr is not None:
        new_r.append(copy.deepcopy(rPr))
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = new_text
    new_r.append(t)
    return new_r


def _split_run_at(run: Run, offset: int) -> tuple[Run, Run]:
    """在字符偏移 offset 处将一个 Run 无损拆成两个保留原 rPr 的 Run。"""
    txt = run.text
    left_txt = txt[:offset]
    right_txt = txt[offset:]

    orig_r = run._r
    right_r = copy.deepcopy(orig_r)
    for tag in (qn("w:commentReference"),):
        for elem in list(right_r.findall(tag)):
            right_r.remove(elem)

    _set_run_text_clean(orig_r, left_txt)
    _set_run_text_clean(right_r, right_txt)
    orig_r.addnext(right_r)
    return run, Run(right_r, run._parent)


def _find_nth(haystack: str, needle: str, occurrence: int = 1) -> int:
    if not needle:
        return -1
    start = 0
    for _ in range(max(1, occurrence)):
        idx = haystack.find(needle, start)
        if idx == -1:
            return -1
        start = idx + max(1, len(needle))
    return idx


def _find_fuzzy_span(haystack: str, needle: str) -> tuple[int, int] | None:
    """忽略空白字符差异，在 haystack 中寻找 needle 的起止下标。"""
    clean_needle = re.sub(r"\s+", "", needle)
    if not clean_needle:
        return None
    mapping: list[int] = []
    chars: list[str] = []
    for i, ch in enumerate(haystack):
        if not ch.isspace():
            chars.append(ch)
            mapping.append(i)
    clean_hay = "".join(chars)
    pos = clean_hay.find(clean_needle)
    if pos == -1:
        return None
    return mapping[pos], mapping[pos + len(clean_needle) - 1] + 1


def _direct_runs(paragraph: Paragraph) -> list[Run]:
    """仅返回段落直接子级 <w:r>（跳过已包裹在 <w:del> 或 <w:ins> 中的修订节点，防止二次误切）。"""
    return [Run(child, paragraph) for child in paragraph._p if child.tag == qn("w:r")]


def _isolate_phrase_runs(
    paragraph: Paragraph,
    phrase: str,
    occurrence: int = 1,
    *,
    allow_fallback: bool = True,
) -> tuple[list[Run], str]:
    """在 paragraph 直接子级 Run 中精确定位并切分出仅包含 phrase 的连续 Run 列表。"""
    runs = [r for r in _direct_runs(paragraph) if r.text]
    if not runs:
        if allow_fallback:
            return list(paragraph.runs), "fallback_para"
        return [], "not_found"

    full_text = "".join(r.text for r in runs)
    match_start = -1
    match_end = -1
    mode = "exact"

    if phrase:
        idx = _find_nth(full_text, phrase, occurrence)
        if idx != -1:
            match_start, match_end = idx, idx + len(phrase)
        else:
            span = _find_fuzzy_span(full_text, phrase)
            if span is not None:
                match_start, match_end = span
                mode = "fuzzy"

    if match_start == -1:
        if not allow_fallback:
            return [], "not_found"
        limit = min(len(full_text), 28)
        match_start, match_end = 0, limit
        mode = "fallback_para"

    def build_spans() -> list[tuple[Run, int, int]]:
        cur = 0
        out: list[tuple[Run, int, int]] = []
        for r in _direct_runs(paragraph):
            t = r.text
            if not t:
                continue
            out.append((r, cur, cur + len(t)))
            cur += len(t)
        return out

    # 先切右端再切左端，保持索引有效
    for r, s, e in build_spans():
        if s < match_end < e:
            _split_run_at(r, match_end - s)
            break

    for r, s, e in build_spans():
        if s < match_start < e:
            _split_run_at(r, match_start - s)
            break

    selected = [r for r, s, e in build_spans() if s >= match_start and e <= match_end]
    if not selected:
        if allow_fallback:
            return [runs[0]], "fallback_para"
        return [], "not_found"
    return selected, mode


def _iter_all_paragraphs(doc: Document) -> list[tuple[int | None, Paragraph]]:
    out: list[tuple[int | None, Paragraph]] = [(i, p) for i, p in enumerate(doc.paragraphs)]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if p.text.strip():
                        out.append((None, p))
    return out


def _paragraph_visible_text(p: Paragraph) -> str:
    """返回段落当前直接子级文本（兼容已做过修订的段落）。"""
    direct = "".join(r.text for r in _direct_runs(p))
    return direct if direct else p.text


def _locate_paragraph(doc: Document, item: dict[str, Any], *, phrase_key: str = "anchor_phrase") -> Paragraph | None:
    para_index = item.get("para_index")
    anchor_para = (item.get("anchor_paragraph") or "").strip()
    anchor_phrase = (item.get(phrase_key) or "").strip()
    occ = int(item.get("occurrence") or 1)

    if isinstance(para_index, int) and 0 <= para_index < len(doc.paragraphs):
        p = doc.paragraphs[para_index]
        txt = _paragraph_visible_text(p)
        if not anchor_para and not anchor_phrase:
            return p
        if (anchor_para and (anchor_para in txt or anchor_para in p.text)) or (
            anchor_phrase and (anchor_phrase in txt or anchor_phrase in p.text)
        ):
            return p
        for delta in (-1, 1, -2, 2):
            ni = para_index + delta
            if 0 <= ni < len(doc.paragraphs):
                np = doc.paragraphs[ni]
                ntxt = _paragraph_visible_text(np)
                if (anchor_para and (anchor_para in ntxt or anchor_para in np.text)) or (
                    anchor_phrase and (anchor_phrase in ntxt or anchor_phrase in np.text)
                ):
                    return np

    all_paras = _iter_all_paragraphs(doc)

    if anchor_para:
        hits = [p for _, p in all_paras if anchor_para in _paragraph_visible_text(p) or anchor_para in p.text]
        if hits:
            return hits[min(occ - 1, len(hits) - 1)]
        hits = [p for _, p in all_paras if _find_fuzzy_span(_paragraph_visible_text(p), anchor_para) is not None]
        if hits:
            return hits[min(occ - 1, len(hits) - 1)]

    if anchor_phrase:
        hits = [p for _, p in all_paras if anchor_phrase in _paragraph_visible_text(p) or anchor_phrase in p.text]
        if hits:
            return hits[min(occ - 1, len(hits) - 1)]
        hits = [p for _, p in all_paras if _find_fuzzy_span(_paragraph_visible_text(p), anchor_phrase) is not None]
        if hits:
            return hits[min(occ - 1, len(hits) - 1)]

    if isinstance(para_index, int) and 0 <= para_index < len(doc.paragraphs) and doc.paragraphs[para_index].text.strip():
        return doc.paragraphs[para_index]
    return None


# ------------------------------------------------------------------ 原生修订（Track Changes）

def apply_track_change(
    doc: Document,
    paragraph: Paragraph,
    rev: dict[str, Any],
    id_gen: _IdGenerator,
    iso_now: str,
    default_author: str = DEFAULT_AUTHOR,
) -> tuple[str, Run | None]:
    """在 paragraph 上执行单条 Word/WPS 原生修订（w:del / w:ins）。

    rev 字段：
      - op: 'replace' | 'delete' | 'insert_after' | 'insert_before'
      - find: 精确锚点文本（replace/delete 为待删文本；insert_* 为锚点文本）
      - replace_with: 替换或新增文本
      - occurrence: 段内第几次出现（默认 1）
      - author: 修订作者（默认 '专利审核'）

    返回 (status, anchor_run_for_optional_comment)。
    """
    op = str(rev.get("op") or "replace").lower()
    find_txt = (rev.get("find") or "").strip()
    new_txt = rev.get("replace_with") or ""
    occ = int(rev.get("occurrence") or 1)
    author = (rev.get("author") or default_author).strip()

    runs, mode = _isolate_phrase_runs(paragraph, find_txt, occurrence=occ, allow_fallback=False)
    if not runs:
        return "not_found", None

    first_r = runs[0]._r
    last_r = runs[-1]._r
    parent_p = paragraph._p

    if op in ("replace", "delete"):
        del_elem = OxmlElement("w:del")
        del_elem.set(qn("w:id"), id_gen.next_id())
        del_elem.set(qn("w:author"), author)
        del_elem.set(qn("w:date"), iso_now)
        for r in runs:
            del_elem.append(_convert_run_to_del_run(r._r))
        # 在原首个 run 之前插入 <w:del>
        first_r.addprevious(del_elem)

        comment_anchor_run: Run | None = None
        if op == "replace" and new_txt:
            ins_elem = OxmlElement("w:ins")
            ins_elem.set(qn("w:id"), id_gen.next_id())
            ins_elem.set(qn("w:author"), author)
            ins_elem.set(qn("w:date"), iso_now)
            ins_r = _build_ins_run(first_r, new_txt)
            ins_elem.append(ins_r)
            del_elem.addnext(ins_elem)
            comment_anchor_run = Run(ins_r, paragraph)

        # 移除原被替换的 run
        for r in runs:
            parent_p.remove(r._r)
        return mode, comment_anchor_run

    if op == "insert_after":
        ins_elem = OxmlElement("w:ins")
        ins_elem.set(qn("w:id"), id_gen.next_id())
        ins_elem.set(qn("w:author"), author)
        ins_elem.set(qn("w:date"), iso_now)
        ins_r = _build_ins_run(last_r, new_txt)
        ins_elem.append(ins_r)
        last_r.addnext(ins_elem)
        return mode, Run(ins_r, paragraph)

    if op == "insert_before":
        ins_elem = OxmlElement("w:ins")
        ins_elem.set(qn("w:id"), id_gen.next_id())
        ins_elem.set(qn("w:author"), author)
        ins_elem.set(qn("w:date"), iso_now)
        ins_r = _build_ins_run(first_r, new_txt)
        ins_elem.append(ins_r)
        first_r.addprevious(ins_elem)
        return mode, Run(ins_r, paragraph)

    return "unsupported_op", None


# ------------------------------------------------------------------ 原生批注（Comments）

def _format_issue_with_rule(issue: str, rule: str) -> str:
    issue = (issue or "").strip()
    rule = (rule or "").strip()
    if not rule:
        return issue
    # 若正文中已自然提及相关法条则不重复拼接
    if ("专利法" in issue or "实施细则" in issue or "审查指南" in issue) and any(
        tok in issue for tok in ("第", "条")
    ):
        return issue
    if rule.startswith(("专利法", "《专利法", "细则", "《专利法实施细则", "实施细则", "审查指南", "《审查指南")):
        norm_rule = rule
        if norm_rule.startswith("细则"):
            norm_rule = "《专利法实施细则》" + norm_rule[2:]
        elif norm_rule.startswith("实施细则"):
            norm_rule = "《专利法实施细则》" + norm_rule[4:]
        elif norm_rule.startswith("专利法"):
            norm_rule = "《专利法》" + norm_rule[3:]
        elif norm_rule.startswith("审查指南"):
            norm_rule = "《专利审查指南》" + norm_rule[4:]
        return f"不符合{norm_rule}的相关规定，{issue}"
    return issue


def add_structured_comment(
    doc: Document,
    runs: list[Run],
    ann: dict[str, Any],
    *,
    default_author: str = DEFAULT_AUTHOR,
    default_initials: str = DEFAULT_INITIALS,
) -> None:
    """以自然、去 AI 化的资深代理师口吻挂载原生批注：仅保留「问题」与「修改建议」。"""
    author = (ann.get("author") or default_author).strip()
    initials = (ann.get("initials") or default_initials).strip()
    rule = (ann.get("rule") or "").strip()
    issue = _format_issue_with_rule(ann.get("issue") or "", rule)
    suggestion = (ann.get("suggestion") or "").strip()

    comment = doc.add_comment(runs=runs, text="", author=author, initials=initials)

    p0 = comment.paragraphs[0]
    if issue:
        r_lbl = p0.add_run("问题：")
        r_lbl.bold = True
        r_lbl.font.size = Pt(9)
        r_txt = p0.add_run(issue)
        r_txt.font.size = Pt(9)

    if suggestion:
        p1 = comment.add_paragraph() if issue else p0
        r_lbl = p1.add_run("修改建议：")
        r_lbl.bold = True
        r_lbl.font.size = Pt(9)
        r_txt = p1.add_run(suggestion)
        r_txt.font.size = Pt(9)


# ------------------------------------------------------------------ 文末报告排版辅助

def _set_run_font(run: Run, *, name: str = "宋体", latin: str = "Times New Roman", size: float = 10.5, bold: bool = False, color: RGBColor | None = None) -> None:
    run.font.name = latin
    run.font.size = Pt(size)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), name)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)


def _add_heading_p(doc: Document, text: str, level: int = 1) -> Paragraph:
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(0)
    if level == 1:
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(8)
        r = p.add_run(text)
        _set_run_font(r, name="黑体", latin="Arial", size=15, bold=True, color=COLOR_NAVY)
        pPr = p._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "8")
        bottom.set(qn("w:space"), "4")
        bottom.set(qn("w:color"), "1B365D")
        pBdr.append(bottom)
        pPr.append(pBdr)
    elif level == 2:
        p.paragraph_format.space_before = Pt(11)
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(text)
        _set_run_font(r, name="黑体", latin="Arial", size=12, bold=True, color=COLOR_SUBTITLE)
    else:
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(text)
        _set_run_font(r, name="黑体", latin="Arial", size=10.5, bold=True, color=COLOR_NAVY)
    return p


def _add_body_p(doc: Document, text: str, *, bold_prefix: str = "", size: float = 10.0, color: RGBColor | None = None, space_after: float = 4.0) -> Paragraph:
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.25
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        _set_run_font(rb, name="宋体", size=size, bold=True, color=color)
    r = p.add_run(text)
    _set_run_font(r, name="宋体", size=size, bold=False, color=color)
    return p


def _add_hyperlink(paragraph: Paragraph, text: str, url: str, *, size: float = 9.0) -> None:
    if not url:
        r = paragraph.add_run(text)
        _set_run_font(r, name="宋体", size=size)
        return
    part = paragraph.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:eastAsia"), "宋体")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rPr.append(rFonts)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def _style_table(table: Any) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "4")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "B8C4D4")
        borders.append(b)
    tblPr.append(borders)
    tblCellMar = OxmlElement("w:tblCellMar")
    for side, val in (("top", "70"), ("bottom", "70"), ("left", "100"), ("right", "100")):
        m = OxmlElement(f"w:{side}")
        m.set(qn("w:w"), val)
        m.set(qn("w:type"), "dxa")
        tblCellMar.append(m)
    tblPr.append(tblCellMar)


def _shade_cell(cell: Any, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def _add_styled_table(doc: Document, headers: list[str], rows: list[list[Any]], *, font_size: float = 9.0) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    _style_table(tbl)
    hdr_cells = tbl.rows[0].cells
    for j, h in enumerate(headers):
        _shade_cell(hdr_cells[j], "E8EEF5")
        p = hdr_cells[j].paragraphs[0]
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        _set_run_font(r, name="黑体", size=font_size, bold=True, color=COLOR_NAVY)

    for i, row_data in enumerate(rows):
        cells = tbl.rows[i + 1].cells
        bg = "F9FBFD" if i % 2 == 1 else ""
        for j in range(len(headers)):
            val = row_data[j] if j < len(row_data) else ""
            if bg:
                _shade_cell(cells[j], bg)
            p = cells[j].paragraphs[0]
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            if isinstance(val, tuple) and len(val) == 2:
                _add_hyperlink(p, str(val[0]), str(val[1]), size=font_size)
            else:
                r = p.add_run(str(val) if val not in (None, "") else "—")
                _set_run_font(r, name="宋体", size=font_size)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


# ------------------------------------------------------------------ 追加文末附录

def append_appendix_reports(
    doc: Document,
    payload: dict[str, Any],
    *,
    include_overview: bool = True,
    include_search: bool = True,
    leading_page_break: bool = True,
) -> None:
    meta = payload.get("meta") or {}
    anns = payload.get("annotations") or []
    revs = payload.get("revisions") or []
    overview = payload.get("overview_tables") or {}
    search_rep = payload.get("search_report") or {}

    if not include_overview and not (include_search and search_rep):
        return

    first_section = True
    if include_overview:
        if leading_page_break:
            doc.add_page_break()
        first_section = False
        _add_heading_p(doc, "附录一：专利核稿意见汇总", level=1)
        if include_overview:
            p_type_cn = "实用新型专利" if meta.get("patent_type") == "utility" else "发明专利"
            review_date = meta.get("review_date") or datetime.now().strftime("%Y-%m-%d")

            _add_styled_table(
                doc,
                ["核稿项目", "详情"],
                [
                    ["申请文件名称", meta.get("document_title") or "（未填写）"],
                    ["专利类型", p_type_cn],
                    ["核稿日期", review_date],
                    ["文件概况", f"权利要求 {meta.get('claims_count', '-')} 项；摘要（含标点）{meta.get('abstract_chars', '-')} 字"],
                    ["修订与批注统计", f"正文修订 {len(revs)} 处，批注意见 {len(anns)} 条"],
                    ["总体核稿意见", meta.get("overall_verdict") or "详见正文修订、批注与下表。"],
                ],
            )

            if overview.get("prescan_summary"):
                _add_body_p(doc, overview["prescan_summary"], bold_prefix="形式与数值核查概况：")

            if revs:
                _add_heading_p(doc, "1.1 正文修订记录（可在审阅模式逐条接受或拒绝）", level=2)
                _add_styled_table(
                    doc,
                    ["序号", "原文本", "修订后文本", "修改说明"],
                    [
                        [
                            str(i),
                            (r.get("find") or "—")[:45],
                            (r.get("replace_with") or "（删除）")[:45],
                            _format_issue_with_rule(r.get("reason") or "", r.get("rule") or "") or "—",
                        ]
                        for i, r in enumerate(revs, start=1)
                    ],
                    font_size=8.5,
                )

            if anns:
                _add_heading_p(doc, "1.2 核稿批注意见汇总", level=2)
                ann_rows = []
                for idx, a in enumerate(anns, start=1):
                    ann_rows.append([
                        f"{idx}",
                        (a.get("anchor_phrase") or a.get("anchor_paragraph") or "—")[:26],
                        _format_issue_with_rule(a.get("issue") or "", a.get("rule") or "") or "—",
                        a.get("suggestion") or "—",
                    ])
                _add_styled_table(
                    doc,
                    ["序号", "定位处", "问题", "修改建议"],
                    ann_rows,
                    font_size=8.5,
                )

            del_test = overview.get("deletion_test") or []
            if del_test:
                _add_heading_p(doc, "1.3 独立权利要求必要技术特征删减测试表", level=2)
                _add_styled_table(
                    doc,
                    ["编号", "技术特征", "是否必要", "删减测试分析与处置"],
                    [[d.get("feature_id", ""), d.get("feature_text", ""), d.get("essential", ""), d.get("reason", "")] for d in del_test],
                )

            sup_mat = overview.get("support_matrix") or []
            if sup_mat:
                _add_heading_p(doc, "1.4 权利要求与说明书支撑度核对矩阵（第26条第3/4款）", level=2)
                _add_styled_table(
                    doc,
                    ["权项", "技术特征", "说明书对应段落", "有无实施例", "支撑判定"],
                    [[s.get("claim_no", ""), s.get("feature", ""), s.get("spec_location", ""), s.get("has_embodiment", ""), s.get("status", "")] for s in sup_mat],
                )

            term_tbl = overview.get("terminology_table") or []
            if term_tbl:
                _add_heading_p(doc, "1.5 术语与附图标记统一对照表", level=2)
                _add_styled_table(
                    doc,
                    ["建议统一名称/标记", "文中检出混用/变体", "处理方式"],
                    [[t.get("unified_term", ""), t.get("variants_found", ""), t.get("action", "")] for t in term_tbl],
                )

    if include_search and search_rep:
        if not first_section or leading_page_break:
            doc.add_page_break()
        _add_heading_p(doc, "附录二：Google Patents 现有技术检索分析报告", level=1)

        if not search_rep.get("performed"):
            _add_body_p(doc, search_rep.get("block_note") or "本次审核为快速体检模式，未执行 Google Patents 联网检索。")
            return

        if search_rep.get("blocked"):
            _add_body_p(
                doc,
                search_rep.get("block_note") or "检索过程中触发 Google Patents 自动流量保护，已按熔断机制停止后续请求；下方保留已完成检索记录与可点击网页直达链接。",
                bold_prefix="【限流熔断提示】",
                color=COLOR_ORANGE,
            )

        _add_heading_p(doc, "2.1 检索要素与权利要求 1 技术特征拆解", level=2)
        ipc_str = "；".join(search_rep.get("predicted_ipc_cpc") or []) or "—"
        _add_styled_table(
            doc,
            ["要素项", "内容"],
            [
                ["核心技术问题", search_rep.get("core_problem") or "—"],
                ["预判 IPC / CPC 分类号", ipc_str],
                ["检索数据源与请求预算", f"Google Patents（本次消耗 {search_rep.get('requests_used', '-')} / {search_rep.get('requests_budget', 7)} 次请求）"],
            ],
        )

        c1_feats = search_rep.get("claim1_features") or []
        if c1_feats:
            _add_styled_table(doc, ["特征编号", "权利要求 1 技术特征描述"], [[f.get("id", ""), f.get("text", "")] for f in c1_feats])

        queries = search_rep.get("queries") or []
        if queries:
            _add_heading_p(doc, "2.2 检索策略与执行记录", level=2)
            q_rows = []
            for q in queries:
                url = q.get("web_url") or ""
                q_rows.append([
                    q.get("round") or "—",
                    q.get("query") or "—",
                    q.get("countries") or "全球",
                    q.get("cpc") or "—",
                    str(q.get("total_hits")) if q.get("total_hits") is not None else "—",
                    q.get("status") or "—",
                    ("打开 Google Patents", url) if url else "—",
                ])
            _add_styled_table(doc, ["轮次", "检索式", "国别", "CPC", "总命中数", "状态", "复核链接"], q_rows, font_size=8.5)

        refs = search_rep.get("references") or []
        _add_heading_p(doc, "2.3 相关对比文件汇总", level=2)
        if refs:
            r_rows = []
            for ref in refs:
                pub = ref.get("pub_no") or "—"
                url = ref.get("url") or ""
                r_rows.append([
                    ref.get("doc_id") or "—",
                    (pub, url) if url else pub,
                    ref.get("title") or "—",
                    ref.get("assignee") or "—",
                    ref.get("priority_date") or ref.get("publication_date") or "—",
                    ref.get("relevance") or "A",
                    "全文/独权" if ref.get("detail_fetched") else "命中片段",
                    ref.get("summary") or "—",
                ])
            _add_styled_table(doc, ["代号", "公开号（可点击）", "专利名称", "申请人", "优先权/公开日", "类别", "依据深度", "与本案关联要点"], r_rows, font_size=8.5)
        else:
            _add_body_p(doc, "本次检索未命中强相关对比文件（或受限流/检索式范围影响，建议通过上方直达链接在浏览器二次复核）。")

        feat_cmp = search_rep.get("feature_comparison") or []
        if feat_cmp and refs:
            _add_heading_p(doc, "2.4 权利要求 1 核心特征比对矩阵（Feature Chart）", level=2)
            doc_ids = [r.get("doc_id") for r in refs[:4] if r.get("doc_id")]
            headers = ["特征编号", "本申请权利要求 1 特征"] + doc_ids
            cmp_rows = []
            for fc in feat_cmp:
                matches = fc.get("matches") or {}
                row = [fc.get("feature_id", ""), fc.get("feature_text", "")]
                for did in doc_ids:
                    row.append(matches.get(did, "未公开"))
                cmp_rows.append(row)
            _add_styled_table(doc, headers, cmp_rows, font_size=8.5)

        _add_heading_p(doc, "2.5 新颖性 / 创造性风险初判与权项重构建议", level=2)
        if search_rep.get("novelty_inventiveness_assessment"):
            _add_body_p(doc, search_rep["novelty_inventiveness_assessment"], bold_prefix="综合研判：")
        for idx, rec in enumerate(search_rep.get("claim_revision_recommendations") or [], start=1):
            _add_body_p(doc, f"{idx}. {rec}")

        _add_heading_p(doc, "2.6 核稿与检索边界声明", level=2)
        _add_body_p(
            doc,
            "1. 本报告、正文修订与批注基于《专利法》（2020修正）及 2023 年修订《专利法实施细则》（2024-01-20 施行）进行质量核查，不替代专利代理师的法定执业责任，亦不构成授权承诺。\n"
            "2. 检索数据来源于 Google Patents 公开数据库，受限于 18 个月未公开申请盲区、部分机译差异及反爬预算约束，仅作提交前风险初筛与权利要求布局参考，不构成法定查新报告、FTO 或无效法律意见。\n"
            "3. 正文修订均以 Word/WPS 原生修订痕迹（Track Changes）呈现，撰稿人及代理师可逐条「接受/拒绝」；涉及实质技术数据或缺失实施例的条目以批注形式退回发明人核实补充。",
            size=9.0,
            color=COLOR_GRAY,
        )


# ------------------------------------------------------------------ 主入口

def main() -> int:
    setup_stdio()
    parser = argparse.ArgumentParser(description="生成带 Word/WPS 原生修订（Track Changes）+ 原生批注 + 可选文末/独立报告的 .docx 文件")
    parser.add_argument("--input", required=True, help="原始专利申请文件 .docx")
    parser.add_argument("--payload", required=True, help="结构化修订、批注与检索报告 JSON")
    parser.add_argument("--output", required=True, help="输出修订批注版 .docx 路径")
    parser.add_argument("--author", default="", help="可选覆盖修订与批注审阅人署名（默认 专利审核）")
    parser.add_argument("--no-overview", action="store_true", help="不在原稿末尾追加《附录一：专利核稿意见汇总》")
    parser.add_argument("--no-search", action="store_true", help="不在原稿末尾追加《附录二：Google Patents 检索分析报告》")
    parser.add_argument("--separate-report", default="", help="可选：将核稿意见汇总与/或检索报告另存为独立 Word 文件路径")
    parser.add_argument("--separate-search-only", action="store_true", help="配合 --separate-report 使用：独立报告仅包含 Google Patents 检索分析报告")
    args = parser.parse_args()

    src = Path(args.input).resolve()
    payload_path = Path(args.payload).resolve()
    out = Path(args.output).resolve()

    if not src.exists():
        print(f"ERROR: 源文件不存在: {src}", file=sys.stderr)
        return 2
    if not payload_path.exists():
        print(f"ERROR: payload JSON 不存在: {payload_path}", file=sys.stderr)
        return 2

    payload = json.loads(payload_path.read_text(encoding="utf-8"))
    meta = payload.get("meta") or {}

    out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, out)

    doc = Document(str(out))
    id_gen = _IdGenerator(doc)
    iso_now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    # 1. 先应用原生修订（Track Changes: <w:del> + <w:ins>）
    default_author = (args.author or meta.get("reviewer_name") or DEFAULT_AUTHOR).strip()
    default_initials = (meta.get("reviewer_initials") or default_author[:1] or DEFAULT_INITIALS).strip()

    rev_stats = Counter()
    rev_failed: list[str] = []
    revs = payload.get("revisions") or []
    if revs:
        _enable_track_revisions(doc)

    for idx, rev in enumerate(revs, start=1):
        p = _locate_paragraph(doc, rev, phrase_key="find")
        if p is None:
            rev_stats["failed"] += 1
            rev_failed.append(rev.get("id") or f"REV-{idx}")
            continue
        status, anchor_run = apply_track_change(doc, p, rev, id_gen, iso_now, default_author=default_author)
        if status in ("not_found", "unsupported_op"):
            rev_stats["failed"] += 1
            rev_failed.append(rev.get("id") or f"REV-{idx}")
            continue
        rev_stats[status] += 1
        # 若该修订同时带有 reason 说明且开启了 attach_comment，则在修订处附带简洁说明批注
        if rev.get("attach_comment") and anchor_run is not None:
            add_structured_comment(
                doc,
                [anchor_run],
                {
                    "author": rev.get("author") or default_author,
                    "rule": rev.get("rule", ""),
                    "issue": rev.get("reason", ""),
                    "suggestion": f"已将此处修订为“{rev.get('replace_with', '')}”，请核对确认。",
                },
                default_author=default_author,
                default_initials=default_initials,
            )

    # 2. 再应用原生批注（Comments）
    ann_stats = Counter()
    ann_failed: list[str] = []
    anns = payload.get("annotations") or []
    for idx, ann in enumerate(anns, start=1):
        p = _locate_paragraph(doc, ann, phrase_key="anchor_phrase")
        if p is None:
            ann_stats["failed"] += 1
            ann_failed.append(ann.get("id") or f"ANN-{idx}")
            continue
        phrase = (ann.get("anchor_phrase") or "").strip()
        occ = int(ann.get("occurrence") or 1)
        runs, mode = _isolate_phrase_runs(p, phrase, occurrence=occ, allow_fallback=True)
        if not runs:
            ann_stats["failed"] += 1
            ann_failed.append(ann.get("id") or f"ANN-{idx}")
            continue
        add_structured_comment(
            doc,
            runs,
            ann,
            default_author=default_author,
            default_initials=default_initials,
        )
        ann_stats[mode] += 1

    # 3. 按开关决定是否在原稿末尾追加附录
    inc_overview = (not args.no_overview) and meta.get("include_overview_appendix", True)
    inc_search = (not args.no_search) and meta.get("include_search_appendix", True)
    append_appendix_reports(
        doc,
        payload,
        include_overview=bool(inc_overview),
        include_search=bool(inc_search),
        leading_page_break=True,
    )
    doc.save(str(out))

    # 4. 如指定了 --separate-report，另存一份独立报告 .docx
    if args.separate_report:
        sep_path = Path(args.separate_report).resolve()
        sep_path.parent.mkdir(parents=True, exist_ok=True)
        rep_doc = Document()
        append_appendix_reports(
            rep_doc,
            payload,
            include_overview=(not args.separate_search_only),
            include_search=True,
            leading_page_break=False,
        )
        rep_doc.save(str(sep_path))
        print(f"SEPARATE_REPORT_DOCX: {sep_path}")

    print(f"DELIVER_DOCX: {out}")
    print(
        f"REVISIONS_STATS: total={len(revs)} exact={rev_stats['exact']} "
        f"fuzzy={rev_stats['fuzzy']} failed={rev_stats['failed']}"
    )
    print(
        f"ANNOTATIONS_STATS: total={len(anns)} exact={ann_stats['exact']} "
        f"fuzzy={ann_stats['fuzzy']} fallback_para={ann_stats['fallback_para']} failed={ann_stats['failed']}"
    )
    if rev_failed:
        print(f"REVISIONS_FAILED_IDS: {', '.join(rev_failed)}", file=sys.stderr)
    if ann_failed:
        print(f"ANNOTATIONS_FAILED_IDS: {', '.join(ann_failed)}", file=sys.stderr)
    return 1 if (rev_failed or ann_failed) else 0


if __name__ == "__main__":
    raise SystemExit(main())
