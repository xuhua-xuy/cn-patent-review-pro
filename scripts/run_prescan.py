#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
cn-patent-review-pro · 三合一本地机械初筛引擎 (run_prescan.py)

整合三大机械核查能力（纯本地运行、不联网、不上传稿件）：
1. 权利要求书结构、引用链与实用新型客体扫描（对齐 2023 修订《专利法实施细则》第 20–26 条）
2. 说明书章节、摘要 300 字（含标点）、附图与附图标记双向一致性、术语与形式扫描
3. 表格与正文实验数据统计初筛（百分比求和、重复值、小数位数/尾数/等差规律初筛）

用法：
  python run_prescan.py <稿件.docx|.md|.txt> [--type auto|invention|utility] [--out-dir <目录>]
"""
from __future__ import annotations

import argparse
import json
import math
import re
import sys
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

try:
    from docx import Document
    from docx.oxml.ns import qn as docx_qn
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph
except ImportError:
    Document = None  # type: ignore
    docx_qn = None  # type: ignore


def setup_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


# ------------------------------------------------------------------ 常量定义

SECTION_ALIASES: dict[str, list[str]] = {
    "claims": ["权利要求书", "权利要求"],
    "title": ["发明名称", "实用新型名称", "发明创造名称"],
    "field": ["技术领域"],
    "background": ["背景技术"],
    "summary": ["发明内容", "实用新型内容"],
    "drawings": ["附图说明"],
    "embodiments": ["具体实施方式", "实施例", "具体实施例"],
    "abstract": ["说明书摘要", "摘要"],
    "abstract_fig": ["摘要附图"],
    "figures": ["说明书附图"],
}

EXPECTED_DESC_ORDER = ["field", "background", "summary", "drawings", "embodiments"]

CLAIM_PROHIBITED_REFS = [
    (r"如说明书[^，。；]{0,20}所述", "权利要求禁止引用说明书（细则第22条第3款）"),
    (r"如图\s*\d+[a-zA-Z]?\s*所示", "权利要求禁止引用附图（细则第22条第3款）"),
]

CLAIM_FUZZY_WORDS = [
    ("大约", "模糊限定词，建议给出明确数值范围"),
    ("接近", "模糊限定词，易导致保护范围不清楚"),
    ("优选地", "独权或非并列限定中易导致范围模糊，建议拆为从权"),
    ("优选", "建议下放至从属权利要求，避免独权范围模糊"),
    ("例如", "列举性模糊用语，建议删去或改写为明确限定"),
    ("尤其是", "不确定限定词，建议拆为从属权利要求"),
    ("必要时", "不确定限定词，易造成不清楚（第26条第4款）"),
    ("最好是", "非规范限定词，易造成不清楚"),
    ("或类似物", "模糊兜底词，保护范围边界不清"),
    ("等等", "模糊省略词，保护范围边界不清"),
    ("核心思想", "非技术特征描述，易导致保护范围不清楚"),
    ("最佳", "商业性/主观评价用语，应删除"),
    ("唯一", "绝对化强硬用语，易不当限缩保护范围"),
]

DESC_PROHIBITED_PHRASES = [
    (r"如权利要求\s*\d+[^，。；]{0,16}所述", "说明书不得使用「如权利要求……所述」引用语（细则第20条第3款）"),
    (r"其特征在于", "说明书正文一般不应直接使用权利要求书专用的「其特征在于」句式"),
]

PROMO_WORDS = [
    "世界领先", "国际领先", "国内领先", "行业领先", "首创", "填补空白",
    "最先进", "最优", "完美", "革命性", "颠覆性", "无与伦比", "划时代",
]

UTILITY_SUBJECT_RED_FLAGS = [
    (r"一种[^，。；]{0,30}(方法|工艺|流程|步骤|算法|模型|程序|软件|系统方法)", "疑似非产品形状/构造客体（方法/工艺/算法），违反实用新型《专利法》第2条第3款"),
    (r"[^，。；]{0,20}在[^，。；]{0,20}中的应用", "用途权利要求不属于实用新型保护客体（《专利法》第2条第3款）"),
    (r"一种[^，。；]{0,25}(组合物|配方|药剂|涂料|溶液|粉末|气体|合金材料|添加剂)", "无固定形状的组合物/材料配方一般不属于实用新型保护客体（《专利法》第2条第3款）"),
    (r"(计算机可读存储介质|存储介质|计算机程序产品|数据处理方法)", "纯软件/存储介质/方法不属于实用新型保护客体（《专利法》第2条第3款）"),
]

INVENTION_TOPIC_RED_FLAGS = [
    (r"一种[^，。；]{0,25}(商业方法|营销策略|游戏规则|评分规则|纯算法|数据结构|帧结构)", "主题名称疑似涉及《专利法》第25条智力活动规则/非技术客体"),
]

STOP_NOUNS = {
    "其", "该", "所述", "上述", "其中", "包括", "具有", "设有", "设置", "安装",
    "连接", "固定", "位于", "用于", "通过", "至少", "一个", "多个", "步骤",
    "其特征在于", "一种", "方法", "装置", "系统", "设备", "技术", "方案", "实施例",
}


# ------------------------------------------------------------------ 文档读取

def _norm_heading(line: str) -> str:
    s = line.strip()
    s = re.sub(r"^#{1,6}\s*", "", s)
    s = re.sub(r"^[（(【\[]?\s*[一二三四五六七八九十\d]{1,3}\s*[、.．)）】\]]\s*", "", s)
    s = re.sub(r"[\s\u3000]+", "", s)
    return s.strip(":：*`")


def _match_section(line: str) -> str | None:
    norm = _norm_heading(line)
    if not norm or len(norm) > 20:
        return None
    for sec_key, names in SECTION_ALIASES.items():
        if norm in names:
            return sec_key
    return None


def _count_docx_images(docx_path: Path) -> int:
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            return sum(
                1 for n in zf.namelist()
                if n.startswith("word/media/") and not n.endswith("/")
            )
    except Exception:
        return 0


def load_document(path: Path) -> dict[str, Any]:
    """读取 .docx 或 .md/.txt，保留段落索引、表格与图片计数。"""
    paragraphs: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    md_lines: list[str] = []
    image_count = 0

    if path.suffix.lower() == ".docx":
        if Document is None:
            raise RuntimeError("需要安装 python-docx 才能解析 .docx 文件")
        image_count = _count_docx_images(path)
        doc = Document(str(path))

        # 解析各 Word 分节（Section）页眉文本，适配国知局 CPC 五书标准模板
        section_headers: list[str] = []
        last_hdr = ""
        for sec in doc.sections:
            if sec.header.is_linked_to_previous and last_hdr:
                hdr = last_hdr
            else:
                hdr = " ".join(p.text.strip() for p in sec.header.paragraphs if p.text.strip())
                last_hdr = hdr
            section_headers.append(hdr)

        p_idx = 0
        t_idx = 0
        cur_sec_idx = 0
        for child in doc.element.body.iterchildren():
            if isinstance(child, CT_P):
                p = Paragraph(child, doc)
                text = p.text.strip()
                style_name = p.style.name if p.style else ""
                hdr_txt = section_headers[cur_sec_idx] if cur_sec_idx < len(section_headers) else ""
                paragraphs.append({
                    "index": p_idx,
                    "style": style_name,
                    "text": p.text,
                    "stripped": text,
                    "word_section_index": cur_sec_idx,
                    "word_section_header": hdr_txt,
                })
                if text:
                    md_lines.append(f"[P{p_idx}] {text}")
                # 若当前段落承载了分节符 <w:pPr><w:sectPr>，下一段进入下一节
                pPr = child.find(docx_qn("w:pPr")) if docx_qn is not None else None
                if pPr is not None and pPr.find(docx_qn("w:sectPr")) is not None:
                    cur_sec_idx += 1
                p_idx += 1
            elif isinstance(child, CT_Tbl):
                tbl = Table(child, doc)
                rows_data: list[list[str]] = []
                for row in tbl.rows:
                    cells = [re.sub(r"\s+", " ", c.text.strip()) for c in row.cells]
                    rows_data.append(cells)
                if rows_data:
                    tables.append({
                        "table_index": t_idx,
                        "after_paragraph": max(0, p_idx - 1),
                        "rows": rows_data,
                    })
                    # Markdown table rendering
                    md_lines.append("")
                    md_lines.append(f"<!-- TABLE {t_idx} (after P{max(0, p_idx - 1)}) -->")
                    header = rows_data[0]
                    md_lines.append("| " + " | ".join(c.replace("|", "\\|") for c in header) + " |")
                    md_lines.append("|" + "---|" * len(header))
                    for r in rows_data[1:]:
                        padded = (r + [""] * len(header))[:len(header)]
                        md_lines.append("| " + " | ".join(c.replace("|", "\\|") for c in padded) + " |")
                    md_lines.append("")
                t_idx += 1
    else:
        raw = path.read_text(encoding="utf-8", errors="replace")
        for i, line in enumerate(raw.splitlines()):
            paragraphs.append({
                "index": i,
                "style": "Text",
                "text": line,
                "stripped": line.strip(),
            })
            if line.strip():
                md_lines.append(f"[P{i}] {line.strip()}")
        # Parse markdown tables from raw text
        tables = _parse_markdown_tables(raw.splitlines())

    return {
        "source_path": str(path),
        "paragraphs": paragraphs,
        "tables": tables,
        "image_count": image_count,
        "markdown": "\n".join(md_lines),
    }


def _parse_markdown_tables(lines: list[str]) -> list[dict[str, Any]]:
    tables: list[dict[str, Any]] = []
    i = 0
    t_idx = 0
    while i < len(lines):
        if "|" in lines[i] and i + 1 < len(lines) and re.match(r"^\s*\|?[\s:\-|]+\|?\s*$", lines[i + 1]):
            rows = []
            start_i = i
            while i < len(lines) and "|" in lines[i]:
                if i == start_i + 1:
                    i += 1
                    continue
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                rows.append(cells)
                i += 1
            if len(rows) >= 2:
                tables.append({"table_index": t_idx, "after_paragraph": start_i, "rows": rows})
                t_idx += 1
        else:
            i += 1
    return tables


# ------------------------------------------------------------------ 章节切分与类型识别

def segment_sections(paragraphs: list[dict[str, Any]]) -> dict[str, Any]:
    found: list[tuple[str, int, str]] = []
    for p in paragraphs:
        sec = _match_section(p["stripped"])
        if sec:
            found.append((sec, p["index"], p["stripped"]))

    sections: dict[str, dict[str, Any]] = {}
    for idx, (sec, start_p, heading) in enumerate(found):
        end_p = found[idx + 1][1] if idx + 1 < len(found) else len(paragraphs)
        body_paras = [
            p for p in paragraphs[start_p + 1 : end_p]
            if p["stripped"]
        ]
        if sec not in sections or len(body_paras) > len(sections[sec]["paragraphs"]):
            sections[sec] = {
                "heading": heading,
                "heading_index": start_p,
                "start_index": start_p + 1,
                "end_index": end_p,
                "paragraphs": body_paras,
                "text": "\n".join(p["stripped"] for p in body_paras),
            }

    # 补充识别国知局 CPC 标准模板的“页眉分节”（如 说明书摘要 / 摘要附图 / 权利要求书 / 说明书附图）
    by_word_sec: dict[int, list[dict[str, Any]]] = defaultdict(list)
    for p in paragraphs:
        if "word_section_index" in p:
            by_word_sec[int(p["word_section_index"])].append(p)

    for ws_idx, ws_paras in sorted(by_word_sec.items()):
        hdr = (ws_paras[0].get("word_section_header") or "").strip()
        sec_key = _match_section(hdr)
        if not sec_key:
            continue
        non_empty = [p for p in ws_paras if p["stripped"]]
        if sec_key in ("abstract", "abstract_fig", "claims", "figures") and sec_key not in sections:
            start_i = ws_paras[0]["index"]
            end_i = ws_paras[-1]["index"] + 1
            sections[sec_key] = {
                "heading": f"[页眉分节] {hdr}",
                "heading_index": start_i,
                "start_index": start_i,
                "end_index": end_i,
                "paragraphs": non_empty,
                "text": "\n".join(p["stripped"] for p in non_empty),
            }
            found.append((sec_key, start_i, f"[页眉分节] {hdr}"))

    return {"order": sorted(found, key=lambda x: x[1]), "sections": sections}


def detect_patent_type(paragraphs: list[dict[str, Any]], seg: dict[str, Any]) -> str:
    full_head = "\n".join(p["stripped"] for p in paragraphs[:60])
    if "实用新型" in full_head or (
        "summary" in seg["sections"] and "实用新型" in seg["sections"]["summary"]["heading"]
    ):
        return "utility"
    return "invention"


# ------------------------------------------------------------------ 模块 A：权利要求扫描

def parse_claims(claims_paras: list[dict[str, Any]]) -> list[dict[str, Any]]:
    claims: list[dict[str, Any]] = []
    cur: dict[str, Any] | None = None
    pat = re.compile(r"^\s*(\d+)\s*[.、．]\s*(.+)$")
    for p in claims_paras:
        t = p["stripped"]
        m = pat.match(t)
        if m:
            if cur:
                claims.append(cur)
            cur = {
                "no": int(m.group(1)),
                "text": m.group(2).strip(),
                "raw": t,
                "para_indices": [p["index"]],
                "first_para_index": p["index"],
            }
        elif cur is not None:
            cur["text"] += "\n" + t
            cur["raw"] += "\n" + t
            cur["para_indices"].append(p["index"])
    if cur:
        claims.append(cur)
    return claims


def parse_claim_references(claim_text: str) -> dict[str, Any]:
    """解析从属权利要求引用关系、是否多项、是否择一、主题名称。"""
    m = re.search(r"根据权利要求\s*([0-9一二三四五六七八九十\-\~～—–、，,和及或任一项之至]+?)(?:所述|中任一项所述|任一项所述|之一所述)", claim_text)
    if not m:
        # 检查是否写了“根据权利要求N，”但漏了“所述”
        m2 = re.search(r"根据权利要求\s*(\d+[\d\-~～、，,或和]*)", claim_text[:40])
        if not m2:
            return {"is_dependent": False, "refs": [], "is_multiple": False, "non_alternative": False, "ref_spec": ""}
        spec = m2.group(1)
    else:
        spec = m.group(1)

    refs: list[int] = []
    for a, b in re.findall(r"(\d+)\s*[-~～—–至]\s*(\d+)", spec):
        ia, ib = int(a), int(b)
        if ia <= ib and ib - ia <= 100:
            refs.extend(range(ia, ib + 1))
    for n in re.findall(r"\d+", spec):
        v = int(n)
        if v not in refs:
            refs.append(v)
    refs = sorted(set(refs))

    is_multiple = len(refs) >= 2
    non_alternative = False
    if is_multiple:
        if any(w in spec for w in ("和", "以及", "与")) and not any(w in spec for w in ("或", "任一", "之一")):
            non_alternative = True

    # 检查引用部分主题名称：根据权利要求 X 所述的 <主题名称>，其特征在于
    topic_m = re.search(r"根据权利要求[^，。；]{1,30}?所述的?\s*([^，。；]{1,35}?)(?:[，,]|其特征在于)", claim_text)
    topic = topic_m.group(1).strip() if topic_m else ""
    missing_topic = False
    if not topic or topic in ("其特征在于", "其", "中", "之"):
        missing_topic = True

    return {
        "is_dependent": True,
        "refs": refs,
        "is_multiple": is_multiple,
        "non_alternative": non_alternative,
        "ref_spec": spec.strip(),
        "topic": topic,
        "missing_topic": missing_topic,
    }


def extract_said_terms(text: str) -> list[tuple[str, int]]:
    """提取「所述X」及在句中的起始位置，排除「根据权利要求…所述的<主题>」引用句式。"""
    results: list[tuple[str, int]] = []
    # 屏蔽开头的从权引用句式「根据权利要求...所述的XXX，」
    ref_end = 0
    m_ref = re.match(r"^\s*根据权利要求[^，。；]{1,35}?所述的?\s*[^，。；]{1,35}?[，,]", text)
    if m_ref:
        ref_end = m_ref.end()
    for m in re.finditer(r"所述(?!的)([\u4e00-\u9fa5A-Za-z0-9]{2,12}?)(?=[，。；：、（）()的在与和或及为是有被将对向于中内上外前后左右侧端面设连装固包具不高低进取执按]|$)", text):
        if m.start() < ref_end:
            continue
        term = m.group(1)
        if term not in STOP_NOUNS and not term.isdigit():
            results.append((term, m.start()))
    return results


def check_claims_module(claims: list[dict[str, Any]], patent_type: str) -> dict[str, Any]:
    findings: list[dict[str, Any]] = []
    if not claims:
        findings.append({
            "module": "claims",
            "severity": "A",
            "rule": "细则第22条",
            "title": "未解析到规范编号的权利要求",
            "detail": "文档中未找到“权利要求书”章节或阿拉伯数字顺序编号（1. / 1、）的权利要求，请核查文档体例。",
            "para_index": 0,
            "anchor_phrase": "",
        })
        return {"claims": [], "findings": findings, "stats": {"total": 0}}

    # 1. 编号连续性
    expected_nos = list(range(1, len(claims) + 1))
    actual_nos = [c["no"] for c in claims]
    if actual_nos != expected_nos:
        findings.append({
            "module": "claims",
            "severity": "A",
            "rule": "细则第22条第1款",
            "title": "权利要求编号不连续或非从1顺序编号",
            "detail": f"检测到编号序列为 {actual_nos}，应为 1～{len(claims)} 连续阿拉伯数字。",
            "para_index": claims[0]["first_para_index"],
            "anchor_phrase": claims[0]["raw"][:15],
        })

    if len(claims) > 10:
        findings.append({
            "module": "claims",
            "severity": "C",
            "rule": "实务提示（超项费）",
            "title": f"权利要求共 {len(claims)} 项，超出 10 项需缴超项附加费",
            "detail": f"超出部分共 {len(claims) - 10} 项，请与申请人确认是否接受附加费或精简合并从权。",
            "para_index": claims[0]["first_para_index"],
            "anchor_phrase": claims[0]["raw"][:12],
        })

    # 解析所有权项引用信息
    claim_map: dict[int, dict[str, Any]] = {}
    for c in claims:
        ref_info = parse_claim_references(c["text"])
        c.update(ref_info)
        claim_map[c["no"]] = c

    # 2. 逐项结构与形式检查
    for c in claims:
        no = c["no"]
        text = c["text"]
        pidx = c["first_para_index"]

        # 长度预警（仅超 500 字提醒，避免对正常细化权项制造噪音）
        if len(text) > 500:
            findings.append({
                "module": "claims",
                "severity": "B",
                "rule": "撰写实务（清楚简要）",
                "title": f"权利要求 {no} 过长（{len(text)} 字）",
                "detail": "单条权利要求超过 500 字，建议核查是否混入非必要限定导致保护范围过窄。",
                "para_index": pidx,
                "anchor_phrase": text[:20],
            })

        # 引用关系硬伤
        if c["is_dependent"]:
            for r in c["refs"]:
                if r >= no:
                    findings.append({
                        "module": "claims",
                        "severity": "A",
                        "rule": "细则第25条第2款",
                        "title": f"权利要求 {no} 引用了自身或在后权利要求 {r}",
                        "detail": f"从属权利要求只能引用在前的权利要求，当前引用了权 {r}。",
                        "para_index": pidx,
                        "anchor_phrase": f"权利要求{c['ref_spec']}"[:20],
                    })
                elif r not in claim_map:
                    findings.append({
                        "module": "claims",
                        "severity": "A",
                        "rule": "细则第25条第2款",
                        "title": f"权利要求 {no} 引用了不存在的权利要求 {r}",
                        "detail": f"文档中不存在编号为 {r} 的权利要求。",
                        "para_index": pidx,
                        "anchor_phrase": f"权利要求{c['ref_spec']}"[:20],
                    })
                else:
                    # 多项引多项检查
                    if c["is_multiple"] and claim_map[r]["is_multiple"]:
                        findings.append({
                            "module": "claims",
                            "severity": "A",
                            "rule": "细则第25条第2款",
                            "title": f"权利要求 {no} 违规以多项从属权利要求 {r} 为引用基础",
                            "detail": f"权利要求 {no}（引用 {c['refs']}）与权利要求 {r}（引用 {claim_map[r]['refs']}）均为多项从属权利要求，构成多项引多项硬伤。",
                            "para_index": pidx,
                            "anchor_phrase": f"权利要求{c['ref_spec']}"[:22],
                        })

            if c["non_alternative"]:
                findings.append({
                    "module": "claims",
                    "severity": "A",
                    "rule": "细则第25条第2款",
                    "title": f"多项从属权利要求 {no} 未使用择一方式引用",
                    "detail": f"引用部分「{c['ref_spec']}」疑似使用并列连接词而非“或/任一项”择一引用。",
                    "para_index": pidx,
                    "anchor_phrase": f"权利要求{c['ref_spec']}"[:22],
                })

            if c["missing_topic"]:
                findings.append({
                    "module": "claims",
                    "severity": "A",
                    "rule": "细则第25条第1款",
                    "title": f"从属权利要求 {no} 引用部分疑似遗漏主题名称",
                    "detail": "从属权利要求引用部分必须写明引用的权利要求编号及其主题名称（如“根据权利要求1所述的XXX”）。",
                    "para_index": pidx,
                    "anchor_phrase": text[:24],
                })
        else:
            # 独立权利要求检查
            if patent_type == "utility":
                for pat, msg in UTILITY_SUBJECT_RED_FLAGS:
                    m = re.search(pat, text[:80])
                    if m:
                        findings.append({
                            "module": "claims",
                            "severity": "A",
                            "rule": "专利法第2条第3款",
                            "title": f"实用新型独立权利要求 {no} 存在保护客体红线风险",
                            "detail": f"命中「{m.group(0)}」：{msg}。",
                            "para_index": pidx,
                            "anchor_phrase": m.group(0)[:20],
                        })
            else:
                for pat, msg in INVENTION_TOPIC_RED_FLAGS:
                    m = re.search(pat, text[:80])
                    if m:
                        findings.append({
                            "module": "claims",
                            "severity": "A",
                            "rule": "专利法第25条第1款",
                            "title": f"发明独立权利要求 {no} 主题客体风险",
                            "detail": f"命中「{m.group(0)}」：{msg}。",
                            "para_index": pidx,
                            "anchor_phrase": m.group(0)[:20],
                        })

        # 禁止引用说明书/附图
        for pat, msg in CLAIM_PROHIBITED_REFS:
            for m in re.finditer(pat, text):
                findings.append({
                    "module": "claims",
                    "severity": "A",
                    "rule": "细则第22条第3款",
                    "title": f"权利要求 {no} 出现禁止引用语「{m.group(0)}」",
                    "detail": msg,
                    "para_index": pidx,
                    "anchor_phrase": m.group(0),
                })

        # 括号注释禁用（排除纯数字/字母附图标记与数学函数区间）
        for m in re.finditer(r"[（(]([^）)]{2,30})[）)]", text):
            inside = m.group(1).strip()
            # 放行附图标记如 10, 10a, 101-1, 10、11 以及纯数学区间如 0,1 或 x,y
            if re.match(r"^[\dA-Za-z\-、，,\s]+$", inside) and re.search(r"\d", inside):
                continue
            if re.match(r"^[a-zA-Z_][a-zA-Z0-9_,\s]*$", inside) and len(inside) <= 6:
                continue
            findings.append({
                "module": "claims",
                "severity": "B",
                "rule": "专利法第26条第4款（撰写规范）",
                "title": f"权利要求 {no} 含非附图标记括号注释「{m.group(0)}」",
                "detail": "权利要求中括号仅用于附图标记或必要数学表达式，解释性注释/英文缩写易引发不清楚及简称引用不一致风险。",
                "para_index": pidx,
                "anchor_phrase": m.group(0),
            })

        # 模糊/禁慎用词（长词优先，避免“优选地”同时触发“优选”）
        matched_fuzzy: list[str] = []
        for word, reason in CLAIM_FUZZY_WORDS:
            if word in text and not any(word in prev for prev in matched_fuzzy):
                matched_fuzzy.append(word)
                findings.append({
                    "module": "claims",
                    "severity": "A" if (not c["is_dependent"] and word in ("大约", "优选", "优选地", "例如", "尤其是", "必要时", "最好是", "或类似物", "最佳")) else "B",
                    "rule": "专利法第26条第4款",
                    "title": f"权利要求 {no} 出现模糊/非规范用语「{word}」",
                    "detail": reason,
                    "para_index": pidx,
                    "anchor_phrase": word,
                })

    # 3. 基于引用链路径累积的「所述X」前向引用初筛
    def enum_paths(c_no: int, visited: tuple[int, ...] = ()) -> list[list[int]]:
        if c_no in visited or c_no not in claim_map:
            return []
        c = claim_map[c_no]
        if not c["is_dependent"] or not c["refs"]:
            return [[c_no]]
        out: list[list[int]] = []
        for r in c["refs"]:
            if r < c_no and r in claim_map:
                for sub in enum_paths(r, visited + (c_no,)):
                    out.append([c_no] + sub)
        return out or [[c_no]]

    antecedent_suspects: list[dict[str, Any]] = []
    for c in claims:
        no = c["no"]
        text = c["text"]
        paths = enum_paths(no)
        said_items = extract_said_terms(text)
        seen_terms: set[str] = set()
        for term, pos in said_items:
            if term in seen_terms:
                continue
            seen_terms.add(term)
            # 规则1：同权项前半句已无定冠词出现（内部回指不误报）
            prefix = text[:pos]
            if term in prefix:
                continue
            # 规则2：若在独权中出现「所述X」且前面没出现过
            if not c["is_dependent"]:
                antecedent_suspects.append({
                    "claim": no,
                    "term": term,
                    "missing_paths": [f"权{no}(独权内部无先行词)"],
                    "para_index": c["first_para_index"],
                })
                continue
            # 规则3：逐路径检查累积文本 S(P)
            missing_paths: list[str] = []
            for p_nodes in paths:
                upstream_nodes = p_nodes[1:]
                upstream_text = "\n".join(claim_map[u]["text"] for u in upstream_nodes if u in claim_map)
                if term not in upstream_text:
                    missing_paths.append("→".join(f"权{n}" for n in p_nodes))
            if missing_paths:
                antecedent_suspects.append({
                    "claim": no,
                    "term": term,
                    "missing_paths": missing_paths,
                    "para_index": c["first_para_index"],
                })

    for sus in antecedent_suspects:
        findings.append({
            "module": "claims_antecedent",
            "severity": "B",
            "rule": "专利法第26条第4款（需AI按四步法消噪确认）",
            "title": f"权利要求 {sus['claim']} 中「所述{sus['term']}」疑似缺乏引用基础",
            "detail": f"缺失路径：{'；'.join(sus['missing_paths'])}（请结合上下文排除「所述已知主体的新属性」或同义上位词后决定是否升级为 A 级）。",
            "para_index": sus["para_index"],
            "anchor_phrase": f"所述{sus['term']}",
        })

    return {
        "claims": [
            {
                "no": c["no"],
                "is_dependent": c["is_dependent"],
                "refs": c["refs"],
                "is_multiple": c["is_multiple"],
                "char_count": len(c["text"]),
                "first_para_index": c["first_para_index"],
                "preview": c["text"][:80],
            }
            for c in claims
        ],
        "findings": findings,
        "stats": {
            "total": len(claims),
            "independent": sum(1 for c in claims if not c["is_dependent"]),
            "dependent": sum(1 for c in claims if c["is_dependent"]),
            "multiple_dependent": sum(1 for c in claims if c["is_multiple"]),
        },
    }


# ------------------------------------------------------------------ 模块 B：说明书与一致性扫描

def _edit_dist_1(a: str, b: str) -> bool:
    if a == b or abs(len(a) - len(b)) > 1:
        return False
    if len(a) == len(b):
        return sum(1 for x, y in zip(a, b) if x != y) == 1
    short, long_ = (a, b) if len(a) < len(b) else (b, a)
    i = j = diff = 0
    while i < len(short) and j < len(long_):
        if short[i] != long_[j]:
            diff += 1
            if diff > 1:
                return False
            j += 1
        else:
            i += 1
            j += 1
    return True


def _clean_part_name(raw: str) -> str:
    # 按常见中文连接词/动词切分，取最靠近附图标记的末尾部件名词
    parts = re.split(
        r"(?:的|所述|上述|该|设有|安装有|设于|位于|贴合|安装|连接|固定|触发|包括|具有|还设有|通过|与|和|及|为|有|在|于|所示|一个|多个|至少一个|第一|第二|第三)",
        raw.strip(),
    )
    s = next((p.strip("，。；：、（）() ") for p in reversed(parts) if p.strip("，。；：、（）() ")), "")
    if len(s) < 2 or len(s) > 12 or s in STOP_NOUNS or s.endswith(("式", "步", "段", "例", "组", "次", "帧")):
        return ""
    return s


def check_consistency_module(
    doc_data: dict[str, Any],
    seg: dict[str, Any],
    claims_res: dict[str, Any],
    patent_type: str,
) -> dict[str, Any]:
    findings: list[dict[str, Any]] = []
    sections = seg["sections"]
    paragraphs = doc_data["paragraphs"]
    full_text = "\n".join(p["stripped"] for p in paragraphs if p["stripped"])

    # 1. 章节完整性与顺序
    for req_sec, label in [
        ("field", "技术领域"),
        ("background", "背景技术"),
        ("summary", "发明/实用新型内容"),
        ("embodiments", "具体实施方式"),
        ("abstract", "摘要"),
    ]:
        if req_sec not in sections:
            findings.append({
                "module": "consistency",
                "severity": "A",
                "rule": "细则第20条/第26条",
                "title": f"缺少标准章节「{label}」",
                "detail": f"未在申请文件中识别到「{label}」标题及对应内容。",
                "para_index": 0,
                "anchor_phrase": "",
            })

    # 实用新型强制附图检查
    if patent_type == "utility":
        has_drawings_sec = "drawings" in sections and len(sections["drawings"]["text"]) > 4
        has_images = doc_data["image_count"] > 0
        if not has_drawings_sec:
            findings.append({
                "module": "consistency",
                "severity": "A",
                "rule": "细则第20条末款（实用新型必有附图）",
                "title": "实用新型缺少「附图说明」章节",
                "detail": "实用新型专利申请必须提交表示产品形状、构造或者其结合的说明书附图及附图说明，否则无法取得申请日。",
                "para_index": 0,
                "anchor_phrase": "",
            })
        if doc_data["source_path"].lower().endswith(".docx") and not has_images:
            findings.append({
                "module": "consistency",
                "severity": "C",
                "rule": "细则第20条末款（实用新型必有附图）",
                "title": "当前 .docx 文件内未检测到嵌入附图",
                "detail": "如附图单独存放在其他文件（如单独的附图 Word/PDF/CAD），请确认交文时一并提交并与附图说明图号一致。",
                "para_index": sections["drawings"]["heading_index"] if "drawings" in sections else 0,
                "anchor_phrase": "附图说明" if "drawings" in sections else "",
            })

    # 2. 名称检查
    title_text = ""
    title_pidx = 0
    if "title" in sections and sections["title"]["paragraphs"]:
        title_text = sections["title"]["paragraphs"][0]["stripped"]
        title_pidx = sections["title"]["paragraphs"][0]["index"]
    else:
        # 尝试在“技术领域”前找非空标题行
        if "field" in sections:
            for p in reversed(paragraphs[: sections["field"]["heading_index"]]):
                t = p["stripped"]
                if t and not _match_section(t) and len(t) <= 60:
                    title_text = t
                    title_pidx = p["index"]
                    break
    if title_text:
        if len(title_text) > 40:
            findings.append({
                "module": "consistency",
                "severity": "A",
                "rule": "审查指南第一部分第一章（发明名称）",
                "title": f"发明/实用新型名称明显过长（{len(title_text)} 字）",
                "detail": f"当前名称：「{title_text}」。超过 40 字，建议精简扼要。",
                "para_index": title_pidx,
                "anchor_phrase": title_text[:20],
            })

    # 3. 摘要 300 字（含标点）与宣传语检查
    abstract_len = 0
    if "abstract" in sections:
        abs_paras = sections["abstract"]["paragraphs"]
        abs_text = "".join(p["stripped"] for p in abs_paras)
        abstract_len = len(abs_text)
        abs_pidx = abs_paras[0]["index"] if abs_paras else sections["abstract"]["heading_index"]
        if abstract_len > 300:
            findings.append({
                "module": "consistency",
                "severity": "A",
                "rule": "细则第26条第2款",
                "title": f"说明书摘要超出 300 字上限（当前含标点共 {abstract_len} 字）",
                "detail": f"超出 {abstract_len - 300} 字（审查指南按含标点字符数计算），须精简压缩至 300 字以内。",
                "para_index": abs_pidx,
                "anchor_phrase": abs_text[:20],
            })
        for pw in PROMO_WORDS:
            if pw in abs_text:
                findings.append({
                    "module": "consistency",
                    "severity": "A",
                    "rule": "细则第26条第2款",
                    "title": f"摘要出现商业宣传用语「{pw}」",
                    "detail": "摘要不得使用商业性宣传用语，须改为客观技术效果表述。",
                    "para_index": abs_pidx,
                    "anchor_phrase": pw,
                })

    # 4. 说明书禁止用语与宣传语
    for sec_key in ("field", "background", "summary", "embodiments"):
        if sec_key not in sections:
            continue
        for p in sections[sec_key]["paragraphs"]:
            txt = p["stripped"]
            for pat, msg in DESC_PROHIBITED_PHRASES:
                for m in re.finditer(pat, txt):
                    findings.append({
                        "module": "consistency",
                        "severity": "A" if "权利要求" in m.group(0) else "B",
                        "rule": "细则第20条第3款",
                        "title": f"说明书（{sec_key}）出现禁止/非规范用语「{m.group(0)}」",
                        "detail": msg,
                        "para_index": p["index"],
                        "anchor_phrase": m.group(0),
                    })
            for pw in PROMO_WORDS:
                if pw in txt:
                    findings.append({
                        "module": "consistency",
                        "severity": "B",
                        "rule": "细则第20条第3款",
                        "title": f"说明书出现商业宣传用语「{pw}」",
                        "detail": "说明书不得使用商业性宣传用语，应改为客观技术效果描述。",
                        "para_index": p["index"],
                        "anchor_phrase": pw,
                    })

    # 5. 图号双向一致性（附图说明 vs 正文）
    fig_in_drawings: set[str] = set()
    fig_in_body: set[str] = set()
    if "drawings" in sections:
        fig_in_drawings = set(re.findall(r"图\s*(\d+[a-zA-Z]?)", sections["drawings"]["text"]))
    for sec_key in ("summary", "embodiments"):
        if sec_key in sections:
            fig_in_body.update(re.findall(r"图\s*(\d+[a-zA-Z]?)", sections[sec_key]["text"]))

    if fig_in_drawings or fig_in_body:
        only_in_drawings = sorted(fig_in_drawings - fig_in_body)
        only_in_body = sorted(fig_in_body - fig_in_drawings)
        if only_in_drawings:
            findings.append({
                "module": "consistency",
                "severity": "A",
                "rule": "细则第21条第2款",
                "title": f"附图说明中的图号在说明书正文未被引用：图 {', '.join(only_in_drawings)}",
                "detail": "说明书附图说明列出的每一幅附图均应在具体实施方式等正文中提及。",
                "para_index": sections["drawings"]["heading_index"] if "drawings" in sections else 0,
                "anchor_phrase": f"图{only_in_drawings[0]}",
            })
        if only_in_body:
            findings.append({
                "module": "consistency",
                "severity": "A",
                "rule": "细则第21条第2款",
                "title": f"说明书正文引用了附图说明中缺失的图号：图 {', '.join(only_in_body)}",
                "detail": "正文提及的每一幅附图必须在《附图说明》中列出并给出简略说明。",
                "para_index": sections["embodiments"]["heading_index"] if "embodiments" in sections else 0,
                "anchor_phrase": f"图{only_in_body[0]}",
            })

    # 6. 附图标记双向映射检查
    num_to_names: dict[str, set[str]] = defaultdict(set)
    name_to_nums: dict[str, set[str]] = defaultdict(set)
    claim_nums: set[str] = set()
    desc_nums: set[str] = set()

    # 提取模式：部件名(10) 或 部件名（10a） 或 10-部件名 / 10、部件名
    pat_paren = re.compile(r"([\u4e00-\u9fa5]{2,12})\s*[（(]\s*(\d{1,4}[a-zA-Z]?)\s*[）)]")
    pat_list = re.compile(r"(?:^|[；;，,。\s])(\d{1,4}[a-zA-Z]?)\s*[-—–、:：]\s*([\u4e00-\u9fa5]{2,12})")

    if "claims" in sections:
        for m in pat_paren.finditer(sections["claims"]["text"]):
            name = _clean_part_name(m.group(1))
            num = m.group(2)
            claim_nums.add(num)
            if name:
                num_to_names[num].add(name)
                name_to_nums[name].add(num)

    for sec_key in ("drawings", "embodiments", "summary"):
        if sec_key not in sections:
            continue
        txt = sections[sec_key]["text"]
        for m in pat_paren.finditer(txt):
            name = _clean_part_name(m.group(1))
            num = m.group(2)
            desc_nums.add(num)
            if name:
                num_to_names[num].add(name)
                name_to_nums[name].add(num)
        # 仅在《附图说明》或显式“附图标记/图中：”段解析“10-部件名”清单，防止误抓化学名（2-乙基-4-甲基咪唑）及条列序号（1、本发明）
        if sec_key == "drawings":
            for m in pat_list.finditer(txt):
                num = m.group(1)
                name = _clean_part_name(m.group(2))
                if not name or re.match(r"^(?:本发明|实施例|对比例|图)", name):
                    continue
                desc_nums.add(num)
                num_to_names[num].add(name)
                name_to_nums[name].add(num)

    for num, names in sorted(num_to_names.items()):
        if len(names) > 1:
            findings.append({
                "module": "ref_numerals",
                "severity": "A",
                "rule": "细则第21条第2款/第22条",
                "title": f"附图标记「{num}」对应多个不同部件名：{sorted(names)}",
                "detail": "同一附图标记在不同位置指向不同部件名称（异物同名或术语不统一），须全文统一。",
                "para_index": sections["embodiments"]["heading_index"] if "embodiments" in sections else 0,
                "anchor_phrase": sorted(names)[0],
            })
    for name, nums in sorted(name_to_nums.items()):
        if len(nums) > 1:
            findings.append({
                "module": "ref_numerals",
                "severity": "B",
                "rule": "细则第21条第2款/第22条",
                "title": f"部件名「{name}」对应多个不同附图标记：{sorted(nums)}",
                "detail": "同一部件名在全文出现了不同数字标记，请确认是否同物异号（若为不同实施例的同类部件需加以区分命名）。",
                "para_index": sections["embodiments"]["heading_index"] if "embodiments" in sections else 0,
                "anchor_phrase": name,
            })

    missing_in_desc = sorted(claim_nums - desc_nums)
    if missing_in_desc:
        findings.append({
            "module": "ref_numerals",
            "severity": "A",
            "rule": "细则第21条第2款",
            "title": f"权利要求中的附图标记在说明书未见记载：{', '.join(missing_in_desc)}",
            "detail": "权利要求书引用的每个附图标记必须在说明书正文中有对应文字说明。",
            "para_index": sections["claims"]["heading_index"] if "claims" in sections else 0,
            "anchor_phrase": f"({missing_in_desc[0]})",
        })

    # 7. 术语近义/形近候选（权项 vs 说明书高频名词编辑距离为 1）
    term_candidates: list[dict[str, Any]] = []
    if "claims" in sections and "embodiments" in sections:
        noun_pat = re.compile(r"[^\s，。；：、（）()的在与和或及为是有被将对向于设装固连包具]{1,4}(?:器|件|部|层|板|片|壳|体|槽|孔|轴|阀|管|块|架|座|端|面|头|盖|套|圈|模块|单元|机构|组件|装置|系统)")
        c_nouns = Counter(m.group(0) for m in noun_pat.finditer(sections["claims"]["text"]) if len(m.group(0)) >= 2)
        d_nouns = Counter(m.group(0) for m in noun_pat.finditer(sections["embodiments"]["text"]) if len(m.group(0)) >= 2)
        seen_pairs: set[tuple[str, str]] = set()
        for cn in c_nouns:
            for dn in d_nouns:
                if cn != dn and dn not in c_nouns and _edit_dist_1(cn, dn):
                    pair = tuple(sorted((cn, dn)))
                    if pair not in seen_pairs:
                        seen_pairs.add(pair)
                        term_candidates.append({
                            "claim_term": cn,
                            "desc_term": dn,
                            "claim_count": c_nouns[cn],
                            "desc_count": d_nouns[dn],
                        })

    # 8. 标点、范围符号与单位格式汇总
    range_symbols = set()
    if re.search(r"\d+\s*~\s*\d+", full_text):
        range_symbols.add("~")
    if re.search(r"\d+\s*～\s*\d+", full_text):
        range_symbols.add("～")
    if re.search(r"\d+\s*[-－]\s*\d+\s*(?:mm|cm|m|℃|%|MPa|kPa|V|A|W|Hz|ms|s|min|h|g|kg)", full_text):
        range_symbols.add("-")
    if len(range_symbols) > 1:
        findings.append({
            "module": "format",
            "severity": "B",
            "rule": "撰写规范（数值范围符号）",
            "title": f"全文数值范围连接符混用：{sorted(range_symbols)}",
            "detail": "建议全文统一使用同一种数值范围符号（如“～”或“~”）。",
            "para_index": 0,
            "anchor_phrase": "",
        })
    if "°C" in full_text or "°c" in full_text:
        findings.append({
            "module": "format",
            "severity": "B",
            "rule": "法定计量单位规范",
            "title": "温度单位混用非标准符号「°C」",
            "detail": "建议统一替换为标准单字符法定计量单位符号「℃」。",
            "para_index": 0,
            "anchor_phrase": "°C",
        })
    fullwidth_hits = re.findall(r"[０-９Ａ-Ｚａ-ｚ]+", full_text)
    if fullwidth_hits:
        findings.append({
            "module": "format",
            "severity": "B",
            "rule": "形式规范",
            "title": f"全文存在全角数字或字母残留（共 {len(fullwidth_hits)} 处，如「{fullwidth_hits[0]}」）",
            "detail": "建议将全角数字/字母统一转为半角。",
            "para_index": 0,
            "anchor_phrase": fullwidth_hits[0],
        })

    return {
        "title": title_text,
        "abstract_len": abstract_len,
        "image_count": doc_data["image_count"],
        "sections_found": list(sections.keys()),
        "ref_numerals": {k: sorted(v) for k, v in sorted(num_to_names.items())},
        "term_candidates": term_candidates[:20],
        "findings": findings,
    }


# ------------------------------------------------------------------ 模块 C：实验数据初筛

def check_data_module(doc_data: dict[str, Any]) -> dict[str, Any]:
    findings: list[dict[str, Any]] = []
    table_stats: list[dict[str, Any]] = []

    for tbl in doc_data["tables"]:
        rows = tbl["rows"]
        if len(rows) < 2:
            continue
        ncols = max(len(r) for r in rows)
        header = (rows[0] + [""] * ncols)[:ncols]

        # 1. 检查行内百分数求和
        for r_idx, row in enumerate(rows[1:], start=1):
            pcts = [float(x) for cell in row for x in re.findall(r"(?<![.\d])(\d+(?:\.\d+)?)\s*%", cell)]
            if len(pcts) >= 2:
                s = sum(pcts)
                if 80.0 <= s <= 120.0 and abs(s - 100.0) > 0.5:
                    findings.append({
                        "module": "data_scan",
                        "severity": "A",
                        "rule": "实验数据 E-1（百分比求和异常）",
                        "title": f"表格 {tbl['table_index'] + 1} 第 {r_idx} 行百分数之和为 {s:.2f}%（≠100%）",
                        "detail": f"检测到百分数 {pcts}，总和偏离 100%，请核查是否遗漏组分或计算笔误。",
                        "para_index": tbl["after_paragraph"],
                        "anchor_phrase": row[0][:15] if row else "",
                    })

        # 2. 按列做 E-2 分布初筛（样本量 >= 5）
        for c_idx in range(ncols):
            col_vals: list[tuple[str, float]] = []
            for row in rows[1:]:
                if c_idx < len(row):
                    m = re.match(r"^\s*(-?\d+(?:\.\d+)?)\s*%?\s*$", row[c_idx])
                    if m:
                        col_vals.append((m.group(1), float(m.group(1))))
            if len(col_vals) < 5:
                continue

            nums = [v for _, v in col_vals]
            strs = [s for s, _ in col_vals]
            col_name = header[c_idx] or f"第{c_idx + 1}列"

            # 等差数列初筛（允许 1e-6 浮点误差，排除整数序号列 1,2,3,4,5）
            diffs = [round(nums[i + 1] - nums[i], 6) for i in range(len(nums) - 1)]
            if len(set(diffs)) == 1 and diffs[0] not in (0.0, 1.0):
                findings.append({
                    "module": "data_scan",
                    "severity": "C",
                    "rule": "实验数据 E-2（分布特征待核实，初步判断）",
                    "title": f"表格 {tbl['table_index'] + 1}「{col_name}」列数值呈严格等差（公差 {diffs[0]}）",
                    "detail": f"该列 {len(nums)} 个数值 {nums[:6]} 差值完全恒定。若为设计梯度属正常；若为实测效果数据，建议与发明人核实原始实测记录与测试条件。",
                    "para_index": tbl["after_paragraph"],
                    "anchor_phrase": col_name[:15],
                })

            # 重复值异常（全部或高比例完全相同且含小数）
            if any("." in s for s in strs) and len(set(nums)) == 1:
                findings.append({
                    "module": "data_scan",
                    "severity": "C",
                    "rule": "实验数据 E-2（重复值待核实，初步判断）",
                    "title": f"表格 {tbl['table_index'] + 1}「{col_name}」列 {len(nums)} 个小数实测值完全相同",
                    "detail": f"均为 {strs[0]}，建议核实是否存在复制粘贴遗漏更新或测试仪器量程截断。",
                    "para_index": tbl["after_paragraph"],
                    "anchor_phrase": col_name[:15],
                })

            table_stats.append({
                "table_index": tbl["table_index"] + 1,
                "column": col_name,
                "count": len(nums),
                "min": min(nums),
                "max": max(nums),
            })

    return {"tables_count": len(doc_data["tables"]), "table_stats": table_stats, "findings": findings}


# ------------------------------------------------------------------ 报告生成与主入口

def render_markdown_report(result: dict[str, Any]) -> str:
    lines: list[str] = [
        "# 三合一本地机械初筛报告",
        "",
        f"- **源文件**：`{result['source_path']}`",
        f"- **识别专利类型**：`{result['patent_type']}`（{'实用新型' if result['patent_type'] == 'utility' else '发明专利'}）",
        f"- **发明/实用新型名称**：{result['consistency']['title'] or '（未识别）'}",
        f"- **权利要求总数**：{result['claims']['stats']['total']} 项（独权 {result['claims']['stats'].get('independent', 0)} / 从权 {result['claims']['stats'].get('dependent', 0)} / 多项从属 {result['claims']['stats'].get('multiple_dependent', 0)}）",
        f"- **摘要字数（含标点）**：{result['consistency']['abstract_len']} 字",
        f"- **文档内表格 / 嵌入图片**：{result['data']['tables_count']} 个表格 / {result['consistency']['image_count']} 张图片",
        "",
        "## 一、初筛问题汇总（按严重程度排序）",
        "",
    ]

    all_findings = result["all_findings"]
    order = {"A": 0, "B": 1, "C": 2}
    all_findings_sorted = sorted(all_findings, key=lambda x: (order.get(x["severity"], 9), x["para_index"]))

    if not all_findings_sorted:
        lines.append("本次机械初筛未发现明显形式/结构/数值硬伤。")
    else:
        lines.append("| 等级 | 模块 | 段落索引 | 依据 | 问题摘要 | 详情 |")
        lines.append("|---|---|---|---|---|---|")
        for f in all_findings_sorted:
            lines.append(
                f"| {f['severity']}级 | {f['module']} | P{f['para_index']} | {f['rule']} | "
                f"{f['title'].replace('|', '\\|')} | {f['detail'].replace('|', '\\|')} |"
            )

    lines.extend(["", "## 二、附图标记映射表", ""])
    ref_map = result["consistency"]["ref_numerals"]
    if ref_map:
        lines.append("| 标记 | 对应部件名 |")
        lines.append("|---|---|")
        for num, names in ref_map.items():
            flag = " ⚠️多义" if len(names) > 1 else ""
            lines.append(f"| {num} | {' / '.join(names)}{flag} |")
    else:
        lines.append("（未检测到标准格式的附图标记）")

    lines.extend(["", "## 三、潜在术语不一致候选（需人工复核）", ""])
    tc = result["consistency"]["term_candidates"]
    if tc:
        lines.append("| 权项用词 | 权项频次 | 说明书候选异形词 | 说明书频次 |")
        lines.append("|---|---|---|---|")
        for item in tc:
            lines.append(f"| {item['claim_term']} | {item['claim_count']} | {item['desc_term']} | {item['desc_count']} |")
    else:
        lines.append("（未检测到明显编辑距离为 1 的权项/说明书异形词对）")

    return "\n".join(lines) + "\n"


def main() -> int:
    setup_stdio()
    parser = argparse.ArgumentParser(description="中国专利申请文件三合一本地机械初筛")
    parser.add_argument("input_file", help="待审专利申请文件 (.docx / .md / .txt)")
    parser.add_argument("--type", choices=("auto", "invention", "utility"), default="auto", help="专利类型")
    parser.add_argument("--out-dir", default="", help="输出目录（默认与源文件同级的 prescan_out）")
    args = parser.parse_args()

    src = Path(args.input_file).resolve()
    if not src.exists():
        print(f"ERROR: 文件不存在: {src}", file=sys.stderr)
        return 2

    out_dir = Path(args.out_dir).resolve() if args.out_dir else (src.parent / f"{src.stem}_prescan")
    out_dir.mkdir(parents=True, exist_ok=True)

    doc_data = load_document(src)
    seg = segment_sections(doc_data["paragraphs"])
    patent_type = detect_patent_type(doc_data["paragraphs"], seg) if args.type == "auto" else args.type

    claims_paras = seg["sections"]["claims"]["paragraphs"] if "claims" in seg["sections"] else []
    claims = parse_claims(claims_paras)
    claims_res = check_claims_module(claims, patent_type)
    cons_res = check_consistency_module(doc_data, seg, claims_res, patent_type)
    data_res = check_data_module(doc_data)

    all_findings = claims_res["findings"] + cons_res["findings"] + data_res["findings"]
    counts = Counter(f["severity"] for f in all_findings)

    result = {
        "source_path": str(src),
        "patent_type": patent_type,
        "summary_counts": {"A": counts.get("A", 0), "B": counts.get("B", 0), "C": counts.get("C", 0)},
        "claims": claims_res,
        "consistency": cons_res,
        "data": data_res,
        "all_findings": all_findings,
        "paragraphs": [
            {"index": p["index"], "style": p["style"], "text": p["stripped"]}
            for p in doc_data["paragraphs"]
            if p["stripped"]
        ],
    }

    extracted_md = out_dir / "extracted_text.md"
    report_md = out_dir / "prescan_report.md"
    result_json = out_dir / "prescan_result.json"

    extracted_md.write_text(doc_data["markdown"], encoding="utf-8")
    report_md.write_text(render_markdown_report(result), encoding="utf-8")
    result_json.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"PRESCAN_TYPE: {patent_type}")
    print(f"PRESCAN_COUNTS: A={counts.get('A', 0)} B={counts.get('B', 0)} C={counts.get('C', 0)}")
    print(f"PRESCAN_EXTRACTED_MD: {extracted_md}")
    print(f"PRESCAN_REPORT_MD: {report_md}")
    print(f"PRESCAN_RESULT_JSON: {result_json}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
