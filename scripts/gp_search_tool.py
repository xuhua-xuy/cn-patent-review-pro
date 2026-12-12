#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
cn-patent-review-pro · Google Patents 低频精准检索与详情抓取 CLI (gp_search_tool.py)

核心风控特性：
1. 强制单案请求预算管理（默认 max_requests=7，通过 --budget-file 持久化计数）。
2. 遇 HTTP 429 / 503 或拦截页立即熔断：退出码 4，写入 blocked=true 到预算文件，阻止后续盲目撞库。
3. 支持自动读取系统代理 / HTTP(S)_PROXY / --proxy 参数。
4. 检索与详情结果均落盘为结构化 JSON，包含可直接点击的 Google Patents 网页链接。

退出码：
  0 成功
  2 参数错误
  4 触发 Google Patents 限流拦截（立即熔断）
  5 单案请求预算耗尽（或先前已触发熔断）
  1 网络不可达 / 404 / 接口异常
"""
from __future__ import annotations

import argparse
import dataclasses
import json
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

from google_patents import (
    DATE_FIELDS,
    GooglePatentsBlocked,
    GooglePatentsError,
    SearchQuery,
    build_q,
    fetch_detail,
    patent_url,
    search,
    validate_query,
    web_url,
)

DEFAULT_MAX_BUDGET = 7


def setup_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def load_budget(path: Path | None, max_budget: int) -> dict[str, Any]:
    if path and path.exists():
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            data.setdefault("max_budget", max_budget)
            data.setdefault("used", 0)
            data.setdefault("blocked", False)
            data.setdefault("history", [])
            return data
        except Exception:
            pass
    return {"max_budget": max_budget, "used": 0, "blocked": False, "history": []}


def save_budget(path: Path | None, state: dict[str, Any]) -> None:
    if path:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def check_budget_before_call(state: dict[str, Any]) -> str | None:
    if state.get("blocked"):
        return "本案先前已触发 Google Patents 流量拦截（熔断生效），已跳过请求。"
    if int(state.get("used", 0)) >= int(state.get("max_budget", DEFAULT_MAX_BUDGET)):
        return f"本案已达到单案最大请求预算（{state['used']}/{state['max_budget']}），已停止继续发请求。"
    return None


def cmd_search(args: argparse.Namespace) -> int:
    budget_path = Path(args.budget_file).resolve() if args.budget_file else None
    state = load_budget(budget_path, args.max_budget)

    q_obj = SearchQuery(
        keywords=args.q or "",
        title=args.title or "",
        abstract=args.abstract or "",
        claims=args.claims or "",
        cpc=args.cpc or [],
        assignees=args.assignee or [],
        inventors=args.inventor or [],
        countries=args.country.split(",") if args.country else [],
        patent_type=args.type or "",
        status=args.status or "",
        language=args.language or "",
        date_field=args.date_field or "priority",
        after=args.after or "",
        before=args.before or "",
        sort=args.sort or "",
        num=args.num,
        page=max(0, args.page - 1),
    )

    try:
        validate_query(q_obj)
    except ValueError as exc:
        print(f"GP_SEARCH_ERROR: reason=invalid_args detail={exc}", file=sys.stderr)
        return 2

    url_for_human = web_url(q_obj)
    err_msg = check_budget_before_call(state)
    if err_msg:
        payload = {
            "status": "skipped",
            "reason": "budget_or_blocked",
            "message": err_msg,
            "query": build_q(q_obj),
            "web_url": url_for_human,
            "hits": [],
        }
        if args.out:
            out_p = Path(args.out).resolve()
            out_p.parent.mkdir(parents=True, exist_ok=True)
            out_p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"GP_SEARCH_SKIPPED: {err_msg}", file=sys.stderr)
        print(f"GP_WEB_URL: {url_for_human}")
        return 5

    state["used"] = int(state.get("used", 0)) + 1
    rec: dict[str, Any] = {
        "time": datetime.now().isoformat(timespec="seconds"),
        "action": "search",
        "query": build_q(q_obj),
        "countries": q_obj.countries,
        "web_url": url_for_human,
    }
    try:
        page = search(q_obj, timeout=args.timeout, proxy=args.proxy or "")
    except GooglePatentsBlocked as exc:
        state["blocked"] = True
        rec["result"] = "blocked"
        rec["error"] = str(exc)
        state["history"].append(rec)
        save_budget(budget_path, state)
        payload = {
            "status": "blocked",
            "reason": exc.reason,
            "message": str(exc),
            "query": build_q(q_obj),
            "web_url": url_for_human,
            "hits": [],
        }
        if args.out:
            Path(args.out).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"GP_SEARCH_ERROR: reason=blocked detail={exc}", file=sys.stderr)
        print(f"GP_WEB_URL: {url_for_human}")
        return 4
    except GooglePatentsError as exc:
        rec["result"] = exc.reason
        rec["error"] = str(exc)
        state["history"].append(rec)
        save_budget(budget_path, state)
        payload = {
            "status": "error",
            "reason": exc.reason,
            "message": str(exc),
            "query": build_q(q_obj),
            "web_url": url_for_human,
            "hits": [],
        }
        if args.out:
            Path(args.out).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"GP_SEARCH_ERROR: reason={exc.reason} detail={exc}", file=sys.stderr)
        print(f"GP_WEB_URL: {url_for_human}")
        return 1

    rec["result"] = "ok"
    rec["total_results"] = page.total_results
    rec["returned"] = len(page.hits)
    state["history"].append(rec)
    save_budget(budget_path, state)

    hits_dicts = []
    for h in page.hits:
        d = dataclasses.asdict(h)
        # 中文专利优先指向 /zh 便于国内撰稿人直接查阅
        if h.country == "CN":
            d["url"] = patent_url(h.publication_number, "zh")
        hits_dicts.append(d)

    payload = {
        "status": "ok",
        "queried_at": datetime.now().isoformat(timespec="seconds"),
        "query": build_q(q_obj),
        "countries": q_obj.countries,
        "cpc": q_obj.cpc,
        "web_url": url_for_human,
        "total_results": page.total_results,
        "total_pages": page.total_pages,
        "page": args.page,
        "num": args.num,
        "budget_used": state["used"],
        "budget_max": state["max_budget"],
        "hits": hits_dicts,
    }

    if args.out:
        out_p = Path(args.out).resolve()
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"GP_SEARCH_JSON: {out_p}")
    else:
        print(json.dumps(payload, ensure_ascii=False, indent=2))

    print(
        f"GP_SEARCH_SUMMARY: total={page.total_results} returned={len(hits_dicts)} "
        f"budget={state['used']}/{state['max_budget']} web_url={url_for_human}"
    )
    return 0


def cmd_detail(args: argparse.Namespace) -> int:
    budget_path = Path(args.budget_file).resolve() if args.budget_file else None
    state = load_budget(budget_path, args.max_budget)

    pub = args.pub_no.strip().upper()
    lang = args.lang or ("zh" if pub.startswith("CN") else "en")
    target_url = patent_url(pub, lang)

    err_msg = check_budget_before_call(state)
    if err_msg:
        print(f"GP_DETAIL_SKIPPED: {err_msg}", file=sys.stderr)
        print(f"GP_PATENT_URL: {target_url}")
        return 5

    state["used"] = int(state.get("used", 0)) + 1
    rec: dict[str, Any] = {
        "time": datetime.now().isoformat(timespec="seconds"),
        "action": "detail",
        "pub_no": pub,
        "url": target_url,
    }
    try:
        detail = fetch_detail(pub, lang=lang, timeout=args.timeout, proxy=args.proxy or "")
    except GooglePatentsBlocked as exc:
        state["blocked"] = True
        rec["result"] = "blocked"
        rec["error"] = str(exc)
        state["history"].append(rec)
        save_budget(budget_path, state)
        print(f"GP_DETAIL_ERROR: reason=blocked detail={exc}", file=sys.stderr)
        return 4
    except GooglePatentsError as exc:
        rec["result"] = exc.reason
        rec["error"] = str(exc)
        state["history"].append(rec)
        save_budget(budget_path, state)
        print(f"GP_DETAIL_ERROR: reason={exc.reason} detail={exc}", file=sys.stderr)
        return 1

    rec["result"] = "ok"
    rec["claims_count"] = len(detail.claims)
    state["history"].append(rec)
    save_budget(budget_path, state)

    payload = {
        "status": "ok",
        "publication_number": detail.publication_number,
        "country": detail.country,
        "kind": detail.kind,
        "title": detail.title,
        "abstract": detail.abstract,
        "assignees": detail.assignees,
        "inventors": detail.inventors,
        "priority_date": detail.priority_date,
        "filing_date": detail.filing_date,
        "publication_date": detail.publication_date,
        "grant_date": detail.grant_date,
        "cpc": detail.cpc,
        "url": detail.url,
        "pdf_url": detail.pdf_url,
        "claims": [
            {
                "number": c.number,
                "is_independent": c.is_independent,
                "depends_on": c.depends_on,
                "text": c.text,
            }
            for c in detail.claims
        ],
        "description_excerpt": dict(list(detail.description.items())[:15]),
        "budget_used": state["used"],
        "budget_max": state["max_budget"],
    }

    if args.out:
        out_p = Path(args.out).resolve()
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"GP_DETAIL_JSON: {out_p}")
    else:
        print(json.dumps(payload, ensure_ascii=False, indent=2))

    print(
        f"GP_DETAIL_SUMMARY: pub={detail.publication_number} claims={len(detail.claims)} "
        f"budget={state['used']}/{state['max_budget']}"
    )
    return 0


def main() -> int:
    setup_stdio()
    parser = argparse.ArgumentParser(description="Google Patents 低频精准检索与详情解析 CLI")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_s = sub.add_parser("search", help="执行一次 Google Patents 检索")
    p_s.add_argument("-q", default="", help="布尔关键词检索式")
    p_s.add_argument("--title", default="", help="名称字段 TI=()")
    p_s.add_argument("--abstract", default="", help="摘要字段 AB=()")
    p_s.add_argument("--claims", default="", help="权要字段 CL=()")
    p_s.add_argument("--cpc", action="append", default=[], help="CPC 分类号，可重复")
    p_s.add_argument("--assignee", action="append", default=[], help="申请人，可重复")
    p_s.add_argument("--inventor", action="append", default=[], help="发明人，可重复")
    p_s.add_argument("--country", default="", help="逗号分隔国家代码，如 CN 或 CN,US,EP,WO,JP,KR")
    p_s.add_argument("--type", default="", help="PATENT 或 DESIGN")
    p_s.add_argument("--status", default="", help="GRANT 或 APPLICATION")
    p_s.add_argument("--language", default="", help="语言过滤")
    p_s.add_argument("--date-field", choices=DATE_FIELDS, default="priority")
    p_s.add_argument("--after", default="", help="起始日期 YYYY / YYYY-MM / YYYY-MM-DD")
    p_s.add_argument("--before", default="", help="截止日期 YYYY / YYYY-MM / YYYY-MM-DD")
    p_s.add_argument("--sort", default="", help="new 或 old")
    p_s.add_argument("--num", type=int, default=15, help="每页条数 (1-100，默认 15)")
    p_s.add_argument("--page", type=int, default=1, help="页码（从 1 起）")
    p_s.add_argument("--timeout", type=float, default=25.0)
    p_s.add_argument("--proxy", default="", help="可选代理地址，如 http://127.0.0.1:7890")
    p_s.add_argument("--budget-file", default="", help="单案请求预算状态 JSON 路径")
    p_s.add_argument("--max-budget", type=int, default=DEFAULT_MAX_BUDGET)
    p_s.add_argument("--out", default="", help="输出 JSON 文件路径")
    p_s.set_defaults(func=cmd_search)

    p_d = sub.add_parser("detail", help="抓取单篇专利详情页（摘要与权利要求）")
    p_d.add_argument("pub_no", help="公开号/公告号，如 CN112345678A 或 US11450918B2")
    p_d.add_argument("--lang", default="", help="页面语言（默认 CN 用 zh，其他用 en）")
    p_d.add_argument("--timeout", type=float, default=25.0)
    p_d.add_argument("--proxy", default="", help="可选代理地址")
    p_d.add_argument("--budget-file", default="", help="单案请求预算状态 JSON 路径")
    p_d.add_argument("--max-budget", type=int, default=DEFAULT_MAX_BUDGET)
    p_d.add_argument("--out", default="", help="输出 JSON 文件路径")
    p_d.set_defaults(func=cmd_detail)

    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
