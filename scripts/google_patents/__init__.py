# -*- coding: utf-8 -*-
"""Google Patents 无密钥轻量客户端（Adapted from handsomestWei/patent-disclosure-skill, MIT License）。"""
from .api import fetch_detail, search
from .client import BASE_URL, DEFAULT_TIMEOUT
from .detail import Claim, PatentDetail, parse_detail_html
from .errors import (
    GooglePatentsBadResponse,
    GooglePatentsBlocked,
    GooglePatentsError,
    GooglePatentsNotFound,
    GooglePatentsUnavailable,
)
from .query import (
    DATE_FIELDS,
    MAX_NUM,
    PATENT_TYPES,
    SORTS,
    STATUSES,
    SearchQuery,
    build_q,
    inner_query_string,
    normalize_date,
    validate_query,
    web_url,
    xhr_url,
)
from .results import SearchHit, SearchPage, parse_search_json, patent_url, split_publication_number

__all__ = [
    "BASE_URL",
    "DEFAULT_TIMEOUT",
    "DATE_FIELDS",
    "MAX_NUM",
    "PATENT_TYPES",
    "SORTS",
    "STATUSES",
    "Claim",
    "PatentDetail",
    "SearchHit",
    "SearchPage",
    "SearchQuery",
    "GooglePatentsBadResponse",
    "GooglePatentsBlocked",
    "GooglePatentsError",
    "GooglePatentsNotFound",
    "GooglePatentsUnavailable",
    "build_q",
    "fetch_detail",
    "inner_query_string",
    "normalize_date",
    "parse_detail_html",
    "parse_search_json",
    "patent_url",
    "search",
    "split_publication_number",
    "validate_query",
    "web_url",
    "xhr_url",
]
