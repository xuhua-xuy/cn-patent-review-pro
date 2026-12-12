# -*- coding: utf-8 -*-
"""Google Patents 单次 HTTP GET 客户端（支持系统/环境变量代理，严格不重试，遇限流立即熔断）。

Adapted from handsomestWei/patent-disclosure-skill (MIT License).
"""
from __future__ import annotations

import os
import socket
import ssl
import urllib.error
import urllib.request

from .errors import (
    GooglePatentsBlocked,
    GooglePatentsNotFound,
    GooglePatentsUnavailable,
)

BASE_URL = "https://patents.google.com"
DEFAULT_TIMEOUT = 25.0
BLOCK_STATUS = frozenset({429, 503})
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)

_SSL_CTX = ssl.create_default_context()


def _build_opener(proxy: str = "") -> urllib.request.OpenerDirector:
    handlers: list[urllib.request.BaseHandler] = [
        urllib.request.HTTPSHandler(context=_SSL_CTX),
    ]
    if proxy:
        handlers.append(urllib.request.ProxyHandler({"http": proxy, "https": proxy}))
    else:
        # 自动沿用环境变量（HTTP_PROXY/HTTPS_PROXY）或 Windows 系统代理
        handlers.append(urllib.request.ProxyHandler())
    return urllib.request.build_opener(*handlers)


def looks_blocked(body: str) -> bool:
    head = (body or "")[:4000].lower()
    return (
        "<title>sorry..." in head
        or "unusual traffic" in head
        or "/sorry/index" in head
    )


def fetch_text(
    url: str,
    *,
    timeout: float = DEFAULT_TIMEOUT,
    accept: str = "",
    accept_language: str = "zh-CN,zh;q=0.9,en-US;q=0.8,en;q=0.7",
    proxy: str = "",
) -> str:
    headers = {
        "User-Agent": USER_AGENT,
        "Accept-Language": accept_language,
        "Referer": BASE_URL + "/",
    }
    if accept:
        headers["Accept"] = accept
    proxy_url = proxy or os.environ.get("GP_PROXY", "").strip()
    opener = _build_opener(proxy_url)
    req = urllib.request.Request(url, headers=headers)
    try:
        with opener.open(req, timeout=timeout) as resp:
            final_url = resp.geturl() if hasattr(resp, "geturl") else url
            body = resp.read().decode("utf-8", errors="replace")
    except urllib.error.HTTPError as exc:
        if exc.code in BLOCK_STATUS:
            raise GooglePatentsBlocked(
                f"Google Patents 触发限流（HTTP {exc.code}），已立即停止请求",
                status=exc.code,
                url=url,
            ) from exc
        if exc.code == 404:
            raise GooglePatentsNotFound(
                "Google Patents 未收录该公开号（HTTP 404）",
                status=404,
                url=url,
            ) from exc
        raise GooglePatentsUnavailable(
            f"Google Patents 返回 HTTP {exc.code}",
            status=exc.code,
            url=url,
        ) from exc
    except (urllib.error.URLError, socket.timeout, TimeoutError, OSError) as exc:
        raise GooglePatentsUnavailable(
            f"无法连接 Google Patents（请检查网络或代理设置）：{type(exc).__name__}: {exc}",
            url=url,
        ) from exc

    if "/sorry/" in (final_url or "") or looks_blocked(body):
        raise GooglePatentsBlocked(
            "Google Patents 返回自动流量拦截页，已立即停止请求",
            status=200,
            url=url,
        )
    return body
