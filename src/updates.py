"""Looks for a newer release on GitHub. Nothing about the user or this computer is sent."""

from __future__ import annotations

import re

import httpx

from . import __version__

REPO = "ching677/toolmen-offic-agent"
API_URL = f"https://api.github.com/repos/{REPO}/releases/latest"
DOWNLOAD_PAGE = f"https://github.com/{REPO}/releases/latest"


class NoReleasePage(Exception):
    """GitHub answers 404: the repository is private or has no release."""


def _numbers(version: str) -> tuple[int, ...]:
    match = re.fullmatch(r"v?(\d+(?:\.\d+)*)", version.strip())
    if not match:
        raise ValueError(f"看不懂的版本號：{version[:40]}")
    return tuple(int(n) for n in match[1].split("."))


def newer_version() -> str | None:
    """The latest release's number when it is newer than this program, else None."""
    reply = httpx.get(API_URL, timeout=15.0, follow_redirects=True, headers={"User-Agent": "update-check"})
    if reply.status_code == 404:
        raise NoReleasePage("查不到發佈頁面，專案可能還沒公開")
    reply.raise_for_status()
    latest = str(reply.json()["tag_name"])
    return latest.strip().removeprefix("v") if _numbers(latest) > _numbers(__version__) else None
