"""Quick buttons, passage replacement, templates and the update check, without Office."""

from __future__ import annotations

from types import SimpleNamespace as NS

import httpx
import pytest
from fastapi.testclient import TestClient

import tray
from src import __version__, agent, config, permissions, server, updates
from src.config import AppConfig
from src.office import selection, templates
from tests.test_long_chats import chat, run, sent, text  # noqa: F401  (run is a fixture)


def replaced(whole: str, old: str, new: str) -> str:
    plan = selection._plan(whole, old, new)
    if plan is None:
        return whole
    raw = whole.encode("utf-16-le")
    return (raw[: plan[0] * 2] + plan[2].encode("utf-16-le") + raw[plan[1] * 2 :]).decode("utf-16-le")


@pytest.mark.parametrize(
    "whole, old, new, want",
    [
        ("我是一段文字。後面", "我是一段文字。", "這是文字。", "這是文字。後面"),
        ("甲乙丙", "乙", "", "甲丙"),
        ("甲乙丙", "甲乙", "甲乙丁", "甲乙丁丙"),
        ("甲乙丙", "乙丙", "丁乙丙", "甲丁乙丙"),
        ("甲乙丙", "乙", "乙", "甲乙丙"),
        ("😀甲𠮷乙", "𠮷乙", "丙乙", "😀甲丙乙"),
        ("一\v二三", "一\n二", "一\n四", "一\v四三"),
        ("註\x02腳文字", "腳文字", "腳內容", "註\x02腳內容"),
        ("前\x02後面", "前後面", "前後方", "前\x02後方"),
    ],
)
def test_replacing_a_passage(whole, old, new, want):
    assert replaced(whole, old, new) == want


def test_only_the_different_middle_is_rewritten():
    assert selection._plan("公司今年賺很多錢。", "公司今年賺很多錢。", "公司今年獲利可觀。") == (4, 8, "獲利可觀")


@pytest.mark.parametrize(
    "whole, old, new, why",
    [("甲乙", "丙", "丁", "not in this paragraph"), ("甲甲", "甲", "丁", "more than once"), ("甲乙", " ", "丁", "empty"),
     ("前\x02後", "前後", "改寫", "footnote")],
)
def test_unsafe_replacements_are_refused(whole, old, new, why):
    with pytest.raises(ValueError, match=why):
        selection._plan(whole, old, new)


def shape(path, text="", **k):
    return NS(Id=path + 10, Name=f"框 {path}", Type=1, HasTable=False, HasTextFrame=True, TextFrame=NS(TextRange=NS(Text=text)), **k)


class Items(list):
    Count = property(len)

    def __call__(self, i):
        return self[i - 1]


def ppt_selection(monkeypatch, kind, chosen, picked=""):
    shapes = Items([shape(0, "標題"), shape(1, "一\r二")])
    slide = NS(SlideIndex=3, Shapes=shapes)
    sel = NS(Type=kind, SlideRange=lambda i: slide, HasChildShapeRange=False, ShapeRange=Items(shapes[i] for i in chosen), TextRange=NS(Text=picked))
    monkeypatch.setattr(selection, "_get_ppt_and_pres", lambda name: (None, NS(Windows=Items([NS(Selection=sel)]))))
    return selection._ppt_selection_sync(None)


def test_powerpoint_selection(monkeypatch):
    assert ppt_selection(monkeypatch, 1, []) == []
    assert ppt_selection(monkeypatch, 3, [1], "") == []
    assert ppt_selection(monkeypatch, 3, [1], "一") == [{"place": "第 3 張（s2）的「框 1」（shape_path 1）", "text": "一"}]
    assert [i["text"] for i in ppt_selection(monkeypatch, 2, [0, 1])] == ["標題", "一", "二"]


def test_quick_button_message(monkeypatch):
    async def resolve(_cfg, _host, url):
        return {"name": "a.docx", "path": url}

    found, seen = [{"place": "第 3 段（p2）", "text": "原文"}], []
    monkeypatch.setattr(server, "resolve_document", resolve)
    monkeypatch.setattr(server.selection, "read", lambda *a: seen.append(a) or found)
    client = TestClient(server.app, base_url="http://127.0.0.1")
    post = lambda **k: client.post("/api/office/selection", json={"host": "word", "document_url": r"C:\a.docx", "action": "polish", **k})  # noqa: E731
    message = post().json()["message"]
    assert message.startswith("潤稿我選取的文字") and message.endswith("第 3 段（p2）：「原文」") and seen == [("word", r"C:\a.docx")]
    found[:] = [{"first": 2, "last": 40}]
    assert "第 3 到 41 段（p2–p40）" in post(action="shorten").json()["message"]
    found.clear()
    assert post().status_code == 409
    assert post(action="x").status_code == 422 and post(host="excel").status_code == 422


@pytest.fixture
def folder(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "TEMPLATES_DIR", tmp_path)
    monkeypatch.setattr(server, "TEMPLATES_DIR", tmp_path)
    return tmp_path


def test_template_files(folder):
    client = TestClient(server.app, base_url="http://127.0.0.1")
    add = lambda name, data=b"PK..": client.post("/api/templates", files={"file": (name, data)}).status_code  # noqa: E731
    assert add("學校.dotx") == add("公司.potx") == 200
    assert add("a.docm") == add("a.xlsx") == add("壞.docx", b"\xd0\xcf") == 400
    assert add("..\\..\\外面.dotx") == 200 and (folder / "外面.dotx").is_file()
    assert [t["name"] for t in client.get("/api/templates?host=word").json()] == ["外面.dotx", "學校.dotx"]
    assert templates.find("templates/學校", "word") == templates.find("學校.DOTX", "word") == str(folder / "學校.dotx")
    with pytest.raises(FileNotFoundError, match="公司.potx"):
        templates.find("學校.dotx", "powerpoint")
    assert client.delete("/api/templates", params={"name": "../x.dotx"}).status_code == 404
    assert client.delete("/api/templates", params={"name": "學校.dotx"}).status_code == 200 and not (folder / "學校.dotx").exists()


def test_the_model_hears_about_templates_of_its_app(run, folder, monkeypatch):  # noqa: F811
    monkeypatch.setattr(agent, "effective_driver", lambda *a, **k: "com")
    for name in ("學校.dotx", "公司.potx"):
        (folder / name).write_bytes(b"PK")
    run(chat(), "hi", text("ok"), cfg=AppConfig(chat_model="m"))
    assert "學校.dotx" in sent(run.requests[0]) and "公司.potx" not in sent(run.requests[0])


def test_replacing_shows_old_and_new_text_before_asking():
    card = permissions.describe("word_replace_text", {"paragraph_index": 2, "old_text": "舊", "new_text": "新"})
    assert card == {"title": "改寫文字", "lines": ["第 3 段原文：舊", "改成：新"]}


def reply(monkeypatch, status=200, tag=""):
    request = httpx.Request("GET", updates.API_URL)
    monkeypatch.setattr(updates.httpx, "get", lambda *a, **k: httpx.Response(status, json={"tag_name": tag}, request=request))


def test_update_check(monkeypatch):
    for tag, want in (("v99.0.0", "99.0.0"), (f"v{__version__}", None), ("v0.4.1", None), ("v99.10.0", "99.10.0")):
        reply(monkeypatch, tag=tag)
        assert updates.newer_version() == want
    reply(monkeypatch, status=404)
    with pytest.raises(updates.NoReleasePage):
        updates.newer_version()


def watch(monkeypatch, rounds, enabled=True):
    """Run the daily loop `rounds` times without waiting; return the notifications."""
    shown, watcher = [], tray.UpdateWatcher()
    waits = iter([False] * rounds + [True])
    watcher._stop = NS(wait=lambda _s: next(waits))
    monkeypatch.setattr(tray, "load_config", lambda: AppConfig(check_updates=enabled))
    watcher._run(NS(update_menu=lambda: None, notify=lambda m, t: shown.append(m)))
    return watcher, shown


def test_the_tray_tells_once_per_version(monkeypatch):
    reply(monkeypatch, tag="v99.0.0")
    watcher, shown = watch(monkeypatch, 3)
    assert len(shown) == 1 and "v99.0.0" in shown[0] and watcher.found == "99.0.0"
    assert watch(monkeypatch, 2, enabled=False)[1] == []
    reply(monkeypatch, status=500)
    assert watch(monkeypatch, 2)[1] == []
