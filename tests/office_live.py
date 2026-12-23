"""Shared by the live tests: call a tool, and Word, Excel and PowerPoint in which a test makes its own files."""

from __future__ import annotations

import gc
import json
import shutil
import uuid

import pytest

from src import tool_registry
from src.com_worker import run_com
from src.config import WORKSPACE_DIR
from src.office.common import get_active_app, get_or_launch_app


def call(tool, **args):
    out = tool_registry.execute_tool(tool, args)
    assert not out["is_error"], (tool, out["text"])
    return json.loads(out["text"])


def fails(tool, **args):
    out = tool_registry.execute_tool(tool, args)
    assert out["is_error"], (tool, out["text"])
    return out["text"]


@pytest.fixture
def folder():
    path = WORKSPACE_DIR / f"_test_{uuid.uuid4().hex[:8]}"
    path.mkdir(parents=True)
    yield path
    shutil.rmtree(path, ignore_errors=True)


TAG = "TOOLMEN_TEST"


class Host:
    """An app in which a test makes its own files. They are closed after every test, and nothing else is."""

    def __init__(self, prog_id, collection):
        self.prog_id, self.collection, self.names = prog_id, collection, []
        self.launched = run_com(lambda: get_or_launch_app(prog_id)[1])

    def __call__(self, fn, name=None):
        def inner():
            app, _ = get_or_launch_app(self.prog_id)
            return fn(app if name is None else self.find(app, name))
        return run_com(inner)

    def find(self, app, name):
        items = getattr(app, self.collection)
        return next(items(i) for i in range(1, items.Count + 1) if name in (items(i).Name, items(i).FullName))

    def add(self, make):
        def inner(app):
            item = getattr(app, self.collection).Add()
            make(item)
            if self.collection == "Presentations":  # it may still be renamed after its first title
                item.Tags.Add(TAG, "1")
            return str(item.Name)
        self.names.append(self(inner))
        return self.names[-1]

    def close(self):
        app = get_active_app(self.prog_id)
        items = getattr(app, self.collection) if app else None
        for i in range(items.Count if app else 0, 0, -1):
            if i > items.Count:  # closing a comparison closes its panes too
                continue
            item = items(i)
            if self.collection == "Presentations":
                if item.Tags(TAG) or str(item.FullName) in self.names:
                    item.Saved = -1
                    item.Close()
            elif str(item.Name) in self.names:
                item.Close(False)
        self.names.clear()

    def stop(self):
        app = get_active_app(self.prog_id)
        if app and self.launched and not getattr(app, self.collection).Count:
            app.Quit()


def _app(prog_id, collection):
    host = Host(prog_id, collection)
    yield host
    run_com(host.stop)
    run_com(gc.collect)


@pytest.fixture(scope="module")
def _word():
    yield from _app("Word.Application", "Documents")


@pytest.fixture(scope="module")
def _excel():
    yield from _app("Excel.Application", "Workbooks")


@pytest.fixture(scope="module")
def _ppt():
    if run_com(lambda: get_active_app("PowerPoint.Application") is not None):
        pytest.skip("PowerPoint is in use")
    yield from _app("PowerPoint.Application", "Presentations")


@pytest.fixture
def word(_word):
    _word.new = lambda *paragraphs: _word.add(lambda doc: setattr(doc.Content, "Text", "\r".join(paragraphs)))
    yield _word
    run_com(_word.close)


@pytest.fixture
def excel(_excel):
    _excel.new = lambda: _excel.add(lambda book: None)
    yield _excel
    run_com(_excel.close)


@pytest.fixture
def ppt(_ppt):
    def fill(titles):
        def make(pres):
            for i, title in enumerate(titles):
                pres.Slides.AddSlide(i + 1, pres.SlideMaster.CustomLayouts(6)).Shapes.Title.TextFrame.TextRange.Text = title
        return make

    _ppt.new = lambda *titles: _ppt.add(fill(titles))
    yield _ppt
    run_com(_ppt.close)
