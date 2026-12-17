"""Unit tests for live comment authoring without a running Word.

The live Comment objects are replaced by small fakes so the routing,
authoring, threading and error paths of ``live_ops.add_comment``,
``reply_to_comment``, ``resolve_comment`` and ``delete_comment`` (and the
``manage_comment`` live branch in the server) run on every platform.

The real COM behaviour is exercised separately against a document open in
Word (see ``scripts/live_comment_check.py``).
"""

from __future__ import annotations

import types

import pytest

import word_mcp.server as srv
from word_mcp.com import live_ops
from word_mcp.core.errors import AmbiguousTarget, WordMcpError


class FakeRange:
    def __init__(self, text: str = "", start: int = 0):
        self.Text = text
        self.Start = start
        self.End = start + len(text)

    def Duplicate(self):
        return FakeRange(self.Text, self.Start)


class FakeComments:
    def __init__(self, doc):
        self.doc = doc

    @property
    def Count(self):
        return len(self.doc._comments)

    def __call__(self, index):
        return self.doc._comments[index - 1]

    def Add(self, rng, text):
        c = FakeComment(self.doc, text, rng)
        self.doc._comments.append(c)
        return c


class FakeReplies:
    """Word's Comment.Replies is a Comments collection of reply comments."""

    def __init__(self, parent):
        self.parent = parent
        self.doc = parent.doc

    @property
    def Count(self):
        return sum(1 for c in self.doc._comments if c.ancestor is self.parent)

    def Add(self, scope, text):
        c = FakeComment(self.doc, text, scope, ancestor=self.parent)
        self.doc._comments.append(c)
        return c


class FakeComment:
    def __init__(self, doc, text, scope, ancestor=None,
                 author="Word User", initial="WU"):
        self.doc = doc
        self.Scope = scope
        self.Range = FakeRange(text)
        self.ancestor = ancestor
        self.Author = author
        self.Initial = initial
        self._done = False

    @property
    def Index(self):
        return self.doc._comments.index(self) + 1

    @property
    def Ancestor(self):
        return self.ancestor

    @property
    def Replies(self):
        return FakeReplies(self)

    @property
    def Done(self):
        return self._done

    @Done.setter
    def Done(self, value):
        if value and self.doc.CompatibilityMode < 15:
            raise RuntimeError("This command is not available")
        self._done = bool(value)

    def Delete(self):
        self.doc._comments.remove(self)


class FakeDoc:
    def __init__(self, mode: int = 15):
        self._comments: list[FakeComment] = []
        self.Comments = FakeComments(self)
        self.CompatibilityMode = mode
        self._text = "xxxxxAnchor paragraph.\r"
        self.Content = FakeRange(self._text)

    def Range(self, start, end):
        text = self._text[start:end]
        return FakeRange(text, start)


def _run_live(monkeypatch, doc):
    def fake_run_live(path, tool_name, body, *, mutating=True):
        session = types.SimpleNamespace(doc=doc)
        out = body(session)
        return {**out, "live": True}

    monkeypatch.setattr(live_ops, "run_live", fake_run_live)


def test_live_add_by_search_ambiguity_and_occurrence(monkeypatch):
    doc = FakeDoc()
    _run_live(monkeypatch, doc)
    matches = [FakeRange("Alpha", 0), FakeRange("Alpha", 20)]
    monkeypatch.setattr(live_ops, "_live_comment_matches",
                        lambda story, text: matches)

    with pytest.raises(AmbiguousTarget) as err:
        live_ops.add_comment("doc.docx", "note", anchor_text="Alpha")
    assert "matches 2 places" in str(err.value)
    assert live_ops and doc.Comments.Count == 0

    out = live_ops.add_comment(
        "doc.docx", "note", anchor_text="Alpha", occurrence=2,
        author="Live Tester",
    )
    assert out["live"] is True and out["author"] == "Live Tester"
    assert out["author_source"] == "explicit"
    assert out["comment_id"] == "1"
    assert doc.Comments.Count == 1
    assert doc.Comments(1).Scope is matches[1]
    assert doc.Comments(1).Author == "Live Tester"
    assert doc.Comments(1).Initial == "LT"


def test_live_add_by_paragraph_index_uses_word_user_when_no_author(monkeypatch):
    doc = FakeDoc()
    _run_live(monkeypatch, doc)
    para = types.SimpleNamespace(
        Range=FakeRange("Anchor paragraph.\r", start=5)
    )
    seen = {}

    def fake_body_paragraphs(document):
        return [para]

    def fake_stale_guard(session, paras, index, expected, what):
        seen["stale"] = (paras, index, expected, what)

    monkeypatch.setattr(live_ops, "_body_paragraphs", fake_body_paragraphs)
    monkeypatch.setattr(live_ops, "_stale_guard", fake_stale_guard)

    out = live_ops.add_comment(
        "doc.docx", "note", paragraph_index=0, verify_text="Anchor paragraph.",
    )
    assert out["live"] is True
    assert out["author"] == "Word User"
    assert out["author_source"] == "office_username"
    assert seen["stale"] == ([para], 0, "Anchor paragraph.", "add comment")
    assert doc.Comments(1).Scope.Text == "Anchor paragraph."


def test_live_add_rejects_empty_paragraph_anchor(monkeypatch):
    doc = FakeDoc()
    _run_live(monkeypatch, doc)
    para = types.SimpleNamespace(Range=FakeRange("\r", start=0))
    monkeypatch.setattr(live_ops, "_body_paragraphs", lambda document: [para])
    monkeypatch.setattr(live_ops, "_stale_guard", lambda *a, **k: None)
    with pytest.raises(WordMcpError, match="empty"):
        live_ops.add_comment(
            "doc.docx", "note", paragraph_index=0,
        )


def test_live_reply_resolve_delete_thread(monkeypatch):
    doc = FakeDoc()
    _run_live(monkeypatch, doc)
    root = doc.Comments.Add(FakeRange("Anchor"), "root")
    root.Author, root.Initial = "Reviewer", "R"

    reply = live_ops.reply_to_comment(
        "doc.docx", str(root.Index), "reply", author="Replier",
    )
    assert reply["live"] is True
    assert reply["parent_id"] == "1" and reply["reply_id"] == "2"
    assert reply["author"] == "Replier" and reply["author_source"] == "explicit"
    assert doc.Comments(2).Ancestor is doc.Comments(1)
    assert doc.Comments(2).Scope.Text == "Anchor"

    resolved = live_ops.resolve_comment("doc.docx", "1", done=True)
    assert resolved["resolved"] is True and doc.Comments(1).Done is True
    reopened = live_ops.resolve_comment("doc.docx", "1", done=False)
    assert reopened["resolved"] is False

    deleted = live_ops.delete_comment("doc.docx", "1")
    assert deleted["live"] is True
    assert deleted["deleted_comments"] == ["1", "2"]
    assert deleted["body_markers_removed"] == 6
    assert doc.Comments.Count == 0


def test_live_resolve_reports_compatibility_mode_refusal(monkeypatch):
    doc = FakeDoc(mode=14)
    _run_live(monkeypatch, doc)
    root = doc.Comments.Add(FakeRange("Anchor"), "root")
    with pytest.raises(WordMcpError) as err:
        live_ops.resolve_comment("doc.docx", str(root.Index), done=True)
    assert "compatibility mode 14" in str(err.value)
    assert "Convert the document" in str(err.value)
    assert doc.Comments(1).Done is False


def test_server_manage_comment_live_search_route(monkeypatch):
    called = {}

    def fake_add(path, text, *, author=None, anchor_text=None,
                 occurrence=None, paragraph_index=None, verify_text=None):
        called.update(
            path=path, text=text, author=author, anchor_text=anchor_text,
            occurrence=occurrence, paragraph_index=paragraph_index,
            verify_text=verify_text,
        )
        return {"comment_id": "7", "author": author or "", "live": True}

    monkeypatch.setattr(live_ops, "add_comment", fake_add)
    out = srv.manage_comment(
        "doc.docx", "add", text="note", author="Tester",
        location={"search": {"text": "Alpha", "occurrence": 2}},
        live="force",
    )
    assert out["live"] is True and out["comment_id"] == "7"
    assert called["anchor_text"] == "Alpha" and called["occurrence"] == 2
    assert called["paragraph_index"] is None and called["text"] == "note"


def test_server_manage_comment_live_other_actions(monkeypatch):
    calls = []
    monkeypatch.setattr(
        live_ops, "reply_to_comment",
        lambda path, cid, text, *, author=None: (
            calls.append(("reply", path, cid, text, author))
            and {"reply_id": "2", "parent_id": cid, "live": True}
        ),
    )
    monkeypatch.setattr(
        live_ops, "resolve_comment",
        lambda path, cid, *, done=True: (
            calls.append(("resolve", path, cid, done))
            and {"comment_id": cid, "resolved": done, "live": True}
        ),
    )
    monkeypatch.setattr(
        live_ops, "delete_comment",
        lambda path, cid: (
            calls.append(("delete", path, cid))
            and {"deleted_comments": [cid], "live": True}
        ),
    )

    srv.manage_comment("doc.docx", "reply", comment_id="1", text="r",
                       author="A", live="force")
    srv.manage_comment("doc.docx", "resolve", comment_id="1", done=True,
                       live="force")
    srv.manage_comment("doc.docx", "delete", comment_id="1", live="force")
    assert calls == [
        ("reply", "doc.docx", "1", "r", "A"),
        ("resolve", "doc.docx", "1", True),
        ("delete", "doc.docx", "1"),
    ]


def test_undo_group_propagates_body_error_for_an_inactive_document():
    """The ActiveDocument probe must not catch the caller's own exception."""
    from word_mcp.com.live import undo_group

    class App:
        class UndoRecord:
            IsRecordingCustomRecord = False

        class ActiveDocument:
            FullName = "other.docx"

    class Doc:
        FullName = "target.docx"

    with pytest.raises(ValueError, match="body boom"):
        with undo_group(App(), "test", Doc()) as grouped:
            assert grouped is False
            raise ValueError("body boom")
