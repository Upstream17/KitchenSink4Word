"""Check live comment authoring against a document already open in Word.

This script never starts, closes, or saves Word. It attaches to the Word the
user already has open and works only on the document path given on the
command line:

    python scripts/live_comment_check.py "C:/path/to/test.docx"
    python scripts/live_comment_check.py "C:/path/to/test.docx" --anchor "text" --occurrence 2

It adds one root comment, replies to it, resolves/reopens it where Word
supports resolved comments, deletes the thread, and finally removes anything
it created (including on failure) by re-reading the live comments. The
document is left unsaved and its original comments are untouched.
"""
from __future__ import annotations

import argparse
import json
import secrets
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
for _p in (
    ROOT / "src",
    ROOT / "packages" / "kitchensink4-license-community" / "src",
    ROOT / "packages" / "kitchensink4word-community" / "src",
):
    sys.path.insert(0, str(_p))

from ks4_license_community.policy import CommunityPolicy, ProductConfig  # noqa: E402
from word_mcp import __version__ as core_version  # noqa: E402
from word_mcp import license_policy  # noqa: E402

license_policy.install(CommunityPolicy(
    ProductConfig(product_id="kitchensink4word", display_name="KitchenSink4Word"),
    core_version,
))

import word_mcp.server as srv  # noqa: E402
from word_mcp.core.errors import WordMcpError  # noqa: E402


def _markers(tag: str) -> dict[str, str]:
    return {
        "root": f"KS4W-LIVE-CHECK-ROOT-{tag}",
        "reply": f"KS4W-LIVE-CHECK-REPLY-{tag}",
        "paragraph": f"KS4W-LIVE-CHECK-PARA-{tag}",
    }


def _find_comments(path: str, texts: set[str]) -> list[dict]:
    return [c for c in srv.get_comments(path) if c.get("text") in texts]


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--anchor", default=None,
                    help="literal text to anchor on; omit to use paragraph 0")
    ap.add_argument("--occurrence", type=int, default=None)
    args = ap.parse_args()
    path = str(Path(args.docx).resolve())
    tag = secrets.token_hex(3)
    texts = _markers(tag)
    watch = set(texts.values())
    initial = srv.get_comments(path)
    report = {"path": path, "initial_comments": len(initial), "steps": []}
    try:
        location = (
            {"search": {"text": args.anchor, "occurrence": args.occurrence}}
            if args.anchor else {"paragraph": 0}
        )
        root = srv.manage_comment(
            path, "add", text=texts["root"], author="Live Tester",
            location=location,
        )
        report["steps"].append({"add": root})
        live = _find_comments(path, watch)
        assert any(c["text"] == texts["root"] and c["author"] == "Live Tester"
                   for c in live), live

        reply = srv.manage_comment(
            path, "reply", comment_id=root["comment_id"],
            text=texts["reply"], author="Live Replier",
        )
        report["steps"].append({"reply": reply})
        live = _find_comments(path, watch)
        assert any(c["text"] == texts["reply"] and
                   c["reply_to"] == root["comment_id"] for c in live), live

        try:
            resolved = srv.manage_comment(
                path, "resolve", comment_id=root["comment_id"], done=True,
            )
            assert resolved.get("resolved") is True, resolved
            reopened = srv.manage_comment(
                path, "resolve", comment_id=root["comment_id"], done=False,
            )
            assert reopened.get("resolved") is False, reopened
            report["steps"].append({"resolve": "supported"})
        except WordMcpError as exc:
            if "compatibility mode" not in str(exc):
                raise
            report["steps"].append({"resolve": f"Word refused: {exc}"})

        # A paragraph-index anchor, for parity with the search-anchor path.
        if args.anchor is not None:
            para = srv.manage_comment(
                path, "add", text=texts["paragraph"], author="assistant",
                location={"paragraph": 0},
            )
            report["steps"].append({"add_paragraph": para})
            assert _find_comments(path, {texts["paragraph"]}), "paragraph comment missing"

        deleted = srv.manage_comment(
            path, "delete", comment_id=root["comment_id"],
        )
        report["steps"].append({"delete": deleted})
        assert not _find_comments(path, {texts["root"], texts["reply"]}), (
            "thread survived delete"
        )
        if args.anchor is not None:
            leftover = _find_comments(path, {texts["paragraph"]})
            if leftover:
                srv.manage_comment(path, "delete",
                                   comment_id=leftover[0]["id"])
        report["ok"] = True
    finally:
        # Re-read ids every time: Word renumbers Comment.Index after deletes.
        for _ in range(20):
            leftover = _find_comments(path, watch)
            if not leftover:
                break
            try:
                srv.manage_comment(path, "delete", comment_id=leftover[0]["id"])
            except Exception as exc:  # noqa: BLE001
                report.setdefault("cleanup_errors", []).append(str(exc))
                break
        final = srv.get_comments(path)
        report["final_comments"] = len(final)
        report["clean"] = not _find_comments(path, watch)

    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report.get("ok") and report.get("clean") else 1


if __name__ == "__main__":
    raise SystemExit(main())
