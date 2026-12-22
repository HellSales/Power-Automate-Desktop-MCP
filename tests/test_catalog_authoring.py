from unittest.mock import Mock
import pytest
from pad_mcp.catalog_authoring import inventory, author_action
from pad_mcp.discovered import DiscoveredAuthoring
from pad_mcp.knowledge import KnowledgeBase
from pad_mcp.models import PadError


def test_catalog_coverage():
    kb = KnowledgeBase()
    pages = [inventory(kb, i, 100) for i in range(0, 619, 100)]
    rows = [a for page in pages for a in page["actions"]]
    assert len(rows) == len({a["action_id"] for a in rows}) == 619
    assert pages[0]["routes"] == dict(semantic=200, native_draft=228,
                                     manual=158, inspection_required=33)


def test_catalog_draft():
    author = Mock()
    author.guard.kb = KnowledgeBase()
    editor = DiscoveredAuthoring(author, None)
    editor.begin, editor.commit = Mock(), Mock()
    def call(phase, params, action="Folder.GetFiles"):
        return author_action(editor, action, params, phase, 42, None, True)
    params = {"Folder": "C:/Lab", "Include subfolders:": "on"}
    preview = call("preview", params)
    assert preview["evidence"]["execution_eligible"] is False
    editor.begin.assert_not_called()
    with pytest.raises(PadError):
        call("commit", params)
    with pytest.raises(PadError):
        call("begin", {}, "Wait")
    with pytest.raises(PadError):
        call("commit", {"unknown": "x"})
    editor.commit.assert_not_called()
    call("begin", {})
    editor.begin.assert_called_once_with(42, "Folder", preview["action_id"], False, True)
    editor.pending[42] = {"entry": dict(name=preview["name"], action_id="Folder.GetFiles",
                                        kb_action_id=preview["action_id"])}
    call("commit", params)
    assert [b.operation for b in editor.commit.call_args.args[1]] == ["text", "toggle"]
