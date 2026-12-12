"""Focused v1.6.7 table-rebuild safety and semantics tests.
Run with: python -m pytest -q
These tests extract pure helpers from the engine so they do not require pikepdf.
"""
from __future__ import annotations
import ast
import os
import re
import time
from types import SimpleNamespace
from pathlib import Path

ENGINE = Path(__file__).resolve().parents[1] / "pdf_a11y_engine.py"


def load_helpers():
    tree = ast.parse(ENGINE.read_text(encoding="utf-8"))
    names = {
        "_t1_ruled_candidate_ownership",
        "_tbl_infer_definition_row_header_cells",
        "_tbl_detect_first_row_header_cells",
        "_tbl_expected_simple_header_scope",
        "_tbl_normalize_match_text",
        "_replace_file_with_retry",
    }
    functions = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in names]
    ns = {
        "re": re,
        "Path": Path,
        "os": os,
        "time": time,
        "_T1_TABLE_BLOCKED": {"Table", "TR", "TH", "TD", "TOC", "TOCI", "Note", "Figure", "Caption", "Lbl", "Link", "Reference", "Form", "Formula", "H1", "H2", "H3", "H4"},
        "_T1_HEADING_ROLES": {"H1", "H2", "H3", "H4"},
        "_note_is_struct_elem": lambda obj: isinstance(obj, Elem),
        "_note_obj_key": lambda obj: ("fake", obj.key),
    }
    exec(compile(ast.Module(body=functions, type_ignores=[]), str(ENGINE), "exec"), ns)
    return ns


class Elem(dict):
    def __init__(self, key, role, parent=None):
        super().__init__({"/Type": "/StructElem", "/S": "/" + role})
        self.key = key
        if parent is not None:
            self["/P"] = parent

    def unparse(self):
        return self.key.encode()


class Doc:
    def __init__(self, owners, page_chars, n=1):
        self.owners = owners
        self.page_chars = page_chars
        self.n = n

    def owner(self, page, mcid):
        return self.owners.get((page, mcid), self.owners.get(mcid))

    def role(self, elem):
        return elem["/S"].lstrip("/")

    def ancestor_roles(self, elem):
        roles, node = set(), elem.get("/P")
        while isinstance(node, Elem):
            roles.add(self.role(node))
            node = node.get("/P")
        return roles


def build_tree():
    root = Elem("root", "Document")
    table = Elem("table", "Table", root)
    tr = Elem("tr", "TR", table)
    th = Elem("th", "TH", tr)
    return root, table, tr, th


def test_definition_table_headers_and_row_label_candidates():
    ns = load_helpers()
    rows = [
        ("Item", "Summary"),
        ("Core problem", "Rural health delivery was weakened by unreliable transport, poor maintenance, weak parts, fuel systems and lack of training."),
        ("Mission", "To ensure reliable transport was available for healthcare services."),
        ("Vision", "A world in which healthcare reached everyone, everywhere."),
        ("Operating logic", "Better transport management improves mobility, outreach frequency and long-run fleet costs."),
    ]
    records = []
    for row, (left, right) in enumerate(rows):
        for col, text in enumerate((left, right)):
            records.append({"row": row, "col": col, "colspan": 1,
                            "role": "/TH" if row == 0 else "/TD", "text": text})
    assert len(ns["_tbl_detect_first_row_header_cells"](records)) == 2
    candidates = ns["_tbl_infer_definition_row_header_cells"](records)
    assert [r["text"] for r in candidates] == ["Core problem", "Mission", "Vision", "Operating logic"]


def test_scope_pattern_includes_both_column_and_row_headers():
    fn = load_helpers()["_tbl_expected_simple_header_scope"]
    records = [
        {"row": 0, "col": 0}, {"row": 0, "col": 1},
        {"row": 1, "col": 0}, {"row": 1, "col": 1},
        {"row": 2, "col": 0}, {"row": 2, "col": 1},
    ]
    expected = [fn(records[i], records) for i in (0, 1, 2)]
    assert expected == ["/Both", "/Column", "/Row"]


def test_complete_malformed_table_shell_can_be_rebuilt():
    ns = load_helpers()
    _, _, _, th = build_tree()
    owners = {i: th for i in range(6)}
    doc = Doc(owners, {0: [{"mcid": i} for i in range(6)]})
    allow, rebuilding, reason = ns["_t1_ruled_candidate_ownership"](doc, 0, set(range(6)), lambda *_: False)
    assert (allow, rebuilding, reason) == (True, True, None)


def test_partial_table_shell_is_rejected():
    ns = load_helpers()
    _, _, _, th = build_tree()
    doc = Doc({i: th for i in range(6)}, {0: [{"mcid": i} for i in range(6)]})
    allow, rebuilding, reason = ns["_t1_ruled_candidate_ownership"](doc, 0, set(range(5)), lambda *_: False)
    assert not allow and rebuilding and "outside the detected cell grid" in reason


def test_link_ancestor_is_protected():
    ns = load_helpers()
    _, _, _, th = build_tree()
    link = Elem("link", "Link", th)
    doc = Doc({0: link}, {0: [{"mcid": 0}]})
    allow, _, reason = ns["_t1_ruled_candidate_ownership"](doc, 0, {0}, lambda *_: False)
    assert not allow and "protected role Link" in reason


def test_page_local_rebuild_does_not_split_a_multi_page_table():
    ns = load_helpers()
    _, _, tr, th = build_tree()
    other_td = Elem("other_td", "TD", tr)
    owners = {**{i: th for i in range(6)}, (1, 99): other_td}
    chars = {0: [{"mcid": i} for i in range(6)], 1: [{"mcid": 99}]}
    doc = Doc(owners, chars, n=2)
    allow, rebuilding, reason = ns["_t1_ruled_candidate_ownership"](doc, 0, set(range(6)), lambda *_: False)
    assert not allow and rebuilding and "cross-page table left intact" in reason


def test_non_definition_tables_are_not_row_header_promoted():
    ns = load_helpers()
    records = []
    for row, (left, right) in enumerate([
        ("ID", "Status"), ("1001", "Open"), ("1002", "Closed"), ("1003", "Pending"),
    ]):
        records.extend([
            {"row": row, "col": 0, "colspan": 1, "role": "/TH" if row == 0 else "/TD", "text": left},
            {"row": row, "col": 1, "colspan": 1, "role": "/TH" if row == 0 else "/TD", "text": right},
        ])
    assert ns["_tbl_infer_definition_row_header_cells"](records) == []


def test_transient_permission_error_is_retried(tmp_path):
    ns = load_helpers()
    source = tmp_path / "source.tmp"
    destination = tmp_path / "destination.pdf"
    source.write_text("ready", encoding="utf-8")
    real_replace = os.replace
    calls = {"count": 0}

    def flaky_replace(src, dst):
        calls["count"] += 1
        if calls["count"] < 3:
            raise PermissionError("temporary Windows sharing violation")
        real_replace(src, dst)

    ns["os"] = SimpleNamespace(replace=flaky_replace)
    ns["time"] = SimpleNamespace(sleep=lambda _seconds: None)
    ns["_replace_file_with_retry"](source, destination, attempts=4, initial_delay=0.01)
    assert calls["count"] == 3
    assert destination.read_text(encoding="utf-8") == "ready"
    assert not source.exists()
