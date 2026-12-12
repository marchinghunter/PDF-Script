"""Focused regression checks for v1.6.5 table structure plus existing reference/role policies.

Run from the extracted project folder:
    python -m pytest -q
To run the geometry tests against a PDF:
    set PDF_A11Y_TEST_PDF=path\to\tagged-sample.pdf
    python -m pytest -q

The core pipeline still requires pikepdf, pdf-a11y and OpenDataLoader.
"""
from __future__ import annotations

import ast
import json
import os
import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ENGINE = ROOT / "pdf_a11y_engine.py"
NOTEBOOK = ROOT / "PDF_A11y_Runner_Simple.ipynb"


def _load_reference_detector():
    tree = ast.parse(ENGINE.read_text(encoding="utf-8"))
    function = next(
        node for node in tree.body
        if isinstance(node, ast.FunctionDef)
        and node.name == "_inline_reference_superscript_ranges"
    )
    namespace = {"re": re}
    module = ast.Module(body=[function], type_ignores=[])
    exec(compile(module, str(ENGINE), "exec"), namespace)
    return namespace[function.name]


class SourceIntegrityTests(unittest.TestCase):
    def test_engine_compiles(self):
        compile(ENGINE.read_text(encoding="utf-8"), str(ENGINE), "exec")

    def test_notebook_is_valid_and_code_cells_compile(self):
        notebook = json.loads(NOTEBOOK.read_text(encoding="utf-8"))
        for index, cell in enumerate(notebook.get("cells", [])):
            if cell.get("cell_type") == "code":
                compile("".join(cell.get("source", [])), f"notebook-cell-{index}", "exec")

    def test_art_and_sect_are_not_allowed_output_roles(self):
        source = ENGINE.read_text(encoding="utf-8")
        tree = ast.parse(source)
        standard_roles = next(
            node.value for node in tree.body
            if isinstance(node, ast.Assign)
            and any(isinstance(t, ast.Name) and t.id == "_STANDARD_ROLES" for t in node.targets)
        )
        self.assertNotIn("Art", ast.literal_eval(standard_roles))
        self.assertNotIn("Sect", ast.literal_eval(standard_roles))
        self.assertIn('raw_role in {"Art", "Sect"} or role in {"Art", "Sect"}', source)
        self.assertIn('art_sect_policy"] = "strict_div_only', source)

    def test_inline_pass_blocks_note_and_figure_ancestors(self):
        source = ENGINE.read_text(encoding="utf-8")
        self.assertIn('blocked_ancestor or role in {', source)
        self.assertIn('"Figure", "Note", "Reference", "Link"', source)
        self.assertIn('"Table", "TR", "TH", "TD"', source)
        self.assertIn('process(item, page, blocked_here)', source)


class ReferenceGeometryTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pdf_path = os.environ.get("PDF_A11Y_TEST_PDF")
        if not cls.pdf_path:
            raise unittest.SkipTest("Set PDF_A11Y_TEST_PDF to run sample-PDF geometry tests.")
        import pdfplumber
        cls.pdfplumber = pdfplumber
        cls.detector = staticmethod(_load_reference_detector())

    def _detected_on_page(self, page_index):
        page = self._pdf.pages[page_index]
        grouped = {}
        for char in page.chars:
            if char.get("mcid") is not None:
                grouped.setdefault(int(char["mcid"]), []).append(char)
        output = set()
        for glyphs in grouped.values():
            text = "".join((char.get("text") or "\ufffd")[:1] for char in glyphs)
            output.update(text[start:end] for start, end in self.detector(text, glyphs, page.chars))
        return output

    def setUp(self):
        self._pdf_context = self.pdfplumber.open(self.pdf_path)
        self._pdf = self._pdf_context.__enter__()

    def tearDown(self):
        self._pdf_context.__exit__(None, None, None)

    def test_all_inline_references_on_printed_page_4(self):
        self.assertTrue({str(n) for n in range(39, 52)} <= self._detected_on_page(3))

    def test_attached_reference_80_and_neighbouring_markers(self):
        self.assertTrue({"78", "79", "80", "81", "82", "83", "84", "85"} <= self._detected_on_page(5))

    def test_all_inline_references_on_printed_page_12(self):
        self.assertTrue({str(n) for n in range(156, 169)} <= self._detected_on_page(11))

    def test_ordinary_body_number_is_not_a_reference(self):
        page = self._pdf.pages[5]
        glyphs = [char for char in page.chars if char.get("mcid") == 6]
        text = "".join((char.get("text") or "\ufffd")[:1] for char in glyphs)
        start = text.find("80,441")
        self.assertGreaterEqual(start, 0)
        spans = self.detector(text, glyphs, page.chars)
        self.assertFalse(any(a < start + 6 and start < b for a, b in spans))


if __name__ == "__main__":
    unittest.main()


def _load_table_helpers():
    tree = ast.parse(ENGINE.read_text(encoding="utf-8"))
    function_names = {
        "_tbl_is_unit_label",
        "_tbl_is_short_section_label",
        "_tbl_weighted_bold_ratio",
        "_tbl_infer_additional_header_cells",
        "_tbl_associated_header_records",
    }
    functions = [node for node in tree.body
                 if isinstance(node, ast.FunctionDef) and node.name in function_names]
    unit_re = [node for node in tree.body if isinstance(node, ast.Assign)
               and any(isinstance(target, ast.Name) and target.id == "_TBL_UNIT_LABEL_RE"
                       for target in node.targets)]
    namespace = {"re": re}
    exec(compile(ast.Module(body=unit_re + functions, type_ignores=[]), str(ENGINE), "exec"), namespace)
    return namespace


class TableStructureRegressionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.helpers = _load_table_helpers()

    @staticmethod
    def _cell(row, col, role, text="", rowspan=1, colspan=1, bold=0.0):
        return {
            "row": row, "col": col, "role": role, "text": text,
            "rowspan": rowspan, "colspan": colspan,
            "bold_ratio": bold, "char_count": len(text),
        }

    def test_epa_table_second_header_tier_and_section_rows(self):
        records = [
            self._cell(0, 0, "/TH", "Bin#", rowspan=2, bold=1.0),
            self._cell(0, 1, "/TH", "Intermediate life", colspan=5, bold=1.0),
            self._cell(0, 6, "/TH", "Full useful life", colspan=5, bold=1.0),
        ]
        labels = ["NMOG*", "CO", "NOx", "PM", "HCHO", "NMOG*", "CO", "NOx†", "PM", "HCHO"]
        records.extend(self._cell(1, col + 1, "/TD", label, bold=1.0)
                       for col, label in enumerate(labels))
        records.append(self._cell(2, 0, "/TD", "Temporary Bins", colspan=11))
        records.extend(self._cell(3, col, "/TD", f"value{col}") for col in range(11))
        records.append(self._cell(6, 0, "/TD", "Permanent Bins", colspan=11))
        records.extend(self._cell(7, col, "/TD", f"value{col}") for col in range(11))
        records.append(self._cell(8, 0, "/TD", "* for diesel fuelled vehicles, NMOG means non-methane organic gases.", colspan=11))

        promoted = self.helpers["_tbl_infer_additional_header_cells"](records, [11] * 9)
        self.assertEqual(sum(kind == "column" for _, kind in promoted), 10)
        self.assertEqual(sum(kind == "row_group" for _, kind in promoted), 2)
        self.assertFalse(any(record["row"] == 8 for record, _ in promoted), "footnote must remain TD")

    def test_eu_table_unit_tier_and_section_rows(self):
        records = [
            self._cell(0, 0, "/TH", "Stage", rowspan=2, bold=1.0),
            self._cell(0, 1, "/TH", "Date", rowspan=2, bold=1.0),
        ]
        records.extend(self._cell(0, col, "/TH", label, bold=1.0)
                       for col, label in enumerate(["CO", "HC", "HC+NOx", "NOx", "PM", "PN"], 2))
        records.extend([
            self._cell(1, 2, "/TD", "g/km", colspan=5),
            self._cell(1, 7, "/TD", "#/km"),
            self._cell(2, 0, "/TD", "Compression Ignition (Diesel)", colspan=8, bold=1.0),
        ])
        records.extend(self._cell(3, col, "/TD", f"value{col}") for col in range(8))
        records.append(self._cell(11, 0, "/TD", "Positive Ignition (Gasoline)", colspan=8, bold=1.0))
        records.extend(self._cell(12, col, "/TD", f"value{col}") for col in range(8))
        records.append(self._cell(18, 0, "/TD", "* At the Euro 1..4 stages, passenger vehicles over 2,500 kg are type approved as category N1 vehicles.", colspan=8))

        promoted = self.helpers["_tbl_infer_additional_header_cells"](records, [8] * 19)
        self.assertEqual(sum(kind == "unit" for _, kind in promoted), 2)
        self.assertEqual(sum(kind == "row_group" for _, kind in promoted), 2)
        self.assertFalse(any(record["row"] == 18 for record, _ in promoted), "footnote must remain TD")

    def test_data_cells_get_the_nearest_section_and_column_headers(self):
        headers = [
            {"row": 0, "col": 1, "rowspan": 1, "colspan": 1, "header_kind": "column", "id": "leaf-a"},
            {"row": 2, "col": 0, "rowspan": 1, "colspan": 4, "header_kind": "row_group", "id": "section-a"},
            {"row": 6, "col": 0, "rowspan": 1, "colspan": 4, "header_kind": "row_group", "id": "section-b"},
        ]
        associated = self.helpers["_tbl_associated_header_records"](
            {"row": 7, "col": 1, "rowspan": 1, "colspan": 1}, headers)
        self.assertEqual([header["id"] for header in associated], ["leaf-a", "section-b"])

    def test_unit_labels_are_restricted_to_unit_like_text(self):
        is_unit = self.helpers["_tbl_is_unit_label"]
        self.assertTrue(is_unit("g/km"))
        self.assertTrue(is_unit("#/km"))
        self.assertTrue(is_unit("mg"))
        self.assertTrue(is_unit("%"))
        self.assertFalse(is_unit("CO"))
        self.assertFalse(is_unit("NOx"))
        self.assertFalse(is_unit("Compression Ignition"))
        self.assertFalse(is_unit("0.07"))

    def test_source_rebuilds_header_ids_and_td_headers_after_promotion(self):
        source = ENGINE.read_text(encoding="utf-8")
        self.assertIn("_tbl_promote_additional_header_cells(", source)
        self.assertIn('record.get("header_kind") in ("row_group", "unit")', source)
        self.assertIn('record["elem"]["/ID"] = pikepdf.String(new_id)', source)
        self.assertIn('_tbl_set_attr(record["elem"], "/Headers", new_value)', source)
        self.assertIn('"multi_level_header_cells_inferred"', source)
        self.assertIn('"row_group_header_cells_inferred"', source)



class SampleTableEvidenceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pdf_path = os.environ.get("PDF_A11Y_TEST_PDF")
        if not cls.pdf_path:
            raise unittest.SkipTest("Set PDF_A11Y_TEST_PDF to inspect the sample table typography.")
        import pdfplumber
        cls.pdf = pdfplumber.open(cls.pdf_path)

    @classmethod
    def tearDownClass(cls):
        if getattr(cls, "pdf", None) is not None:
            cls.pdf.close()

    def test_epa_leaf_headers_are_bold_and_section_labels_are_present(self):
        words = self.pdf.pages[7].extract_words(extra_attrs=["fontname"])
        table_headers = [word for word in words
                         if word["text"] in {"NMOG*", "CO", "NOx", "PM", "HCHO"}
                         and 120 <= word["top"] <= 140]
        self.assertGreaterEqual(len(table_headers), 8)
        self.assertTrue(all("bold" in word["fontname"].lower() for word in table_headers))
        visible = {word["text"] for word in words if 140 <= word["top"] <= 210}
        self.assertIn("Temporary", visible)
        self.assertIn("Permanent", visible)

    def test_eu_units_and_section_rows_have_distinct_typography(self):
        words = self.pdf.pages[15].extract_words(extra_attrs=["fontname"])
        unit_words = [word for word in words if word["text"] in {"g/km", "#/km"}
                      and 130 <= word["top"] <= 150]
        self.assertEqual({word["text"] for word in unit_words}, {"g/km", "#/km"})
        self.assertTrue(all("italic" in word["fontname"].lower() for word in unit_words))
        section_words = [word for word in words
                         if word["text"] in {"Compression", "Positive"}
                         and 150 <= word["top"] <= 315]
        self.assertEqual({word["text"] for word in section_words}, {"Compression", "Positive"})
        self.assertTrue(all("bold" in word["fontname"].lower() for word in section_words))


def _load_reference_target_matcher():
    tree = ast.parse(ENGINE.read_text(encoding="utf-8"))
    function = next(
        node for node in tree.body
        if isinstance(node, ast.FunctionDef)
        and node.name == "_reference_resolve_note_target"
    )
    namespace = {}
    module = ast.Module(body=[function], type_ignores=[])
    exec(compile(module, str(ENGINE), "exec"), namespace)
    return namespace[function.name]


class ReferenceLinkOptionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.matcher = staticmethod(_load_reference_target_matcher())

    def test_reference_link_option_defaults_to_false_and_is_public(self):
        source = ENGINE.read_text(encoding="utf-8")
        tree = ast.parse(source)
        assignment = next(
            node for node in tree.body
            if isinstance(node, ast.Assign)
            and any(isinstance(target, ast.Name) and target.id == "AUTO_CREATE_REFERENCE_LINKS"
                    for target in node.targets)
        )
        self.assertIs(ast.literal_eval(assignment.value), False)
        self.assertIn("AUTO_CREATE_REFERENCE_LINKS", source.split("_OPTION_NAMES =", 1)[1].split("\n", 1)[0])
        self.assertIn('"AUTO_CREATE_REFERENCE_LINKS"', source.split("_BOOL_OPTIONS =", 1)[1].split("]", 1)[0])

    def test_reference_markers_are_direct_mcid_by_default(self):
        source = ENGINE.read_text(encoding="utf-8")
        tree = ast.parse(source)
        function = next(node for node in tree.body
                        if isinstance(node, ast.FunctionDef)
                        and node.name == "tag_footnotes_and_references")
        function_source = ast.get_source_segment(source, function)
        self.assertIn('elem["/S"] = pikepdf.Name("/Reference")', function_source)
        self.assertIn("reference_elements_with_direct_mcid", function_source)
        self.assertNotIn("_note_wrap_whole_k_in_lbl(", function_source)
        self.assertIn("_note_normalize_reference_direct_mcid(", function_source)

    def test_inline_reference_detection_is_not_disabled_with_link_annotations(self):
        source = ENGINE.read_text(encoding="utf-8")
        self.assertIn("if AUTO_TAG_LINK_ANNOTATIONS or AUTO_TAG_FOOTNOTES:", source)
        self.assertIn("create_missing_url_links=(AUTO_TAG_LINK_ANNOTATIONS and AUTO_CREATE_MISSING_URL_LINKS)", source)

    def test_unique_same_page_note_target_wins(self):
        notes = [
            {"label": "7", "page_index": 2, "target": "same-page"},
            {"label": "7", "page_index": 9, "target": "other-page"},
        ]
        result = self.matcher("7", 2, notes)
        self.assertEqual(result["target"], "same-page")

    def test_unique_global_target_can_be_used_across_pages(self):
        notes = [{"label": "8", "page_index": 12, "target": "unique"}]
        result = self.matcher("8", 1, notes)
        self.assertEqual(result["target"], "unique")

    def test_ambiguous_cross_page_targets_are_not_linked(self):
        notes = [
            {"label": "9", "page_index": 12, "target": "first"},
            {"label": "9", "page_index": 18, "target": "second"},
        ]
        self.assertIsNone(self.matcher("9", 1, notes))

    def test_opt_in_stage_builds_internal_link_and_objr(self):
        source = ENGINE.read_text(encoding="utf-8")
        self.assertIn("def create_links_for_reference_tags(", source)
        self.assertIn('S=pikepdf.Name("/GoTo")', source)
        self.assertIn('pikepdf.Name("/FitH")', source)
        self.assertIn('Subtype=pikepdf.Name("/Link")', source)
        self.assertIn('Type=pikepdf.Name("/OBJR")', source)
        self.assertIn('elem["/K"] = link_elem', source)

    def test_notebook_exposes_opt_in_flag_as_false(self):
        notebook = json.loads(NOTEBOOK.read_text(encoding="utf-8"))
        first_cell = "".join(notebook["cells"][0].get("source", []))
        self.assertIn('"AUTO_CREATE_REFERENCE_LINKS": False', first_cell)

    def test_default_pipeline_gates_reference_link_stage(self):
        source = ENGINE.read_text(encoding="utf-8")
        self.assertIn("if AUTO_CREATE_REFERENCE_LINKS:", source)
        self.assertIn('"status": "disabled", "enabled": False', source)
        self.assertNotIn("_note_wrap_whole_k_in_lbl", source)
