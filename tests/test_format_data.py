"""Integration checks for the PDF-to-Markdown pipeline."""
import json
import runpy
from pathlib import Path
import subprocess
import sys
import tempfile
from types import SimpleNamespace
import unittest

import pymupdf
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]


class PipelineTest(unittest.TestCase):
    def test_ledger_preserves_scientific_symbols_and_normalizes_ligatures(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        ledger = m["character_ledger"]
        self.assertEqual(ledger("ﬁsh 10 % ×"), ledger("FISH 10% ×"))
        self.assertEqual(dict(ledger("10 ± 2") - ledger("10 2")), {"±": 1})
        self.assertEqual(dict(ledger("p < 0.05") - ledger("p ≥ 0.05")), {"<": 1})

    def test_literal_pdf_text_is_not_parsed_as_a_table(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        body = "<pre>\n| literal | text |\n|---|---|\n</pre>\n\n|A|B|\n|---|---|\n|1|2|\n"
        self.assertEqual(m["parsed_tables"](body), [([["A", "B"], ["1", "2"]], {})])

    def test_numbering_and_caption_roles_use_source_evidence(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        self.assertEqual(m["section_path"]("3.0 Method"), (3,))
        self.assertEqual(m["section_path"]("3.1.0 Design"), (3, 1))
        heading = "# Study\n## 3.0 Method\n### 3.1 Design\n"
        self.assertTrue(m["heading_validation"](heading, "Study", source_numbers={(3,), (3, 1)})["valid"])
        for label, expected in [("Table 2 shows the recorded values.", False), ("TABLE 2 | values", True)]:
            line = m["TextLine"](label, pymupdf.Rect(0, 0, 200, 10), 0)
            self.assertEqual(m["is_caption"](line, m["TABLE_CAPTION"]), expected)

    def test_baseline_fails_a_single_document_even_when_totals_improve(self):
        compare = runpy.run_path(str(ROOT / "compare_baseline.py"))["compare"]
        def entry(name, missing):
            return {"filename": name, "sha256": name, "table_regions": 0, "pages": 1,
                    "metrics": {"missing_characters": missing}}
        before = {"a": entry("a", 100), "b": entry("b", 0)}
        after = {"a": entry("a", 0), "b": entry("b", 1)}
        self.assertEqual([row["result"] for row in compare(before, after)], ["better", "worse"])
        self.assertEqual(compare(before, {"a": after["a"]})[-1]["changes"], {"document_missing": 1})

    def test_figure_text_can_be_preserved_in_metadata_without_a_ledger_loss(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        rect = pymupdf.Rect
        item = m["TextLine"]("10 ± 2", rect(20, 20, 90, 30), 0)
        page = SimpleNamespace(number=0, rect=rect(0, 0, 100, 100), get_image_info=lambda: [])
        codes = []
        report = m["validation_page"](page, [item], [], "", "", [], 0, [], [], [],
                                      lambda code, *_, **__: codes.append(code), set(), [item])
        self.assertEqual(report["embedded_figure_characters"], 4)
        self.assertFalse(report["missing_characters"])
        self.assertFalse(report["missing_numbers"])
        self.assertNotIn("text_missing", codes)

    def test_run_in_heading_matches_two_pdf_lines_but_keeps_role_label(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        source = []
        lines = []
        matched = {}
        for index, (label, body) in enumerate([
            ("2.1.1. Context.", "The observations follow."),
            ("3.1.1. Sampling.", "The samples were retained."),
            ("3.1.2 Measurements.", "The results follow."),
            ("Methodology:", "Jane Doe, John Smith."),
        ]):
            heading = m["TextLine"](label, pymupdf.Rect(50, index * 20, 160, index * 20 + 10), index,
                                    spans=({"text": label, "flags": 16, "size": 10},))
            tail = m["TextLine"](body, pymupdf.Rect(167, index * 20, 290, index * 20 + 10), index,
                                 spans=({"text": body, "flags": 0, "size": 10},))
            source.extend((heading, tail))
            lines.append(f"**{label}** {body}\n")
            if label == "Methodology:":
                matched[index] = m["TextLine"](label + " " + body, heading.bbox | tail.bbox, index,
                                               spans=heading.spans + tail.spans)
        m["reconstruct_paragraphs"](lines, matched, source, [])
        rendered = "".join(lines)
        self.assertIn("#### 2.1.1. Context.\n\nThe observations", rendered)
        self.assertIn("#### 3.1.1. Sampling.", rendered)
        self.assertIn("#### 3.1.2 Measurements.", rendered)
        self.assertIn("**Methodology:** Jane Doe", rendered)

    def test_external_table_header_uses_source_instead_of_clipped_fragments(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        with pymupdf.open() as document:
            page = document.new_page()
            page.insert_text((50, 95), "Scope: What the measure addresses")
            page.insert_text((52, 117), "A")
            page.insert_text((118, 117), "1.25")
            row = SimpleNamespace(cells=[(50, 100, 114, 125), (114, 100, 300, 125)])
            table = SimpleNamespace(
                bbox=(50, 100, 300, 125), rows=[row], row_count=1, col_count=2,
                header=SimpleNamespace(external=True, bbox=(50, 82, 300, 100),
                                       names=["Scope: What th", "he measure addresses"]),
            )
            block = m["Block"](0, 3, pymupdf.Rect(50, 82, 300, 125.001), "")
            m["restore_table_cells"](SimpleNamespace(find_tables=lambda **_: [table]), [block],
                                     m["source_lines"](page), self.fail)
            self.assertEqual(block.grid[0], ["Scope: What the measure addresses", None])
            self.assertEqual(block.spans[(0, 0)], (1, 2))
            self.assertIn("<th colspan=\"2\">Scope: What the measure addresses</th>", block.markdown)

    def test_wrapped_word_alignment_handles_merged_and_spaced_extractor_output(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        source = []
        rendered = []
        for block, (before, after, extracted) in enumerate([
            ("This is recom-", "mended today.", "This is recom-mended today."),
            ("Planning needs prioritisa-", "tion here.", "Planning needs prioritisa-tion here."),
            ("Actual vulner-", "abilities vary.", "Actual vulner-abilities vary."),
            ("Multiple stress-", "ors matter.", "Multiple stress ors matter."),
            ("The pre-", "existing condition remains.", "The preexisting condition remains."),
        ]):
            for index, text in enumerate((before, after)):
                source.append(m["TextLine"](text, pymupdf.Rect(40, index * 12, 180, index * 12 + 10), block))
            rendered.append(extracted + "\n")
        m["repair_text"](rendered, source, set(), {"stressors", "pre-existing"})
        self.assertEqual("".join(rendered), "This is recommended today.\nPlanning needs prioritisation here.\n"
                         "Actual vulnerabilities vary.\nMultiple stressors matter.\n"
                         "The pre-existing condition remains.\n")

    def test_wrap_requires_neighboring_lines_in_the_same_column(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        line = m["TextLine"]
        previous = line("An investi-", pymupdf.Rect(40, 10, 170, 21), 0)
        for x, y in [(240, 10), (240, 22), (40, 90)]:
            following = line("gation resumes.", pymupdf.Rect(x, y, x + 120, y + 11), 0)
            self.assertEqual(list(m["wrapped_words"]([previous, following], {"investigation"})), [])

    def test_equation_visual_order_and_scripts_from_pdf(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        with pymupdf.open() as document:
            page = document.new_page()
            for x, y, value, size in [
                (66, 100, ") + y", 11), (54.5, 103, "i", 7), (57, 95, "2", 7),
                (45, 100, "(x", 11), (91, 100, "= z", 11),
            ]:
                page.insert_text((x, y), value, fontsize=size)
            for extracted in [["y + (x 2 i) = z\n"], [")\n", "\n", "(x 2 i\n", "\n", "+ y = z\n"]]:
                with self.subTest(extracted=extracted.copy()):
                    source = m["equation_source"](m["source_lines"](page), extracted, set(), [])
                    m["repair_text"](extracted, source, set(), set())
                    self.assertRegex("".join(extracted), r"^\(x<sub>i</sub><sup>2</sup>\s*\) \+ y = z\n$")

    def test_table_echoes_preserve_identical_standalone_prose(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        line = m["TextLine"]
        caption = line("Table 1. Observations", pymupdf.Rect(40, 75, 180, 88), 0)
        cell = line("Observed value", pymupdf.Rect(40, 110, 100, 123), 1)
        prose = line("Observed value", pymupdf.Rect(40, 300, 130, 313), 2)
        unique = line("Sample ID", pymupdf.Rect(110, 110, 170, 123), 1)
        lines = [caption.text, "**" + caption.text + "**", "|Observed value|Sample ID|",
                 "Observed value Sample ID", "Sample ID", "Observed value"]
        m["remove_table_echoes"](lines, [caption, cell, prose, unique], {id(cell), id(unique)}, {2})
        m["remove_repeated_table_captions"](lines, [caption], [pymupdf.Rect(35, 100, 200, 150)], {2})
        self.assertEqual(lines, [caption.text, "", "|Observed value|Sample ID|", "", "", prose.text])

    def test_caption_ownership_and_figure_paragraph_placement(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        rect = pymupdf.Rect
        figure = m["Figure"](Path("chart.png"), 1, rect(100, 100, 160, 160))
        neighbor = m["Figure"](Path("icon.png"), 1, rect(50, 100, 80, 160))
        caption = m["TextLine"]("Figure 2. Chart", rect(72, 168, 155, 180), 0)
        self.assertEqual(m["find_caption"](figure, [caption], [figure, neighbor], []), caption.text)
        self.assertIsNone(m["find_caption"](neighbor, [caption], [figure, neighbor], []))
        lines = ["The sentence spans\n", "![](chart.png)\n", "two source lines.\n", "\n"]
        block = m["Block"](1, 2, figure.bbox, "![](chart.png)", figure)
        body = m["position_blocks"](lines, [block], [(0, 3, rect(40, 130, 180, 145))], lambda *_: None)
        self.assertIn("The sentence spans\ntwo source lines.", body)
        self.assertLess(body.index("two source lines."), body.index("![](chart.png)"))
        page = SimpleNamespace(number=0, rect=rect(0, 0, 500, 700))
        prose = m["TextLine"]("A small icon interrupts this line.", rect(90, 195, 240, 209), 1)
        self.assertTrue(m["figure_is_decoration"](rect(145, 198, 153, 207), page, [prose], [], []))
        self.assertFalse(m["figure_is_decoration"](figure.bbox, page, [caption, prose], [], []))

    def test_heading_uses_typography_with_an_unlisted_title(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        with pymupdf.open() as document:
            page = document.new_page()
            page.insert_text((45, 100), "Sampling frame", fontname="hebo", fontsize=11)
            page.insert_text((45, 125), "These are the first observations made during the experiment.", fontsize=11)
            lines = ["**Sampling frame**\n", "These are the first observations made during the experiment.\n"]
            m["detect_headings"](lines, m["source_lines"](page), set())
            self.assertEqual(lines[0], "## Sampling frame\n")

    def test_numbered_heading_detection_across_pages_and_exclusions(self):
        with pymupdf.open() as document:
            document.set_metadata({"title": "Hierarchy fixture", "author": "Jane Example"})
            lines = [
                ("Hierarchy fixture", 19), ("Jane Example", 14), ("1. Sampling", 14),
                ("1.1 Coastal sites", 12), ("1.1.1. Site setup.", 11),
                ("Fig 3. Site photograph", 14), ("Table 3. Location data", 14),
            ]
            page = document.new_page()
            for i, (value, size) in enumerate(lines):
                page.insert_text((50, 95 + i * 35), value, fontname="hebo", fontsize=size)
            page = document.new_page()
            label = "1.1.2 Sample collection."
            page.insert_text((50, 100), label, fontname="hebo")
            x = 50 + pymupdf.get_text_length(label, fontname="hebo") + 3
            page.insert_text((x, 100), "The teams collected seven samples.")
            page.insert_text((50, 155), "Author Contributions", fontname="hebo", fontsize=14)
            page.insert_text((50, 185), "Methodology", fontname="hebo")
            page.insert_text((50, 204), "Jane Example prepared the protocol.")
            page.insert_text((50, 240), "References", fontname="hebo", fontsize=14)
            document.set_toc([[1, "Hierarchy fixture", 1], [2, "Fig 3. Site photograph", 1],
                              [2, "Table 3. Location data", 1]])
            document.save(self.input / "Hierarchy.pdf")
        run = self.run_pipeline()
        self.assertEqual(run.returncode, 0, run.stderr)
        folder, _, markdown = self.results()
        hierarchy = json.loads((folder / "validation_report.json").read_text(encoding="utf-8"))["heading_hierarchy"]
        self.assertEqual(hierarchy["status"], "PASS", hierarchy["issues"])
        self.assertEqual([(h["heading"], h["level"], h["page"]) for h in hierarchy["tree"]], [
            ("Hierarchy fixture", 1, 1), ("1. Sampling", 2, 1), ("1.1 Coastal sites", 3, 1),
            ("1.1.1. Site setup.", 4, 1), ("1.1.2 Sample collection.", 4, 2),
            ("Author Contributions", 2, 2), ("References", 2, 2),
        ])
        self.assertIn("#### 1.1.2 Sample collection.\n\nThe teams collected seven samples.", markdown)
        for value in ("Fig 3. Site photograph", "Table 3. Location data", "Jane Example prepared the protocol."):
            self.assertIn(value, markdown)

    def test_unnumbered_headings_use_weight_and_layout_with_same_point_size(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        with pymupdf.open() as document:
            page = document.new_page()
            document.set_metadata({"title": "Layout fixture"})
            entries = [("Regional observations", "hebo", 45),
                       ("Following observations", "hebo", 45),
                       ("Local sampling", "hebo", 65),
                       ("Local measurements", "hebo", 65)]
            for i, (title, font, x) in enumerate(entries):
                y = 105 + 70 * i
                page.insert_text((x, y), title, fontname=font, fontsize=11)
                page.insert_text((45, y + 23), "This paragraph supplies the nearby body style and column edge.", fontsize=11)
            source = m["source_lines"](page)
            lines = [item.text + "\n" for item in source]
            profile = m["HeadingProfile"](document)
            m["detect_headings"](lines, source, set(), profile)
            bodies, _, expected = m["normalize_document_headings"](["".join(lines)], "Layout fixture", profile)
            self.assertEqual(expected[1], [("Regional observations", 2), ("Following observations", 2),
                                           ("Local sampling", 3), ("Local measurements", 3)])
            self.assertTrue(m["heading_validation"]("# Layout fixture\n" + bodies[0], "Layout fixture", expected)["valid"])

    def test_heading_validation_rejects_duplicates_wrong_parent_and_caption(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        markdown = ("# Study\n<!-- page: 4 -->\n## 2. Results\n"
                    "#### 1.2. Wrong parent and level\n### 1.2. Duplicate\n"
                    "## Fig 3. Illustration\n# Another title\n")
        result = m["heading_validation"](markdown, "Study")
        self.assertEqual(result["status"], "FAIL")
        kinds = {entry["type"] for entry in result["issues"]}
        self.assertTrue({"wrong_numbered_parent", "wrong_level", "level_skip", "duplicate_heading",
                         "caption_heading", "unexpected_h1", "title_count"} <= kinds)
        error = next(entry for entry in result["issues"] if entry["type"] == "wrong_level")
        self.assertEqual(error, {"type": "wrong_level", "heading": "1.2. Wrong parent and level",
                                 "page": 4, "current_level": 4, "expected_level": 3})

    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(dir=ROOT)
        self.addCleanup(self.temp.cleanup)
        self.input = Path(self.temp.name) / "PDF input"
        self.input.mkdir()
        self.output = Path(self.temp.name) / "Markdown output"

    def run_pipeline(self, *args):
        return subprocess.run(
            [sys.executable, str(ROOT / "format-data.py"), "--input-dir", str(self.input),
             "--out-dir", str(self.output), *args],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )

    def results(self):
        metadata_path, = self.output.glob("*/metadata.json")
        metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
        markdown = metadata_path.with_name(metadata["document_id"] + ".md").read_text(encoding="utf-8")
        return metadata_path.parent, metadata, markdown

    def make_pdf(self):
        pdf = self.input / "Study (test).pdf"
        with pymupdf.open() as document:
            page = document.new_page()
            document.set_metadata({"title": "Research fixture", "subject": "DOI: 10.1234/example.1"})
            page.insert_text((60, 35), "Research fixture", fontsize=20)
            page.insert_text((60, 75), "Results", fontsize=15)
            page.insert_text((60, 96), "Text before chart.")
            page.draw_rect((60, 110, 220, 210), color=(0, 0, 0))
            for x, height in [(80, 35), (120, 75), (160, 55)]:
                page.draw_rect((x, 200-height, x+20, 200), fill=(0, 0, 1))
            page.insert_text((60, 230), "Figure 1. Vector chart.")
            page.insert_text((60, 270), "Text before table.")
            for y in (300, 330, 360):
                page.draw_line((60, y), (260, y))
            for x in (60, 160, 260):
                page.draw_line((x, 300), (x, 360))
            for x, y, text in [(70, 320, "Group"), (170, 320, "Weight"), (70, 350, "Control"), (170, 350, "25")]:
                page.insert_text((x, y), text)
            page.insert_text((60, 380), "Table 1. Original data.")
            bitmap = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 80, 60), False)
            bitmap.clear_with(48)
            page.insert_image((60, 410, 180, 500), stream=bitmap.tobytes("png"))
            page.insert_text((60, 520), "Figure 2. Raster image.")
            page.insert_text((60, 550), "References", fontsize=15)
            page.insert_text((60, 580), "Original reference entry.")
            document.set_toc([[1, "Research fixture", 1], [2, "Results", 1], [2, "References", 1]])
            document.save(pdf)
        return pdf

    def test_order_traceability_and_cache(self):
        pdf = self.make_pdf()
        original = pdf.read_bytes()
        run = self.run_pipeline()
        self.assertEqual(run.returncode, 0, run.stderr)
        folder, metadata, markdown = self.results()
        self.assertEqual(metadata["page_count"], 1)
        self.assertEqual(metadata["title"], "Research fixture")
        self.assertEqual(metadata["doi"], "10.1234/example.1")
        expected = ["# Research fixture", "## Results", "Text before chart.",
                    "images/figure_001.png", "Figure 1. Vector chart.", "Text before table.",
                    "|Group|Weight|", "|Control|25|", "Table 1. Original data.",
                    "images/figure_002.png", "Figure 2. Raster image.", "Original reference entry."]
        offsets = [markdown.index(fragment) for fragment in expected]
        self.assertEqual(offsets, sorted(offsets), markdown)
        self.assertEqual([figure["caption"] for figure in metadata["figures"]],
                         ["Figure 1. Vector chart.", "Figure 2. Raster image."])
        for figure in metadata["figures"]:
            self.assertEqual(figure["page"], 1)
            self.assertEqual(len(figure["bbox"]), 4)
            self.assertTrue(figure["figure_id"].startswith(metadata["document_id"]))
            self.assertTrue((folder / figure["image_path"]).is_file())
        self.assertIn("SKIP", self.run_pipeline().stderr)
        (folder / "images" / "figure_001.png").unlink()
        repair = self.run_pipeline()
        self.assertEqual(repair.returncode, 0, repair.stderr)
        self.assertTrue((folder / "images" / "figure_001.png").is_file())
        self.assertEqual(pdf.read_bytes(), original)

    def test_workbook_values_require_pdf_evidence(self):
        pdf = self.make_pdf()
        self.assertEqual(self.run_pipeline().returncode, 0)
        folder, metadata, old_markdown = self.results()
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Papers"
        sheet.append(["Tiêu đề", "DOI", "Tác giả", "Năm", "Tạp chí", "Từ khoá", "Tên file PDF"])
        sheet.append(["Research fixture", "10.1234/workbook", "A; B", 2023, "Journal", "A, B", pdf.name])
        workbook.save(self.input / "papers.xlsx")
        run = self.run_pipeline()
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertIn("NEEDS_REVIEW", run.stderr)
        _, refreshed, markdown = self.results()
        self.assertTrue(markdown.startswith("---\ntitle: "))
        self.assertIn('\nyear: null\n', markdown)
        self.assertIn('# Research fixture', markdown)
        self.assertEqual(refreshed["doi"], "10.1234/example.1")
        self.assertEqual(markdown.split("<!-- page: 1 -->", 1)[1], old_markdown.split("<!-- page: 1 -->", 1)[1])
        report = json.loads((folder / "validation_report.json").read_text(encoding="utf-8"))
        self.assertEqual(report["status"], "needs_review")
        self.assertTrue(any(warning.get("field") == "doi" for warning in report["warnings"]))

    def test_rotated_borderless_table_and_scientific_values(self):
        with pymupdf.open() as document:
            document.set_metadata({"title": "Rotated fixture"})
            first = document.new_page()
            first.insert_text((50, 100), "Rotated fixture", fontsize=18)
            first.insert_text((50, 130), "Main body.")
            page = document.new_page()
            for x, y, value in [
                (100, 700, "Table 7. Results"),
                (125, 700, "Group"), (125, 590, "Yield (g/m)"),
                (140, 700, "Control"), (140, 590, "1.25 +/- 0.04 a"),
                (155, 700, "Treatment"), (155, 590, "2.30 +/- 0.08 b"),
                (180, 700, "Means differ at P > 0.05."),
            ]:
                page.insert_text((x, y), value, rotate=90)
            page.insert_text((40, 25), "2")
            document.save(self.input / "Rotated.pdf")
        run = self.run_pipeline()
        self.assertEqual(run.returncode, 0, run.stderr)
        folder, metadata, markdown = self.results()
        self.assertEqual([line for line in markdown.splitlines() if line.startswith("|")], [
            "|Group|Yield (g/m)|", "|---|---|", "|Control|1.25 +/- 0.04 a|", "|Treatment|2.30 +/- 0.08 b|",
        ])
        for value in ("Table 7. Results", "2.30 +/- 0.08 b", "Means differ at P > 0.05."):
            self.assertEqual(markdown.count(value), 1, markdown)
        report = json.loads((folder / "validation_report.json").read_text(encoding="utf-8"))
        self.assertTrue(report["page_count_valid"])
        self.assertTrue(report["image_links_valid"])
        self.assertEqual(report["pages"][1]["markdown_tables"], 1)
        self.assertEqual(
            [(table["text_rotation_degrees"], table["rows_including_header"], table["columns"])
             for table in report["pages"][1]["recovered_tables"]],
            [(90, 3, 2)],
        )
        self.assertFalse(report["pages"][1]["missing_numbers"])
        self.assertFalse(report["pages"][1]["extra_numbers"])
        self.assertFalse(report["pages"][1]["missing_scientific_symbols"])

    def test_open_grid_preserves_offset_header_and_sparse_cells(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        for scale in (0.65, 1.5):
            with self.subTest(scale=scale), pymupdf.open() as document:
                page = document.new_page()
                for y in (96, 123, 192):
                    page.draw_line((45 * scale, y * scale), (320 * scale, y * scale))
                for x, y, label in [
                    (45, 90, "Table 1. Pairwise counts"), (125, 116, "North"),
                    (190, 116, "South"), (265, 116, "Combined"),
                    (45, 140, "East"), (135, 140, "10"), (200, 140, "8"),
                    (45, 160, "North"), (200, 160, "7"),
                    (45, 180, "Total"), (275, 180, "25"),
                ]:
                    page.insert_text((x * scale, y * scale), label, fontsize=10 * scale)
                rules = [item["rect"] for item in page.get_drawings()]
                (_, _, grid, _, spans, headers), = m["caption_tables"](m["source_lines"](page), [], rules)
                self.assertEqual(grid, [
                    ["", "North", "South", "Combined"], ["East", "10", "8", ""],
                    ["North", "", "7", ""], ["Total", "", "", "25"],
                ])
                self.assertEqual((spans, headers), ({}, 1))

    def test_rotated_open_grid_with_grouped_header_and_continuations(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        with pymupdf.open() as document:
            page = document.new_page()
            for y in (103, 147, 222):
                page.draw_line((y, 700), (y, 437))
            page.draw_line((122, 598), (122, 463))
            for x, y, label in [
                (0, 98, "Table 2. Estimates"), (0, 118, "Group"), (137, 118, "Score"),
                (112, 139, "Mean"), (188, 139, "Median"),
                (0, 160, "First"), (110, 160, "1.12 ±"), (190, 160, "1.05 ±"),
                (115, 174, "0.08"), (195, 174, "0.04"),
                (0, 196, "Second"), (110, 196, "2.15 ±"), (190, 196, "2.09 ±"),
                (115, 209, "0.09"), (195, 209, "0.02"),
            ]:
                page.insert_text((y, 700 - x), label, fontsize=10, rotate=90)
            rules = [item["rect"] for item in page.get_drawings()]
            (_, _, grid, consumed, spans, headers), = m["caption_tables"](m["source_lines"](page), [], rules)
            self.assertEqual(grid, [
                ["Group", "Score", None], [None, "Mean", "Median"],
                ["First", "1.12 ±\n0.08", "1.05 ±\n0.04"], ["Second", "2.15 ±\n0.09", "2.09 ±\n0.02"],
            ])
            self.assertEqual(len(consumed), 14)
            self.assertEqual((spans, headers), ({(0, 0): (2, 1), (0, 1): (1, 2)}, 2))
            table = m["markdown_table"](grid, spans, headers)
            self.assertIn('<th colspan="2">Score</th>', table)
            self.assertIn("<th>Mean</th>", table)

    def test_reflowed_table_dedup_requires_bounded_complete_content(self):
        m = runpy.run_path(str(ROOT / "format-data.py"))
        rect = pymupdf.Rect
        caption = m["TextLine"]("Table 2. Estimates", rect(10, 10, 110, 20), 0)
        table = [m["TextLine"](text, rect(x, 24, x + 35, 34), 1)
                 for x, text in [(10, "North"), (50, "1.25"), (90, "South")]]
        note = m["TextLine"]("Note about the estimates.", rect(10, 40, 120, 50), 2)
        source = [caption, *table, note]
        for text, expected in [("North South 1.25\n", ""), ("North South 125\n", "North South 125\n")]:
            with self.subTest(text=text):
                lines = ["Opening prose.\n", caption.text + "\n", text, note.text + "\n"]
                m["remove_reflowed_table_text"](lines, source, caption, rect(10, 24, 125, 34), table, set())
                self.assertEqual(lines, ["Opening prose.\n", caption.text + "\n", expected, note.text + "\n"])

    def test_merged_cells_and_validation_preserve_grid(self):
        with pymupdf.open() as document:
            page = document.new_page()
            document.set_metadata({"title": "Merged table fixture"})
            page.insert_text((50, 85), "Merged table fixture", fontsize=20)
            page.insert_text((50, 155), "Table 1. Shared measurements.")
            for y in (170, 200, 260):
                page.draw_line((50, y), (350, y))
            page.draw_line((150, 230), (350, 230))
            for x in (50, 250, 350):
                page.draw_line((x, 170), (x, 260))
            page.draw_line((150, 200), (150, 260))
            for x, y, value in [
                (60, 187, "Measurements"), (260, 187, "Unit"),
                (60, 218, "Site A"), (160, 218, "1.25"), (260, 218, "mg"),
                (160, 248, "2.50"), (260, 248, "mg"), (219, 187, "Boundary"),
            ]:
                page.insert_text((x, y), value)
            document.save(self.input / "Merged.pdf")
        run = self.run_pipeline()
        self.assertEqual(run.returncode, 0, run.stderr)
        folder, _, markdown = self.results()
        self.assertIn('<th colspan="2">Measurements', markdown)
        self.assertEqual(markdown.count("Boundary"), 1, markdown)
        self.assertIn('<td rowspan="2">Site A</td>', markdown)
        self.assertIn("Table 1. Shared measurements.", markdown)
        report = json.loads((folder / "validation_report.json").read_text(encoding="utf-8"))
        checks = report["pages"][0]["table_checks"]
        self.assertEqual([(item["rows"], item["columns"], item["merged_cells"], item["structure_valid"])
                          for item in checks], [(3, 3, 2, True)])
        self.assertFalse(report["pages"][0]["missing_tokens"])
        self.assertFalse(report["pages"][0]["extra_numbers"])

    def test_inline_heading_and_reconstructed_paragraph(self):
        with pymupdf.open() as document:
            document.set_metadata({"title": "Inline fixture"})
            page = document.new_page()
            page.insert_text((50, 85), "Inline fixture", fontsize=20)
            label = "1. Methods"
            page.insert_text((50, 150), label, fontsize=11, fontname="hebo")
            x = 50 + pymupdf.get_text_length(label, fontname="hebo", fontsize=11) + 3
            page.insert_text((x, 150), "We recorded the first value.")
            page.insert_text((50, 163), "The same paragraph ends here.")
            page.insert_text((50, 195), "A separate paragraph starts here.\nIt continues on this line.", lineheight=1.15)
            document.save(self.input / "Inline.pdf")
        run = self.run_pipeline()
        self.assertEqual(run.returncode, 0, run.stderr)
        folder, _, markdown = self.results()
        self.assertIn("## 1. Methods\n\nWe recorded the first value. The same paragraph ends here.", markdown)
        self.assertIn("A separate paragraph starts here. It continues on this line.", markdown)
        report = json.loads((folder / "validation_report.json").read_text(encoding="utf-8"))
        self.assertTrue(report["heading_hierarchy"]["valid"])
        self.assertFalse(report["pages"][0]["missing_tokens"])
        self.assertEqual(report["pages"][0]["reconstruction"]["inline_headings"], 1)

    def test_formatted_wraps_preserve_compound(self):
        pipeline = runpy.run_path(str(ROOT / "format-data.py"))
        line = pipeline["TextLine"]
        source = [
            line(text, pymupdf.Rect(0, i * 12, 120, i * 12 + 11), i // 2)
            for i, text in enumerate(["An inves-", "tigation follows.", "A pre-", "existing condition."])
        ]
        markdown_lines = ["An **inves-**\n", "**tigation** follows.\n", "A _pre-_\n", "_existing_ condition.\n"]
        pipeline["repair_text"](markdown_lines, source, set(), {"investigation", "pre-existing"})
        combined = "".join(markdown_lines)
        self.assertIn("An **investigation** follows.", combined)
        self.assertIn("A _pre-existing_ condition.", combined)
        scientific = pipeline["scientific_text"]({
            "dir": (1, 0),
            "spans": [
                {"text": "CO", "size": 10, "origin": (0, 0), "flags": 0},
                {"text": "2 ", "size": 7, "origin": (14, 3), "flags": 0},
                {"text": "is absorbed", "size": 10, "origin": (20, 0), "flags": 0},
            ],
        })
        self.assertEqual(scientific, "CO<sub>2</sub> is absorbed")

    def test_wrapping_heading_and_repeated_margin(self):
        with pymupdf.open() as document:
            document.set_metadata({"title": "Heading fixture"})
            icon = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 40, 40), False)
            icon.clear_with(48)
            png = icon.tobytes("png")
            for index in range(2):
                page = document.new_page()
                page.insert_image((8, 12, 30, 34), stream=png)
                page.insert_text((50, 28), "Journal Header https://doi.org/10.1234/fixture")
                page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(50, 14, 285, 31),
                                  "uri": "https://doi.org/10.1234/fixture"})
                page.insert_text((50, 100), "Heading fixture", fontsize=20)
                page.insert_text((50, 155), "Pre-existing terminology.\nA pre-\nexisting condition.\n"
                                 "An inves-\ntigation followed. Investigation and investigation.", lineheight=1.1)
                page.insert_text((50, 820), str(index + 1))
            document.save(self.input / "Wrapping.pdf")
        run = self.run_pipeline()
        self.assertEqual(run.returncode, 0, run.stderr)
        folder, _, markdown = self.results()
        self.assertEqual(markdown.count("# Heading fixture"), 1, markdown)
        self.assertNotIn("Journal Header", markdown)
        self.assertIn("pre-existing condition", markdown)
        self.assertIn("An investigation followed.", markdown)
        report = json.loads((folder / "validation_report.json").read_text(encoding="utf-8"))
        self.assertTrue(report["heading_hierarchy"]["valid"])
        self.assertGreater(report["issue_counts"]["INFO"], 0)
        self.assertEqual(sum(len(page["excluded_decorative_regions"]) for page in report["pages"]), 2)
        self.assertTrue(all(page["markdown_image_links"] == 0 for page in report["pages"]))

    def test_columns_scan_and_batch_failure(self):
        (self.input / "A broken.pdf").write_bytes(b"invalid PDF")
        with pymupdf.open() as document:
            page = document.new_page()
            for x, name in ((50, "Left"), (330, "Right")):
                page.insert_text((x, 100), f"{name} column begins here.")
                page.insert_text((x, 300), f"{name} column ends here.")
            page.draw_rect((50, 130, 245, 255), color=(0, 0, 0))
            for x, height in [(75, 70), (125, 100), (175, 85)]:
                page.draw_rect((x, 245-height, x+30, 245), fill=(0, 0, 1))
            scan = document.new_page()
            bitmap = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 120, 160), False)
            bitmap.clear_with(100)
            scan.insert_image(scan.rect, stream=bitmap.tobytes("png"))
            document.save(self.input / "B columns and scan.pdf")
        run = self.run_pipeline()
        self.assertEqual(run.returncode, 1, run.stderr)
        self.assertIn("FAILED A broken.pdf", run.stderr)
        _, metadata, markdown = self.results()
        expected = ["Left column begins", "images/figure_001.png", "Left column ends",
                    "Right column begins", "Right column ends", "<!-- page: 2 -->",
                    "images/figure_002.png"]
        offsets = [markdown.index(fragment) for fragment in expected]
        self.assertEqual(offsets, sorted(offsets), markdown)
        self.assertTrue(any(warning.get("page") == 2 and warning["code"] == "no_pdf_text"
                            for warning in metadata["warnings"]))


if __name__ == "__main__":
    unittest.main()
