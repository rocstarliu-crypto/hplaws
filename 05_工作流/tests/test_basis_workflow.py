from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from docx import Document

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

from basis_parser import extract_docx_items  # noqa: E402
import basis_workflow  # noqa: E402
from official_scan_engine import OfficialScanner  # noqa: E402


class BasisParserTests(unittest.TestCase):
    def make_docx(self, directory: Path) -> Path:
        path = directory / "sample.docx"
        doc = Document()
        doc.add_heading("一、法律法规", level=1)
        doc.add_paragraph("目录《中华人民共和国环境保护法》\t2")
        doc.add_paragraph("《中华人民共和国环境保护法》（2014年修订）")
        doc.add_paragraph("HJ 2.2-2018 环境影响评价技术导则 大气环境")
        table = doc.add_table(rows=1, cols=1)
        table.cell(0, 0).text = "GB/T 14848-2017 地下水质量标准"
        doc.save(path)
        return path

    def test_parser_skips_toc_and_reads_table(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            records = extract_docx_items(self.make_docx(Path(temp)))
        self.assertEqual(len(records), 3)
        self.assertTrue(all(record["id"].startswith("BASIS-") for record in records))
        self.assertTrue(any(record["word_location"].get("table_index") == 0 for record in records))
        self.assertTrue(all(record["content_hash"] for record in records))

    def test_parser_id_is_stable(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            path = self.make_docx(Path(temp))
            first = extract_docx_items(path)
            second = extract_docx_items(path)
        self.assertEqual([item["id"] for item in first], [item["id"] for item in second])


class WorkflowSafetyTests(unittest.TestCase):
    def test_candidates_are_grouped_into_readme_sections(self) -> None:
        grouped = basis_workflow.group_candidates(
            [
                {"status": "NEW", "item_id": "new"},
                {"status": "REVISED", "item_id": "revised"},
                {"status": "SUPERSEDES", "item_id": "supersedes"},
                {"status": "REPEALED", "item_id": "repealed"},
                {"status": "CORRIGENDUM", "item_id": "errata"},
                {"status": "UNCERTAIN", "item_id": "uncertain"},
            ]
        )
        self.assertEqual([item["item_id"] for item in grouped["NEW"]], ["new"])
        self.assertEqual(
            [item["item_id"] for item in grouped["UPDATE"]], ["revised", "supersedes"]
        )
        self.assertEqual([item["item_id"] for item in grouped["REPEALED"]], ["repealed"])
        self.assertEqual([item["item_id"] for item in grouped["CORRIGENDUM"]], ["errata"])
        self.assertEqual([item["item_id"] for item in grouped["UNCERTAIN"]], ["uncertain"])

    def test_topic_scan_requires_scope(self) -> None:
        with self.assertRaises(SystemExit):
            basis_workflow.scan("topic")

    def test_current_word_requires_exact_name(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            directory = Path(temp)
            Document().save(directory / "候选.docx")
            with mock.patch.object(basis_workflow, "BASELINE_DIR", directory):
                with self.assertRaises(FileNotFoundError):
                    basis_workflow.current_word()

    def test_scanner_is_explicitly_not_ready(self) -> None:
        source_file = Path(__file__).resolve().parents[1] / "sources.yml"
        scanner = OfficialScanner(source_file)
        result = scanner.scan([])
        self.assertEqual(result, [])
        self.assertFalse(scanner.last_run["ready"])
        self.assertEqual(scanner.last_run["reason"], "OFFICIAL_ADAPTERS_NOT_IMPLEMENTED")

    def test_blocked_scan_does_not_advance_cursor(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            baseline_dir = root / "00_基准库"
            baseline_dir.mkdir()
            current = baseline_dir / basis_workflow.CURRENT_NAME
            doc = Document()
            doc.add_heading("一、法律法规", level=1)
            doc.add_paragraph("《中华人民共和国环境保护法》")
            doc.save(current)

            state_path = root / "04_状态" / "state.json"
            state_path.parent.mkdir()
            state_path.write_text(
                json.dumps({"schema_version": "1.1", "last_incremental_scan_at": "old"}),
                encoding="utf-8",
            )
            with mock.patch.multiple(
                basis_workflow,
                ROOT=root,
                STATE=state_path,
                BASELINE_DIR=baseline_dir,
                REVIEW_DIR=root / "01_待审核",
                SOURCES_FILE=Path(__file__).resolve().parents[1] / "sources.yml",
            ):
                basis_workflow.scan("incremental")
            updated = json.loads(state_path.read_text(encoding="utf-8"))
            self.assertEqual(updated["last_incremental_scan_at"], "old")
            self.assertEqual(updated["last_scan_status"], "BLOCKED_NO_EVIDENCE")
            self.assertIsNone(updated["pending_batch"])


if __name__ == "__main__":
    unittest.main()
