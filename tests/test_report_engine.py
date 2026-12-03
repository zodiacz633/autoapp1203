import unittest
from io import BytesIO
from pathlib import Path
import tempfile

import pandas as pd
from docx import Document
from openpyxl import load_workbook

from report_engine import analyze, build_excel, build_word, filter_data, load_sources, save_bytes_without_overwrite


def workbook_bytes(frame: pd.DataFrame) -> bytes:
    output = BytesIO()
    frame.to_excel(output, index=False)
    return output.getvalue()


class ReportEngineTests(unittest.TestCase):
    def setUp(self) -> None:
        self.frame = pd.DataFrame(
            [
                ["2026-01-01", "L1", "P1", 100, 90, 2, 10],
                ["2026-01-01", "L2", "P2", 100, 110, 1, 5],
            ],
            columns=["일자", "생산라인", "품목", "계획수량", "생산수량", "불량수량", "정지시간(분)"],
        )

    def test_weighted_totals_and_zero_denominators(self) -> None:
        weighted_frame = pd.DataFrame(
            [
                ["2026-01-01", "L1", "P1", 100, 50, 5, 0],
                ["2026-01-02", "L2", "P2", 900, 900, 0, 0],
            ],
            columns=self.frame.columns,
        )
        data, issues, _ = load_sources([("a.xlsx", workbook_bytes(weighted_frame))])
        result = analyze(data, 100, 2)
        self.assertAlmostEqual(result["totals"]["달성률(%)"], 95.0)
        self.assertAlmostEqual(result["totals"]["불량률(%)"], 0.526315789, places=6)
        self.assertEqual(result["totals"]["양품수량"], 945)
        empty_result = analyze(data.iloc[0:0])
        self.assertEqual(empty_result["totals"]["달성률(%)"], 0)
        self.assertEqual(empty_result["totals"]["불량률(%)"], 0)

    def test_filter_conditions_drive_analysis_totals(self) -> None:
        data, _, _ = load_sources([("a.xlsx", workbook_bytes(self.frame))])
        filtered = filter_data(data, pd.Timestamp("2026-01-01").date(), pd.Timestamp("2026-01-01").date(), ["L1"], ["P1"])
        result = analyze(filtered)
        self.assertEqual(len(filtered), 1)
        self.assertEqual(result["totals"]["계획수량"], 100)
        self.assertEqual(result["totals"]["생산수량"], 90)
        template = Path(__file__).resolve().parents[1] / "templates" / "report_template.docx"
        document = Document(BytesIO(build_word(result, template_path=template)))
        report_text = "\n".join(paragraph.text for paragraph in document.paragraphs)
        self.assertIn("생산 90개", report_text)
        summary = load_workbook(BytesIO(build_excel(result)), read_only=True)["종합 요약"]
        self.assertEqual(summary["B5"].value, 100)
        self.assertEqual(summary["B6"].value, 90)

    def test_duplicate_and_invalid_rows_are_reported_and_excluded(self) -> None:
        frame = pd.concat(
            [
                self.frame.iloc[[0]],
                self.frame.iloc[[0]],
                pd.DataFrame([["2026-01-02", "L1", "P1", 10, 4, 5, 0]], columns=self.frame.columns),
            ],
            ignore_index=True,
        )
        data, issues, _ = load_sources([("a.xlsx", workbook_bytes(frame))])
        self.assertEqual(len(data), 1)
        self.assertEqual(len(issues), 2)

    def test_multiple_files_and_output_formats(self) -> None:
        data, issues, names = load_sources(
            [("a.xlsx", workbook_bytes(self.frame.iloc[[0]])), ("b.xlsx", workbook_bytes(self.frame.iloc[[1]]))]
        )
        self.assertEqual(len(names), 2)
        self.assertEqual(len(data), 2)
        result = analyze(data)
        template = Path(__file__).resolve().parents[1] / "templates" / "report_template.docx"
        word = build_word(result, issues, template)
        document = Document(BytesIO(word))
        self.assertTrue(any("생산실적 분석 보고서" in paragraph.text for paragraph in document.paragraphs))
        self.assertFalse(any("{{" in paragraph.text for paragraph in document.paragraphs))
        self.assertGreaterEqual(len(document.tables), 3)
        self.assertGreaterEqual(len(document.inline_shapes), 1)
        excel = load_workbook(BytesIO(build_excel(result, issues)), read_only=True)
        self.assertEqual(
            excel.sheetnames,
            ["종합 요약", "통합 생산실적", "생산라인별 분석", "제품별 분석", "날짜별 분석", "이상 항목 및 데이터 검증 결과"],
        )
        self.assertEqual(excel["종합 요약"]["A2"].value, "항목")

    def test_missing_columns_file_is_reported_when_valid_file_exists(self) -> None:
        invalid = workbook_bytes(pd.DataFrame({"날짜": ["2026-01-01"]}))
        data, issues, names = load_sources([("bad.xlsx", invalid), ("good.xlsx", workbook_bytes(self.frame))])
        self.assertEqual(len(data), 2)
        self.assertEqual(names, ["good.xlsx"])
        self.assertIn("필수 열", set(issues["항목"]))

    def test_malformed_numeric_rows_are_excluded_and_reported(self) -> None:
        frame = pd.DataFrame(
            [
                ["2026-01-01", "L1", "P1", "not-a-number", 10, 0, 0],
                ["2026-01-02", "L2", "P2", 10, 8, 0, -1],
            ],
            columns=self.frame.columns,
        )
        data, issues, _ = load_sources([("bad-values.xlsx", workbook_bytes(frame))])
        self.assertTrue(data.empty)
        self.assertEqual(len(issues), 2)
        self.assertIn("계획수량", set(issues["항목"]))
        self.assertIn("수량/시간", set(issues["항목"]))

    def test_unreadable_file_is_reported_without_discarding_valid_file(self) -> None:
        data, issues, names = load_sources([("broken.xlsx", b"not an excel workbook"), ("good.xlsx", workbook_bytes(self.frame))])
        self.assertEqual(len(data), 2)
        self.assertEqual(names, ["good.xlsx"])
        self.assertIn("파일", set(issues["항목"]))

    def test_saved_files_are_timestamped_and_never_overwritten(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            first = save_bytes_without_overwrite(Path(temp_dir), "report", ".docx", b"first")
            second = save_bytes_without_overwrite(Path(temp_dir), "report", ".docx", b"second")
            self.assertNotEqual(first, second)
            self.assertEqual(first.read_bytes(), b"first")
            self.assertEqual(second.read_bytes(), b"second")
            self.assertRegex(first.name, r"report_\d{8}_\d{6}(?:_\d+)?\.docx")


if __name__ == "__main__":
    unittest.main()
