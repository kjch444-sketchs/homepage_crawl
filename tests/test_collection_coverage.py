import shutil
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook
from playwright.sync_api import Error as PlaywrightError

import mvno_combined_edge_v56 as crawler
import mvno_history as history
import mvno_notify as notify
from mvno_price_analysis import failed_providers


def row(provider, name="fixture", fee="5000"):
    return dict(zip(crawler.COLUMNS, [
        provider, name, "기본제공", "기본제공", "95GB", "LG U+", "5G",
        fee, "7", "35000", "후불", "홈페이지",
    ]))


class CollectionCoverageTests(unittest.TestCase):
    def tearDown(self):
        crawler.COLLECTION_FAILURES.clear()

    def test_sugar_outage_is_bounded_and_captures_network_reason(self):
        page = Mock()
        attempts = []

        def goto(url, **kwargs):
            if url == "about:blank":
                return None
            attempts.append(url.rsplit("=", 1)[-1])
            raise PlaywrightError("Page.goto: net::ERR_CONNECTION_TIMED_OUT")

        page.goto.side_effect = goto
        with self.assertRaisesRegex(RuntimeError, "연속 2개"):
            crawler.crawl_sugar(page)
        self.assertEqual(attempts, ["T012"] * 3 + ["T016"] * 3)
        self.assertIn("ERR_CONNECTION_TIMED_OUT", crawler.COLLECTION_FAILURES["슈가모바일"])

    def test_sugar_transient_failure_then_success_still_checks_all_codes(self):
        page = Mock()
        seen = []
        card = Mock()
        card.inner_text.return_value = "요금제 카드"
        page.locator.return_value.all.return_value = [card]

        def goto(url, **kwargs):
            if url == "about:blank":
                return None
            code = url.rsplit("=", 1)[-1]
            seen.append(code)
            if code == "T012":
                return SimpleNamespace(status=503 if seen.count(code) == 1 else 200)
            return SimpleNamespace(status=404)

        page.goto.side_effect = goto
        found = list(crawler.type_pages(page, "슈가모바일", crawler.SUGAR_URLS, ".card_list_item", stop_on_outage=True))
        self.assertEqual(found, [crawler.SUGAR_URLS[0]])
        self.assertEqual(set(seen), set(crawler.TYPE_CODES))
        self.assertNotIn("슈가모바일", crawler.COLLECTION_FAILURES)

    def test_provider_failure_discards_partial_and_does_not_stop_later_provider(self):
        def failed_eyes(page, batch):
            batch.append(row("아이즈비전"))
            raise RuntimeError("10/13페이지 로딩 실패")

        context = Mock()
        context.__enter__ = Mock(return_value=context)
        context.__exit__ = Mock(return_value=False)
        browser = Mock()
        browser.new_context.return_value = context
        playwright = Mock()
        playwright.__enter__ = Mock(return_value=playwright)
        playwright.__exit__ = Mock(return_value=False)
        playwright.chromium.launch.return_value = browser

        good = {"crawl_freet": Mock(return_value=[row("프리티")]),
                "crawl_toss": Mock(return_value=[row("토스모바일")])}
        others = "mobing asia siwol eyagi kg easy chance mona ajd amobile joytel shake".split()
        with patch.multiple(crawler, sync_playwright=lambda: playwright, edge_path=lambda: "edge",
                            crawl_sugar=Mock(side_effect=RuntimeError("슈가 0건")),
                            crawl_tplus=Mock(side_effect=RuntimeError("KCT 목록 없음")),
                            crawl_eyes=failed_eyes, crawl_ins=lambda page, batch: batch.append(row("인스모바일")), **good,
                            **{f"crawl_{name}": Mock(return_value=[row(name)]) for name in others}):
            rows = crawler.crawl_all()
        self.assertEqual(len(rows), 15)
        self.assertEqual(set(crawler.COLLECTION_FAILURES), {"슈가모바일", "아이즈비전", "KCT"})
        self.assertNotIn("아이즈비전", {item["사업자"] for item in rows})
        good["crawl_toss"].assert_called_once()
        self.assertEqual(browser.new_context.call_count, 18)

    def test_report_retains_normal_baseline_and_excludes_unavailable_minimums(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            archive = root / "history"
            archive.mkdir()
            for name in ("latest.xlsx", "runs.csv"):
                shutil.copyfile(Path("history") / name, archive / name)
            original = {name: (archive / name).read_bytes() for name in ("latest.xlsx", "runs.csv")}
            report = root / "result.xlsx"
            previous = root / "comparison.xlsx"
            crawler.COLLECTION_FAILURES.update({"슈가모바일": "과거 오류"})
            crawler.write_report([row("프리티", fee="9000"), row("KCT", fee="4000")],
                                 crawler.TEMPLATE_FILE, None, previous)
            crawler.COLLECTION_FAILURES.clear()
            crawler.COLLECTION_FAILURES.update({"KCT": "목록 없음", "아이즈비전": "10/13 실패"})
            crawler.write_report(
                [row("프리티", fee="5900"), row("KCT", fee="100"), row("슈가모바일", fee="4500")],
                crawler.TEMPLATE_FILE, previous, report,
            )
            with_report = load_workbook(report)
            try:
                changes = list(with_report["전일 대비 변동"].values)[1:]
                self.assertEqual(len(changes), 1)
                self.assertEqual(changes[0][:2], ("월요금변경", "프리티"))
                self.assertEqual(failed_providers(with_report), {"KCT", "아이즈비전"})
                sheet = with_report["홈페이지"]
                self.assertIsNotNone(sheet["M2"].value)
                self.assertTrue(any(sheet.cell(2, col).data_type == "f" for col in range(15, 19)))
            finally:
                with_report.close()

            history.record(report, "20261214_204200", "123_1", "https://example.com/run", archive, root)
            for name, before in original.items():
                self.assertEqual((archive / name).read_bytes(), before)
            self.assertTrue((archive / "last_incomplete.json").exists())
            self.assertFalse(list(archive.rglob("mvno_combined_plans_*.xlsx")))
            lowest, partial = notify.lowest_price_rows(report)
            self.assertTrue(partial)
            self.assertTrue(any(item[-1] == 4500 for item in lowest))
            self.assertFalse(any(item[-1] == 100 for item in lowest))
            sections = notify.guide_sections(report)
            for rendered in (notify.email_body(sections, report, "result.xlsx"),
                             "\n".join(notify.telegram_messages(sections, report))):
                self.assertIn("미집계 사업자: KCT, 아이즈비전", rendered)
                self.assertIn("수집 완료분", rendered)

            crawler.COLLECTION_FAILURES.clear()
            crawler.write_report([row("프리티", fee="5900")], crawler.TEMPLATE_FILE, None, report)
            self.assertNotIn("미집계 사업자", notify.email_body(notify.guide_sections(report), report, "result.xlsx"))
            history.record(report, "20261215_071200", "124_1", "https://example.com/next", archive, root)
            self.assertNotEqual((archive / "latest.xlsx").read_bytes(), original["latest.xlsx"])
            self.assertIn("124_1", (archive / "runs.csv").read_text(encoding="utf-8-sig"))

    def test_raw_partial_cannot_be_replayed_as_regular_report(self):
        with tempfile.TemporaryDirectory() as directory:
            partial = Path(directory) / "partial.xlsx"
            book = Workbook()
            book.active.title = "부분수집"
            book.active.append(crawler.COLUMNS)
            book.save(partial)
            book.close()
            with self.assertRaisesRegex(ValueError, "부분수집"):
                crawler.sheet_rows(partial)


if __name__ == "__main__":
    unittest.main()
