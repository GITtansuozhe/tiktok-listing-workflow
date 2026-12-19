"""Offline checks. Only synthetic in-memory data and disposable workbooks."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from openpyxl import Workbook

SCRIPTS = Path(__file__).resolve().parents[1] / "skills" / "tiktok-listing-workflow" / "scripts"
sys.path.insert(0, str(SCRIPTS))
from check_export import inspect_book
from split_videos import split

HEADER = ["SPU（仅用于区分产品）", "SKU", "产品标题（必填）", "价格",
          "变种主题1", "变种属性值1", "来源1（URL）", "来源2（URL）"]
URL = "https://www.tiktok.com/view/product/"
A = ["P1", "DEMO-A", "示例台灯", 11, "数量", "1", URL + "10001", ""]
B = ["P1", "DEMO-B", "", 15, "数量", "2", "", ""]
C = ["P2", "DEMO-C", "示例笔筒", 9, "颜色", "蓝", "", "https://shop.tiktok.com/us/pdp/demo/10002"]
VIDEOS = [f"https://www.tiktok.com/@demo/video/{i}" for i in range(1, 10)]


class ExportTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / "demo.xlsx"

    def write(self, *rows, extra=False):
        wb = Workbook()
        wb.active.append(HEADER)
        for row in rows:
            wb.active.append(row)
        if extra:
            wb.create_sheet().append(["extra"])
        wb.save(self.path)
        wb.close()
        return self.path

    def test_variant_is_not_product(self):
        result = inspect_book(self.write(A, B, C), ["10001", "10002"], ["DEMO-C", "DEMO-A", "DEMO-B"])
        self.assertEqual((result["product_count"], result["variant_count"]), (2, 3))
        self.assertEqual(result["products"]["10001"]["variants"][1]["options"], [["数量", "2"]])

    def test_wrong_file(self):
        with self.assertRaises(ValueError):
            inspect_book(self.write(C), ["10001"])

    def test_extra_product(self):
        with self.assertRaises(ValueError):
            inspect_book(self.write(A, C), ["10001"])

    def test_missing_sku(self):
        with self.assertRaises(ValueError):
            inspect_book(self.write(A), ["10001"], ["DEMO-A", "DEMO-B"])

    def test_duplicate_sku(self):
        with self.assertRaises(ValueError):
            inspect_book(self.write(A, A), ["10001"])

    def test_long_number_stored_as_text(self):
        key = "1" * 19
        row = list(A)
        row[1] = key
        self.assertTrue(inspect_book(self.write(row), ["10001"], [key])["sku_set_checked"])
        row[1] = int(key)
        with self.assertRaises(ValueError):
            inspect_book(self.write(row), ["10001"])

    def test_unresolved_or_invalid_source(self):
        for link in ["", "https://www.tiktok.com/t/demo/", "https://example.org/view/product/10001",
                     "https://www.tiktok.com/@demo/video/10001"]:
            with self.subTest(link=link), self.assertRaises(ValueError):
                inspect_book(self.write(A[:6] + [link]), ["10001"])

    def test_conflicting_product_for_spu(self):
        with self.assertRaises(ValueError):
            inspect_book(self.write(A, B[:6] + [URL + "10002"]), ["10001", "10002"])

    def test_extra_unresolved_source(self):
        for extra in ["https://www.tiktok.com/t/Demo/", URL + "10003", "https://example.org/item"]:
            with self.subTest(extra=extra), self.assertRaisesRegex(ValueError, "第 2 行"):
                inspect_book(self.write(A[:7] + [extra]), ["10001"], ["DEMO-A"])

    def test_two_urls_in_one_cell(self):
        with self.assertRaisesRegex(ValueError, "第 2 行"):
            inspect_book(self.write(A[:6] + [URL + "10001?ref=demo " + URL + "10002"]), ["10001"])

    def test_same_id_in_two_formats(self):
        other = "https://shop.tiktok.com/us/pdp/demo/10001"
        result = inspect_book(self.write(A[:7] + [other]), ["10001"], ["DEMO-A"])
        self.assertEqual(result["variant_count"], 1)

    def test_no_extra_sheets(self):
        with self.assertRaises(ValueError):
            inspect_book(self.write(A, extra=True), ["10001"])

    def test_formula(self):
        with self.assertRaises(ValueError):
            inspect_book(self.write(A[:3] + ["=1+1"] + A[4:]), ["10001"])

    def test_cli(self):
        args = [sys.executable, str(SCRIPTS / "check_export.py"), str(self.write(A)), "--product-id", "10001"]
        ok = subprocess.run(args, text=True, capture_output=True, check=True)
        self.assertFalse(json.loads(ok.stdout)["sku_set_checked"])
        self.path.write_bytes(b"not a workbook")
        failed = subprocess.run(args, text=True, capture_output=True)
        self.assertEqual(failed.returncode, 2)


class VideoTest(unittest.TestCase):
    def test_one_through_eight(self):
        for n, first in enumerate([1, 2, 3, 4, 5, 3, 4, 4], 1):
            with self.subTest(n=n):
                result = split(VIDEOS[:n])
                self.assertEqual(result["ordinary"], VIDEOS[:first])
                self.assertEqual(result["flexible"], VIDEOS[first:n])

    def test_explicit_override(self):
        self.assertEqual(split(VIDEOS, 5)["flexible"], VIDEOS[5:])

    def test_missing_or_excess(self):
        for urls in [[], [" "], VIDEOS]:
            with self.assertRaises(ValueError):
                split(urls)

    def test_bad_counts(self):
        for n in [-1, 0, 7]:
            with self.assertRaises(ValueError):
                split(VIDEOS[:6], n)

    def test_duplicate_with_tracking(self):
        with self.assertRaises(ValueError):
            split([VIDEOS[0], VIDEOS[0] + "?ref=demo"])

    def test_product_and_joined_links(self):
        for url in [URL + "10001", VIDEOS[1] + VIDEOS[2], "https://example.org/video/3"]:
            with self.assertRaises(ValueError):
                split([url])

    def test_cli_preserves_short_link_case(self):
        short = "https://www.tiktok.com/t/DemoCase/"
        run = subprocess.run([sys.executable, str(SCRIPTS / "split_videos.py")],
                             input=short + "\n", text=True, capture_output=True, check=True)
        self.assertEqual(json.loads(run.stdout), {"ordinary": [short], "flexible": [], "short_links_to_verify": 1})


if __name__ == "__main__":
    unittest.main()
