"""使用合成数据检查核对记录的排版和数值。"""
import unittest
from pathlib import Path
from unicodedata import normalize

from enhance import Source, Target, emit_report


class Pages:
    def __len__(self):
        return 3

    def get_toc(self):
        return []


def image(before, after, *, original=None, state="恢复分辨率",
          name="figure.png", frame=(216, 144)):
    source = Source(name, (), after, frame, original or after, None, 0, 0) if after else None
    return Target(12, 2, before, frame, None, 0, 0, source, .982 if source else 0, state)


def report(*items):
    _, text = emit_report(Path("demo.pdf"), Path("demo.docx"), "", "", None,
                          Pages(), {}, [], list(items), [], 0)
    return text


class ImageReportTest(unittest.TestCase):
    def test_columns_across_name_lengths_and_crop(self):
        text = report(image((600, 400), (1200, 800), original=(1200, 999)),
                      image((70, 32), (12345, 1024), name="图" * 35 + ".jpg"))
        self.assertNotIn("\t", text)
        rows = [line for line in text.splitlines() if line.startswith(
            ("  输入像素", "  输出像素", "  原稿全图", "  原稿可见"))]
        self.assertEqual(len(rows), 8)
        self.assertEqual(len({row.index("×") for row in rows}), 1)
        self.assertEqual(len({row.index(" PPI") for row in rows[:2]}), 1)
        self.assertIn("　　６００　×　　４００", rows[0])
        self.assertIn("１２００　×　　９９９", rows[2])
        self.assertIn("已裁剪", rows[3])
        self.assertIn("200.0 PPI", rows[0])
        self.assertIn("400.0 PPI", rows[1])
        self.assertIn("横向 PPI  2.00 倍（+100.0%）    总像素  4.00 倍（+300.0%）", text)

    def test_skipped_candidate_never_counts_as_output(self):
        text = report(image((505, 302), (1010, 604), state="跳过 · 存在差异"),
                      image((320, 240), None, state="跳过 · 无法匹配"))
        self.assertIn("输出像素 505 × 302", " ".join(normalize("NFKC", text).split()))
        self.assertIn("候选图，未采用", text)
        self.assertIn("未确认匹配", text)
        self.assertEqual(text.count("1.00 倍（不变）"), 4)
        self.assertIn("增加 0 张，持平 2 张，减少 0 张", text)

    def test_same_size_and_height_only(self):
        text = report(image((600, 400), (600, 400), state="恢复同尺寸原图"),
                      image((600, 400), (600, 400), state="已与原图一致"),
                      image((600, 400), (600, 500)))
        self.assertIn("增加 1 张，持平 2 张，减少 0 张", text)
        self.assertEqual(text.count("横向 PPI  1.00 倍（不变）"), 3)
        self.assertEqual(text.count("总像素  1.00 倍（不变）"), 2)
        self.assertIn("总像素  1.25 倍（+25.0%）", text)

    def test_change_uses_original_dimensions_before_rounding(self):
        text = report(image((55, 30), (66, 48), frame=(4000, 2200)))
        self.assertIn("横向 PPI  1.20 倍（+20.0%）", text)
        self.assertIn("总像素  1.92 倍（+92.0%）", text)
        tiny = report(image((10000, 100), (10001, 100)))
        self.assertIn("1.0001 倍（+0.01%）", tiny)
        self.assertNotIn("不变", tiny)

    def test_no_width_or_no_images(self):
        text = report(image((300, 200), (600, 400), frame=(0, 0)))
        self.assertIn("横向 PPI  无法计算", text)
        self.assertIn("总像素  4.00 倍", text)
        self.assertNotIn("插图核对明细", report())
