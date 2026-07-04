"""赤枠アノテーションの安定性・精度に関わる純粋ロジックのユニットテスト。

LLM呼び出しを伴わない幾何・画像処理ヘルパーのみを対象とする。
実行方法: python -m unittest discover -s tests -v
"""
import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image, ImageDraw

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.capture_poc import (  # noqa: E402
    _box_foreground_ratio,
    _clamp_box,
    _consensus_matches,
    _draw_red_boxes_on_image,
    _is_evidence_request,
    _median_box,
    _snap_box_to_foreground_text,
)


class ClampBoxTest(unittest.TestCase):
    def test_normal_box_is_preserved(self):
        box = {"x1": 100, "y1": 50, "x2": 300, "y2": 120}
        self.assertEqual(_clamp_box(box, 1000, 800), box)

    def test_swapped_coordinates_are_normalized(self):
        result = _clamp_box({"x1": 300, "y1": 120, "x2": 100, "y2": 50}, 1000, 800)
        self.assertEqual(result, {"x1": 100, "y1": 50, "x2": 300, "y2": 120})

    def test_tiny_box_is_expanded_instead_of_dropped(self):
        result = _clamp_box({"x1": 100, "y1": 100, "x2": 101, "y2": 101}, 1000, 800)
        self.assertIsNotNone(result)
        self.assertGreaterEqual(result["x2"] - result["x1"], 8)
        self.assertGreaterEqual(result["y2"] - result["y1"], 8)
        # 中心はほぼ維持される
        self.assertAlmostEqual((result["x1"] + result["x2"]) / 2, 100.5, delta=1.0)
        self.assertAlmostEqual((result["y1"] + result["y2"]) / 2, 100.5, delta=1.0)

    def test_tiny_box_near_edge_stays_in_bounds(self):
        result = _clamp_box({"x1": 0, "y1": 0, "x2": 1, "y2": 1}, 1000, 800)
        self.assertIsNotNone(result)
        self.assertGreaterEqual(result["x1"], 0)
        self.assertGreaterEqual(result["y1"], 0)
        self.assertGreaterEqual(result["x2"] - result["x1"], 8)

    def test_box_entirely_outside_image_is_rejected(self):
        self.assertIsNone(_clamp_box({"x1": 5000, "y1": 100, "x2": 6000, "y2": 200}, 1000, 800))
        self.assertIsNone(_clamp_box({"x1": 100, "y1": 900, "x2": 200, "y2": 950}, 1000, 800))
        self.assertIsNone(_clamp_box({"x1": -300, "y1": 100, "x2": -100, "y2": 200}, 1000, 800))

    def test_partially_outside_box_is_clamped(self):
        result = _clamp_box({"x1": -50, "y1": 100, "x2": 200, "y2": 300}, 1000, 800)
        self.assertEqual(result, {"x1": 0, "y1": 100, "x2": 200, "y2": 300})

    def test_non_numeric_values_are_coerced(self):
        result = _clamp_box({"x1": "100", "y1": "50.4", "x2": "300", "y2": "120"}, 1000, 800)
        self.assertEqual(result, {"x1": 100, "y1": 50, "x2": 300, "y2": 120})


class EvidenceRequestMarkerTest(unittest.TestCase):
    def test_japanese_markers_match(self):
        # 以前は文字化けした比較文字列のため「根拠」「内訳」が一致しなかった
        self.assertTrue(_is_evidence_request("金額の算出根拠", ""))
        self.assertTrue(_is_evidence_request("費用の内訳", ""))
        self.assertTrue(_is_evidence_request("", "amount basis: table"))

    def test_unrelated_phrase_does_not_match(self):
        self.assertFalse(_is_evidence_request("請求日", "invoice date"))


class ConsensusMatchesTest(unittest.TestCase):
    def _match(self, phrase, x1, y1, x2, y2):
        return {"phrase": phrase, "box": {"x1": x1, "y1": y1, "x2": x2, "y2": y2}, "reason": "r"}

    def test_median_box(self):
        boxes = [
            {"x1": 100, "y1": 100, "x2": 200, "y2": 200},
            {"x1": 110, "y1": 90, "x2": 210, "y2": 190},
            {"x1": 90, "y1": 110, "x2": 190, "y2": 210},
        ]
        self.assertEqual(_median_box(boxes), {"x1": 100, "y1": 100, "x2": 200, "y2": 200})

    def test_majority_cluster_uses_median_coordinates(self):
        samples = [
            [self._match("date", 100, 100, 200, 150)],
            [self._match("date", 110, 105, 205, 155)],
            [self._match("date", 700, 600, 800, 650)],  # 外れ値サンプル
        ]
        result = _consensus_matches(samples, width=1000, height=800)
        self.assertEqual(len(result), 1)
        self.assertEqual(result[0]["box"], {"x1": 105, "y1": 102, "x2": 202, "y2": 152})

    def test_minority_only_detection_is_dropped(self):
        samples = [
            [self._match("date", 100, 100, 200, 150), self._match("total", 500, 500, 600, 550)],
            [self._match("date", 100, 100, 200, 150)],
            [self._match("date", 100, 100, 200, 150)],
        ]
        result = _consensus_matches(samples, width=1000, height=800)
        phrases = [m["phrase"] for m in result]
        self.assertEqual(phrases, ["date"])

    def test_no_majority_falls_back_to_first_sample(self):
        samples = [
            [self._match("date", 100, 100, 200, 150)],
            [self._match("date", 700, 600, 800, 650)],
            [self._match("date", 400, 300, 500, 350)],
        ]
        result = _consensus_matches(samples, width=1000, height=800)
        self.assertEqual(len(result), 1)
        self.assertEqual(result[0]["box"]["x1"], 100)

    def test_single_sample_is_passthrough(self):
        samples = [[self._match("date", 100, 100, 200, 150)]]
        self.assertEqual(_consensus_matches(samples, width=1000, height=800), samples[0])

    def test_empty_samples(self):
        self.assertEqual(_consensus_matches([], width=1000, height=800), [])


class ForegroundRatioTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)

    def _make_image(self, name, draw_fn=None, size=(600, 400), background=(255, 255, 255)):
        im = Image.new("RGB", size, background)
        if draw_fn is not None:
            draw_fn(ImageDraw.Draw(im))
        path = self.dir / name
        im.save(path, format="PNG")
        return path

    def test_blank_region_has_zero_ratio(self):
        path = self._make_image("blank.png")
        ratio = _box_foreground_ratio(path, {"x1": 100, "y1": 100, "x2": 300, "y2": 200})
        self.assertLess(ratio, 0.003)

    def test_text_like_region_has_positive_ratio(self):
        path = self._make_image(
            "text.png",
            lambda d: d.rectangle([120, 140, 280, 160], fill=(0, 0, 0)),
        )
        ratio = _box_foreground_ratio(path, {"x1": 100, "y1": 100, "x2": 300, "y2": 200})
        self.assertGreater(ratio, 0.003)


class SnapToForegroundTextTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)

    def _snap_test(self, background, ink, name):
        width, height = 800, 600
        im = Image.new("RGB", (width, height), background)
        draw = ImageDraw.Draw(im)
        # テキスト行に見立てた矩形の列
        for x in range(200, 480, 40):
            draw.rectangle([x, 300, x + 25, 322], fill=ink)
        path = self.dir / name
        im.save(path, format="PNG")

        # 実際のテキスト行から少し上にずれたボックスをスナップさせる
        box = {"x1": 210, "y1": 240, "x2": 470, "y2": 280}
        snapped = _snap_box_to_foreground_text(path, box, width, height)
        self.assertLessEqual(snapped["y1"], 300)
        self.assertGreaterEqual(snapped["y2"], 322)
        self.assertLessEqual(snapped["x1"], 200 + 3)
        self.assertGreaterEqual(snapped["x2"], 480 - 40 + 25 - 3)

    def test_dark_text_on_light_background(self):
        self._snap_test(background=(255, 255, 255), ink=(20, 20, 20), name="light.png")

    def test_light_text_on_dark_background(self):
        # 以前は固定閾値(<185)のため暗背景では背景全体が前景扱いになっていた
        self._snap_test(background=(30, 30, 30), ink=(240, 240, 240), name="dark.png")


class DrawRedBoxesTest(unittest.TestCase):
    def test_draw_preserves_image_size_and_runs(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "img.png"
            Image.new("RGB", (500, 400), (255, 255, 255)).save(path, format="PNG")
            boxes = [{"x1": 50, "y1": 50, "x2": 200, "y2": 150}]
            out = _draw_red_boxes_on_image(path, boxes, annotations=["テスト"])
            self.assertEqual(out.size, (500, 400))


if __name__ == "__main__":
    unittest.main()
