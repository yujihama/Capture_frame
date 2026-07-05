"""赤枠アノテーションの安定性・精度に関わる純粋ロジックのユニットテスト。

LLM呼び出しを伴わない幾何・画像処理ヘルパーのみを対象とする。
実行方法: python -m unittest discover -s tests -v
"""
import base64
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from PIL import Image, ImageDraw

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.capture_poc import (  # noqa: E402
    FindPhraseBoundingBoxesOutput,
    _box_foreground_ratio,
    _clamp_box,
    _compute_detection_scale,
    _consensus_matches,
    _draw_red_boxes_on_image,
    _is_evidence_request,
    _median_box,
    _scale_box_coords,
    _snap_box_to_foreground_text,
    llm_find_phrase_bounding_boxes,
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


class ComputeDetectionScaleTest(unittest.TestCase):
    def test_downscale_when_long_side_exceeds_limit(self):
        self.assertEqual(_compute_detection_scale(3000, 2000, 1500), (1500, 1000))

    def test_no_resize_when_within_limit(self):
        self.assertEqual(_compute_detection_scale(1200, 800, 1536), (1200, 800))

    def test_no_resize_when_exactly_at_limit(self):
        self.assertEqual(_compute_detection_scale(1536, 900, 1536), (1536, 900))

    def test_disabled_when_max_long_side_is_zero_or_negative(self):
        self.assertEqual(_compute_detection_scale(5000, 3000, 0), (5000, 3000))
        self.assertEqual(_compute_detection_scale(5000, 3000, -10), (5000, 3000))

    def test_aspect_ratio_is_preserved_for_portrait_image(self):
        new_w, new_h = _compute_detection_scale(2000, 4000, 1500)
        self.assertEqual(new_h, 1500)
        self.assertAlmostEqual(new_w / new_h, 2000 / 4000, places=2)

    def test_never_upscales_small_images(self):
        self.assertEqual(_compute_detection_scale(500, 300, 1536), (500, 300))


class ScaleBoxCoordsTest(unittest.TestCase):
    def test_scale_up_basic(self):
        box = {"x1": 100, "y1": 50, "x2": 300, "y2": 200}
        scaled = _scale_box_coords(box, 2.0, 2.0)
        self.assertEqual(scaled, {"x1": 200, "y1": 100, "x2": 600, "y2": 400})

    def test_per_axis_scale_factors(self):
        box = {"x1": 100, "y1": 100, "x2": 200, "y2": 200}
        scaled = _scale_box_coords(box, 2.0, 3.0)
        self.assertEqual(scaled, {"x1": 200, "y1": 300, "x2": 400, "y2": 600})

    def test_round_trip_within_one_pixel(self):
        original = {"x1": 137, "y1": 241, "x2": 985, "y2": 733}
        width, height = 3000, 2000
        resized_w, resized_h = _compute_detection_scale(width, height, 1500)
        sx_down = resized_w / width
        sy_down = resized_h / height
        down = _scale_box_coords(original, sx_down, sy_down)
        sx_up = width / resized_w
        sy_up = height / resized_h
        back = _scale_box_coords(down, sx_up, sy_up)
        for key in ("x1", "y1", "x2", "y2"):
            self.assertLessEqual(abs(back[key] - original[key]), 1)


class LlmFindPhraseBoundingBoxesScalingTest(unittest.TestCase):
    """入力解像度正規化: LLMに送る画像の縮小と、回答boxの元画像座標へのスケールバックを検証する。"""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)

    def _make_image(self, name, size):
        path = self.dir / name
        Image.new("RGB", size, (255, 255, 255)).save(path, format="PNG")
        return path

    @staticmethod
    def _decode_image_url_size(data_url):
        _, b64data = data_url.split(",", 1)
        raw = base64.b64decode(b64data)
        with Image.open(io.BytesIO(raw)) as im:
            return im.size

    @staticmethod
    def _image_contents(messages):
        content = messages[0].content
        return [item for item in content if isinstance(item, dict) and item.get("type") == "image_url"]

    def test_large_image_is_downscaled_and_box_is_scaled_back(self):
        image_path = self._make_image("large.png", (3000, 2000))
        mock_output = FindPhraseBoundingBoxesOutput(
            contains=True,
            matches=[
                {
                    "phrase": "total amount",
                    "box": {"x1": 100, "y1": 100, "x2": 300, "y2": 200},
                    "reason": "found",
                    "evidence_role": "direct_value",
                    "confidence": "high",
                }
            ],
        )
        with patch("src.capture_poc._invoke_structured_output", return_value=mock_output) as mock_invoke:
            result = llm_find_phrase_bounding_boxes(
                llm=object(),
                image_path=image_path,
                target_phrases=["total amount"],
                use_candidate_guides=False,
                max_long_side=1500,
            )

        # モックに渡された画像（Image1, Image2どちらも）が縮小後サイズ(長辺1500)であること
        messages = mock_invoke.call_args[0][2]
        image_contents = self._image_contents(messages)
        self.assertEqual(len(image_contents), 2)
        for item in image_contents:
            self.assertEqual(self._decode_image_url_size(item["image_url"]["url"]), (1500, 1000))

        # 縮小画像がwork dirに保存されていること
        work_dir = image_path.parent / ".capture_frame_work"
        scaled_path = work_dir / f"{image_path.stem}__llm_scaled.png"
        self.assertTrue(scaled_path.exists())
        with Image.open(scaled_path) as im:
            self.assertEqual(im.size, (1500, 1000))

        # スケールメタ情報が書き出されていること
        meta_path = work_dir / f"{image_path.stem}__llm_scale_meta.json"
        self.assertTrue(meta_path.exists())
        meta = json.loads(meta_path.read_text(encoding="utf-8"))
        self.assertEqual(meta["original_width"], 3000)
        self.assertEqual(meta["original_height"], 2000)
        self.assertEqual(meta["resized_width"], 1500)
        self.assertEqual(meta["resized_height"], 1000)
        self.assertAlmostEqual(meta["sx"], 2.0)
        self.assertAlmostEqual(meta["sy"], 2.0)

        # モックが縮小座標系で返したboxが、元画像座標系へ正しくスケールバックされていること
        box = result["matches"][0]["box"]
        self.assertEqual(box, {"x1": 200, "y1": 200, "x2": 600, "y2": 400})

    def test_small_image_is_not_resized_or_rescaled(self):
        image_path = self._make_image("small.png", (800, 600))
        mock_output = FindPhraseBoundingBoxesOutput(
            contains=True,
            matches=[
                {
                    "phrase": "total amount",
                    "box": {"x1": 50, "y1": 60, "x2": 150, "y2": 160},
                    "reason": "found",
                    "evidence_role": "direct_value",
                    "confidence": "high",
                }
            ],
        )
        with patch("src.capture_poc._invoke_structured_output", return_value=mock_output) as mock_invoke:
            result = llm_find_phrase_bounding_boxes(
                llm=object(),
                image_path=image_path,
                target_phrases=["total amount"],
                use_candidate_guides=False,
                max_long_side=1500,
            )

        messages = mock_invoke.call_args[0][2]
        for item in self._image_contents(messages):
            self.assertEqual(self._decode_image_url_size(item["image_url"]["url"]), (800, 600))

        work_dir = image_path.parent / ".capture_frame_work"
        self.assertFalse((work_dir / f"{image_path.stem}__llm_scaled.png").exists())
        self.assertFalse((work_dir / f"{image_path.stem}__llm_scale_meta.json").exists())

        box = result["matches"][0]["box"]
        self.assertEqual(box, {"x1": 50, "y1": 60, "x2": 150, "y2": 160})


if __name__ == "__main__":
    unittest.main()
