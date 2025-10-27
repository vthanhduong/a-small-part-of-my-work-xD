import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import cv2
import numpy as np

import app.services.image_extractor as image_extractor
from app.services.image_extractor import PageImage


class DummyScalar:
    def __init__(self, value: float) -> None:
        self._value = value

    def item(self) -> float:
        return float(self._value)


class DummyCoords:
    def __init__(self, coords) -> None:
        self._coords = [float(c) for c in coords]

    def __getitem__(self, index: int):
        if index == 0:
            return self
        raise IndexError(index)

    def cpu(self):
        return self

    def numpy(self):
        return self

    def tolist(self):
        return list(self._coords)


class DummyBox:
    def __init__(self, coords, conf: float = 0.9, cls_id: int = 0) -> None:
        self.conf = DummyScalar(conf)
        self.cls = DummyScalar(cls_id)
        self.xyxy = DummyCoords(coords)


class DummyResult:
    def __init__(self, boxes, names=None) -> None:
        self.boxes = boxes
        self.names = names or {0: "image"}


class DummyModel:
    def __init__(self) -> None:
        self.results = []

    def predict(self, source, verbose=False):  # pragma: no cover - behavior validated via tests
        return self.results


class ImageExtractorTestCase(unittest.TestCase):
    def setUp(self) -> None:
        image_extractor._load_model.cache_clear()

    def _create_page(self, directory: Path) -> PageImage:
        image_path = directory / "page.png"
        dummy_image = np.zeros((800, 600, 3), dtype=np.uint8)
        cv2.imwrite(image_path.as_posix(), dummy_image)
        return PageImage(
            page_index=0,
            image_path=image_path,
            width_px=600,
            height_px=800,
            width_pt=595.0,
            height_pt=842.0,
        )

    def test_large_regions_are_skipped(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_path = Path(tmpdir)
            page = self._create_page(tmp_path)
            crops_dir = tmp_path / "crops"

            dummy_model = DummyModel()
            dummy_model.results = [DummyResult([DummyBox((0, 0, 500, 700))])]

            with patch.object(image_extractor, "_load_model", return_value=dummy_model):
                regions = image_extractor.detect_regions(
                    [page],
                    crop_dir=crops_dir,
                    confidence_threshold=0.1,
                )

            self.assertEqual(len(regions), 0)
            self.assertFalse(crops_dir.exists() and any(crops_dir.iterdir()))

    def test_smaller_regions_are_retained(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_path = Path(tmpdir)
            page = self._create_page(tmp_path)
            crops_dir = tmp_path / "crops"

            dummy_model = DummyModel()
            dummy_model.results = [DummyResult([DummyBox((50, 60, 200, 220))])]

            with patch.object(image_extractor, "_load_model", return_value=dummy_model):
                regions = image_extractor.detect_regions(
                    [page],
                    crop_dir=crops_dir,
                    confidence_threshold=0.1,
                )

            self.assertEqual(len(regions), 1)
            crop_payload = regions[0].to_payload()
            self.assertLess(crop_payload["size_px"]["width"], page.width_px * image_extractor.MAX_RELATIVE_WIDTH)
            self.assertLess(crop_payload["size_px"]["height"], page.height_px * image_extractor.MAX_RELATIVE_HEIGHT)
            self.assertTrue(Path(crop_payload["image_path"]).exists())


if __name__ == "__main__":  # pragma: no cover
    unittest.main()
