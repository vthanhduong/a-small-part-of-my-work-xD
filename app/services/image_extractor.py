from __future__ import annotations

from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Dict, Iterable, List, Sequence

import cv2
import fitz  # type: ignore[import-untyped]
from ultralytics import YOLO

EMU_PER_POINT = 12_700  # 1 point == 1/72 inch == 12,700 EMUs
MODEL_FILENAME = "yolo-doclaynet.pt"
MAX_RELATIVE_WIDTH = 0.60 # 60% width of the root picture
MAX_RELATIVE_HEIGHT = 0.50 # 50% height of the root picture


@dataclass(frozen=True)
class PageImage:
    page_index: int
    image_path: Path
    width_px: int
    height_px: int
    width_pt: float
    height_pt: float

    @property
    def size_emu(self) -> Dict[str, int]:
        return {
            "width": int(round(self.width_pt * EMU_PER_POINT)),
            "height": int(round(self.height_pt * EMU_PER_POINT)),
        }


@dataclass(frozen=True)
class CroppedRegion:
    page: PageImage
    bbox_xyxy: Sequence[int]
    crop_path: Path

    def to_payload(self) -> Dict[str, object]:
        x1, y1, x2, y2 = map(int, self.bbox_xyxy)
        width_px = x2 - x1
        height_px = y2 - y1

        return {
            "page_index": self.page.page_index,
            "page_number": self.page.page_index + 1,
            "image_path": str(self.crop_path),
            "bbox_xyxy": [x1, y1, x2, y2],
            "size_px": {"width": width_px, "height": height_px},
            "position_emu": {
                "left": _px_to_emu(x1, self.page.width_px, self.page.width_pt),
                "top": _px_to_emu(y1, self.page.height_px, self.page.height_pt),
                "width": _px_to_emu(width_px, self.page.width_px, self.page.width_pt),
                "height": _px_to_emu(height_px, self.page.height_px, self.page.height_pt),
            },
            "page_size_emu": self.page.size_emu,
        }


def _px_to_emu(value_px: int, total_px: int, total_pt: float) -> int:
    if total_px == 0 or total_pt == 0:
        return 0
    proportion = value_px / total_px
    value_pt = proportion * total_pt
    return int(round(value_pt * EMU_PER_POINT))


@lru_cache(maxsize=1)
def _load_model(model_path: Path) -> YOLO:
    return YOLO(model_path.as_posix())


def convert_pdf_to_images(pdf_path: Path, output_dir: Path, dpi: int = 144) -> List[PageImage]:
    output_dir.mkdir(parents=True, exist_ok=True)

    doc = fitz.open(pdf_path.as_posix())
    zoom = dpi / 72.0
    matrix = fitz.Matrix(zoom, zoom)

    pages: List[PageImage] = []
    for page_index, page in enumerate(doc):
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        image_path = output_dir / f"page_{page_index + 1:03d}.png"
        pix.save(image_path.as_posix())

        page_image = PageImage(
            page_index=page_index,
            image_path=image_path,
            width_px=pix.width,
            height_px=pix.height,
            width_pt=page.rect.width,
            height_pt=page.rect.height,
        )
        pages.append(page_image)

    return pages


def detect_regions(
    pages: Iterable[PageImage],
    *,
    model_path: Path | None = None,
    crop_dir: Path,
    labels_of_interest: Sequence[str] | None = None,
    confidence_threshold: float = 0.25,
) -> List[CroppedRegion]:
    model_location = model_path or Path(__file__).with_name(MODEL_FILENAME)
    model = _load_model(model_location)

    crop_dir.mkdir(parents=True, exist_ok=True)

    allowed_keywords = tuple((labels_of_interest or ("image", "picture")))

    regions: List[CroppedRegion] = []
    for page in pages:
        results = model.predict(source=page.image_path.as_posix(), verbose=False)
        page_image = cv2.imread(page.image_path.as_posix())
        if page_image is None:
            continue

        for res in results:
            boxes = getattr(res, "boxes", None)
            names = getattr(res, "names", {}) or {}
            if boxes is None:
                continue

            for box_index, box in enumerate(boxes):
                conf_tensor = getattr(box, "conf", None)
                if conf_tensor is None:
                    continue
                conf = float(conf_tensor.item()) if hasattr(conf_tensor, "item") else float(conf_tensor)
                if conf < confidence_threshold:
                    continue

                cls_tensor = getattr(box, "cls", None)
                cls_id = int(cls_tensor.item()) if cls_tensor is not None and hasattr(cls_tensor, "item") else None
                label = names.get(cls_id, str(cls_id) if cls_id is not None else "")
                label_lower = (label or "").lower()

                if allowed_keywords and not any(keyword in label_lower for keyword in allowed_keywords):
                    continue

                coords_tensor = getattr(box, "xyxy", None)
                if coords_tensor is None:
                    continue
                coords = coords_tensor[0].cpu().numpy().tolist()  # type: ignore[operator]
                x1, y1, x2, y2 = [
                    max(0, min(int(round(value)), limit))
                    for value, limit in zip(
                        (coords[0], coords[1], coords[2], coords[3]),
                        (page.width_px - 1, page.height_px - 1, page.width_px - 1, page.height_px - 1),
                    )
                ]

                if x2 <= x1 or y2 <= y1:
                    continue

                page_width = max(page.width_px, 1)
                page_height = max(page.height_px, 1)
                region_width = x2 - x1
                region_height = y2 - y1

                if (
                    region_width / page_width >= MAX_RELATIVE_WIDTH
                    or region_height / page_height >= MAX_RELATIVE_HEIGHT
                ):
                    continue

                crop = page_image[y1:y2, x1:x2]
                crop_path = crop_dir / (
                    f"page_{page.page_index + 1:03d}_"
                    f"bbox_{x1}_{y1}_{x2}_{y2}_idx{box_index:02d}.png"
                )
                cv2.imwrite(crop_path.as_posix(), crop)

                regions.append(
                    CroppedRegion(
                        page=page,
                        bbox_xyxy=(x1, y1, x2, y2),
                        crop_path=crop_path,
                    )
                )
    return regions


def extract_image_regions_from_pdf(
    pdf_path: Path,
    *,
    workspace: Path,
    model_path: Path | None = None,
    dpi: int = 144,
    confidence_threshold: float = 0.25,
) -> List[Dict[str, object]]:
    pages_dir = workspace / "pages"
    crops_dir = workspace / "crops"

    pages = convert_pdf_to_images(pdf_path, pages_dir, dpi=dpi)
    regions = detect_regions(
        pages,
        model_path=model_path,
        crop_dir=crops_dir,
        confidence_threshold=confidence_threshold,
    )

    return [region.to_payload() for region in regions]
