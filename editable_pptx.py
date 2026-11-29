import argparse
import io
import math
from dataclasses import dataclass
from pathlib import Path
from typing import List, Tuple

# Dependency: pip install python-pptx pillow opencv-python numpy pytesseract

import cv2
import numpy as np
import pytesseract
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu, Pt


@dataclass
class TextBlock:
    text: str
    left_px: int
    top_px: int
    width_px: int
    height_px: int
    glyph_height_px: int
    color_rgb: Tuple[int, int, int]


def pil_to_cv2(img: Image.Image) -> np.ndarray:
    rgb = np.array(img.convert("RGB"))
    return cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR)


def cv2_to_pil(bgr: np.ndarray) -> Image.Image:
    rgb = cv2.cvtColor(bgr, cv2.COLOR_BGR2RGB)
    return Image.fromarray(rgb)


def estimate_text_color_and_glyph_height(
    bgr_img: np.ndarray, x: int, y: int, w: int, h: int
) -> Tuple[Tuple[int, int, int], int]:
    """
    Estimate foreground text RGB color and actual glyph height (in pixels)
    inside a bounding box using Otsu thresholding.
    """
    img_h, img_w = bgr_img.shape[:2]
    x1 = max(0, x)
    y1 = max(0, y)
    x2 = min(img_w, x + w)
    y2 = min(img_h, y + h)

    if x2 <= x1 or y2 <= y1:
        return (0, 0, 0), max(1, h)

    crop_bgr = bgr_img[y1:y2, x1:x2]
    gray = cv2.cvtColor(crop_bgr, cv2.COLOR_BGR2GRAY)

    # Determine whether text is lighter or darker than the surrounding border
    border_vals = np.concatenate(
        [
            gray[0, :],
            gray[-1, :],
            gray[:, 0],
            gray[:, -1],
        ]
    )
    border_median = float(np.median(border_vals))

    _, binary = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    crop_rgb = cv2.cvtColor(crop_bgr, cv2.COLOR_BGR2RGB)

    # If border is dark, foreground glyphs are brighter; otherwise darker
    if border_median < 127.5:
        fg_mask = binary > 0
    else:
        fg_mask = binary == 0

    fg_count = int(np.count_nonzero(fg_mask))
    total_count = gray.size

    # Fallback if Otsu over- or under-segments
    if fg_count < 3 or fg_count > total_count * 0.85:
        mean_rgb = tuple(int(c) for c in np.mean(crop_rgb.reshape(-1, 3), axis=0))
        return mean_rgb, max(1, int(round(h * 0.72)))

    # Measure vertical span of foreground pixels for more accurate cap/x-height
    ys, _ = np.where(fg_mask)
    glyph_h = max(1, int(ys.max() - ys.min() + 1))

    # Use median RGB of foreground pixels to resist anti-aliasing fringe
    fg_pixels = crop_rgb[fg_mask]
    median_rgb = np.median(fg_pixels, axis=0)
    color_rgb = (
        int(np.clip(round(median_rgb[0]), 0, 255)),
        int(np.clip(round(median_rgb[1]), 0, 255)),
        int(np.clip(round(median_rgb[2]), 0, 255)),
    )
    return color_rgb, glyph_h


def extract_text_blocks(
    pil_img: Image.Image, bgr_img: np.ndarray, min_conf: int = 45
) -> List[TextBlock]:
    """Group word-level OCR detections into line-level text blocks with color and size cues."""
    data = pytesseract.image_to_data(pil_img, output_type=pytesseract.Output.DICT)
    lines = {}

    n_boxes = len(data["text"])
    for i in range(n_boxes):
        raw_text = (data["text"][i] or "").strip()
        try:
            conf = float(data["conf"][i])
        except (ValueError, TypeError):
            conf = -1.0

        if not raw_text or conf < min_conf:
            continue

        key = (data["block_num"][i], data["par_num"][i], data["line_num"][i])
        x = int(data["left"][i])
        y = int(data["top"][i])
        w = int(data["width"][i])
        h = int(data["height"][i])

        if key not in lines:
            lines[key] = {
                "words": [raw_text],
                "x1": x,
                "y1": y,
                "x2": x + w,
                "y2": y + h,
            }
        else:
            entry = lines[key]
            entry["words"].append(raw_text)
            entry["x1"] = min(entry["x1"], x)
            entry["y1"] = min(entry["y1"], y)
            entry["x2"] = max(entry["x2"], x + w)
            entry["y2"] = max(entry["y2"], y + h)

    blocks: List[TextBlock] = []
    for entry in lines.values():
        text = " ".join(entry["words"]).strip()
        if not text:
            continue

        left_px = entry["x1"]
        top_px = entry["y1"]
        width_px = max(1, entry["x2"] - entry["x1"])
        height_px = max(1, entry["y2"] - entry["y1"])

        color_rgb, glyph_h_px = estimate_text_color_and_glyph_height(
            bgr_img, left_px, top_px, width_px, height_px
        )

        blocks.append(
            TextBlock(
                text=text,
                left_px=left_px,
                top_px=top_px,
                width_px=width_px,
                height_px=height_px,
                glyph_height_px=glyph_h_px,
                color_rgb=color_rgb,
            )
        )
    return blocks


def create_text_mask(
    shape_hw: Tuple[int, int], blocks: List[TextBlock], pad: int = 4
) -> np.ndarray:
    """Create a binary mask covering detected text regions."""
    h, w = shape_hw
    mask = np.zeros((h, w), dtype=np.uint8)
    for b in blocks:
        x1 = max(0, b.left_px - pad)
        y1 = max(0, b.top_px - pad)
        x2 = min(w, b.left_px + b.width_px + pad)
        y2 = min(h, b.top_px + b.height_px + pad)
        mask[y1:y2, x1:x2] = 255
    return mask


def inpaint_text(bgr_img: np.ndarray, text_mask: np.ndarray) -> np.ndarray:
    """Remove text from an image so editable text boxes do not overlap baked-in text."""
    if np.count_nonzero(text_mask) == 0:
        return bgr_img.copy()
    return cv2.inpaint(bgr_img, text_mask, inpaintRadius=3, flags=cv2.INPAINT_TELEA)


def px_box_to_emu(
    x_px: int,
    y_px: int,
    w_px: int,
    h_px: int,
    img_w_px: int,
    img_h_px: int,
    target_left_emu: int,
    target_top_emu: int,
    target_w_emu: int,
    target_h_emu: int,
) -> Tuple[int, int, int, int]:
    """Map pixel coordinates inside a slide image to PowerPoint EMU coordinates."""
    scale_x = target_w_emu / float(img_w_px)
    scale_y = target_h_emu / float(img_h_px)

    left = int(target_left_emu + x_px * scale_x)
    top = int(target_top_emu + y_px * scale_y)
    width = max(Emu(Pt(12)), int(w_px * scale_x))
    height = max(Emu(Pt(10)), int(h_px * scale_y))
    return left, top, width, height


def estimate_font_pt(glyph_height_px: int, img_h_px: int, target_h_emu: int) -> int:
    """
    Estimate font size in points from glyph pixel height.
    - If detected size > 20 pt: return the largest multiple of 4 strictly smaller
      than the detected size.
    - Otherwise: subtract 1 pt and round up to the nearest integer.
    """
    slide_height_pt = target_h_emu / 12700.0
    glyph_pt = (glyph_height_px / float(max(1, img_h_px))) * slide_height_pt
    detected_pt = glyph_pt * 1.25

    if detected_pt > 20.0:
        adjusted_pt = int(math.floor((detected_pt - 1e-9) / 4.0) * 4)
    else:
        adjusted_pt = int(math.ceil(detected_pt - 1.0))

    return max(8, min(96, adjusted_pt))


def add_editable_text_boxes(
    slide,
    blocks: List[TextBlock],
    mapper_fn,
    img_h_px: int,
    target_h_emu: int,
) -> None:
    for block in blocks:
        left, top, width, height = mapper_fn(
            block.left_px, block.top_px, block.width_px, block.height_px
        )
        box_width = int(round(width * 1.1))
        tb = slide.shapes.add_textbox(left, top, box_width, height)
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = Emu(0)
        tf.margin_right = Emu(0)
        tf.margin_top = Emu(0)
        tf.margin_bottom = Emu(0)

        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = block.text

        font_pt = estimate_font_pt(block.glyph_height_px, img_h_px, target_h_emu)
        run.font.size = Pt(font_pt)

        r, g, b = block.color_rgb
        run.font.color.rgb = RGBColor(r, g, b)


def convert_pptx(
    input_path: Path,
    output_path: Path,
    mode: str = "text_only",
    inpaint_background: bool = True,
    min_conf: int = 45,
) -> None:
    if mode != "text_only":
        raise ValueError("Only 'text_only' mode is supported")

    src_prs = Presentation(str(input_path))
    dst_prs = Presentation()
    dst_prs.slide_width = src_prs.slide_width
    dst_prs.slide_height = src_prs.slide_height
    blank_layout = dst_prs.slide_layouts[6]

    for src_slide in src_prs.slides:
        dst_slide = dst_prs.slides.add_slide(blank_layout)
        pictures = [shp for shp in src_slide.shapes if shp.shape_type == 13]

        for pic in pictures:
            pil_img = Image.open(io.BytesIO(pic.image.blob))
            img_w_px, img_h_px = pil_img.size
            bgr_img = pil_to_cv2(pil_img)

            blocks = extract_text_blocks(pil_img, bgr_img, min_conf=min_conf)
            text_mask = create_text_mask((img_h_px, img_w_px), blocks)

            def map_coords(x, y, w, h, _pic=pic, _iw=img_w_px, _ih=img_h_px):
                return px_box_to_emu(
                    x, y, w, h, _iw, _ih, _pic.left, _pic.top, _pic.width, _pic.height
                )

            bg_bgr = inpaint_text(bgr_img, text_mask) if inpaint_background else bgr_img
            bg_pil = cv2_to_pil(bg_bgr)
            bg_buf = io.BytesIO()
            bg_pil.save(bg_buf, format="PNG")
            bg_buf.seek(0)

            dst_slide.shapes.add_picture(bg_buf, pic.left, pic.top, pic.width, pic.height)
            add_editable_text_boxes(
                dst_slide,
                blocks,
                map_coords,
                img_h_px=img_h_px,
                target_h_emu=pic.height,
            )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    dst_prs.save(str(output_path))


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Convert an image-based PPTX into an editable PPTX."
    )
    parser.add_argument("input_pptx", type=Path, help="Path to source image-only .pptx")
    parser.add_argument("output_pptx", type=Path, help="Path to save editable .pptx")
    parser.add_argument(
        "--mode",
        choices=["text_only"],
        default="text_only",
        help="Mode (default: text_only)",
    )
    parser.add_argument(
        "--no-inpaint",
        action="store_true",
        help="Keep original image untouched behind added text boxes",
    )
    parser.add_argument(
        "--min-conf",
        type=int,
        default=45,
        help="Minimum OCR confidence threshold (0-100)",
    )
    args = parser.parse_args()

    convert_pptx(
        input_path=args.input_pptx,
        output_path=args.output_pptx,
        mode=args.mode,
        inpaint_background=not args.no_inpaint,
        min_conf=args.min_conf,
    )


if __name__ == "__main__":
    main()
