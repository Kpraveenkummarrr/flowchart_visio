"""
Offline Flowchart Image -> Editable Microsoft Visio (.vsdx) Converter
Supports:
  1. Pure Offline Computer Vision Engine (OpenCV Flood-Fill + Color Mask + RapidOCR)
  2. Optional Local Offline VLM Engine (Ollama e.g., qwen2.5vl) for complex diagrams
  3. Hybrid Editable Visio (.vsdx) Output: Microsoft Visio COM (pywin32) with automatic Pure Python .vsdx fallback
  4. Both Desktop GUI (for .exe usage) and CLI (single file or batch folder)
"""

import argparse
import base64
import json
import math
import os
import re
import socket
import sys
import tempfile
import threading
import time
import traceback
import urllib.error
import urllib.request
import zipfile
from collections import deque
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from xml.sax.saxutils import escape

import cv2
import numpy as np

# RapidOCR (100% offline, ONNX based, easy to bundle into .exe)
try:
    from rapidocr_onnxruntime import RapidOCR
except ImportError:
    RapidOCR = None

# Windows Visio COM automation
try:
    import pythoncom
    import win32com.client
except ImportError:
    pythoncom = None
    win32com = None


# ==============================================================================
# DATA MODELS
# ==============================================================================

@dataclass
class TextBox:
    x: int
    y: int
    w: int
    h: int
    text: str
    conf: float

    @property
    def cx(self) -> float:
        return self.x + self.w / 2.0

    @property
    def cy(self) -> float:
        return self.y + self.h / 2.0


@dataclass
class IconGraphic:
    x: int
    y: int
    w: int
    h: int
    png_path: str


@dataclass
class FloatingTextShape:
    x: int
    y: int
    w: int
    h: int
    text: str
    horz_align: int = 0   # 0 = left, 1 = center, 2 = right
    vert_align: int = 1   # 0 = top, 1 = middle, 2 = bottom
    font_pt: float = 10.0
    rgb: Tuple[int, int, int] = (0, 0, 0)


@dataclass
class ShapeNode:
    id: int
    shape_type: str  # process, rounded_rect, terminator, decision, hexagon, cylinder, data, document, note, package, circle, bullseye, bar, graphic
    x: int
    y: int
    w: int
    h: int
    text: str = ""
    fill_rgb: Tuple[int, int, int] = (255, 255, 255)
    border_rgb: Tuple[int, int, int] = (40, 40, 40)
    icons: List[IconGraphic] = field(default_factory=list)
    is_dashed: bool = False
    parent_id: Optional[int] = None
    has_children: bool = False
    horz_align: int = 1   # 0 = left, 1 = center, 2 = right
    vert_align: int = 1   # 0 = top, 1 = middle, 2 = bottom
    font_pt: float = 10.0
    angle_deg: float = 0.0
    line_pattern: int = 1  # 1=solid, 2=dashed, 3=dotted
    line_weight_pt: float = 1.2
    is_borderless: bool = False
    tab_label: str = ""

    @property
    def cx(self) -> float:
        return self.x + self.w / 2.0

    @property
    def cy(self) -> float:
        return self.y + self.h / 2.0


@dataclass
class EdgeLink:
    src_id: int
    dst_id: int
    label: str = ""
    waypoints: List[Tuple[int, int]] = field(default_factory=list)
    line_rgb: Tuple[int, int, int] = (40, 40, 40)
    line_pattern: int = 1  # 1=solid, 2=dashed, 3=dotted
    has_end_arrow: bool = True
    has_start_arrow: bool = False
    dst_point: Optional[Tuple[int, int]] = None
    label_pos: Optional[Tuple[int, int]] = None


@dataclass
class DiagramGraph:
    img_w: int
    img_h: int
    nodes: List[ShapeNode] = field(default_factory=list)
    edges: List[EdgeLink] = field(default_factory=list)
    text_shapes: List[FloatingTextShape] = field(default_factory=list)


# ==============================================================================
# STAGE 1: OFFLINE IMAGE ANALYSIS ENGINE (OpenCV + RapidOCR)
# ==============================================================================

class OfflineFlowchartAnalyzer:
    def __init__(self):
        if RapidOCR is None:
            raise RuntimeError(
                "rapidocr-onnxruntime install aagala. Run: pip install rapidocr-onnxruntime"
            )
        self.ocr = RapidOCR()

    @staticmethod
    def _ensure_bgr(img: Optional[np.ndarray], image_path: str = "") -> np.ndarray:
        """Normalize grayscale (2D / 1-ch) or BGRA (4-ch) images to 3-channel uint8 BGR."""
        if img is None:
            raise ValueError(f"Image load panna mudiyala: {image_path}")
        if img.ndim == 2:
            return cv2.cvtColor(img, cv2.COLOR_GRAY2BGR)
        if img.ndim == 3:
            ch = img.shape[2]
            if ch == 1:
                return cv2.cvtColor(img[:, :, 0], cv2.COLOR_GRAY2BGR)
            if ch == 4:
                alpha = img[:, :, 3:4].astype(np.float32) / 255.0
                rgb = img[:, :, :3].astype(np.float32)
                return np.clip(rgb * alpha + 255.0 * (1.0 - alpha), 0, 255).astype(np.uint8)
            if ch > 3:
                return img[:, :, :3].copy()
            return img
        raise ValueError(f"Unsupported image shape {img.shape}: {image_path}")

    def analyze(
        self,
        image_path: str,
        extract_icons: bool = False,
        debug_out_path: Optional[str] = None,
        mode: str = "auto",
    ) -> DiagramGraph:
        raw_img = cv2.imread(image_path, cv2.IMREAD_UNCHANGED)
        raw_bgr = self._ensure_bgr(raw_img, image_path)

        # Upscale small screenshots for cleaner contour geometry while keeping raw_bgr for Pass-2 OCR
        orig_h, orig_w = raw_bgr.shape[:2]
        canvas_scale = 1.0
        if max(orig_h, orig_w) < 1100:
            canvas_scale = 1200.0 / float(max(1, max(orig_h, orig_w)))
            img = cv2.resize(
                raw_bgr,
                (max(1, int(round(orig_w * canvas_scale))), max(1, int(round(orig_h * canvas_scale)))),
                interpolation=cv2.INTER_CUBIC,
            )
        else:
            img = raw_bgr.copy()
        h, w = img.shape[:2]

        bg_bgr = self._estimate_background_color(img)

        # 1. Pass-1 Layout OCR on full canvas (upscaled >= 2200px + CLAHE + unsharp mask)
        text_boxes_p1 = self._run_ocr(img)

        # 2. Erase Pass-1 text pixels gently without introducing artificial rectangle borders
        img_no_text = self._erase_text(img, text_boxes_p1)

        # 3. Detect nested rectilinear (solid + dashed) boxes via 2-stage Line-Grid + Contour Fusion
        nodes = self._detect_shapes(img, img_no_text, bg_bgr, text_boxes_p1)

        # 4. Build strict parent-child containment hierarchy & snap aligned siblings
        self._build_hierarchy(nodes)
        self._align_siblings(nodes)
        self._build_hierarchy(nodes)

        # 5. Extract ALL distinct color/complexity-aware icons inside leaf boxes BEFORE Pass-2 OCR
        if extract_icons:
            self._extract_embedded_icons(img, nodes, text_boxes_p1)

        # 6. Pass-2 High-Res Crop OCR (3x LANCZOS4 + 16px local fill pad) on leaf boxes & container headers
        text_boxes = self._refine_ocr_pass2(
            raw_bgr, img, canvas_scale, nodes, text_boxes_p1
        )

        # 7. Assign refined OCR text strictly to smallest containing ShapeNode
        node_texts, floating_texts = self._assign_text_to_nodes(nodes, text_boxes)

        # 8. Detect connectors & true triangular/chevron arrowheads according to mode
        edges, used_floating_idxs = self._detect_connectors(
            img_no_text, bg_bgr, nodes, floating_texts, mode=mode
        )

        # 9. Smart text placement (container headers, multi-block leaf sub-labels, floating legends)
        text_shapes = self._finalize_text_layout(
            img, nodes, node_texts, floating_texts, used_floating_idxs
        )

        graph = DiagramGraph(
            img_w=w, img_h=h, nodes=nodes, edges=edges, text_shapes=text_shapes
        )

        if debug_out_path:
            self._save_debug_image(img, graph, debug_out_path)

        return graph

    def _estimate_background_color(self, img: np.ndarray) -> np.ndarray:
        img = self._ensure_bgr(img)
        h, w = img.shape[:2]
        b = max(1, min(5, h, w))
        top = img[0:b, :, :].reshape(-1, 3)
        bot = img[max(0, h - b) :, :, :].reshape(-1, 3)
        left = img[:, 0:b, :].reshape(-1, 3)
        right = img[:, max(0, w - b) :, :].reshape(-1, 3)
        border_pixels = np.vstack([top, bot, left, right])
        return np.median(border_pixels, axis=0).astype(np.uint8)

    @staticmethod
    def _enhance_for_ocr(img: np.ndarray) -> Tuple[np.ndarray, float]:
        """Upscale low-res images so max(w, h) >= 2200 and apply CLAHE + gentle unsharp mask."""
        img = OfflineFlowchartAnalyzer._ensure_bgr(img)
        h, w = img.shape[:2]
        ocr_scale = 1.0
        if max(w, h) < 2200:
            ocr_scale = 2400.0 / float(max(1, max(w, h)))
            work = cv2.resize(
                img,
                (max(1, int(round(w * ocr_scale))), max(1, int(round(h * ocr_scale)))),
                interpolation=cv2.INTER_CUBIC,
            )
        else:
            work = img.copy()

        lab = cv2.cvtColor(work, cv2.COLOR_BGR2LAB)
        l_ch, a_ch, b_ch = cv2.split(lab)
        clahe = cv2.createCLAHE(clipLimit=1.5, tileGridSize=(8, 8))
        l_enh = clahe.apply(l_ch)
        enhanced = cv2.cvtColor(cv2.merge([l_enh, a_ch, b_ch]), cv2.COLOR_LAB2BGR)

        blur = cv2.GaussianBlur(enhanced, (0, 0), sigmaX=1.2)
        sharpened = cv2.addWeighted(enhanced, 1.35, blur, -0.35, 0)
        return sharpened, ocr_scale

    @staticmethod
    def _extract_char_x_range(cb, ox1: int) -> Optional[Tuple[float, float]]:
        """Safely parse a single character box whether 2D polygon [[x,y],...] or 1D [x1,y1,x2,y2]."""
        if cb is None:
            return None
        try:
            arr = np.asarray(cb, dtype=np.float32)
        except (TypeError, ValueError):
            return None
        if arr.size == 0:
            return None
        if arr.ndim == 2 and arr.shape[0] >= 1 and arr.shape[1] >= 2:
            return float(np.min(arr[:, 0]) - ox1), float(np.max(arr[:, 0]) - ox1)
        if arr.ndim == 1 and arr.shape[0] >= 4:
            return float(min(arr[0], arr[2]) - ox1), float(max(arr[0], arr[2]) - ox1)
        return None

    @staticmethod
    def _postprocess_ocr_item(
        ocr_gray: np.ndarray,
        poly,
        text: str,
        score: float,
        char_boxes: Optional[list],
        char_list: Optional[list],
        ocr_scale: float,
        canvas_w: int,
        canvas_h: int,
    ) -> List[TextBox]:
        """
        Keep RapidOCR word spacing clean without splitting normal kerning inside words;
        only split a horizontal box into two TextBoxes when a blank column gap exceeds 1.8x
        the box's character height (clearly separate columns/sub-labels).
        """
        if ocr_gray.ndim != 2 or ocr_gray.size == 0:
            return []
        try:
            poly_arr = np.asarray(poly, dtype=np.float32)
        except (TypeError, ValueError):
            return []
        if poly_arr.ndim == 1 and poly_arr.shape[0] == 4:
            xs = np.array([poly_arr[0], poly_arr[2]], dtype=np.float32)
            ys = np.array([poly_arr[1], poly_arr[3]], dtype=np.float32)
        elif poly_arr.ndim == 2 and poly_arr.shape[0] >= 1 and poly_arr.shape[1] >= 2:
            xs = poly_arr[:, 0]
            ys = poly_arr[:, 1]
        else:
            return []

        ox1 = max(0, int(math.floor(float(np.min(xs)))))
        oy1 = max(0, int(math.floor(float(np.min(ys)))))
        ox2 = min(ocr_gray.shape[1], int(math.ceil(float(np.max(xs)))))
        oy2 = min(ocr_gray.shape[0], int(math.ceil(float(np.max(ys)))))
        if ox2 <= ox1 or oy2 <= oy1:
            return []
        bw = max(1, ox2 - ox1)
        bh = max(1, oy2 - oy1)

        clean_text = " ".join(text.strip().split())
        if not clean_text:
            return []
        split_spans: List[Tuple[int, int, str]] = []

        # Compute empty background column gaps inside this crop ONLY to detect wide multi-column splits (> 1.8x bh)
        crop = ocr_gray[oy1:oy2, ox1:ox2]
        wide_gaps: List[Tuple[int, int]] = []
        if crop.ndim == 2 and crop.size > 0 and bw >= 12 and bh >= 6:
            _, bin_crop = cv2.threshold(crop, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
            if float(np.mean(crop)) < 128.0:
                bin_crop = 255 - bin_crop
            col_ink = np.max(bin_crop, axis=0) > 0
            nz = np.where(col_ink)[0]
            if nz.size > 0:
                cur_start = -1
                cur_len = 0
                min_col_gap = max(24.0, bh * 2.0)
                for c_idx in range(int(nz[0]), int(nz[-1]) + 1):
                    if not col_ink[c_idx]:
                        if cur_len == 0:
                            cur_start = c_idx
                        cur_len += 1
                    else:
                        if cur_len >= min_col_gap:
                            wide_gaps.append((cur_start, cur_len))
                        cur_len = 0

        # If RapidOCR omitted spaces inside a multi-word line, recover spaces from clear char_box gaps
        if (
            " " not in clean_text
            and len(clean_text) >= 6
            and isinstance(char_boxes, (list, tuple, np.ndarray))
            and isinstance(char_list, (list, tuple, np.ndarray))
            and len(char_boxes) == len(char_list)
            and len(char_list) >= 4
        ):
            parsed_chars: List[Tuple[float, float, str]] = []
            for cb, ch in zip(char_boxes, char_list):
                xr = OfflineFlowchartAnalyzer._extract_char_x_range(cb, ox1)
                if xr is None:
                    parsed_chars = []
                    break
                parsed_chars.append((xr[0], xr[1], str(ch)))
            if len(parsed_chars) >= 4:
                rebuilt = [parsed_chars[0][2]]
                space_gap = max(5.5, bh * 0.50)
                for idx_c in range(1, len(parsed_chars)):
                    prev_x2 = parsed_chars[idx_c - 1][1]
                    cur_x1 = parsed_chars[idx_c][0]
                    if (cur_x1 - prev_x2) >= space_gap and rebuilt[-1] != " ":
                        rebuilt.append(" ")
                    rebuilt.append(parsed_chars[idx_c][2])
                cand_spaced = " ".join("".join(rebuilt).split())
                if " " in cand_spaced:
                    clean_text = cand_spaced

        if (
            wide_gaps
            and " " in clean_text
            and isinstance(char_boxes, (list, tuple, np.ndarray))
            and isinstance(char_list, (list, tuple, np.ndarray))
            and len(char_boxes) == len(char_list)
            and len(char_list) >= 2
        ):
            c_ranges: List[Tuple[float, float, str]] = []
            valid_word_boxes = True
            for cb, ch in zip(char_boxes, char_list):
                xr = OfflineFlowchartAnalyzer._extract_char_x_range(cb, ox1)
                if xr is None:
                    valid_word_boxes = False
                    break
                c_ranges.append((xr[0], xr[1], str(ch)))

            if valid_word_boxes and len(c_ranges) >= 2:
                # Group existing space-separated words by their average char X center
                word_tokens: List[Tuple[float, str]] = []
                cur_w: List[str] = []
                cur_xs: List[float] = []
                for cx1_c, cx2_c, ch_s in c_ranges:
                    if ch_s == " ":
                        if cur_w:
                            word_tokens.append((float(np.mean(cur_xs)), "".join(cur_w)))
                            cur_w = []
                            cur_xs = []
                    else:
                        cur_w.append(ch_s)
                        cur_xs.append(ox1 + (cx1_c + cx2_c) * 0.5)
                if cur_w:
                    word_tokens.append((float(np.mean(cur_xs)) if cur_xs else float(ox1), "".join(cur_w)))

                if len(word_tokens) >= len(wide_gaps) + 1:
                    boundaries = [ox1] + [ox1 + gs + gl // 2 for gs, gl in wide_gaps] + [ox2]
                    for bi in range(len(boundaries) - 1):
                        b_lo, b_hi = boundaries[bi], boundaries[bi + 1]
                        seg_words = [w_txt for wx, w_txt in word_tokens if b_lo <= wx <= b_hi]
                        if seg_words:
                            split_spans.append((int(b_lo), int(b_hi), " ".join(seg_words)))

        if not split_spans:
            split_spans = [(ox1, ox2, clean_text)]

        out_boxes: List[TextBox] = []
        for sx1, sx2, stext in split_spans:
            stext = " ".join(stext.split())
            if not stext:
                continue
            cx1 = max(0, int(round(sx1 / ocr_scale)))
            cy1 = max(0, int(round(oy1 / ocr_scale)))
            cx2 = min(canvas_w, int(round(sx2 / ocr_scale)))
            cy2 = min(canvas_h, int(round(oy2 / ocr_scale)))
            out_boxes.append(
                TextBox(
                    x=cx1,
                    y=cy1,
                    w=max(1, cx2 - cx1),
                    h=max(1, cy2 - cy1),
                    text=stext,
                    conf=score,
                )
            )
        return out_boxes

    def _ocr_on_prepared_img(
        self, ocr_img: np.ndarray, ocr_scale: float, out_w: int, out_h: int
    ) -> List[TextBox]:
        ocr_gray = cv2.cvtColor(ocr_img, cv2.COLOR_BGR2GRAY)
        try:
            result, _ = self.ocr(ocr_img, return_word_box=True)
        except Exception:
            result, _ = self.ocr(ocr_img)

        boxes: List[TextBox] = []
        if not result or not isinstance(result, (list, tuple)):
            return boxes
        for item in result:
            if not isinstance(item, (list, tuple)) or len(item) < 3:
                continue
            poly, text, score = item[0], str(item[1]), float(item[2])
            if score < 0.40 or not text.strip():
                continue
            char_boxes = item[3] if len(item) >= 5 else None
            char_list = item[4] if len(item) >= 5 else None
            boxes.extend(
                self._postprocess_ocr_item(
                    ocr_gray,
                    poly,
                    text,
                    score,
                    char_boxes,
                    char_list,
                    ocr_scale,
                    out_w,
                    out_h,
                )
            )
        return boxes

    def _run_ocr(self, img: np.ndarray) -> List[TextBox]:
        img = self._ensure_bgr(img)
        canvas_h, canvas_w = img.shape[:2]
        ocr_img, ocr_scale = self._enhance_for_ocr(img)
        return self._ocr_on_prepared_img(ocr_img, ocr_scale, canvas_w, canvas_h)

    def _erase_text(self, img: np.ndarray, text_boxes: List[TextBox]) -> np.ndarray:
        """
        Gently erase text strokes using local rim color while preserving pixels lying on
        long horizontal/vertical/diagonal border lines (via HoughLinesP + morphology) so
        text overlapping diamond or pill borders never breaks shape walls open.
        """
        cleaned = self._ensure_bgr(img).copy()
        h, w = cleaned.shape[:2]

        # Build long-line preservation mask on original border ink
        raw_ink = self._build_border_ink(cleaned)
        h_lines = cv2.morphologyEx(raw_ink, cv2.MORPH_OPEN, np.ones((1, 23), np.uint8))
        v_lines = cv2.morphologyEx(raw_ink, cv2.MORPH_OPEN, np.ones((23, 1), np.uint8))
        preserve_lines = cv2.bitwise_or(h_lines, v_lines)
        lines = cv2.HoughLinesP(
            raw_ink, 1, np.pi / 180.0, threshold=32, minLineLength=32, maxLineGap=3
        )
        if lines is not None and lines.ndim >= 2:
            for seg in lines.reshape(-1, 4):
                x1_l, y1_l, x2_l, y2_l = (int(v) for v in seg)
                dx_l, dy_l = x2_l - x1_l, y2_l - y1_l
                ang = abs(math.degrees(math.atan2(dy_l, dx_l)))
                if ang > 90.0:
                    ang = 180.0 - ang
                # Preserve diagonal border lines (>12 deg) or long segments extending outside text boxes
                if ang > 12.0 or math.hypot(dx_l, dy_l) >= 55.0:
                    cv2.line(preserve_lines, (x1_l, y1_l), (x2_l, y2_l), 255, thickness=2)

        for tb in text_boxes:
            pad = 4
            rx1, ry1 = max(0, tb.x - pad), max(0, tb.y - pad)
            rx2, ry2 = min(w, tb.x + tb.w + pad), min(h, tb.y + tb.h + pad)
            if rx2 <= rx1 or ry2 <= ry1:
                continue
            patch = cleaned[ry1:ry2, rx1:rx2]
            if patch.ndim != 3 or patch.shape[0] < 1 or patch.shape[1] < 1:
                continue
            rim = np.concatenate([patch[0, :], patch[-1, :], patch[:, 0], patch[:, -1]], axis=0)
            if rim.ndim != 2 or rim.shape[0] == 0:
                continue
            local_bgr = np.median(rim, axis=0).astype(np.float32)

            tx1, ty1 = max(0, tb.x), max(0, tb.y)
            tx2, ty2 = min(w, tb.x + tb.w), min(h, tb.y + tb.h)
            if tx2 <= tx1 or ty2 <= ty1:
                continue
            roi = cleaned[ty1:ty2, tx1:tx2]
            if roi.ndim != 3 or roi.size == 0:
                continue

            diff = np.linalg.norm(roi.astype(np.float32) - local_bgr, axis=2)
            text_mask = (diff > 20).astype(np.uint8) * 255
            text_mask = cv2.dilate(text_mask, np.ones((3, 3), np.uint8), iterations=1)
            # Protect pixels on detected border lines passing through this text box
            pres_roi = preserve_lines[ty1:ty2, tx1:tx2]
            if pres_roi.shape == text_mask.shape:
                text_mask[pres_roi > 0] = 0
            roi[text_mask > 0] = local_bgr.astype(np.uint8)
        return cleaned

    def _build_border_ink(self, clean_img: np.ndarray) -> np.ndarray:
        """Build multi-channel edge ink mask catching solid, dashed, and faint colored borders."""
        clean_img = self._ensure_bgr(clean_img)
        gray = cv2.cvtColor(clean_img, cv2.COLOR_BGR2GRAY)
        blur = cv2.GaussianBlur(gray, (3, 3), 0)
        e_gray = cv2.Canny(blur, 25, 85)
        e_b = cv2.Canny(clean_img[:, :, 0], 25, 85)
        e_g = cv2.Canny(clean_img[:, :, 1], 25, 85)
        e_r = cv2.Canny(clean_img[:, :, 2], 25, 85)
        return cv2.bitwise_or(e_gray, cv2.bitwise_or(e_b, cv2.bitwise_or(e_g, e_r)))

    @staticmethod
    def _is_dashed_border(
        clean_img: np.ndarray,
        raw_border_ink: np.ndarray,
        x: int,
        y: int,
        bw: int,
        bh: int,
        fill_rgb: Tuple[int, int, int],
        text_boxes: List[TextBox],
    ) -> Tuple[bool, float]:
        """
        Sample raw border stroke ink along the 4 edges of (x, y, bw, bh) directly from
        clean_img (contrasting against both interior and exterior colors so Canny edge bloat
        never hides dash gaps), excluding crossings under OCR text.
        Returns (is_dashed, coverage).
        """
        clean_img = OfflineFlowchartAnalyzer._ensure_bgr(clean_img)
        if raw_border_ink.ndim != 2 or clean_img.ndim != 3:
            return False, 0.0
        h, w = clean_img.shape[:2]
        if h < 4 or w < 4:
            return False, 0.0
        snap_r = 10
        band = 2
        fill_bgr = np.array([fill_rgb[2], fill_rgb[1], fill_rgb[0]], dtype=np.float32)

        def sample_edge_1d(is_horiz: bool, pos: int, start: int, end: int, ext_dir: int) -> Tuple[np.ndarray, np.ndarray]:
            if is_horiz:
                x1, x2 = max(0, start), min(w, end)
                sy1, sy2 = max(0, pos - snap_r), min(h, pos + snap_r + 1)
                if sy2 <= sy1 or x2 <= x1:
                    return np.empty(0, dtype=np.float32), np.empty(0, dtype=bool)
                ey = max(0, min(h - 1, pos + ext_dir * 10))
                ext_patch = clean_img[ey : ey + 1, x1:x2]
                snap_patch = clean_img[sy1:sy2, x1:x2].astype(np.float32)
                if ext_patch.size == 0 or snap_patch.ndim != 3 or snap_patch.size == 0:
                    return np.empty(0, dtype=np.float32), np.empty(0, dtype=bool)
                ext_bgr = np.median(ext_patch, axis=(0, 1)).astype(np.float32)
                snap_strength = np.minimum(
                    np.linalg.norm(snap_patch - fill_bgr, axis=2),
                    np.linalg.norm(snap_patch - ext_bgr, axis=2),
                )
                row_energy = np.mean(snap_strength, axis=1)
                true_pos = sy1 + int(np.argmax(row_energy)) if np.max(row_energy) > 10.0 else pos

                y1, y2 = max(0, true_pos - band), min(h, true_pos + band + 1)
                if y2 <= y1:
                    return np.empty(0, dtype=np.float32), np.empty(0, dtype=bool)
                patch = clean_img[y1:y2, x1:x2].astype(np.float32)
                if patch.ndim != 3 or patch.size == 0:
                    return np.empty(0, dtype=np.float32), np.empty(0, dtype=bool)
                d_in = np.linalg.norm(patch - fill_bgr, axis=2)
                d_out = np.linalg.norm(patch - ext_bgr, axis=2)
                strength_1d = np.mean(np.minimum(d_in, d_out), axis=0)
                canny_vec = np.max(raw_border_ink[y1:y2, x1:x2], axis=0) > 0
                keep = np.ones(x2 - x1, dtype=bool)
                for tb in text_boxes:
                    if tb.y - 4 <= true_pos <= tb.y + tb.h + 4:
                        ox1 = max(0, tb.x - 2 - x1)
                        ox2 = min(x2 - x1, tb.x + tb.w + 2 - x1)
                        if ox2 > ox1:
                            keep[ox1:ox2] = False
                return strength_1d[keep], canny_vec[keep]
            else:
                y1, y2 = max(0, start), min(h, end)
                sx1, sx2 = max(0, pos - snap_r), min(w, pos + snap_r + 1)
                if y2 <= y1 or sx2 <= sx1:
                    return np.empty(0, dtype=np.float32), np.empty(0, dtype=bool)
                ex = max(0, min(w - 1, pos + ext_dir * 10))
                ext_patch = clean_img[y1:y2, ex : ex + 1]
                snap_patch = clean_img[y1:y2, sx1:sx2].astype(np.float32)
                if ext_patch.size == 0 or snap_patch.ndim != 3 or snap_patch.size == 0:
                    return np.empty(0, dtype=np.float32), np.empty(0, dtype=bool)
                ext_bgr = np.median(ext_patch, axis=(0, 1)).astype(np.float32)
                snap_strength = np.minimum(
                    np.linalg.norm(snap_patch - fill_bgr, axis=2),
                    np.linalg.norm(snap_patch - ext_bgr, axis=2),
                )
                col_energy = np.mean(snap_strength, axis=0)
                true_pos = sx1 + int(np.argmax(col_energy)) if np.max(col_energy) > 10.0 else pos

                x1, x2 = max(0, true_pos - band), min(w, true_pos + band + 1)
                if x2 <= x1:
                    return np.empty(0, dtype=np.float32), np.empty(0, dtype=bool)
                patch = clean_img[y1:y2, x1:x2].astype(np.float32)
                if patch.ndim != 3 or patch.size == 0:
                    return np.empty(0, dtype=np.float32), np.empty(0, dtype=bool)
                d_in = np.linalg.norm(patch - fill_bgr, axis=2)
                d_out = np.linalg.norm(patch - ext_bgr, axis=2)
                strength_1d = np.mean(np.minimum(d_in, d_out), axis=1)
                canny_vec = np.max(raw_border_ink[y1:y2, x1:x2], axis=1) > 0
                keep = np.ones(y2 - y1, dtype=bool)
                for tb in text_boxes:
                    if tb.x - 4 <= true_pos <= tb.x + tb.w + 4:
                        oy1 = max(0, tb.y - 2 - y1)
                        oy2 = min(y2 - y1, tb.y + tb.h + 2 - y1)
                        if oy2 > oy1:
                            keep[oy1:oy2] = False
                return strength_1d[keep], canny_vec[keep]

        inset = min(5, bw // 6, bh // 6)
        samples = [
            sample_edge_1d(True, y, x + inset, x + bw - inset, -1),
            sample_edge_1d(True, y + bh, x + inset, x + bw - inset, +1),
            sample_edge_1d(False, x, y + inset, y + bh - inset, -1),
            sample_edge_1d(False, x + bw, y + inset, y + bh - inset, +1),
        ]
        strength_edges = [s for s, _ in samples if s.size >= 8]
        canny_edges = [c for _, c in samples if c.size >= 8]
        if len(canny_edges) < 3:
            return False, 0.0

        canny_covs = [float(np.mean(ev)) for ev in canny_edges]
        if min(canny_covs) < 0.16:
            return False, float(np.mean(canny_covs))

        # Threshold adaptively against peak border contrast to ignore JPEG ringing in gaps
        all_strength = np.concatenate(strength_edges)
        p85 = float(np.percentile(all_strength, 85))
        if p85 >= 18.0:
            thresh = max(16.0, p85 * 0.45)
            use_edges = [se > thresh for se in strength_edges]
            coverage = float(np.mean(np.concatenate(use_edges)))
        else:
            use_edges = canny_edges
            coverage = float(np.mean(canny_covs))

        ink_runs = 0
        gap_runs = 0
        for ev in use_edges:
            in_ink = bool(ev[0])
            run_len = 1
            for val in ev[1:]:
                bval = bool(val)
                if bval == in_ink:
                    run_len += 1
                else:
                    if run_len >= 2:
                        if in_ink:
                            ink_runs += 1
                        else:
                            gap_runs += 1
                    in_ink = bval
                    run_len = 1
            if run_len >= 2:
                if in_ink:
                    ink_runs += 1
                else:
                    gap_runs += 1

        is_dashed = (0.25 <= coverage <= 0.82) and (ink_runs >= 6) and (gap_runs >= 5)
        return is_dashed, float(np.mean(canny_covs))

    def _validate_box_edges(
        self,
        clean_img: np.ndarray,
        raw_border_ink: np.ndarray,
        x: int,
        y: int,
        bw: int,
        bh: int,
        fill_rgb: Tuple[int, int, int],
        text_boxes: List[TextBox],
    ) -> Tuple[bool, bool, float, float]:
        """
        Validate a candidate rectangle against raw border ink on all 4 sides.
        Returns (is_valid, is_dashed, avg_canny_cov, min_edge_cov).
        """
        is_dashed, cov = self._is_dashed_border(
            clean_img, raw_border_ink, x, y, bw, bh, fill_rgb, text_boxes
        )
        if cov < 0.20:
            return False, False, cov, 0.0

        # Also inspect individual 4 edges with text-gap tolerance
        h, w = raw_border_ink.shape[:2]
        band = 4
        inset = min(5, bw // 6, bh // 6)
        edge_covs: List[float] = []
        for is_horiz, pos, start, end in [
            (True, y, x + inset, x + bw - inset),
            (True, y + bh, x + inset, x + bw - inset),
            (False, x, y + inset, y + bh - inset),
            (False, x + bw, y + inset, y + bh - inset),
        ]:
            if end <= start + 4:
                continue
            if is_horiz:
                y1, y2 = max(0, pos - band), min(h, pos + band + 1)
                x1, x2 = max(0, start), min(w, end)
                if y2 <= y1 or x2 <= x1:
                    continue
                ev = (np.max(raw_border_ink[y1:y2, x1:x2], axis=0) > 0).astype(np.float32)
                for tb in text_boxes:
                    if tb.y - 4 <= pos <= tb.y + tb.h + 4:
                        ox1, ox2 = max(0, tb.x - 2 - x1), min(x2 - x1, tb.x + tb.w + 2 - x1)
                        if ox2 > ox1:
                            ev[ox1:ox2] = np.maximum(ev[ox1:ox2], 0.5)
                edge_covs.append(float(np.mean(ev)))
            else:
                x1, x2 = max(0, pos - band), min(w, pos + band + 1)
                y1, y2 = max(0, start), min(h, end)
                if y2 <= y1 or x2 <= x1:
                    continue
                ev = (np.max(raw_border_ink[y1:y2, x1:x2], axis=1) > 0).astype(np.float32)
                for tb in text_boxes:
                    if tb.x - 4 <= pos <= tb.x + tb.w + 4:
                        oy1, oy2 = max(0, tb.y - 2 - y1), min(y2 - y1, tb.y + tb.h + 2 - y1)
                        if oy2 > oy1:
                            ev[oy1:oy2] = np.maximum(ev[oy1:oy2], 0.5)
                edge_covs.append(float(np.mean(ev)))

        if len(edge_covs) < 4:
            return False, False, cov, 0.0
        min_edge = min(edge_covs)
        if min_edge < 0.22:
            return False, False, cov, min_edge
        # Valid if solid-like (>=0.65) or periodic dashed
        if not is_dashed and min_edge < 0.35 and cov < 0.55:
            return False, False, cov, min_edge
        return True, is_dashed, cov, min_edge

    @staticmethod
    def _snap_and_merge_1d_lines(
        line_mask: np.ndarray,
        raw_axis_ink: np.ndarray,
        is_horizontal: bool,
        bridge_gap: int,
        text_boxes: List[TextBox],
    ) -> List[Tuple[int, int, int]]:
        """
        Extract 1D segments from a directional line mask, snap near-collinear coordinates
        within +-3px, and merge collinear segments bridged by raw dashed ink or overlapping text.
        Returns list of (pos, span_start, span_end).
        """
        h, w = line_mask.shape[:2]
        num_l, _, stats, _ = cv2.connectedComponentsWithStats(line_mask, connectivity=8)
        raw_segs: List[Tuple[float, int, int]] = []
        for cid in range(1, num_l):
            x = int(stats[cid, cv2.CC_STAT_LEFT])
            y = int(stats[cid, cv2.CC_STAT_TOP])
            cw = int(stats[cid, cv2.CC_STAT_WIDTH])
            ch = int(stats[cid, cv2.CC_STAT_HEIGHT])
            if is_horizontal:
                if cw >= 16 and ch <= 12:
                    raw_segs.append((y + (ch - 1) * 0.5, x, x + cw - 1))
            else:
                if ch >= 16 and cw <= 12:
                    raw_segs.append((x + (cw - 1) * 0.5, y, y + ch - 1))

        if not raw_segs:
            return []

        raw_segs.sort(key=lambda s: s[0])
        clusters: List[List[Tuple[float, int, int]]] = [[raw_segs[0]]]
        for seg in raw_segs[1:]:
            c_mean = float(np.mean([s[0] for s in clusters[-1]]))
            if abs(seg[0] - c_mean) <= 3.5:
                clusters[-1].append(seg)
            else:
                clusters.append([seg])

        merged_out: List[Tuple[int, int, int]] = []
        for cl in clusters:
            pos = int(round(float(np.median([s[0] for s in cl]))))
            segs = sorted([(s[1], s[2]) for s in cl], key=lambda p: p[0])
            cur_s, cur_e = segs[0]
            for ns, ne in segs[1:]:
                gap = ns - cur_e
                should_merge = False
                if gap <= 4:
                    should_merge = True
                elif gap <= bridge_gap * 2:
                    # Merge only if raw dashed ink exists inside the gap or a header text box bridges it
                    if is_horizontal:
                        y1, y2 = max(0, pos - 4), min(h, pos + 5)
                        x1, x2 = max(0, cur_e), min(w, ns + 1)
                        gap_ink = int(np.count_nonzero(raw_axis_ink[y1:y2, x1:x2])) if x2 > x1 and y2 > y1 else 0
                        text_bridge = any(
                            tb.y - 5 <= pos <= tb.y + tb.h + 5 and tb.x <= ns + 4 and tb.x + tb.w >= cur_e - 4
                            for tb in text_boxes
                        )
                        if gap_ink >= max(4, gap // 4) or text_bridge:
                            should_merge = True
                    else:
                        x1, x2 = max(0, pos - 4), min(w, pos + 5)
                        y1, y2 = max(0, cur_e), min(h, ns + 1)
                        gap_ink = int(np.count_nonzero(raw_axis_ink[y1:y2, x1:x2])) if x2 > x1 and y2 > y1 else 0
                        text_bridge = any(
                            tb.x - 5 <= pos <= tb.x + tb.w + 5 and tb.y <= ns + 4 and tb.y + tb.h >= cur_e - 4
                            for tb in text_boxes
                        )
                        if gap_ink >= max(4, gap // 4) or text_bridge:
                            should_merge = True
                if should_merge:
                    cur_e = max(cur_e, ne)
                else:
                    merged_out.append((pos, cur_s, cur_e))
                    cur_s, cur_e = ns, ne
            merged_out.append((pos, cur_s, cur_e))

        return merged_out

    def _detect_rectilinear_boxes(
        self,
        clean_img: np.ndarray,
        border_ink: np.ndarray,
        text_boxes: List[TextBox],
    ) -> List[Tuple]:
        """
        2-Stage Line-Grid + Contour Fusion detector for nested solid & dashed containers/boxes:
          1. Multi-channel directional Sobel gradients -> 1D closing -> long-line opening -> +-3px snapping.
          2. Closed rectangle enumeration from BOTH snapped H/V line intersections AND clean contours,
             validated against raw border ink on all 4 sides, plus legend swatch recovery.
        """
        clean_img = self._ensure_bgr(clean_img)
        h, w = clean_img.shape[:2]
        img_area = h * w
        min_area = max(900, int(img_area * 0.0010))
        max_area = int(img_area * 0.96)

        # Stage A: Multi-channel directional gradient edges (catches faint light-blue/gray & dark borders)
        gx_list = [np.abs(cv2.Sobel(clean_img[:, :, c], cv2.CV_32F, 1, 0, ksize=3)) for c in range(3)]
        gy_list = [np.abs(cv2.Sobel(clean_img[:, :, c], cv2.CV_32F, 0, 1, ksize=3)) for c in range(3)]
        grad_x = np.maximum.reduce(gx_list)
        grad_y = np.maximum.reduce(gy_list)

        h_raw = ((grad_y > 42.0) | ((border_ink > 0) & (grad_y >= grad_x * 0.75))).astype(np.uint8) * 255
        v_raw = ((grad_x > 42.0) | ((border_ink > 0) & (grad_x >= grad_y * 0.75))).astype(np.uint8) * 255

        # Bridge collinear dashed/gapped borders strictly along their 1D axis
        k_h = max(19, min(33, int(w * 0.020))) | 1
        k_v = max(19, min(33, int(h * 0.020))) | 1
        closed_h = cv2.morphologyEx(h_raw, cv2.MORPH_CLOSE, np.ones((1, k_h), np.uint8))
        closed_v = cv2.morphologyEx(v_raw, cv2.MORPH_CLOSE, np.ones((k_v, 1), np.uint8))

        min_h_len = max(24, min(40, int(w * 0.022)))
        min_v_len = max(20, min(36, int(h * 0.020)))
        horiz_lines = cv2.morphologyEx(closed_h, cv2.MORPH_OPEN, np.ones((1, min_h_len), np.uint8))
        vert_lines = cv2.morphologyEx(closed_v, cv2.MORPH_OPEN, np.ones((min_v_len, 1), np.uint8))

        # Snap collinear segments within +-3px to clean orthogonal coordinates
        h_segs = self._snap_and_merge_1d_lines(horiz_lines, h_raw, True, k_h, text_boxes)
        v_segs = self._snap_and_merge_1d_lines(vert_lines, v_raw, False, k_v, text_boxes)

        candidates: List[Tuple[int, int, int, int, int, bool]] = []  # (x, y, bw, bh, priority, is_legend)

        # Stage B1: Enumerate closed rectangles from snapped H/V line intersections
        ctol = 12
        v_segs_sorted = sorted(v_segs, key=lambda s: s[0])
        h_segs_sorted = sorted(h_segs, key=lambda s: s[0])
        for i in range(len(v_segs_sorted)):
            x_l, yl1, yl2 = v_segs_sorted[i]
            for j in range(i + 1, len(v_segs_sorted)):
                x_r, yr1, yr2 = v_segs_sorted[j]
                bw = x_r - x_l
                if bw < 28 or bw >= w - 6:
                    continue
                ov_y1 = max(yl1, yr1) - ctol
                ov_y2 = min(yl2, yr2) + ctol
                if ov_y2 - ov_y1 < 20:
                    continue
                spanning_h = [
                    (yh, hx1, hx2)
                    for (yh, hx1, hx2) in h_segs_sorted
                    if ov_y1 <= yh <= ov_y2 and hx1 <= x_l + ctol and hx2 >= x_r - ctol
                ]
                if len(spanning_h) < 2:
                    continue
                for hi in range(len(spanning_h)):
                    y_t = spanning_h[hi][0]
                    for hj in range(hi + 1, len(spanning_h)):
                        y_b = spanning_h[hj][0]
                        bh = y_b - y_t
                        if bh < 20 or bh >= h - 6:
                            continue
                        b_area = bw * bh
                        if min_area <= b_area <= max_area and (0.07 <= bw / float(bh) <= 15.0):
                            candidates.append((x_l, y_t, bw, bh, 3, False))

        # Stage B2: Fuse with clean contours on snapped H/V grid mask (captures slightly rounded corners)
        snapped_mask = np.zeros((h, w), dtype=np.uint8)
        for yp, xs_h, xe_h in h_segs:
            cv2.line(snapped_mask, (xs_h, yp), (xe_h, yp), 255, 2)
        for xp, ys_v, ye_v in v_segs:
            cv2.line(snapped_mask, (xp, ys_v), (xp, ye_v), 255, 2)
        corner_zone = cv2.bitwise_and(
            cv2.dilate(horiz_lines, np.ones((7, 7), np.uint8)),
            cv2.dilate(vert_lines, np.ones((7, 7), np.uint8)),
        )
        corner_ink = cv2.bitwise_and(cv2.dilate(border_ink, np.ones((3, 3), np.uint8)), corner_zone)
        hv_mask = cv2.bitwise_or(snapped_mask, cv2.bitwise_or(horiz_lines, cv2.bitwise_or(vert_lines, corner_ink)))
        hv_mask = cv2.morphologyEx(hv_mask, cv2.MORPH_CLOSE, np.ones((5, 5), np.uint8))

        cnts, hierarchy = cv2.findContours(hv_mask, cv2.RETR_TREE, cv2.CHAIN_APPROX_SIMPLE)
        if hierarchy is not None and hierarchy.ndim >= 3 and cnts and hierarchy.shape[1] == len(cnts):
            for idx, cnt in enumerate(cnts):
                if cnt is None or cnt.size < 4:
                    continue
                x, y, bw, bh = cv2.boundingRect(cnt)
                if bw < 28 or bh < 20 or (bw >= w - 6 and bh >= h - 6):
                    continue
                bbox_area = float(bw * bh)
                if bbox_area < min_area or bbox_area > max_area:
                    continue
                area = cv2.contourArea(cnt)
                if (area / bbox_area if bbox_area > 0 else 0.0) < 0.85:
                    continue
                aspect = bw / float(bh)
                if aspect > 15.0 or aspect < 0.07:
                    continue
                depth = 0
                p_idx = int(hierarchy[0][idx][3])
                while p_idx != -1:
                    depth += 1
                    p_idx = int(hierarchy[0][p_idx][3])
                is_hole = (depth % 2 == 1)
                if not is_hole and min(bw, bh) < 52:
                    continue
                candidates.append((x, y, bw, bh, 2 if is_hole else 1, False))

        # Stage B3: Recover small dashed/solid legend swatches immediately left of ": <Legend>" text
        for tb in text_boxes:
            if not tb.text.lstrip().startswith(":"):
                continue
            sx1 = max(0, tb.x - max(70, tb.h * 4))
            sy1 = max(0, tb.y - 12)
            sx2 = min(w, tb.x + 6)
            sy2 = min(h, tb.y + tb.h + 12)
            if sx2 - sx1 < 18 or sy2 - sy1 < 14:
                continue
            sub_ink = border_ink[sy1:sy2, sx1:sx2]
            sub_h = cv2.morphologyEx(sub_ink, cv2.MORPH_CLOSE, np.ones((1, 9), np.uint8))
            sub_v = cv2.morphologyEx(sub_ink, cv2.MORPH_CLOSE, np.ones((9, 1), np.uint8))
            sub_hv = cv2.morphologyEx(cv2.bitwise_or(sub_h, sub_v), cv2.MORPH_CLOSE, np.ones((5, 5), np.uint8))
            lcnts, _ = cv2.findContours(sub_hv, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
            for lc in lcnts:
                lx, ly, lw_c, lh_c = cv2.boundingRect(lc)
                if 16 <= lw_c <= 65 and 12 <= lh_c <= 45:
                    l_area = cv2.contourArea(lc)
                    if l_area / float(lw_c * lh_c) >= 0.78:
                        raw_pts = np.argwhere(sub_ink[ly : ly + lh_c, lx : lx + lw_c] > 0)
                        if raw_pts.ndim == 2 and raw_pts.shape[0] >= 8:
                            ry_min = int(np.min(raw_pts[:, 0]))
                            ry_max = int(np.max(raw_pts[:, 0])) + 1
                            rx_min = int(np.min(raw_pts[:, 1]))
                            rx_max = int(np.max(raw_pts[:, 1])) + 1
                            tlw = rx_max - rx_min
                            tlh = ry_max - ry_min
                            if 16 <= tlw <= 65 and 12 <= tlh <= 45:
                                candidates.append((sx1 + lx + rx_min, sy1 + ly + ry_min, tlw, tlh, 3, True))
                                continue
                        candidates.append((sx1 + lx, sy1 + ly, lw_c, lh_c, 3, True))

        # Validate every candidate rectangle against original raw border ink
        validated = []
        for x, y, bw, bh, prio, is_legend in candidates:
            rect_cnt = np.array(
                [[[x, y]], [[x + bw, y]], [[x + bw, y + bh]], [[x, y + bh]]], dtype=np.int32
            )
            fill_rgb, border_rgb = self._sample_colors(clean_img, rect_cnt, x, y, bw, bh)
            if is_legend:
                is_dashed, cov = self._is_dashed_border(
                    clean_img, border_ink, x, y, bw, bh, fill_rgb, text_boxes
                )
                valid = cov >= 0.16
                min_edge = cov
            else:
                valid, is_dashed, cov, min_edge = self._validate_box_edges(
                    clean_img, border_ink, x, y, bw, bh, fill_rgb, text_boxes
                )
                if valid and bw >= 44 and bh >= 22:
                    # Reject rounded pills/ovals whose 4 sharp corners lack border ink or whose
                    # semicircular endcaps only touch the vertical bounding-box tangent briefly
                    cr = 3
                    corners = [(x, y), (x + bw - 1, y), (x + bw - 1, y + bh - 1), (x, y + bh - 1)]
                    corner_hits = 0
                    bh_i, bw_i = border_ink.shape[:2]
                    for cx_c, cy_c in corners:
                        c_patch = border_ink[
                            max(0, cy_c - cr) : min(bh_i, cy_c + cr + 1),
                            max(0, cx_c - cr) : min(bw_i, cx_c + cr + 1),
                        ]
                        if c_patch.size > 0 and np.any(c_patch > 0):
                            corner_hits += 1
                    if corner_hits <= 2:
                        valid = False
                    elif bw / float(max(1, bh)) >= 1.75:
                        # Check straight vertical edge coverage at left/right walls (pills curve away!)
                        v_band_l = border_ink[y : y + bh, max(0, x - 2) : min(bw_i, x + 3)]
                        v_band_r = border_ink[y : y + bh, max(0, x + bw - 3) : min(bw_i, x + bw + 2)]
                        l_cov = float(np.count_nonzero(np.any(v_band_l > 0, axis=1))) / float(max(1, bh))
                        r_cov = float(np.count_nonzero(np.any(v_band_r > 0, axis=1))) / float(max(1, bh))
                        if l_cov < 0.65 and r_cov < 0.65:
                            valid = False
            if not valid:
                continue
            validated.append(
                (float(bw * bh), x, y, bw, bh, "process", fill_rgb, border_rgb, is_dashed, prio, cov, min_edge, is_legend)
            )

        # Suppress partial half-containers when an enclosing full container shares 3 edges
        keep_mask = [True] * len(validated)
        for i in range(len(validated)):
            if not keep_mask[i]:
                continue
            area_i, xi, yi, wi, hi, _, _, _, _, _, cov_i, min_ei, leg_i = validated[i]
            if leg_i:
                continue
            for j in range(len(validated)):
                if i == j or not keep_mask[j]:
                    continue
                area_j, xj, yj, wj, hj, _, _, _, _, _, cov_j, min_ej, _ = validated[j]
                if area_j <= area_i * 1.15:
                    continue
                same_lr = abs(xi - xj) <= 8 and abs((xi + wi) - (xj + wj)) <= 8
                same_tb = abs(yi - yj) <= 8 and abs((yi + hi) - (yj + hj)) <= 8
                shares_top_or_bot = abs(yi - yj) <= 8 or abs((yi + hi) - (yj + hj)) <= 8
                shares_left_or_right = abs(xi - xj) <= 8 or abs((xi + wi) - (xj + wj)) <= 8
                if (same_lr and shares_top_or_bot and min_ei < 0.45 and min_ej >= 0.45) or (
                    same_tb and shares_left_or_right and min_ei < 0.45 and min_ej >= 0.45
                ):
                    keep_mask[i] = False
                    break

        results = []
        for idx, item in enumerate(validated):
            if not keep_mask[idx]:
                continue
            b_area, x, y, bw, bh, st, fill_rgb, border_rgb, is_dashed, prio, _, _, is_legend = item
            results.append((b_area, x, y, bw, bh, st, fill_rgb, border_rgb, is_dashed, prio, is_legend))
        return results

    def _detect_shapes(
        self,
        orig_img: np.ndarray,
        clean_img: np.ndarray,
        bg_bgr: np.ndarray,
        text_boxes: List[TextBox],
    ) -> List[ShapeNode]:
        orig_img = self._ensure_bgr(orig_img)
        clean_img = self._ensure_bgr(clean_img)
        h, w = clean_img.shape[:2]
        img_area = h * w
        min_area = max(900, int(img_area * 0.0012))
        max_area = int(img_area * 0.96)

        border_ink = self._build_border_ink(clean_img)

        # --- PASS 1: 2-Stage Line-Grid + Contour Rectilinear solid + dashed nested boxes ---
        parsed = self._detect_rectilinear_boxes(clean_img, border_ink, text_boxes)

        # --- PASS 2: Non-rectangular / enclosed interiors via directional border sealing + flood-fill ---
        # Seal text/anti-aliasing gaps along 0, 90, +45, -45 degrees for diamonds, hexagons, and ovals
        k_diag_pos = np.eye(9, dtype=np.uint8)
        k_diag_neg = np.fliplr(k_diag_pos)
        sealed_ink = cv2.bitwise_or(
            cv2.morphologyEx(border_ink, cv2.MORPH_CLOSE, np.ones((1, 9), np.uint8)),
            cv2.morphologyEx(border_ink, cv2.MORPH_CLOSE, np.ones((9, 1), np.uint8)),
        )
        sealed_ink = cv2.bitwise_or(
            sealed_ink,
            cv2.bitwise_or(
                cv2.morphologyEx(border_ink, cv2.MORPH_CLOSE, k_diag_pos),
                cv2.morphologyEx(border_ink, cv2.MORPH_CLOSE, k_diag_neg),
            ),
        )
        edges_closed = cv2.dilate(
            sealed_ink, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3)), iterations=1
        )
        pad = 10
        padded = cv2.copyMakeBorder(edges_closed, pad, pad, pad, pad, cv2.BORDER_CONSTANT, value=0)
        ff = padded.copy()
        ff_mask = np.zeros((padded.shape[0] + 2, padded.shape[1] + 2), np.uint8)
        cv2.floodFill(ff, ff_mask, (0, 0), 255)

        interiors = cv2.bitwise_not(ff)[pad:-pad, pad:-pad]
        interiors = cv2.morphologyEx(
            interiors, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5))
        )

        non_rect_candidates = []
        cnts_a, _ = cv2.findContours(interiors, cv2.RETR_TREE, cv2.CHAIN_APPROX_SIMPLE)
        for c in cnts_a:
            if c is None or c.size < 4:
                continue
            area = cv2.contourArea(c)
            if min_area <= area <= max_area:
                non_rect_candidates.append(c)

        # --- PASS 3: Borderless colored shapes (color distance from canvas background) ---
        diff = np.linalg.norm(clean_img.astype(np.float32) - bg_bgr.astype(np.float32), axis=2)
        fg_mask = (diff > 22).astype(np.uint8) * 255
        opened = cv2.morphologyEx(
            fg_mask, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (11, 11))
        )
        cnts_b, _ = cv2.findContours(opened, cv2.RETR_TREE, cv2.CHAIN_APPROX_SIMPLE)
        for c in cnts_b:
            if c is None or c.size < 4:
                continue
            area = cv2.contourArea(c)
            if min_area <= area <= max_area:
                non_rect_candidates.append(c)

        for cnt in non_rect_candidates:
            x, y, bw, bh = cv2.boundingRect(cnt)
            if bw < 28 or bh < 20 or (bw >= w - 6 and bh >= h - 6):
                continue
            aspect = bw / float(bh)
            if aspect > 12.0 or aspect < 0.08:
                continue

            shape_type = self._classify_contour(cnt, bw, bh, from_rectilinear=False)
            fill_rgb, border_rgb = self._sample_colors(clean_img, cnt, x, y, bw, bh)
            parsed.append(
                (float(bw * bh), x, y, bw, bh, shape_type, fill_rgb, border_rgb, False, 0, False)
            )

        # --- PASS 4: Explicit Hough Diagonal Diamond Detector (for heavily text-broken diamonds) ---
        for dx1, dy1, dw_d, dh_d in self._detect_hough_diamonds(border_ink, h, w):
            d_cnt = np.array(
                [
                    [[dx1 + dw_d // 2, dy1]],
                    [[dx1 + dw_d, dy1 + dh_d // 2]],
                    [[dx1 + dw_d // 2, dy1 + dh_d]],
                    [[dx1, dy1 + dh_d // 2]],
                ],
                dtype=np.int32,
            )
            fill_rgb, border_rgb = self._sample_colors(clean_img, d_cnt, dx1, dy1, dw_d, dh_d)
            parsed.append(
                (float(dw_d * dh_d), dx1, dy1, dw_d, dh_d, "decision", fill_rgb, border_rgb, False, 1, False)
            )

        # Deduplicate via IoU > 0.78 and suppress outer-wall shell halos around small/legend boxes
        parsed.sort(key=lambda item: (item[9], item[0]), reverse=True)
        final_nodes: List[ShapeNode] = []
        node_flags: List[Tuple[int, bool]] = []  # (priority, is_legend)
        for item in parsed:
            _, x, y, bw, bh, shape_type, fill_rgb, border_rgb, is_dashed, prio, is_legend = item
            dup = False
            for idx_e, existing in enumerate(final_nodes):
                iou = self._bbox_iou((x, y, bw, bh), (existing.x, existing.y, existing.w, existing.h))
                if iou > 0.72:
                    dup = True
                    break
                _, ex_is_legend = node_flags[idx_e]
                edge_gap = max(
                    abs(x - existing.x),
                    abs(y - existing.y),
                    abs((x + bw) - (existing.x + existing.w)),
                    abs((y + bh) - (existing.y + existing.h)),
                )
                ex_area = max(1, existing.w * existing.h)
                cur_area = max(1, bw * bh)
                area_ratio = max(ex_area, cur_area) / float(min(ex_area, cur_area))
                max_edge_tol = max(44, int(max(bw, bh, existing.w, existing.h) * 0.16))
                if iou > 0.52 and area_ratio < 1.95 and (
                    edge_gap <= max_edge_tol or shape_type == existing.shape_type
                ):
                    dup = True
                    break
                if (ex_is_legend or is_legend) and iou > 0.35 and edge_gap <= 16:
                    dup = True
                    break
                if min(bw, bh, existing.w, existing.h) < 75 and iou > 0.42 and edge_gap <= 12:
                    dup = True
                    break
            if not dup:
                final_nodes.append(
                    ShapeNode(
                        id=len(final_nodes) + 1,
                        shape_type=shape_type,
                        x=x,
                        y=y,
                        w=bw,
                        h=bh,
                        fill_rgb=fill_rgb,
                        border_rgb=border_rgb,
                        is_dashed=is_dashed,
                    )
                )
                node_flags.append((prio, is_legend))

        # Anti-hallucination filter: reject logo/icon artifacts trapped inside boxes
        # (preserve explicit legend swatches near ": <text>")
        hsv_orig = cv2.cvtColor(orig_img, cv2.COLOR_BGR2HSV)
        filtered_nodes: List[ShapeNode] = []
        for idx_n, node in enumerate(final_nodes):
            prio, is_legend = node_flags[idx_n]
            if is_legend:
                filtered_nodes.append(node)
                continue

            node_area = node.w * node.h
            inside_larger = any(
                other is not node
                and (other.w * other.h > node_area * 1.2)
                and (other.x - 4 <= node.x)
                and (other.y - 4 <= node.y)
                and (node.x + node.w <= other.x + other.w + 4)
                and (node.y + node.h <= other.y + other.h + 4)
                for other in final_nodes
            )

            has_centered_text = any(
                (node.x + node.w * 0.10 <= tb.cx <= node.x + node.w * 0.90)
                and (node.y + node.h * 0.10 <= tb.cy <= node.y + node.h * 0.90)
                for tb in text_boxes
            )
            has_any_text = any(
                (node.x - 4 <= tb.cx <= node.x + node.w + 4)
                and (node.y - 4 <= tb.cy <= node.y + node.h + 4)
                for tb in text_boxes
            )

            # Reject legend swatches beside ":" if picked up outside Stage B3 without legend flag
            if not has_any_text and any(
                tb.text.lstrip().startswith(":")
                and abs(node.cy - tb.cy) <= max(28, tb.h * 1.8)
                and -8 <= (tb.x - (node.x + node.w)) <= max(50, node.w * 1.8)
                for tb in text_boxes
            ):
                # Keep small legend swatch if it's a valid dashed/solid rectangle!
                if prio >= 1 and 16 <= node.w <= 65 and 12 <= node.h <= 45:
                    filtered_nodes.append(node)
                continue

            if inside_larger:
                # Inspect interior saturation & edge complexity in text-erased image to detect logos
                rx1, ry1 = max(0, node.x + 3), max(0, node.y + 3)
                rx2, ry2 = min(w, node.x + node.w - 3), min(h, node.y + node.h - 3)
                sat_frac = 0.0
                internal_comps = 0
                if rx2 > rx1 + 4 and ry2 > ry1 + 4:
                    sat_roi = hsv_orig[ry1:ry2, rx1:rx2, 1]
                    sat_frac = float(np.mean(sat_roi > 55))
                    sub_edges = border_ink[ry1:ry2, rx1:rx2]
                    nc_i, _, st_i, _ = cv2.connectedComponentsWithStats(sub_edges, connectivity=8)
                    internal_comps = sum(
                        1 for k_i in range(1, nc_i) if int(st_i[k_i, cv2.CC_STAT_AREA]) >= 12
                    )

                is_non_rect_or_small = (node.shape_type != "process") or (node_area < img_area * 0.015)
                if is_non_rect_or_small and not has_centered_text:
                    if sat_frac > 0.12 or internal_comps >= 3 or node.w < 80 or node.h < 60 or node_area < 4800:
                        continue
                # Even with text, reject hallucinated non-rectangular logos (e.g., green NGINX letters -> diamond)
                if node.shape_type != "process" and not has_centered_text:
                    continue
                if prio == 0 and internal_comps >= 4 and not has_centered_text:
                    continue

            filtered_nodes.append(node)

        # Anti-arrow-loop validation: discard giant (>85%) margin wrappers and empty
        # connector loops (both those enclosing inner shapes and those partially crossing shapes)
        bg_rgb = (int(bg_bgr[2]), int(bg_bgr[1]), int(bg_bgr[0]))
        validated_nodes: List[ShapeNode] = []
        for node in filtered_nodes:
            n_area = max(1, node.w * node.h)
            inner_shapes = [
                other
                for other in filtered_nodes
                if other is not node
                and (other.w * other.h * 1.15 < n_area)
                and (node.x - 6 <= other.x)
                and (node.y - 6 <= other.y)
                and (other.x + other.w <= node.x + node.w + 6)
                and (other.y + other.h <= node.y + node.h + 6)
            ]
            if inner_shapes:
                if n_area > img_area * 0.85:
                    continue
                if not self._validate_container_frame(
                    clean_img, bg_rgb, border_ink, node, inner_shapes, text_boxes
                ):
                    continue
            elif node.shape_type == "process":
                fill_dist = math.hypot(
                    node.fill_rgb[0] - bg_rgb[0],
                    node.fill_rgb[1] - bg_rgb[1],
                    node.fill_rgb[2] - bg_rgb[2],
                )
                has_centered_txt = any(
                    (node.x + node.w * 0.22 <= tb.cx <= node.x + node.w * 0.78)
                    and (node.y + node.h * 0.22 <= tb.cy <= node.y + node.h * 0.78)
                    for tb in text_boxes
                )
                if fill_dist <= 10.0 and not has_centered_txt:
                    crosses_shape = False
                    for other in filtered_nodes:
                        if other is node:
                            continue
                        ix = max(0, min(node.x + node.w, other.x + other.w) - max(node.x, other.x))
                        iy = max(0, min(node.y + node.h, other.y + other.h) - max(node.y, other.y))
                        inter = ix * iy
                        if inter > 0 and inter < 0.85 * min(n_area, max(1, other.w * other.h)):
                            crosses_shape = True
                            break
                    if crosses_shape:
                        continue
            validated_nodes.append(node)

        final_nodes = validated_nodes
        final_nodes.sort(key=lambda n: (round(n.y / 40), n.x))
        for idx, node in enumerate(final_nodes, start=1):
            node.id = idx
        return final_nodes

    @staticmethod
    def _detect_hough_diamonds(
        border_ink: np.ndarray, h: int, w: int
    ) -> List[Tuple[int, int, int, int]]:
        """Detect symmetric rhombus diamonds directly from Hough diagonal line pairs."""
        lines = cv2.HoughLinesP(
            border_ink, 1, np.pi / 180.0, threshold=20, minLineLength=22, maxLineGap=14
        )
        if lines is None or lines.size == 0:
            return []
        pos_segs = []
        neg_segs = []
        for seg in lines.reshape(-1, 4):
            x1, y1, x2, y2 = (float(v) for v in seg)
            dx, dy = x2 - x1, y2 - y1
            length = math.hypot(dx, dy)
            if length < 20.0:
                continue
            ang = math.degrees(math.atan2(dy, dx))
            if ang < -90:
                ang += 180
            elif ang > 90:
                ang -= 180
            if 18.0 <= abs(ang) <= 72.0:
                if (dx * dy) > 0:
                    pos_segs.append((x1, y1, x2, y2, (x1 + x2) * 0.5, (y1 + y2) * 0.5, length))
                else:
                    neg_segs.append((x1, y1, x2, y2, (x1 + x2) * 0.5, (y1 + y2) * 0.5, length))

        if len(pos_segs) < 2 or len(neg_segs) < 2:
            return []

        found: List[Tuple[int, int, int, int]] = []
        for i in range(len(pos_segs)):
            p1 = pos_segs[i]
            for j in range(i + 1, len(pos_segs)):
                p2 = pos_segs[j]
                dist_p = math.hypot(p1[4] - p2[4], p1[5] - p2[5])
                if dist_p < 28.0 or dist_p > max(w, h) * 0.65:
                    continue
                # Opposite parallel sides of a rhombus
                cx_pair = (p1[4] + p2[4]) * 0.5
                cy_pair = (p1[5] + p2[5]) * 0.5
                near_negs = [
                    n for n in neg_segs if math.hypot(n[4] - cx_pair, n[5] - cy_pair) <= dist_p * 0.85
                ]
                if len(near_negs) < 2:
                    continue
                all_x = [p1[0], p1[2], p2[0], p2[2]]
                all_y = [p1[1], p1[3], p2[1], p2[3]]
                for n in near_negs[:2]:
                    all_x.extend([n[0], n[2]])
                    all_y.extend([n[1], n[3]])
                bx1 = max(0, int(round(min(all_x))))
                by1 = max(0, int(round(min(all_y))))
                bx2 = min(w, int(round(max(all_x))))
                by2 = min(h, int(round(max(all_y))))
                bw_d, bh_d = bx2 - bx1, by2 - by1
                if bw_d < 44 or bh_d < 32 or not (0.55 <= bw_d / float(max(1, bh_d)) <= 3.2):
                    continue
                # Verify edge ink along all 4 rhombus sides
                pts = [
                    (bx1 + bw_d * 0.5, by1),
                    (bx2, by1 + bh_d * 0.5),
                    (bx1 + bw_d * 0.5, by2),
                    (bx1, by1 + bh_d * 0.5),
                ]
                edge_covs = []
                for k in range(4):
                    ax, ay = pts[k]
                    zx, zy = pts[(k + 1) % 4]
                    hits = 0
                    steps = 16
                    for s in range(steps):
                        t = (s + 0.5) / steps
                        sx = int(round(ax + (zx - ax) * t))
                        sy = int(round(ay + (zy - ay) * t))
                        rx1, ry1 = max(0, sx - 3), max(0, sy - 3)
                        rx2, ry2 = min(w, sx + 4), min(h, sy + 4)
                        if rx2 > rx1 and ry2 > ry1 and np.any(border_ink[ry1:ry2, rx1:rx2] > 0):
                            hits += 1
                    edge_covs.append(hits / float(steps))
                if min(edge_covs) >= 0.30 and sum(edge_covs) / 4.0 >= 0.45:
                    found.append((bx1, by1, bw_d, bh_d))
        return found

    @staticmethod
    def _validate_container_frame(
        clean_img: np.ndarray,
        bg_rgb: Tuple[int, int, int],
        border_ink: np.ndarray,
        node: ShapeNode,
        inner_shapes: List[ShapeNode],
        text_boxes: List[TextBox],
    ) -> bool:
        """
        Distinguish genuine architecture/server containers from flowchart outer arrow loops.
        Rejects frames with perpendicular T-junction branches on their perimeter unless
        they are genuine headered/tinted containers.
        """
        h, w = border_ink.shape[:2]
        x1, y1 = max(0, node.x), max(0, node.y)
        x2, y2 = min(w - 1, node.x + node.w), min(h - 1, node.y + node.h)
        if x2 - x1 < 40 or y2 - y1 < 30:
            return False

        # (a) Distinct fill color from background
        fill_dist = math.hypot(
            node.fill_rgb[0] - bg_rgb[0],
            node.fill_rgb[1] - bg_rgb[1],
            node.fill_rgb[2] - bg_rgb[2],
        )
        has_distinct_fill = fill_dist > 10.0

        # (b) Container header label inside top/left band outside inner shapes
        min_child_y = min(c.y for c in inner_shapes)
        has_header_label = False
        for tb in text_boxes:
            if not (x1 - 4 <= tb.cx <= x2 + 4 and y1 - 8 <= tb.cy <= min(y2, max(y1 + 52, min_child_y + 4))):
                continue
            in_child = any(
                c.x - 4 <= tb.cx <= c.x + c.w + 4 and c.y - 4 <= tb.cy <= c.y + c.h + 4
                for c in inner_shapes
            )
            if not in_child:
                has_header_label = True
                break

        # Detect perpendicular T-junction branches crossing into/out of the border perimeter
        mask = border_ink.copy()
        for c in inner_shapes:
            cv2.rectangle(mask, (max(0, c.x - 4), max(0, c.y - 4)), (min(w, c.x + c.w + 4), min(h, c.y + c.h + 4)), 0, -1)
        for tb in text_boxes:
            cv2.rectangle(mask, (max(0, tb.x - 2), max(0, tb.y - 2)), (min(w, tb.x + tb.w + 2), min(h, tb.y + tb.h + 2)), 0, -1)

        tjunc_hits = 0
        # Top/bottom borders: require >= 5px continuous perpendicular stem across the 7px band (ignore JPEG specks)
        for yy in (y1, y2):
            for offset in (-10, 10):
                sy1, sy2 = max(0, yy + offset - 3), min(h, yy + offset + 4)
                sx1, sx2 = max(0, x1 + 14), min(w, x2 - 14)
                if sy2 - sy1 >= 5 and sx2 > sx1:
                    cols = np.sum(mask[sy1:sy2, sx1:sx2] > 0, axis=0) >= 5
                    col_active = int(np.count_nonzero(cols))
                    if col_active >= 2:
                        transitions = int(np.count_nonzero(np.diff(cols.astype(np.int8)) == 1)) + (1 if cols[0] else 0)
                        if 1 <= transitions <= 6 and col_active < (sx2 - sx1) * 0.25:
                            tjunc_hits += transitions

        # Left/right borders: require >= 5px continuous perpendicular stem across the 7px band
        for xx in (x1, x2):
            for offset in (-10, 10):
                sx1, sx2 = max(0, xx + offset - 3), min(w, xx + offset + 4)
                sy1, sy2 = max(0, y1 + 14), min(h, y2 - 14)
                if sx2 - sx1 >= 5 and sy2 > sy1:
                    rows = np.sum(mask[sy1:sy2, sx1:sx2] > 0, axis=1) >= 5
                    row_active = int(np.count_nonzero(rows))
                    if row_active >= 2:
                        transitions = int(np.count_nonzero(np.diff(rows.astype(np.int8)) == 1)) + (1 if rows[0] else 0)
                        if 1 <= transitions <= 6 and row_active < (sy2 - sy1) * 0.25:
                            tjunc_hits += transitions

        if tjunc_hits >= 1 and not (has_distinct_fill or has_header_label):
            return False

        return has_distinct_fill or has_header_label or (tjunc_hits == 0)

    def _classify_contour(
        self, cnt: np.ndarray, bw: int, bh: int, from_rectilinear: bool = False
    ) -> str:
        if cnt is None or cnt.size < 4:
            return "process"
        area = cv2.contourArea(cnt)
        bbox_area = float(bw * bh)
        extent = area / bbox_area if bbox_area > 0 else 0.0

        # Rectilinear boxes are plain rectangles ("process")
        if from_rectilinear:
            return "process"

        peri = cv2.arcLength(cnt, True)
        circularity = (4.0 * math.pi * area) / (peri * peri) if peri > 0 else 0.0
        hull = cv2.convexHull(cnt)
        hull_area = cv2.contourArea(hull)
        solidity = area / hull_area if hull_area > 0 else 0.0

        approx = cv2.approxPolyDP(cnt, 0.03 * peri, True)
        verts = len(approx) if approx is not None else 0
        aspect = bw / float(max(1, bh))

        # Distinguish rounded pills (terminator) / rounded_rect from sharp-cornered rectangles even when extent >= 0.88
        if extent >= 0.72 and solidity > 0.90:
            x_b, y_b, _, _ = cv2.boundingRect(cnt)
            c_pts_raw = np.asarray(cnt).reshape(-1, 2)
            if c_pts_raw.ndim == 2 and c_pts_raw.shape[0] >= 6 and c_pts_raw.shape[1] >= 2:
                c_tol = max(4.0, min(bw, bh) * 0.13)
                b_corners = [
                    (x_b, y_b),
                    (x_b + bw, y_b),
                    (x_b + bw, y_b + bh),
                    (x_b, y_b + bh),
                ]
                c_hits = sum(
                    1
                    for bx_c, by_c in b_corners
                    if float(np.min(np.hypot(c_pts_raw[:, 0] - bx_c, c_pts_raw[:, 1] - by_c))) <= c_tol
                )
                if c_hits <= 1 and bw >= 40 and bh >= 20:
                    if aspect >= 1.55 or circularity > 0.65:
                        return "terminator"
                    return "rounded_rect"
        if extent >= 0.88:
            return "process"

        # 1. Diamond (Decision): area ~50% of bbox, 4 vertices near edge midpoints
        if 0.38 <= extent <= 0.64 and verts in (4, 5, 6) and approx is not None and approx.size >= 8:
            x, y, _, _ = cv2.boundingRect(cnt)
            pts = np.asarray(approx).reshape(-1, 2)
            if pts.ndim == 2 and pts.shape[0] >= 3 and pts.shape[1] >= 2:
                mid_hits = 0
                mids = [
                    (x + bw / 2.0, y),
                    (x + bw, y + bh / 2.0),
                    (x + bw / 2.0, y + bh),
                    (x, y + bh / 2.0),
                ]
                tol = max(bw, bh) * 0.22
                for mx, my in mids:
                    if any(math.hypot(px - mx, py - my) < tol for px, py in pts):
                        mid_hits += 1
                if mid_hits >= 3:
                    return "decision"

        # 2. Hexagon (UML loop/condition): 6 vertices with extent ~0.62..0.86
        if verts == 6 and 0.60 <= extent <= 0.86 and solidity > 0.90:
            return "hexagon"

        # 3. Circle / On-page reference
        if circularity > 0.80 and 0.80 <= aspect <= 1.25:
            return "circle"

        # 4. Oval / Pill / Rounded Terminator vs Rounded Rect
        if circularity > 0.72 and extent < 0.89 and verts >= 6:
            return "terminator"
        if verts >= 7 and solidity > 0.93 and 0.72 <= extent <= 0.91 and aspect > 1.35:
            return "terminator"
        if verts >= 7 and solidity > 0.93 and 0.84 <= extent < 0.94:
            return "rounded_rect"

        # 4. Parallelogram (Data / I/O): 4 vertices, skewed top vs bottom
        if verts == 4 and 0.64 <= extent <= 0.88 and approx is not None and approx.size >= 8:
            pts = np.asarray(approx).reshape(-1, 2)
            if pts.ndim == 2 and pts.shape[0] == 4 and pts.shape[1] >= 2:
                pts_sorted_y = pts[np.argsort(pts[:, 1])]
                top_pts = pts_sorted_y[:2][np.argsort(pts_sorted_y[:2, 0])]
                bot_pts = pts_sorted_y[2:][np.argsort(pts_sorted_y[2:, 0])]
                if top_pts.shape[0] == 2 and bot_pts.shape[0] == 2:
                    left_shift = top_pts[0][0] - bot_pts[0][0]
                    right_shift = top_pts[1][0] - bot_pts[1][0]
                    if (
                        abs(left_shift) > bw * 0.08
                        and abs(right_shift) > bw * 0.08
                        and (left_shift * right_shift > 0)
                    ):
                        return "data"

        # 5. Document (wavy bottom): require straight top/left/right AND clearly curved bottom
        if solidity < 0.94 and 0.76 <= extent < 0.88 and cnt.size >= 10:
            x, y, _, _ = cv2.boundingRect(cnt)
            c_pts = np.asarray(cnt).reshape(-1, 2)
            if c_pts.ndim == 2 and c_pts.shape[0] >= 5 and c_pts.shape[1] >= 2:
                top_edge = c_pts[c_pts[:, 1] <= y + bh * 0.12]
                left_edge = c_pts[c_pts[:, 0] <= x + bw * 0.12]
                right_edge = c_pts[c_pts[:, 0] >= x + bw * 0.88]
                bot_edge = c_pts[c_pts[:, 1] >= y + bh * 0.68]
                if (
                    top_edge.shape[0] >= 2
                    and left_edge.shape[0] >= 2
                    and right_edge.shape[0] >= 2
                    and bot_edge.shape[0] >= 5
                ):
                    top_flat = float(np.std(top_edge[:, 1])) < bh * 0.03
                    left_flat = float(np.std(left_edge[:, 0])) < bw * 0.03
                    right_flat = float(np.std(right_edge[:, 0])) < bw * 0.03
                    bot_wave_span = float(np.max(bot_edge[:, 1]) - np.min(bot_edge[:, 1]))
                    if top_flat and left_flat and right_flat and bot_wave_span > bh * 0.09:
                        return "document"

        # 6. Default: Process Rectangle
        return "process"

    def _sample_colors(
        self, clean_img: np.ndarray, cnt: np.ndarray, x: int, y: int, bw: int, bh: int
    ) -> Tuple[Tuple[int, int, int], Tuple[int, int, int]]:
        clean_img = self._ensure_bgr(clean_img)
        if cnt is None or cnt.size < 4:
            return (255, 255, 255), (40, 40, 40)
        mask = np.zeros(clean_img.shape[:2], dtype=np.uint8)
        cv2.drawContours(mask, [cnt], -1, 255, thickness=-1)
        # Erode inward so we sample interior fill, not border
        eroded = cv2.erode(mask, np.ones((7, 7), np.uint8), iterations=1)
        roi = clean_img[eroded > 0]
        if roi.ndim == 2 and roi.shape[0] > 0 and roi.shape[1] >= 3:
            bgr = np.median(roi, axis=0).astype(int)
            fill_rgb = (int(bgr[2]), int(bgr[1]), int(bgr[0]))
        else:
            fill_rgb = (255, 255, 255)

        # Sample border ring
        ring = cv2.subtract(cv2.dilate(mask, np.ones((5, 5), np.uint8)), eroded)
        b_roi = clean_img[ring > 0]
        if b_roi.ndim == 2 and b_roi.shape[0] > 0 and b_roi.shape[1] >= 3:
            bgr_b = np.percentile(b_roi, 25, axis=0).astype(int)
            border_rgb = (int(bgr_b[2]), int(bgr_b[1]), int(bgr_b[0]))
        else:
            border_rgb = (40, 40, 40)

        return fill_rgb, border_rgb

    @staticmethod
    def _build_hierarchy(nodes: List[ShapeNode]) -> None:
        """Compute strict parent_id (smallest enclosing container) and has_children flags."""
        for n in nodes:
            n.parent_id = None
            n.has_children = False

        tol = 6
        node_by_id = {n.id: n for n in nodes}
        for child in nodes:
            child_area = child.w * child.h
            best_parent: Optional[ShapeNode] = None
            best_area = float("inf")
            for cand in nodes:
                if cand.id == child.id:
                    continue
                cand_area = cand.w * cand.h
                if cand_area <= child_area * 1.15:
                    continue
                if (
                    cand.x - tol <= child.x
                    and cand.y - tol <= child.y
                    and child.x + child.w <= cand.x + cand.w + tol
                    and child.y + child.h <= cand.y + cand.h + tol
                ):
                    if cand_area < best_area:
                        best_area = cand_area
                        best_parent = cand
            if best_parent is not None:
                child.parent_id = best_parent.id
                node_by_id[best_parent.id].has_children = True

    @staticmethod
    def _align_siblings(nodes: List[ShapeNode], tol: int = 6) -> None:
        """
        Snap slightly offset sibling edges (left, top, right, bottom) within ±6px per parent
        in top-down hierarchy order without breaking containment or introducing new overlaps.
        """
        if len(nodes) < 2:
            return

        node_by_id: Dict[int, ShapeNode] = {n.id: n for n in nodes}

        def get_depth(n: ShapeNode) -> int:
            d = 0
            cur = n
            seen = set()
            while cur.parent_id is not None and cur.parent_id in node_by_id:
                if cur.id in seen:
                    break
                seen.add(cur.id)
                cur = node_by_id[cur.parent_id]
                d += 1
            return d

        groups: Dict[Tuple[int, Optional[int]], List[ShapeNode]] = {}
        for n in nodes:
            key = (get_depth(n), n.parent_id)
            groups.setdefault(key, []).append(n)

        def snap_1d(pairs: List[Tuple[int, int]]) -> Dict[int, int]:
            if len(pairs) < 2:
                return {}
            ordered = sorted(pairs, key=lambda kv: kv[1])
            snapped: Dict[int, int] = {}
            cluster: List[Tuple[int, int]] = [ordered[0]]
            anchor = ordered[0][1]
            for nid, val in ordered[1:]:
                if val - anchor <= tol:
                    cluster.append((nid, val))
                else:
                    if len(cluster) >= 2:
                        med = int(round(float(np.median([v for _, v in cluster]))))
                        for cid, _ in cluster:
                            snapped[cid] = med
                    cluster = [(nid, val)]
                    anchor = val
            if len(cluster) >= 2:
                med = int(round(float(np.median([v for _, v in cluster]))))
                for cid, _ in cluster:
                    snapped[cid] = med
            return snapped

        def overlap_area(a: Tuple[int, int, int, int], b: Tuple[int, int, int, int]) -> int:
            ax1, ay1, aw, ah = a
            bx1, by1, bw, bh = b
            iw = max(0, min(ax1 + aw, bx1 + bw) - max(ax1, bx1))
            ih = max(0, min(ay1 + ah, by1 + bh) - max(ay1, by1))
            return iw * ih

        for key in sorted(groups.keys(), key=lambda k: (k[0], -1 if k[1] is None else k[1])):
            grp = groups[key]
            if len(grp) < 2:
                continue
            orig = {n.id: (n.x, n.y, n.w, n.h) for n in grp}
            sx = snap_1d([(n.id, n.x) for n in grp])
            sy = snap_1d([(n.id, n.y) for n in grp])
            sx2 = snap_1d([(n.id, n.x + n.w) for n in grp])
            sy2 = snap_1d([(n.id, n.y + n.h) for n in grp])

            candidates: Dict[int, Tuple[int, int, int, int]] = {}
            parent = node_by_id.get(key[1]) if key[1] is not None else None
            for n in grp:
                ox, oy, ow, oh = orig[n.id]
                nx1 = sx.get(n.id, ox)
                ny1 = sy.get(n.id, oy)
                nx2 = sx2.get(n.id, ox + ow)
                ny2 = sy2.get(n.id, oy + oh)

                if parent is not None:
                    if ox >= parent.x:
                        nx1 = max(parent.x + 1, nx1)
                    if ox + ow <= parent.x + parent.w:
                        nx2 = min(parent.x + parent.w - 1, nx2)
                    if oy >= parent.y:
                        ny1 = max(parent.y + 1, ny1)
                    if oy + oh <= parent.y + parent.h:
                        ny2 = min(parent.y + parent.h - 1, ny2)

                nw = nx2 - nx1
                nh = ny2 - ny1
                if nw < 12 or nh < 12:
                    candidates[n.id] = (ox, oy, ow, oh)
                else:
                    candidates[n.id] = (nx1, ny1, nw, nh)

            # Reject candidate move if it creates an artificial overlap between previously disjoint siblings
            for n in grp:
                cand = candidates[n.id]
                bad = False
                for other in grp:
                    if other.id == n.id:
                        continue
                    if overlap_area(orig[n.id], orig[other.id]) == 0 and overlap_area(cand, candidates[other.id]) > 16:
                        bad = True
                        break
                if bad:
                    n.x, n.y, n.w, n.h = orig[n.id]
                else:
                    n.x, n.y, n.w, n.h = cand

    def _assign_text_to_nodes(
        self, nodes: List[ShapeNode], text_boxes: List[TextBox]
    ) -> Tuple[Dict[int, List[TextBox]], List[TextBox]]:
        """Assign each OCR TextBox strictly to the smallest containing ShapeNode."""
        node_texts: Dict[int, List[TextBox]] = {n.id: [] for n in nodes}
        floating: List[TextBox] = []

        for tb in text_boxes:
            best_node = None
            best_area = float("inf")
            for n in nodes:
                pad_x = 6
                # Allow container header sitting astride the top border
                top_pad = max(6, int(tb.h * 0.5)) if n.has_children else 6
                if (n.x - pad_x <= tb.cx <= n.x + n.w + pad_x) and (
                    n.y - top_pad <= tb.cy <= n.y + n.h + 6
                ):
                    area = n.w * n.h
                    if area < best_area:
                        best_area = area
                        best_node = n
            if best_node is not None:
                node_texts[best_node.id].append(tb)
            else:
                floating.append(tb)

        return node_texts, floating

    def _extract_embedded_icons(
        self, orig_img: np.ndarray, nodes: List[ShapeNode], text_boxes: List[TextBox]
    ) -> None:
        """
        Inside leaf boxes (shapes without child boxes), detect ALL distinct color- and
        complexity-aware icon clusters (preserving brand logos and monochrome vector icons),
        split side-by-side icons across vertical whitespace valleys, and crop each to PNG.
        """
        tmp_dir = Path(tempfile.gettempdir()) / "flowchart_visio_icons"
        tmp_dir.mkdir(exist_ok=True)

        orig_img = self._ensure_bgr(orig_img)
        img_h, img_w = orig_img.shape[:2]

        for n in nodes:
            n.icons = []
            if n.has_children or n.shape_type == "graphic":
                continue

            nx1, ny1 = max(0, n.x), max(0, n.y)
            nx2, ny2 = min(img_w, n.x + n.w), min(img_h, n.y + n.h)
            if nx2 <= nx1 or ny2 <= ny1:
                continue
            roi = orig_img[ny1:ny2, nx1:nx2].copy()
            rh, rw = roi.shape[:2]
            if roi.ndim != 3 or rh < 16 or rw < 16:
                continue

            # Build actual inner shape polygon mask (never crop corners outside diamonds/ovals!)
            b_margin = min(8, max(4, min(rw, rh) // 10))
            poly_mask = np.zeros((rh, rw), dtype=np.uint8)
            st_l = (n.shape_type or "process").lower()
            if st_l == "decision":
                pts_p = np.array(
                    [[rw // 2, 0], [rw - 1, rh // 2], [rw // 2, rh - 1], [0, rh // 2]],
                    dtype=np.int32,
                )
                cv2.fillPoly(poly_mask, [pts_p], 255)
            elif st_l == "hexagon":
                pts_p = np.array(
                    [
                        [int(rw * 0.15), 0],
                        [int(rw * 0.85), 0],
                        [rw - 1, rh // 2],
                        [int(rw * 0.85), rh - 1],
                        [int(rw * 0.15), rh - 1],
                        [0, rh // 2],
                    ],
                    dtype=np.int32,
                )
                cv2.fillPoly(poly_mask, [pts_p], 255)
            elif st_l == "data":
                pts_p = np.array(
                    [[int(rw * 0.15), 0], [rw - 1, 0], [int(rw * 0.85), rh - 1], [0, rh - 1]],
                    dtype=np.int32,
                )
                cv2.fillPoly(poly_mask, [pts_p], 255)
            elif st_l in ("circle", "bullseye"):
                cv2.ellipse(
                    poly_mask, (rw // 2, rh // 2), (max(1, rw // 2), max(1, rh // 2)), 0, 0, 360, 255, -1
                )
            elif st_l == "terminator":
                rad = max(2, min(rw, rh) // 2)
                if rw > rh * 1.2:
                    cv2.rectangle(poly_mask, (rad, 0), (max(rad, rw - rad), rh - 1), 255, -1)
                    cv2.circle(poly_mask, (rad, rh // 2), rad, 255, -1)
                    cv2.circle(poly_mask, (max(rad, rw - rad), rh // 2), rad, 255, -1)
                else:
                    cv2.ellipse(
                        poly_mask, (rw // 2, rh // 2), (max(1, rw // 2), max(1, rh // 2)), 0, 0, 360, 255, -1
                    )
            else:
                poly_mask[:] = 255

            ek = max(3, b_margin * 2 + 1)
            if rh > ek and rw > ek:
                poly_mask = cv2.erode(
                    poly_mask,
                    np.ones((ek, ek), np.uint8),
                    iterations=1,
                    borderType=cv2.BORDER_CONSTANT,
                    borderValue=0,
                )
            else:
                continue

            hsv = cv2.cvtColor(roi, cv2.COLOR_BGR2HSV)
            if st_l in ("decision", "terminator", "circle", "bullseye", "hexagon", "bar"):
                inside_px = max(1, int(np.count_nonzero(poly_mask > 0)))
                sat_inside = float(np.count_nonzero((hsv[:, :, 1] > 48) & (poly_mask > 0))) / float(inside_px)
                if sat_inside < 0.06:
                    continue

            fill_bgr = np.array([n.fill_rgb[2], n.fill_rgb[1], n.fill_rgb[0]], dtype=np.float32)
            diff = np.linalg.norm(roi.astype(np.float32) - fill_bgr, axis=2)

            fill_patch = np.uint8([[[n.fill_rgb[2], n.fill_rgb[1], n.fill_rgb[0]]]])
            fill_sat = int(cv2.cvtColor(fill_patch, cv2.COLOR_BGR2HSV)[0, 0, 1])
            sat_high = hsv[:, :, 1] > 42
            sat_delta = (hsv[:, :, 1].astype(np.int16) - fill_sat) > 36 if fill_sat < 65 else np.zeros((rh, rw), dtype=bool)

            raw_mask = ((diff > 24) | (sat_high & (diff > 14)) | sat_delta).astype(np.uint8) * 255
            raw_mask[poly_mask == 0] = 0

            # Suppress genuine label OCR regions while protecting saturated brand emblems misread as 1-2 glyph junk
            for tb in text_boxes:
                lx1 = max(0, tb.x - nx1 - 2)
                ly1 = max(0, tb.y - ny1 - 2)
                lx2 = min(rw, tb.x + tb.w - nx1 + 2)
                ly2 = min(rh, tb.y + tb.h - ny1 + 2)
                if lx2 <= lx1 or ly2 <= ly1:
                    continue
                txt_compact = re.sub(r"\s+", "", tb.text)
                patch_sat = hsv[ly1:ly2, lx1:lx2, 1]
                sat_frac = float(np.count_nonzero(patch_sat > 42)) / float(max(1, patch_sat.size))
                is_weak_glyph_hit = len(txt_compact) <= 2 and tb.conf < 0.88
                is_square_emblem_hit = sat_frac > 0.25 and tb.conf < 0.78 and (tb.w / float(max(1, tb.h))) < 2.2
                if is_weak_glyph_hit or is_square_emblem_hit:
                    continue
                raw_mask[ly1:ly2, lx1:lx2] = 0

            mask_raw = raw_mask.copy()

            # Narrow vertical-biased close merges stacked pieces (e.g. Docker whale+blocks)
            # without bridging horizontal gaps between separate side-by-side icons
            vk = max(5, min(9, rh // 14))
            closed_mask = cv2.morphologyEx(mask_raw, cv2.MORPH_CLOSE, np.ones((vk, 3), np.uint8))
            cnts, _ = cv2.findContours(closed_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

            roi_gray = cv2.cvtColor(roi, cv2.COLOR_BGR2GRAY)
            gx = cv2.Sobel(roi_gray, cv2.CV_32F, 1, 0, ksize=3)
            gy = cv2.Sobel(roi_gray, cv2.CV_32F, 0, 1, ksize=3)

            candidate_boxes: List[Tuple[int, int, int, int]] = []
            for c in cnts:
                if c is None or c.size < 4:
                    continue
                ix, iy, iw, ih = cv2.boundingRect(c)
                if iw < 14 or ih < 14:
                    continue
                sub_raw = mask_raw[iy : iy + ih, ix : ix + iw]
                if sub_raw.size == 0 or sub_raw.ndim != 2:
                    continue

                # Split side-by-side icons across vertical whitespace valleys
                if iw >= 28 and iw > ih * 1.30:
                    col_sums = np.sum(sub_raw > 0, axis=0)
                    col_thresh = max(0, int(round(ih * 0.02)))
                    is_gap = col_sums <= col_thresh
                    splits: List[Tuple[int, int]] = []
                    cur_start: Optional[int] = None
                    in_gap = True
                    gap_start = 0
                    for ci in range(iw):
                        if is_gap[ci]:
                            if not in_gap:
                                gap_start = ci
                                in_gap = True
                        else:
                            if in_gap and cur_start is not None and (ci - gap_start) >= 2:
                                splits.append((cur_start, gap_start))
                                cur_start = ci
                            elif cur_start is None:
                                cur_start = ci
                            in_gap = False
                    if cur_start is not None:
                        end_c = gap_start if in_gap else iw
                        if end_c > cur_start:
                            splits.append((cur_start, end_c))

                    if len(splits) >= 2:
                        for sx1, sx2 in splits:
                            piece = sub_raw[:, sx1:sx2]
                            pts = np.argwhere(piece > 0)
                            if pts.size == 0 or pts.ndim != 2:
                                continue
                            py1 = int(np.min(pts[:, 0]))
                            py2 = int(np.max(pts[:, 0])) + 1
                            px1 = int(np.min(pts[:, 1]))
                            px2 = int(np.max(pts[:, 1])) + 1
                            candidate_boxes.append((ix + sx1 + px1, iy + py1, px2 - px1, py2 - py1))
                        continue

                pts = np.argwhere(sub_raw > 0)
                if pts.size == 0 or pts.ndim != 2:
                    continue
                py1 = int(np.min(pts[:, 0]))
                py2 = int(np.max(pts[:, 0])) + 1
                px1 = int(np.min(pts[:, 1]))
                px2 = int(np.max(pts[:, 1])) + 1
                candidate_boxes.append((ix + px1, iy + py1, px2 - px1, py2 - py1))

            detected: List[Tuple[int, int, int, int]] = []
            for ix, iy, iw, ih in candidate_boxes:
                bbox_area = iw * ih
                if not (
                    14 <= iw <= rw * 0.88
                    and 14 <= ih <= rh * 0.88
                    and bbox_area >= 220
                    and 0.30 <= (iw / float(max(1, ih))) <= 3.0
                ):
                    continue
                sub_m = mask_raw[iy : iy + ih, ix : ix + iw]
                if sub_m.size == 0 or sub_m.ndim != 2:
                    continue
                fg_pixels = int(np.count_nonzero(sub_m))
                fg_density = fg_pixels / float(bbox_area)
                if fg_density < 0.08:
                    continue

                # Color/complexity verification: preserve colorful logos + 2D monochrome vectors, drop pure divider hairlines
                sub_sat = hsv[iy : iy + ih, ix : ix + iw, 1]
                sat_pixels = int(np.count_nonzero(sub_sat > 42))
                is_colorful = sat_pixels >= max(14, int(bbox_area * 0.06))
                sub_gx = float(np.mean(np.abs(gx[iy : iy + ih, ix : ix + iw])))
                sub_gy = float(np.mean(np.abs(gy[iy : iy + ih, ix : ix + iw])))
                has_2d_structure = min(sub_gx, sub_gy) >= 2.2
                if not (is_colorful or has_2d_structure):
                    continue

                # Deduplicate heavily overlapping clusters
                if any(self._bbox_iou((ix, iy, iw, ih), d) > 0.60 for d in detected):
                    continue
                detected.append((ix, iy, iw, ih))

            # Sort icons left-to-right, top-to-bottom
            detected.sort(key=lambda r: (round(r[1] / 25), r[0]))
            for icon_idx, (ix, iy, iw, ih) in enumerate(detected, start=1):
                pad_c = 2
                cx1 = max(b_margin // 2, ix - pad_c)
                cy1 = max(b_margin // 2, iy - pad_c)
                cx2 = min(rw - b_margin // 2, ix + iw + pad_c)
                cy2 = min(rh - b_margin // 2, iy + ih + pad_c)
                if cx2 <= cx1 or cy2 <= cy1:
                    continue
                crop = roi[cy1:cy2, cx1:cx2]
                if crop.size == 0:
                    continue
                icon_file = tmp_dir / f"icon_node_{n.id}_{icon_idx}.png"
                cv2.imwrite(str(icon_file), crop)
                n.icons.append(
                    IconGraphic(
                        x=nx1 + cx1,
                        y=ny1 + cy1,
                        w=cx2 - cx1,
                        h=cy2 - cy1,
                        png_path=str(icon_file),
                    )
                )

    def _refine_ocr_pass2(
        self,
        raw_bgr: np.ndarray,
        canvas_img: np.ndarray,
        canvas_scale: float,
        nodes: List[ShapeNode],
        text_boxes_p1: List[TextBox],
    ) -> List[TextBox]:
        """
        Pass-2 High-Res Crop OCR on leaf boxes & container header strips:
        extracts from raw_bgr (un-interpolated if upscaled), masks icons on leaf boxes
        and child boxes on container headers, upscales 3x with INTER_LANCZOS4, pads 16px
        with local fill color, and merges improvements cleanly with Pass-1 results.
        """
        if getattr(self, "ocr", None) is None or not nodes:
            return list(text_boxes_p1)

        raw_bgr = self._ensure_bgr(raw_bgr)
        raw_h, raw_w = raw_bgr.shape[:2]
        can_h, can_w = canvas_img.shape[:2]

        children_by_parent: Dict[int, List[ShapeNode]] = {}
        for n in nodes:
            if n.parent_id is not None:
                children_by_parent.setdefault(n.parent_id, []).append(n)

        # Build targeted crop descriptors in canvas coordinates
        regions: List[Tuple[int, int, int, int, Tuple[int, int, int], List[Tuple[int, int, int, int]]]] = []
        for n in nodes:
            if n.w < 16 or n.h < 14:
                continue
            if not n.has_children:
                inset = max(4, min(6, min(n.w, n.h) // 6)) if min(n.w, n.h) < 52 else min(4, max(1, min(n.w, n.h) // 12))
                cx1 = max(0, n.x + inset)
                cy1 = max(0, n.y + inset)
                cx2 = min(can_w, n.x + n.w - inset)
                cy2 = min(can_h, n.y + n.h - inset)
                if cx2 - cx1 < 12 or cy2 - cy1 < 10:
                    continue
                mask_rects = [(ic.x, ic.y, ic.x + ic.w, ic.y + ic.h) for ic in n.icons]
                regions.append((cx1, cy1, cx2, cy2, n.fill_rgb, mask_rects))
            else:
                ch_list = children_by_parent.get(n.id, [])
                min_child_y = min((c.y for c in ch_list), default=n.y + min(56, max(28, int(n.h * 0.25))))
                hy1 = max(0, n.y - 10)
                hy2 = min(can_h, min(n.y + n.h - 2, max(n.y + 34, min_child_y + 4)))
                hx1 = max(0, n.x + 2)
                hx2 = min(can_w, n.x + n.w - 2)
                if hx2 - hx1 >= 24 and hy2 - hy1 >= 14:
                    mask_rects = [(c.x, c.y, c.x + c.w, c.y + c.h) for c in ch_list]
                    regions.append((hx1, hy1, hx2, hy2, n.fill_rgb, mask_rects))

                # Also inspect bottom header band if container had Pass-1 text below children
                max_child_y2 = max((c.y + c.h for c in ch_list), default=n.y)
                if n.y + n.h - max_child_y2 >= 18:
                    by1 = max(0, max_child_y2 - 2)
                    by2 = min(can_h, n.y + n.h + 10)
                    if hx2 - hx1 >= 24 and by2 - by1 >= 14:
                        mask_rects = [(c.x, c.y, c.x + c.w, c.y + c.h) for c in ch_list]
                        regions.append((hx1, by1, hx2, by2, n.fill_rgb, mask_rects))

        if not regions:
            return list(text_boxes_p1)

        c_scale = max(1e-4, float(canvas_scale))
        replaced_p1_indices: set = set()
        pass2_boxes: List[TextBox] = []

        for cx1, cy1, cx2, cy2, fill_rgb, mask_rects in regions:
            rx1 = max(0, min(raw_w - 1, int(np.floor(cx1 / c_scale))))
            ry1 = max(0, min(raw_h - 1, int(np.floor(cy1 / c_scale))))
            rx2 = max(rx1 + 1, min(raw_w, int(np.ceil(cx2 / c_scale))))
            ry2 = max(ry1 + 1, min(raw_h, int(np.ceil(cy2 / c_scale))))
            rw, rh = rx2 - rx1, ry2 - ry1
            if rw < 6 or rh < 6:
                continue

            crop = raw_bgr[ry1:ry2, rx1:rx2].copy()
            if crop.size == 0 or crop.ndim != 3:
                continue

            fill_bgr = (int(fill_rgb[2]), int(fill_rgb[1]), int(fill_rgb[0]))
            for mx1, my1, mx2, my2 in mask_rects:
                lrx1 = max(0, int(np.floor(mx1 / c_scale)) - rx1)
                lry1 = max(0, int(np.floor(my1 / c_scale)) - ry1)
                lrx2 = min(rw, int(np.ceil(mx2 / c_scale)) - rx1)
                lry2 = min(rh, int(np.ceil(my2 / c_scale)) - ry1)
                if lrx2 > lrx1 and lry2 > lry1:
                    crop[lry1:lry2, lrx1:lrx2] = fill_bgr

            p1_in_region_idxs = [
                idx
                for idx, tb in enumerate(text_boxes_p1)
                if (cx1 - 2 <= tb.cx <= cx2 + 2) and (cy1 - 2 <= tb.cy <= cy2 + 2)
            ]

            # Skip blank interiors (e.g. empty dashed legend swatches) and drop false Pass-1 dash hits inside them
            diff_fill = np.linalg.norm(
                crop.astype(np.float32) - np.array(fill_bgr, dtype=np.float32), axis=2
            )
            if int(np.count_nonzero(diff_fill > 26)) < 12:
                replaced_p1_indices.update(p1_in_region_idxs)
                continue

            # 3x INTER_LANCZOS4 upscale (capped to keep giant containers responsive) + 16px local fill pad
            up_scale = min(3.0, 2200.0 / float(max(1, max(rw, rh))))
            up_scale = max(1.0, up_scale)
            up_w = max(8, int(round(rw * up_scale)))
            up_h = max(8, int(round(rh * up_scale)))
            up = cv2.resize(crop, (up_w, up_h), interpolation=cv2.INTER_LANCZOS4)

            blur = cv2.GaussianBlur(up, (0, 0), sigmaX=0.9)
            sharp = cv2.addWeighted(up, 1.35, blur, -0.35, 0)

            pad = 16
            padded = cv2.copyMakeBorder(
                sharp, pad, pad, pad, pad, borderType=cv2.BORDER_CONSTANT, value=fill_bgr
            )

            crop_tbs: List[TextBox] = []
            pad_h, pad_w = padded.shape[:2]
            for local_tb in self._ocr_on_prepared_img(padded, 1.0, pad_w, pad_h):
                tx = int(round((rx1 + (local_tb.x - pad) / up_scale) * c_scale))
                ty = int(round((ry1 + (local_tb.y - pad) / up_scale) * c_scale))
                tw = max(4, int(round((local_tb.w / up_scale) * c_scale)))
                th = max(4, int(round((local_tb.h / up_scale) * c_scale)))
                tx = max(0, min(can_w - 2, tx))
                ty = max(0, min(can_h - 2, ty))
                tw = min(can_w - tx, tw)
                th = min(can_h - ty, th)
                if tw >= 3 and th >= 3 and local_tb.text.strip():
                    crop_tbs.append(
                        TextBox(x=tx, y=ty, w=tw, h=th, text=local_tb.text, conf=local_tb.conf)
                    )

            if crop_tbs:
                p2_chars = sum(len(re.sub(r"\s+", "", t.text)) for t in crop_tbs)
                p1_chars = sum(len(re.sub(r"\s+", "", text_boxes_p1[i].text)) for i in p1_in_region_idxs)
                p2_conf = float(np.mean([t.conf for t in crop_tbs]))
                p1_conf = (
                    float(np.mean([text_boxes_p1[i].conf for i in p1_in_region_idxs]))
                    if p1_in_region_idxs
                    else 0.0
                )
                # Keep Pass-2 if Pass-1 was missing/short OR Pass-2 maintains/improves confidence without losing text
                if not p1_in_region_idxs or (p2_chars >= max(1, int(p1_chars * 0.7)) and p2_conf >= p1_conf - 0.06):
                    replaced_p1_indices.update(p1_in_region_idxs)
                    pass2_boxes.extend(crop_tbs)

        # Combine preserved Pass-1 boxes (floating labels & regions where Pass-2 didn't beat Pass-1) + Pass-2 boxes
        merged: List[TextBox] = [
            tb for idx, tb in enumerate(text_boxes_p1) if idx not in replaced_p1_indices
        ]
        for tb2 in pass2_boxes:
            dup = False
            for idx, existing in enumerate(merged):
                if self._bbox_iou((tb2.x, tb2.y, tb2.w, tb2.h), (existing.x, existing.y, existing.w, existing.h)) > 0.55:
                    if tb2.conf > existing.conf:
                        merged[idx] = tb2
                    dup = True
                    break
            if not dup:
                merged.append(tb2)

        merged.sort(key=lambda t: (t.y, t.x))
        return merged

    @staticmethod
    def _skeletonize_mask(bin_mask: np.ndarray) -> np.ndarray:
        """Fast vectorized Zhang-Suen thinning on a binary uint8 mask (0/255)."""
        img = (bin_mask > 0).astype(np.uint8)
        padded = np.pad(img, 1, mode="constant", constant_values=0)
        for _ in range(25):
            changed = False
            for step in (0, 1):
                p2 = padded[:-2, 1:-1]
                p3 = padded[:-2, 2:]
                p4 = padded[1:-1, 2:]
                p5 = padded[2:, 2:]
                p6 = padded[2:, 1:-1]
                p7 = padded[2:, :-2]
                p8 = padded[1:-1, :-2]
                p9 = padded[:-2, :-2]
                center = padded[1:-1, 1:-1]

                neighbors = p2 + p3 + p4 + p5 + p6 + p7 + p8 + p9
                transitions = (
                    ((p2 == 0) & (p3 == 1)).astype(np.uint8)
                    + ((p3 == 0) & (p4 == 1)).astype(np.uint8)
                    + ((p4 == 0) & (p5 == 1)).astype(np.uint8)
                    + ((p5 == 0) & (p6 == 1)).astype(np.uint8)
                    + ((p6 == 0) & (p7 == 1)).astype(np.uint8)
                    + ((p7 == 0) & (p8 == 1)).astype(np.uint8)
                    + ((p8 == 0) & (p9 == 1)).astype(np.uint8)
                    + ((p9 == 0) & (p2 == 1)).astype(np.uint8)
                )
                if step == 0:
                    cond3 = (p2 * p4 * p6) == 0
                    cond4 = (p4 * p6 * p8) == 0
                else:
                    cond3 = (p2 * p4 * p8) == 0
                    cond4 = (p2 * p6 * p8) == 0

                to_remove = (
                    (center == 1)
                    & (neighbors >= 2)
                    & (neighbors <= 6)
                    & (transitions == 1)
                    & cond3
                    & cond4
                )
                if np.any(to_remove):
                    center[to_remove] = 0
                    changed = True
            if not changed:
                break
        return (padded[1:-1, 1:-1] * 255).astype(np.uint8)

    @staticmethod
    def _skeleton_endpoints(skel: np.ndarray) -> np.ndarray:
        """Return (N, 2) array of (x, y) endpoint coordinates in local skel coordinates."""
        if skel is None or skel.ndim != 2 or skel.size == 0:
            return np.empty((0, 2), dtype=np.int32)
        s = (skel > 0).astype(np.uint8)
        padded = np.pad(s, 1, mode="constant", constant_values=0)
        neighbors = (
            padded[:-2, 1:-1]
            + padded[:-2, 2:]
            + padded[1:-1, 2:]
            + padded[2:, 2:]
            + padded[2:, 1:-1]
            + padded[2:, :-2]
            + padded[1:-1, :-2]
            + padded[:-2, :-2]
        )
        ys, xs = np.where((s == 1) & (neighbors == 1))
        if xs.size == 0 or ys.size == 0:
            return np.empty((0, 2), dtype=np.int32)
        pts = np.column_stack((xs, ys))
        if pts.ndim != 2 or pts.shape[1] < 2:
            return np.empty((0, 2), dtype=np.int32)
        return pts

    @staticmethod
    def _geodesic_adjacency(
        sub_mask: np.ndarray, local_contacts: List[Tuple[int, int]]
    ) -> Dict[int, Dict[int, int]]:
        """
        Compute direct shortest-path distances along sub_mask between touched node contact points,
        stopping expansion when entering another node's contact zone to avoid jumping over intermediate nodes.
        """
        if sub_mask is None or sub_mask.ndim != 2 or sub_mask.size == 0 or not local_contacts:
            return {}
        mh, mw = sub_mask.shape
        fg_ys, fg_xs = np.where(sub_mask > 0)
        if fg_xs.size == 0 or fg_ys.size == 0:
            return {}

        # Snap each contact point to nearest foreground pixel in sub_mask
        seeds: List[Tuple[int, int]] = []
        for cx, cy in local_contacts:
            d2 = (fg_xs - cx) ** 2 + (fg_ys - cy) ** 2
            idx = int(np.argmin(d2))
            seeds.append((int(fg_xs[idx]), int(fg_ys[idx])))

        # Mark small zone around each seed so BFS identifies direct hits
        zone = np.full((mh, mw), -1, dtype=np.int32)
        for idx, (sx, sy) in enumerate(seeds):
            y1, y2 = max(0, sy - 6), min(mh, sy + 7)
            x1, x2 = max(0, sx - 6), min(mw, sx + 7)
            for yy in range(y1, y2):
                for xx in range(x1, x2):
                    if sub_mask[yy, xx] > 0 and (xx - sx) ** 2 + (yy - sy) ** 2 <= 36:
                        if zone[yy, xx] == -1:
                            zone[yy, xx] = idx

        adj: Dict[int, Dict[int, int]] = {i: {} for i in range(len(seeds))}
        dirs = [(-1, 0), (1, 0), (0, -1), (0, 1), (-1, -1), (-1, 1), (1, -1), (1, 1)]

        for src_i, (sx, sy) in enumerate(seeds):
            visited = np.zeros((mh, mw), dtype=bool)
            q = deque([(sx, sy, 0)])
            visited[sy, sx] = True
            while q:
                x, y, dist = q.popleft()
                z = int(zone[y, x])
                if z != -1 and z != src_i:
                    if z not in adj[src_i] or dist < adj[src_i][z]:
                        adj[src_i][z] = dist
                    continue  # Do not pass through another node's contact zone
                for dx, dy in dirs:
                    nx, ny = x + dx, y + dy
                    if 0 <= nx < mw and 0 <= ny < mh and not visited[ny, nx] and sub_mask[ny, nx] > 0:
                        visited[ny, nx] = True
                        q.append((nx, ny, dist + 1))
        return adj

    @staticmethod
    def _is_ancestor_or_overlapping(
        n1: ShapeNode, n2: ShapeNode, node_map: Dict[int, ShapeNode]
    ) -> bool:
        """Return True if n1 is an ancestor/descendant of n2 or their bboxes overlap."""
        cur = n1.parent_id
        while cur is not None:
            if cur == n2.id:
                return True
            cur = node_map[cur].parent_id if cur in node_map else None

        cur = n2.parent_id
        while cur is not None:
            if cur == n1.id:
                return True
            cur = node_map[cur].parent_id if cur in node_map else None

        # Check bbox overlap
        xi1 = max(n1.x, n2.x)
        yi1 = max(n1.y, n2.y)
        xi2 = min(n1.x + n1.w, n2.x + n2.w)
        yi2 = min(n1.y + n1.h, n2.y + n2.h)
        if xi2 > xi1 and yi2 > yi1:
            return True
        return False

    @staticmethod
    def _is_tight_aligned_grid_pair(n1: ShapeNode, n2: ShapeNode) -> bool:
        """
        Return True when two boxes sit side-by-side or stacked in an aligned grid
        within a narrow gap (< 25px). Used to prevent stray unarrowed border links.
        """
        gap_x = max(0, max(n1.x - (n2.x + n2.w), n2.x - (n1.x + n1.w)))
        gap_y = max(0, max(n1.y - (n2.y + n2.h), n2.y - (n1.y + n1.h)))
        v_ov = max(0, min(n1.y + n1.h, n2.y + n2.h) - max(n1.y, n2.y))
        h_ov = max(0, min(n1.x + n1.w, n2.x + n2.w) - max(n1.x, n2.x))

        row_aligned = (
            abs(n1.y - n2.y) <= 18
            or abs((n1.y + n1.h) - (n2.y + n2.h)) <= 18
            or v_ov >= min(n1.h, n2.h) * 0.45
        )
        col_aligned = (
            abs(n1.x - n2.x) <= 18
            or abs((n1.x + n1.w) - (n2.x + n2.w)) <= 18
            or h_ov >= min(n1.w, n2.w) * 0.45
        )
        if row_aligned and gap_y == 0 and gap_x < 25:
            return True
        if col_aligned and gap_x == 0 and gap_y < 25:
            return True
        return False

    @staticmethod
    def _is_border_collinear(
        raw_xs: np.ndarray, raw_ys: np.ndarray, nodes: List[ShapeNode]
    ) -> bool:
        """Return True if >= 70% of component pixels hug a single shape's border edge."""
        if raw_xs.size == 0 or raw_ys.size == 0:
            return False
        tol = 11
        total = float(raw_xs.size)
        for n in nodes:
            in_x = (raw_xs >= n.x - tol) & (raw_xs <= n.x + n.w + tol)
            in_y = (raw_ys >= n.y - tol) & (raw_ys <= n.y + n.h + tol)
            near_top = in_x & (np.abs(raw_ys - n.y) <= tol)
            near_bot = in_x & (np.abs(raw_ys - (n.y + n.h)) <= tol)
            near_left = in_y & (np.abs(raw_xs - n.x) <= tol)
            near_right = in_y & (np.abs(raw_xs - (n.x + n.w)) <= tol)
            if (
                int(np.count_nonzero(near_top)) / total >= 0.70
                or int(np.count_nonzero(near_bot)) / total >= 0.70
                or int(np.count_nonzero(near_left)) / total >= 0.70
                or int(np.count_nonzero(near_right)) / total >= 0.70
            ):
                return True
        return False

    @staticmethod
    def _detect_geometric_arrowhead(
        raw_xs: np.ndarray,
        raw_ys: np.ndarray,
        cx_pt: int,
        cy_pt: int,
    ) -> Tuple[bool, float]:
        """
        Inspect the perpendicular stroke width profile across steps d = 0..24 backward
        from contact point (cx_pt, cy_pt) along the connector shaft.
        Detects symmetric filled triangles or open chevrons expanding >= 2.1x shaft width
        and dropping back to thin shaft, while rejecting L-bends, corners, and T-junctions.
        """
        if raw_xs.size < 14 or raw_ys.size < 14:
            return False, 0.0

        pts_x = raw_xs.astype(np.float32)
        pts_y = raw_ys.astype(np.float32)
        dx = pts_x - float(cx_pt)
        dy = pts_y - float(cy_pt)
        dists = np.hypot(dx, dy)

        # Estimate inward shaft direction pointing away from the tip into the connector
        ring = (dists >= 8.0) & (dists <= 24.0)
        if np.count_nonzero(ring) < 6:
            ring = (dists >= 5.0) & (dists <= 30.0)
        if np.count_nonzero(ring) < 4:
            return False, 0.0

        mx = float(np.median(dx[ring]))
        my = float(np.median(dy[ring]))
        norm = math.hypot(mx, my)
        if norm < 1e-3:
            return False, 0.0
        ux, uy = mx / norm, my / norm
        vx, vy = -uy, ux

        # Refine actual tip point (furthest extent toward -u near contact)
        near = dists <= 20.0
        if np.count_nonzero(near) < 4:
            return False, 0.0
        near_x = pts_x[near]
        near_y = pts_y[near]
        d_near = (near_x - float(cx_pt)) * ux + (near_y - float(cy_pt)) * uy
        tip_idx = int(np.argmin(d_near))
        tip_x = float(near_x[tip_idx])
        tip_y = float(near_y[tip_idx])

        loc_dx = pts_x - tip_x
        loc_dy = pts_y - tip_y
        loc_r = np.hypot(loc_dx, loc_dy)
        local_mask = loc_r <= 34.0
        if np.count_nonzero(local_mask) < 10:
            return False, 0.0

        d_proj = loc_dx[local_mask] * ux + loc_dy[local_mask] * uy
        p_proj = loc_dx[local_mask] * vx + loc_dy[local_mask] * vy

        widths = np.zeros(25, dtype=np.float32)
        pos_ext = np.zeros(25, dtype=np.float32)
        neg_ext = np.zeros(25, dtype=np.float32)
        valid_steps = 0

        for d in range(25):
            band = (d_proj >= d - 0.8) & (d_proj <= d + 0.8) & (np.abs(p_proj) <= 24.0)
            p_vals = p_proj[band]
            if p_vals.size > 0:
                widths[d] = float(np.max(p_vals) - np.min(p_vals) + 1.0)
                pos_ext[d] = max(0.0, float(np.max(p_vals)))
                neg_ext[d] = max(0.0, float(-np.min(p_vals)))
                valid_steps += 1

        if valid_steps < 9:
            return False, 0.0

        # Reject T-junctions / perpendicular borders whose crossbar spans > 28px in the head zone
        if float(np.max(widths[:17])) > 28.0:
            return False, 0.0

        head_slice = widths[2:16]
        if head_slice.size == 0:
            return False, 0.0
        peak_idx = int(np.argmax(head_slice)) + 2
        peak_w = float(widths[peak_idx])
        if peak_w < 5.5:
            return False, 0.0

        # Must taper near tip rather than ending as a flat blunt bar
        tip_w = float(np.min(widths[0:2])) if np.any(widths[0:2] > 0) else float(widths[2])
        if tip_w > peak_w * 0.68:
            return False, 0.0

        # Require symmetry around shaft centerline (rejects one-sided L-elbows/corners)
        sym_lo = max(1, peak_idx - 1)
        sym_hi = min(24, peak_idx + 1)
        pos_peak = float(np.max(pos_ext[sym_lo : sym_hi + 1]))
        neg_peak = float(np.max(neg_ext[sym_lo : sym_hi + 1]))
        if min(pos_peak, neg_peak) < 1.6:
            return False, 0.0
        if (min(pos_peak, neg_peak) / max(1e-3, max(pos_peak, neg_peak))) < 0.40:
            return False, 0.0

        # Measure trailing shaft width just behind arrowhead peak
        tail_start = min(23, peak_idx + 2)
        tail_vals = widths[tail_start : min(25, tail_start + 10)]
        tail_nz = tail_vals[tail_vals > 0]
        if tail_nz.size < 2:
            return False, 0.0
        shaft_w = max(1.5, float(np.percentile(tail_nz, 35)))
        if shaft_w > 9.0:
            return False, 0.0

        ratio = peak_w / shaft_w
        if ratio < 2.10 or peak_w <= shaft_w + 3.0:
            return False, 0.0

        head_nz = int(np.count_nonzero(widths[1 : peak_idx + 1] > 0))
        if head_nz < max(2, peak_idx // 2):
            return False, 0.0

        return True, ratio

    def _detect_connectors(
        self,
        clean_img: np.ndarray,
        bg_bgr: np.ndarray,
        nodes: List[ShapeNode],
        floating_texts: List[TextBox],
        mode: str = "auto",
    ) -> Tuple[List[EdgeLink], set]:
        mode_norm = (mode or "auto").strip().lower()
        if mode_norm == "architecture":
            return [], set()

        clean_img = self._ensure_bgr(clean_img)
        h, w = clean_img.shape[:2]
        if not nodes or h < 2 or w < 2:
            return [], set()

        # Light denoising to suppress JPEG ringing/compression specks while keeping thin lines intact
        denoised = cv2.GaussianBlur(clean_img, (3, 3), 0)
        denoised = cv2.medianBlur(denoised, 3)

        # Global canvas ink mask
        diff = np.linalg.norm(denoised.astype(np.float32) - bg_bgr.astype(np.float32), axis=2)
        ink = (diff > 30).astype(np.uint8) * 255

        # Inside parent containers (largest -> smallest), re-evaluate ink against the container's
        # own fill color so tinted containers don't flood the ink mask, while preserving inner arrows!
        containers = sorted(
            [n for n in nodes if n.has_children], key=lambda n: n.w * n.h, reverse=True
        )
        for cont in containers:
            pad_in = 6
            ix1, iy1 = max(0, cont.x + pad_in), max(0, cont.y + pad_in)
            ix2, iy2 = min(w, cont.x + cont.w - pad_in), min(h, cont.y + cont.h - pad_in)
            if ix2 > ix1 and iy2 > iy1:
                c_bgr = np.array(
                    [cont.fill_rgb[2], cont.fill_rgb[1], cont.fill_rgb[0]], dtype=np.float32
                )
                sub_diff = np.linalg.norm(
                    denoised[iy1:iy2, ix1:ix2].astype(np.float32) - c_bgr, axis=2
                )
                ink[iy1:iy2, ix1:ix2] = (sub_diff > 30).astype(np.uint8) * 255

        # Erase ALL detected shape borders (solid + dashed) on containers, full interiors on leaf boxes,
        # and all extracted IconGraphic bounding boxes (dilated by 4px)
        for n in nodes:
            if n.has_children:
                cv2.rectangle(
                    ink,
                    (max(0, n.x), max(0, n.y)),
                    (min(w - 1, n.x + n.w), min(h - 1, n.y + n.h)),
                    0,
                    thickness=18,
                )
            else:
                pad = 2
                st_l = (n.shape_type or "process").lower()
                if st_l == "decision":
                    d_pad = 7
                    pts_d = np.array(
                        [
                            [int(n.cx), max(0, n.y - d_pad)],
                            [min(w - 1, n.x + n.w + d_pad), int(n.cy)],
                            [int(n.cx), min(h - 1, n.y + n.h + d_pad)],
                            [max(0, n.x - d_pad), int(n.cy)],
                        ],
                        dtype=np.int32,
                    )
                    cv2.fillPoly(ink, [pts_d], 0)
                elif st_l in ("circle", "bullseye"):
                    cv2.ellipse(
                        ink,
                        (int(n.cx), int(n.cy)),
                        (max(2, n.w // 2 + pad), max(2, n.h // 2 + pad)),
                        0,
                        0,
                        360,
                        0,
                        -1,
                    )
                else:
                    cv2.rectangle(
                        ink,
                        (max(0, n.x - pad), max(0, n.y - pad)),
                        (min(w, n.x + n.w + pad), min(h, n.y + n.h + pad)),
                        0,
                        thickness=-1,
                    )
            for icon in n.icons:
                icx1 = max(0, icon.x - 4)
                icy1 = max(0, icon.y - 4)
                icx2 = min(w, icon.x + icon.w + 4)
                icy2 = min(h, icon.y + icon.h + 4)
                if icx2 > icx1 and icy2 > icy1:
                    ink[icy1:icy2, icx1:icx2] = 0

        # Erase floating legend swatches/symbols outside boxes (e.g. tiny dashed icon before ": External")
        for ft in floating_texts:
            if ft.text.lstrip().startswith(":"):
                lx1 = max(0, ft.x - max(45, ft.h * 3))
                ly1 = max(0, ft.y - 6)
                lx2 = min(w, ft.x + ft.w + 6)
                ly2 = min(h, ft.y + ft.h + 6)
                if lx2 > lx1 and ly2 > ly1:
                    ink[ly1:ly2, lx1:lx2] = 0

        # Drop isolated tiny JPEG specks before closing/bridging
        n_specks, speck_labels, speck_stats, _ = cv2.connectedComponentsWithStats(ink, connectivity=8)
        for sid in range(1, n_specks):
            s_area = speck_stats[sid, cv2.CC_STAT_AREA]
            s_w = speck_stats[sid, cv2.CC_STAT_WIDTH]
            s_h = speck_stats[sid, cv2.CC_STAT_HEIGHT]
            if s_area < 16 or (s_w < 7 and s_h < 7):
                ink[speck_labels == sid] = 0

        # Bridge small gaps only where short connector labels ("Yes"/"No") sit on a line
        bridge_mask = ink.copy()
        for ft in floating_texts:
            if len(ft.text) > 20 or ft.w > w * 0.20 or ft.h > h * 0.10:
                continue
            if ft.text.lstrip().startswith(":"):
                continue
            x1, y1 = max(0, ft.x - 6), max(0, ft.y - 6)
            x2, y2 = min(w, ft.x + ft.w + 6), min(h, ft.y + ft.h + 6)
            if x2 <= x1 or y2 <= y1:
                continue
            sub = bridge_mask[y1:y2, x1:x2]
            if sub.size > 0 and np.count_nonzero(sub) >= 6:
                bridge_mask[y1:y2, x1:x2] = cv2.dilate(sub, np.ones((5, 5), np.uint8), iterations=1)

        # Connect tiny 1-2px anti-aliasing breaks in thin lines without merging distant artifacts
        conn_mask = cv2.morphologyEx(
            bridge_mask, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
        )

        num_labels, labels, stats, _ = cv2.connectedComponentsWithStats(conn_mask, connectivity=8)

        node_map = {n.id: n for n in nodes}
        nested_count = sum(1 for n in nodes if n.parent_id is not None)
        is_nested_arch = len(nodes) >= 4 and (nested_count / float(len(nodes))) > 0.30
        reach = max(14, min(24, int(min(h, w) * 0.018)))
        edge_records: List[Tuple[EdgeLink, np.ndarray, bool]] = []
        single_node_arrow_comps: List[Tuple[ShapeNode, int, int, int, int, np.ndarray, np.ndarray]] = []

        for comp_id in range(1, num_labels):
            cx0 = int(stats[comp_id, cv2.CC_STAT_LEFT])
            cy0 = int(stats[comp_id, cv2.CC_STAT_TOP])
            cw = int(stats[comp_id, cv2.CC_STAT_WIDTH])
            ch = int(stats[comp_id, cv2.CC_STAT_HEIGHT])
            area = int(stats[comp_id, cv2.CC_STAT_AREA])
            span = math.hypot(cw, ch)

            if area < 35 or max(cw, ch) < 16 or span < 18 or cw <= 0 or ch <= 0:
                continue

            comp_ys, comp_xs = np.where(labels == comp_id)
            if comp_ys.size == 0 or comp_xs.size == 0:
                continue
            raw_mask = ink[comp_ys, comp_xs] > 0
            raw_ink = int(np.count_nonzero(raw_mask))
            if raw_ink < 24 or raw_ink < area * 0.35:
                continue

            # Reject compact non-line noise blobs
            bbox_area = float(cw * ch)
            fill_ratio = area / bbox_area if bbox_area > 0 else 1.0
            aspect = max(cw, ch) / float(max(1, min(cw, ch)))
            if aspect < 2.2 and fill_ratio > 0.42:
                continue

            raw_xs = comp_xs[raw_mask]
            raw_ys = comp_ys[raw_mask]
            if raw_xs.size == 0 or raw_ys.size == 0:
                continue

            # Reject leftover border fragments running parallel/collinear along any box edge
            if self._is_border_collinear(raw_xs, raw_ys, nodes):
                continue

            # Verify stroke continuity in un-bridged ink (reject fragmented dashed-border remnants)
            raw_sub = np.zeros((ch, cw), dtype=np.uint8)
            raw_sub[raw_ys - cy0, raw_xs - cx0] = 255
            n_rp, _, rp_stats, _ = cv2.connectedComponentsWithStats(raw_sub, connectivity=8)
            sig_pieces = []
            for rpid in range(1, n_rp):
                rpw = int(rp_stats[rpid, cv2.CC_STAT_WIDTH])
                rph = int(rp_stats[rpid, cv2.CC_STAT_HEIGHT])
                rpa = int(rp_stats[rpid, cv2.CC_STAT_AREA])
                if rpa >= 10 or max(rpw, rph) >= 6:
                    sig_pieces.append(math.hypot(rpw, rph))
            if len(sig_pieces) >= 3 and max(sig_pieces, default=0.0) < 0.45 * span:
                continue

            sub_mask = ((labels[cy0 : cy0 + ch, cx0 : cx0 + cw] == comp_id).astype(np.uint8)) * 255
            if sub_mask.ndim != 2 or sub_mask.size == 0:
                continue
            skel = self._skeletonize_mask(sub_mask)
            skel_len = max(1, int(np.count_nonzero(skel)))
            stroke_width = area / float(skel_len)
            if stroke_width > 14.0:
                continue

            local_eps = self._skeleton_endpoints(skel)
            if local_eps.ndim == 2 and local_eps.shape[0] > 0 and local_eps.shape[1] >= 2:
                ep_pts = local_eps + np.array([cx0, cy0])
            else:
                ep_pts = np.empty((0, 2), dtype=np.int32)

            # Find all nodes touched by this connector component (using actual un-bridged ink)
            touched = []  # (node, contact_x, contact_y, arrow_score, min_dist, ep_dist)
            for n in nodes:
                # Ignore outer diagram frames covering almost the entire canvas
                if n.has_children and n.w > w * 0.78 and n.h > h * 0.78:
                    continue
                dx = np.maximum(0, np.maximum(n.x - raw_xs, raw_xs - (n.x + n.w)))
                dy = np.maximum(0, np.maximum(n.y - raw_ys, raw_ys - (n.y + n.h)))
                dists = np.hypot(dx, dy)
                if dists.size == 0:
                    continue
                min_dist = float(np.min(dists))
                if min_dist <= reach:
                    near_idxs = np.where(dists <= min_dist + 3.0)[0]
                    if near_idxs.size == 0:
                        continue
                    r = 14
                    best_pt = (int(raw_xs[near_idxs[0]]), int(raw_ys[near_idxs[0]]))
                    best_score = -1
                    for cand_idx in near_idxs[:: max(1, len(near_idxs) // 8)]:
                        tx, ty = int(raw_xs[cand_idx]), int(raw_ys[cand_idx])
                        px1, py1 = max(0, tx - r), max(0, ty - r)
                        px2, py2 = min(w, tx + r), min(h, ty + r)
                        if px2 > px1 and py2 > py1:
                            sc = int(np.count_nonzero(ink[py1:py2, px1:px2]))
                        else:
                            sc = 0
                        if sc > best_score:
                            best_score = sc
                            best_pt = (tx, ty)
                    cx_pt, cy_pt = best_pt

                    if ep_pts.ndim == 2 and ep_pts.shape[0] >= 2 and ep_pts.shape[1] >= 2:
                        edx = np.maximum(0, np.maximum(n.x - ep_pts[:, 0], ep_pts[:, 0] - (n.x + n.w)))
                        edy = np.maximum(0, np.maximum(n.y - ep_pts[:, 1], ep_pts[:, 1] - (n.y + n.h)))
                        ep_dist = float(np.min(np.hypot(edx, edy)))
                    else:
                        ep_dist = min_dist

                    if ep_pts.ndim == 2 and ep_pts.shape[0] >= 2 and ep_dist > reach + 10 and min_dist > 8:
                        continue

                    is_geom_ah, geom_ah_score = self._detect_geometric_arrowhead(
                        raw_xs, raw_ys, cx_pt, cy_pt
                    )
                    touched.append(
                        (n, cx_pt, cy_pt, best_score, min_dist, ep_dist, is_geom_ah, geom_ah_score)
                    )

            if len(touched) == 1:
                # Track potential arrow-to-arrow T-junction branch (1 source node + free arrowhead tip)
                n_only, cx_only, cy_only, _, _, _, _, _ = touched[0]
                d_from_src = np.hypot(raw_xs - float(cx_only), raw_ys - float(cy_only))
                if d_from_src.size > 0:
                    far_idx = int(np.argmax(d_from_src))
                    if float(d_from_src[far_idx]) >= 18.0:
                        tip_x = int(raw_xs[far_idx])
                        tip_y = int(raw_ys[far_idx])
                        is_tip_ah, _ = self._detect_geometric_arrowhead(
                            raw_xs, raw_ys, tip_x, tip_y
                        )
                        if is_tip_ah:
                            single_node_arrow_comps.append(
                                (n_only, cx_only, cy_only, tip_x, tip_y, raw_xs, raw_ys)
                            )
                continue

            if len(touched) < 2:
                continue

            if len(touched) == 2:
                (n1, cx1, cy1, s1, d1, ep1, ah1, ahs1) = touched[0]
                (n2, cx2, cy2, s2, d2, ep2, ah2, ahs2) = touched[1]
                if self._is_ancestor_or_overlapping(n1, n2, node_map):
                    continue

                contact_dist = math.hypot(cx1 - cx2, cy1 - cy2)
                if contact_dist < 12 or contact_dist < 0.40 * span:
                    continue

                # Ensure shapes are separated across open canvas space
                gap_x = max(0, max(n1.x - (n2.x + n2.w), n2.x - (n1.x + n1.w)))
                gap_y = max(0, max(n1.y - (n2.y + n2.h), n2.y - (n1.y + n1.h)))
                if max(gap_x, gap_y) < 10 and contact_dist < 16:
                    continue

                has_geom_ah = (ah1 ^ ah2) or ((ah1 or ah2) and abs(ahs1 - ahs2) >= 0.45)
                has_arrowhead = has_geom_ah
                if self._is_tight_aligned_grid_pair(n1, n2) and not has_arrowhead:
                    continue
                if not has_arrowhead:
                    if mode_norm == "auto" and is_nested_arch:
                        continue
                    # Without a clear arrowhead, require tight endpoint contact on both sides
                    if max(d1, d2) > 10 or max(ep1, ep2) > reach:
                        continue

                if ah2 and not ah1:
                    src, dst = n1, n2
                elif ah1 and not ah2:
                    src, dst = n2, n1
                elif ah1 and ah2 and abs(ahs1 - ahs2) >= 0.35:
                    src, dst = (n1, n2) if ahs2 > ahs1 else (n2, n1)
                elif s2 > s1 * 1.18:
                    src, dst = n1, n2
                elif s1 > s2 * 1.18:
                    src, dst = n2, n1
                else:
                    if abs(n1.cy - n2.cy) > 25:
                        src, dst = (n1, n2) if n1.cy < n2.cy else (n2, n1)
                    else:
                        src, dst = (n1, n2) if n1.cx < n2.cx else (n2, n1)

                raw_pts = np.column_stack((raw_xs, raw_ys))
                if raw_pts.ndim == 2 and raw_pts.shape[0] > 0 and raw_pts.shape[1] >= 2:
                    e = EdgeLink(src_id=src.id, dst_id=dst.id)
                    edge_records.append((e, raw_pts, has_arrowhead))
            else:
                # 3+ touched shapes: use geodesic adjacency + geometric arrowhead detection
                local_contacts = [(t[1] - cx0, t[2] - cy0) for t in touched]
                adj = self._geodesic_adjacency(sub_mask, local_contacts)

                geom_dsts = [i for i, t in enumerate(touched) if t[6]]
                geom_srcs = [i for i, t in enumerate(touched) if not t[6]]
                scores = [t[3] for t in touched]
                min_s, max_s = min(scores), max(scores)
                comp_has_arrowhead = len(geom_dsts) > 0

                if geom_dsts and geom_srcs:
                    src_indices = geom_srcs
                    dst_indices = geom_dsts
                elif max_s > min_s * 1.25 and not (mode_norm == "auto" and is_nested_arch):
                    sorted_idx = sorted(range(len(touched)), key=lambda i: scores[i])
                    best_split = 1
                    best_ratio = -1.0
                    for m in range(1, len(sorted_idx)):
                        s_lo = scores[sorted_idx[m - 1]]
                        s_hi = scores[sorted_idx[m]]
                        ratio = (s_hi + 5.0) / (s_lo + 5.0)
                        if ratio > best_ratio:
                            best_ratio = ratio
                            best_split = m
                    src_indices = sorted_idx[:best_split]
                    dst_indices = sorted_idx[best_split:]
                else:
                    order = sorted(range(len(touched)), key=lambda i: (touched[i][0].cy, touched[i][0].cx))
                    src_indices = [order[0]]
                    dst_indices = order[1:]

                if not src_indices:
                    order = sorted(range(len(touched)), key=lambda i: (touched[i][3], touched[i][0].cy, touched[i][0].cx))
                    src_indices = [order[0]]
                    dst_indices = order[1:]
                if not dst_indices:
                    continue

                comp_pairs = set()
                candidate_links: List[Tuple[int, int]] = []

                def add_pair(si: int, ti: int) -> None:
                    if si == ti:
                        return
                    sn, tn = touched[si][0], touched[ti][0]
                    if sn.id == tn.id or self._is_ancestor_or_overlapping(sn, tn, node_map):
                        return
                    pair_has_ah = bool(touched[si][6] ^ touched[ti][6]) or bool(touched[ti][6])
                    if self._is_tight_aligned_grid_pair(sn, tn) and not pair_has_ah:
                        return
                    undirected = (min(sn.id, tn.id), max(sn.id, tn.id))
                    if undirected in comp_pairs:
                        return
                    comp_pairs.add(undirected)
                    candidate_links.append((si, ti))

                if len(src_indices) == 1:
                    si = src_indices[0]
                    reachable_targets = [ti for ti in dst_indices if ti in adj.get(si, {})]
                    chosen_targets = reachable_targets if reachable_targets else dst_indices
                    for ti in chosen_targets:
                        add_pair(si, ti)
                else:
                    matched_sources = set()
                    for ti in dst_indices:
                        reach_srcs = [si for si in src_indices if si in adj.get(ti, {})]
                        if reach_srcs:
                            best_si = min(reach_srcs, key=lambda si: adj[ti][si])
                        else:
                            best_si = min(
                                src_indices,
                                key=lambda si: math.hypot(
                                    touched[si][1] - touched[ti][1], touched[si][2] - touched[ti][2]
                                ),
                            )
                        matched_sources.add(best_si)
                        add_pair(best_si, ti)

                    for si in src_indices:
                        if si not in matched_sources:
                            reach_dsts = [ti for ti in dst_indices if ti in adj.get(si, {})]
                            if reach_dsts:
                                best_ti = min(reach_dsts, key=lambda ti: adj[si][ti])
                                add_pair(si, best_ti)

                if not candidate_links:
                    continue

                # Assign actual un-bridged ink pixels of this component to nearest branch endpoint
                raw_pts = np.column_stack((raw_xs, raw_ys))
                if raw_pts.ndim != 2 or raw_pts.shape[0] == 0 or raw_pts.shape[1] < 2:
                    continue
                if len(candidate_links) == 1:
                    si, ti = candidate_links[0]
                    e = EdgeLink(src_id=touched[si][0].id, dst_id=touched[ti][0].id)
                    pair_ah = bool(touched[si][6] ^ touched[ti][6]) or bool(touched[ti][6])
                    edge_records.append((e, raw_pts, pair_ah))
                else:
                    link_targets = np.array(
                        [[touched[ti][1], touched[ti][2]] for _, ti in candidate_links],
                        dtype=np.float32,
                    )
                    if link_targets.ndim != 2 or link_targets.shape[0] == 0 or link_targets.shape[1] < 2:
                        continue
                    dmat = np.hypot(
                        raw_pts[:, 0:1].astype(np.float32) - link_targets[:, 0][None, :],
                        raw_pts[:, 1:2].astype(np.float32) - link_targets[:, 1][None, :],
                    )
                    owner = np.argmin(dmat, axis=1)
                    for l_idx, (si, ti) in enumerate(candidate_links):
                        s_node = touched[si][0]
                        t_node = touched[ti][0]
                        e = EdgeLink(src_id=s_node.id, dst_id=t_node.id)
                        branch_pts = raw_pts[owner == l_idx]
                        if branch_pts.ndim != 2 or branch_pts.shape[0] == 0 or branch_pts.shape[1] < 2:
                            branch_pts = np.array(
                                [[touched[si][1], touched[si][2]], [touched[ti][1], touched[ti][2]]],
                                dtype=np.int32,
                            )
                        pair_ah = bool(touched[si][6] ^ touched[ti][6]) or bool(touched[ti][6])
                        edge_records.append((e, branch_pts, pair_ah))

        # Resolve arrow-to-arrow T-junction merges (branch arrow ending on another connector trunk)
        for src_node, sx_pt, sy_pt, tx_pt, ty_pt, s_xs, s_ys in single_node_arrow_comps:
            best_trunk_edge: Optional[EdgeLink] = None
            best_merge_pt: Optional[Tuple[int, int]] = None
            best_t_dist = 24.0
            for e_trunk, t_pts, _ in edge_records:
                if t_pts.ndim != 2 or t_pts.shape[0] == 0 or t_pts.shape[1] < 2:
                    continue
                if e_trunk.dst_id == src_node.id:
                    continue
                dists = np.hypot(t_pts[:, 0] - float(tx_pt), t_pts[:, 1] - float(ty_pt))
                min_idx = int(np.argmin(dists))
                md = float(dists[min_idx])
                if md < best_t_dist:
                    best_t_dist = md
                    best_trunk_edge = e_trunk
                    best_merge_pt = (int(t_pts[min_idx, 0]), int(t_pts[min_idx, 1]))
            if best_trunk_edge is not None and best_merge_pt is not None:
                raw_pts = np.column_stack((s_xs, s_ys))
                if raw_pts.ndim == 2 and raw_pts.shape[0] > 0 and raw_pts.shape[1] >= 2:
                    mx, my = best_merge_pt
                    wps = (
                        [(sx_pt, sy_pt), (mx, sy_pt), (mx, my)]
                        if abs(mx - sx_pt) > 12 and abs(my - sy_pt) > 12
                        else [(sx_pt, sy_pt), (mx, my)]
                    )
                    e_merge = EdgeLink(
                        src_id=src_node.id,
                        dst_id=best_trunk_edge.dst_id,
                        dst_point=(mx, my),
                        waypoints=wps,
                    )
                    edge_records.append((e_merge, raw_pts, True))

        # Auto-mode architecture safeguard: if >30% of boxes are nested inside parents
        # and zero high-confidence geometric arrowheads exist, discard all unarrowed lines
        if mode_norm == "auto" and is_nested_arch and not any(has_ah for _, _, has_ah in edge_records):
            return [], set()

        # Sample actual stroke color along each edge
        for e, pts, _ in edge_records:
            if pts.ndim == 2 and pts.shape[0] > 0 and pts.shape[1] >= 2:
                xs_c = np.clip(pts[:, 0].astype(int), 0, w - 1)
                ys_c = np.clip(pts[:, 1].astype(int), 0, h - 1)
                med_bgr = np.median(clean_img[ys_c, xs_c], axis=0).astype(int)
                e.line_rgb = (int(med_bgr[2]), int(med_bgr[1]), int(med_bgr[0]))

        edges = [rec[0] for rec in edge_records]
        edge_segments = [(rec[0], rec[1]) for rec in edge_records]

        # Attach floating text ("Yes", "No", etc.) only when genuinely near a real connector
        used_floating_idxs = set()
        for ft_idx, ft in enumerate(floating_texts):
            if ft.text.lstrip().startswith(":") or len(ft.text) > 25:
                continue
            best_edge = None
            best_dist = 65.0
            for e, pts in edge_segments:
                if pts.ndim != 2 or pts.shape[0] == 0 or pts.shape[1] < 2:
                    continue
                dists = np.hypot(pts[:, 0] - ft.cx, pts[:, 1] - ft.cy)
                d = float(np.min(dists))
                if d < best_dist:
                    best_dist = d
                    best_edge = e
            if best_edge is not None:
                if best_edge.label and best_edge.label_pos is not None:
                    px, py = best_edge.label_pos
                    if abs(ft.cy - py) > 28 or abs(ft.cx - px) > 90:
                        continue
                best_edge.label = f"{best_edge.label} {ft.text}".strip()
                best_edge.label_pos = (int(round(ft.cx)), int(round(ft.cy)))
                used_floating_idxs.add(ft_idx)

        # Deduplicate edges and drop accidental duplicate reverse edges
        unique_edges = []
        seen = set()
        for e in edges:
            key = (e.src_id, e.dst_id)
            rev_key = (e.dst_id, e.src_id)
            if key not in seen and rev_key not in seen:
                seen.add(key)
                unique_edges.append(e)
        return unique_edges, used_floating_idxs

    @staticmethod
    def _group_tbs_into_blocks(tbs: List[TextBox]) -> List[Tuple[int, int, int, int, str]]:
        """
        Group TextBoxes into distinct spatial text blocks (splitting wide horizontal gaps
        such as two sub-labels side-by-side and large vertical gaps around icons).
        Returns list of (x, y, w, h, text).
        """
        if not tbs:
            return []

        ordered = sorted(tbs, key=lambda t: (round(t.cy / 12), t.x))
        rows: List[List[TextBox]] = [[ordered[0]]]
        for t in ordered[1:]:
            row_cy = float(np.mean([r.cy for r in rows[-1]]))
            row_h = float(np.mean([r.h for r in rows[-1]]))
            if abs(t.cy - row_cy) < max(12.0, min(t.h, row_h) * 0.65):
                rows[-1].append(t)
            else:
                rows.append([t])

        # Split each row horizontally if there's a wide gap between distinct sub-labels
        line_segments: List[Tuple[int, int, int, int, str, int]] = []  # (x, y, w, h, text, row_seg_count)
        for row in rows:
            row.sort(key=lambda z: z.x)
            segs: List[List[TextBox]] = [[row[0]]]
            for t in row[1:]:
                prev = segs[-1][-1]
                h_gap = t.x - (prev.x + prev.w)
                if h_gap > max(20.0, min(prev.h, t.h) * 1.35):
                    segs.append([t])
                else:
                    segs[-1].append(t)
            for seg in segs:
                x1 = min(z.x for z in seg)
                y1 = min(z.y for z in seg)
                x2 = max(z.x + z.w for z in seg)
                y2 = max(z.y + z.h for z in seg)
                txt = " ".join(z.text for z in seg)
                line_segments.append((x1, y1, max(1, x2 - x1), max(1, y2 - y1), txt, len(segs)))

        # Merge vertically adjacent single-column lines into paragraphs
        blocks: List[Tuple[int, int, int, int, str]] = []
        cur: Optional[Tuple[int, int, int, int, str, int]] = None
        for seg in line_segments:
            sx, sy, sw, sh, stxt, scount = seg
            if cur is None:
                cur = seg
                continue
            cx1, cy1, cw1, ch1, ctxt, ccount = cur
            v_gap = sy - (cy1 + ch1)
            center_dx = abs((sx + sw * 0.5) - (cx1 + cw1 * 0.5))
            if (
                scount == 1
                and ccount == 1
                and v_gap <= max(14.0, min(sh, ch1) * 0.90)
                and center_dx <= max(sw, cw1) * 0.65
            ):
                nx1 = min(cx1, sx)
                ny1 = min(cy1, sy)
                nx2 = max(cx1 + cw1, sx + sw)
                ny2 = max(cy1 + ch1, sy + sh)
                cur = (nx1, ny1, nx2 - nx1, ny2 - ny1, f"{ctxt}\n{stxt}", 1)
            else:
                blocks.append((cx1, cy1, cw1, ch1, ctxt))
                cur = seg
        if cur is not None:
            blocks.append((cur[0], cur[1], cur[2], cur[3], cur[4]))
        return blocks

    @staticmethod
    def _sample_text_color(img: np.ndarray, x: int, y: int, w_box: int, h_box: int) -> Tuple[int, int, int]:
        h, w = img.shape[:2]
        x1, y1 = max(0, x), max(0, y)
        x2, y2 = min(w, x + w_box), min(h, y + h_box)
        patch = img[y1:y2, x1:x2]
        if patch.size == 0:
            return (0, 0, 0)
        bg = np.median(patch, axis=(0, 1))
        dists = np.linalg.norm(patch.astype(np.float32) - bg.astype(np.float32), axis=2)
        fg = patch[dists > 25]
        if fg.size > 0:
            bgr = np.median(fg, axis=0).astype(int)
            return (int(bgr[2]), int(bgr[1]), int(bgr[0]))
        return (0, 0, 0)

    def _finalize_text_layout(
        self,
        orig_img: np.ndarray,
        nodes: List[ShapeNode],
        node_texts: Dict[int, List[TextBox]],
        floating_texts: List[TextBox],
        used_floating_idxs: set,
    ) -> List[FloatingTextShape]:
        text_shapes: List[FloatingTextShape] = []
        img_w_can = max(1, int(orig_img.shape[1])) if orig_img is not None and orig_img.ndim >= 2 else 1000
        vis_scale = 10.0 / float(img_w_can)

        def est_font_pt(px_heights: List[int], default_pt: float = 10.0) -> float:
            if not px_heights:
                return default_pt
            med_h = float(np.median(px_heights))
            pt = med_h * vis_scale * 72.0 * 0.78
            return round(max(7.0, min(13.0, pt)), 1)

        def tbs_in_block(pool: List[TextBox], bx: int, by: int, bw: int, bh: int) -> List[int]:
            return [
                t.h
                for t in pool
                if (bx - 4 <= t.cx <= bx + bw + 4) and (by - 4 <= t.cy <= by + bh + 4)
            ]

        for n in nodes:
            tbs = node_texts.get(n.id, [])
            if not tbs:
                continue
            blocks = self._group_tbs_into_blocks(tbs)
            if not blocks:
                continue

            if n.has_children:
                # Container header: place at top/left/middle based on observed text position
                n.text = "\n".join(b[4] for b in blocks)
                n.font_pt = est_font_pt([t.h for t in tbs], 10.5)
                avg_cx = float(np.mean([t.cx for t in tbs]))
                avg_cy = float(np.mean([t.cy for t in tbs]))
                rel_y = (avg_cy - n.y) / max(1.0, float(n.h))
                rel_x = (avg_cx - n.x) / max(1.0, float(n.w))
                n.vert_align = 0 if rel_y < 0.35 else (2 if rel_y > 0.72 else 1)
                n.horz_align = 0 if rel_x < 0.35 else (2 if rel_x > 0.72 else 1)
            elif n.icons and len(blocks) >= 2:
                # Leaf box with icons + multiple distinct text blocks (e.g. title + sub-labels):
                # keep top title on shape at VerticalAlign=0 and emit sub-labels as FloatingTextShapes
                top_b = blocks[0]
                n.text = top_b[4]
                n.font_pt = est_font_pt(
                    tbs_in_block(tbs, top_b[0], top_b[1], top_b[2], top_b[3]) or [t.h for t in tbs],
                    9.5,
                )
                n.vert_align = 0
                rel_bx = (top_b[0] + top_b[2] * 0.5 - n.x) / max(1.0, float(n.w))
                n.horz_align = 0 if rel_bx < 0.32 else (2 if rel_bx > 0.68 else 1)

                for bx, by, bw, bh, btext in blocks[1:]:
                    txt_rgb = self._sample_text_color(orig_img, bx, by, bw, bh)
                    sub_pt = est_font_pt(tbs_in_block(tbs, bx, by, bw, bh) or [bh], 8.5)
                    text_shapes.append(
                        FloatingTextShape(
                            x=bx,
                            y=by,
                            w=max(bw + 8, 24),
                            h=max(bh + 4, 16),
                            text=btext,
                            horz_align=1,
                            vert_align=1,
                            font_pt=sub_pt,
                            rgb=txt_rgb,
                        )
                    )
            elif n.icons and len(blocks) == 1:
                bx, by, bw, bh, btext = blocks[0]
                n.text = btext
                n.font_pt = est_font_pt(tbs_in_block(tbs, bx, by, bw, bh) or [t.h for t in tbs], 9.5)
                rel_by = (by + bh * 0.5 - n.y) / max(1.0, float(n.h))
                rel_bx = (bx + bw * 0.5 - n.x) / max(1.0, float(n.w))
                n.vert_align = 0 if rel_by < 0.40 else (2 if rel_by > 0.65 else 1)
                n.horz_align = 0 if rel_bx < 0.32 else (2 if rel_bx > 0.68 else 1)
            else:
                n.text = "\n".join(b[4] for b in blocks)
                n.font_pt = est_font_pt([t.h for t in tbs], 10.0)
                n.vert_align = 1
                n.horz_align = 1

        # Emit floating text outside all boxes (not consumed by connectors) as borderless transparent text shapes
        unused_fts = [
            ft for idx, ft in enumerate(floating_texts) if idx not in used_floating_idxs
        ]
        for bx, by, bw, bh, btext in self._group_tbs_into_blocks(unused_fts):
            txt_rgb = self._sample_text_color(orig_img, bx, by, bw, bh)
            ft_pt = est_font_pt(tbs_in_block(unused_fts, bx, by, bw, bh) or [bh], 10.0)
            text_shapes.append(
                FloatingTextShape(
                    x=bx,
                    y=by,
                    w=max(bw + 10, 28),
                    h=max(bh + 4, 18),
                    text=btext,
                    horz_align=0,
                    vert_align=1,
                    font_pt=ft_pt,
                    rgb=txt_rgb,
                )
            )

        return text_shapes

    @staticmethod
    def _bbox_iou(b1, b2) -> float:
        x1, y1, w1, h1 = b1
        x2, y2, w2, h2 = b2
        xi1, yi1 = max(x1, x2), max(y1, y2)
        xi2, yi2 = min(x1 + w1, x2 + w2), min(y1 + h1, y2 + h2)
        inter = max(0, xi2 - xi1) * max(0, yi2 - yi1)
        union = w1 * h1 + w2 * h2 - inter
        return inter / float(union) if union > 0 else 0.0

    @staticmethod
    def _draw_dashed_rect(
        vis: np.ndarray, pt1: Tuple[int, int], pt2: Tuple[int, int], color: Tuple[int, int, int], thickness: int = 3
    ) -> None:
        x1, y1 = pt1
        x2, y2 = pt2
        dash_len = 10
        for x in range(x1, x2, dash_len * 2):
            cv2.line(vis, (x, y1), (min(x2, x + dash_len), y1), color, thickness)
            cv2.line(vis, (x, y2), (min(x2, x + dash_len), y2), color, thickness)
        for y in range(y1, y2, dash_len * 2):
            cv2.line(vis, (x1, y), (x1, min(y2, y + dash_len)), color, thickness)
            cv2.line(vis, (x2, y), (x2, min(y2, y + dash_len)), color, thickness)

    @staticmethod
    def _save_debug_image(img: np.ndarray, graph: DiagramGraph, out_path: str) -> None:
        vis = img.copy()
        node_map = {n.id: n for n in graph.nodes}
        colors = {
            "process": (255, 100, 0),
            "decision": (0, 165, 255),
            "terminator": (0, 200, 0),
            "data": (200, 0, 200),
            "document": (150, 150, 0),
            "circle": (0, 0, 255),
        }
        for n in graph.nodes:
            c = colors.get(n.shape_type, (255, 0, 0))
            if n.is_dashed:
                OfflineFlowchartAnalyzer._draw_dashed_rect(
                    vis, (n.x, n.y), (n.x + n.w, n.y + n.h), c, 3
                )
            else:
                cv2.rectangle(vis, (n.x, n.y), (n.x + n.w, n.y + n.h), c, 3)

            tag_parts = [f"#{n.id}", "container" if n.has_children else n.shape_type]
            if n.is_dashed:
                tag_parts.append("DASHED")
            label = " ".join(tag_parts)
            cv2.putText(vis, label, (n.x, max(18, n.y - 6)), cv2.FONT_HERSHEY_SIMPLEX, 0.55, c, 2)

            for icon in n.icons:
                cv2.rectangle(
                    vis,
                    (icon.x, icon.y),
                    (icon.x + icon.w, icon.y + icon.h),
                    (255, 0, 255),
                    2,
                )
                cv2.putText(
                    vis,
                    "icon",
                    (icon.x, max(14, icon.y - 3)),
                    cv2.FONT_HERSHEY_SIMPLEX,
                    0.42,
                    (255, 0, 255),
                    1,
                )

        for ts in graph.text_shapes:
            cv2.rectangle(vis, (ts.x, ts.y), (ts.x + ts.w, ts.y + ts.h), (0, 180, 120), 1)

        for e in graph.edges:
            if e.src_id in node_map and e.dst_id in node_map:
                s, d = node_map[e.src_id], node_map[e.dst_id]
                p1 = (int(s.cx), int(s.cy))
                p2 = (int(d.cx), int(d.cy))
                cv2.arrowedLine(vis, p1, p2, (0, 0, 220), 2, tipLength=0.05)
                if e.label:
                    mid = ((p1[0] + p2[0]) // 2, (p1[1] + p2[1]) // 2)
                    cv2.putText(vis, e.label, mid, cv2.FONT_HERSHEY_SIMPLEX, 0.6, (0, 0, 200), 2)
        cv2.imwrite(out_path, vis)


# ==============================================================================
# OPTIONAL LOCAL OFFLINE VLM ENGINE (Ollama - 100% Local, Zero Cloud)
# ==============================================================================

VLM_UNIVERSAL_PROMPT = (
    "Analyze this diagram image (flowchart, architecture, UML, network topology, or system diagram) "
    "with high precision. Return ONLY valid JSON with keys 'nodes', 'edges', and 'graphics'.\n"
    "1) 'nodes': list of primitive/container shapes:\n"
    "   {\"id\": 1, \"shape_type\": \"process|rounded_rect|terminator|decision|hexagon|cylinder|data|"
    "document|note|package|circle|bullseye|bar\", "
    "\"x_pct\": 0-100, \"y_pct\": 0-100, \"w_pct\": 1-100, \"h_pct\": 1-100, "
    "\"angle_deg\": 0, \"line_pattern\": 1, \"is_borderless\": false, "
    "\"text\": \"exact text\", \"tab_label\": \"optional UML package tab\"}\n"
    "   (line_pattern: 1=solid, 2=dashed, 3=dotted)\n"
    "2) 'edges': list of connectors/arrows:\n"
    "   {\"src_id\": 1, \"dst_id\": 2, \"label\": \"\", \"line_pattern\": 1, "
    "\"waypoints_pct\": [[x_pct, y_pct], ...], \"has_start_arrow\": false, \"has_end_arrow\": true}\n"
    "3) 'graphics': non-primitive illustrations/icons/logos (3D servers, towers, cloud/brand logos):\n"
    "   {\"x_pct\": 0-100, \"y_pct\": 0-100, \"w_pct\": 1-100, \"h_pct\": 1-100, \"label\": \"\"}\n"
    "Use exact top-left percentage coordinates (0-100). Output JSON only."
)


def _extract_json_from_vlm(raw_text: str) -> dict:
    txt = (raw_text or "").strip()
    if txt.startswith("```"):
        lines = txt.splitlines()
        if lines and lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip().startswith("```"):
            lines = lines[:-1]
        txt = "\n".join(lines).strip()
    start = txt.find("{")
    end = txt.rfind("}")
    if start != -1 and end > start:
        txt = txt[start : end + 1]
    return json.loads(txt)


def _refine_vlm_graph_with_opencv(
    raw_bgr: np.ndarray,
    parsed: dict,
    extract_icons: bool = True,
    debug_out_path: Optional[str] = None,
) -> DiagramGraph:
    """
    OpenCV Post-Refinement on VLM JSON output:
    - Snaps node bboxes within ±3% to real pixel edges
    - Samples exact fill_rgb, border_rgb, and edge line_rgb
    - Crops 'graphics' entries directly from raw_bgr into borderless PNGs
    - Runs Pass-2 zoomed RapidOCR fallback on empty non-container text boxes
    """
    img = OfflineFlowchartAnalyzer._ensure_bgr(raw_bgr)
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    border_ink = cv2.Canny(cv2.GaussianBlur(gray, (3, 3), 0), 25, 85)
    bg_color = np.median(
        np.concatenate([img[0, :], img[-1, :], img[:, 0], img[:, -1]], axis=0), axis=0
    )

    snap_rx = max(3, int(round(w * 0.03)))
    snap_ry = max(3, int(round(h * 0.03)))

    def snap_coord(val: int, is_x: bool) -> int:
        limit = w if is_x else h
        radius = snap_rx if is_x else snap_ry
        lo = max(0, val - radius)
        hi = min(limit - 1, val + radius)
        if hi <= lo:
            return max(0, min(limit, val))
        if is_x:
            proj = np.sum(border_ink[:, lo : hi + 1] > 0, axis=0)
        else:
            proj = np.sum(border_ink[lo : hi + 1, :] > 0, axis=1)
        if proj.size == 0 or int(np.max(proj)) < 6:
            return max(0, min(limit, val))
        best_off = int(np.argmax(proj))
        return lo + best_off

    nodes: List[ShapeNode] = []
    valid_types = {
        "process", "rounded_rect", "terminator", "decision", "hexagon",
        "cylinder", "data", "document", "note", "package", "circle",
        "bullseye", "bar", "graphic",
    }
    raw_nodes = (
        parsed.get("nodes")
        or parsed.get("shapes")
        or parsed.get("boxes")
        or parsed.get("elements")
        or []
    )

    def _parse_bbox(item: dict, def_w_pct: float = 15.0, def_h_pct: float = 8.0) -> Tuple[int, int, int, int]:
        bbox_2d = item.get("bbox_2d")
        if isinstance(bbox_2d, (list, tuple)) and len(bbox_2d) >= 4:
            bx1, by1, bx2, by2 = (float(bbox_2d[0]), float(bbox_2d[1]), float(bbox_2d[2]), float(bbox_2d[3]))
            mx = max(bx1, by1, bx2, by2)
            if mx <= 100.0:
                sx, sy = w / 100.0, h / 100.0
            elif mx <= 1005.0:
                sx, sy = w / 1000.0, h / 1000.0
            else:
                sx, sy = 1.0, 1.0
            px1 = int(round(min(bx1, bx2) * sx))
            py1 = int(round(min(by1, by2) * sy))
            px2 = int(round(max(bx1, bx2) * sx))
            py2 = int(round(max(by1, by2) * sy))
            return px1, py1, max(12, px2 - px1), max(10, py2 - py1)
        px = int(round(float(item.get("x_pct", 10)) / 100.0 * w))
        py = int(round(float(item.get("y_pct", 10)) / 100.0 * h))
        pw = max(12, int(round(float(item.get("w_pct", def_w_pct)) / 100.0 * w)))
        ph = max(10, int(round(float(item.get("h_pct", def_h_pct)) / 100.0 * h)))
        return px, py, pw, ph

    for idx, n in enumerate(raw_nodes, start=1):
        nid = int(n.get("id", idx))
        st = str(n.get("shape_type", "process")).lower().strip()
        if st not in valid_types:
            st = "process"
        x, y, bw, bh = _parse_bbox(n, 15.0, 8.0)
        is_borderless = bool(n.get("is_borderless", False))

        if not is_borderless and st not in ("circle", "bullseye"):
            sx1 = snap_coord(x, True)
            sx2 = snap_coord(x + bw, True)
            sy1 = snap_coord(y, False)
            sy2 = snap_coord(y + bh, False)
            if sx2 - sx1 >= 12:
                x, bw = sx1, sx2 - sx1
            if sy2 - sy1 >= 10:
                y, bh = sy1, sy2 - sy1

        x = max(0, min(w - 12, x))
        y = max(0, min(h - 10, y))
        bw = max(12, min(w - x, bw))
        bh = max(10, min(h - y, bh))

        # Sample interior fill & border color directly from raw_bgr
        ix1, iy1 = min(w - 1, x + max(3, bw // 6)), min(h - 1, y + max(3, bh // 6))
        ix2, iy2 = max(ix1 + 1, x + bw - max(3, bw // 6)), max(iy1 + 1, y + bh - max(3, bh // 6))
        interior = img[iy1:iy2, ix1:ix2]
        if interior.size > 0:
            fbgr = np.median(interior.reshape(-1, 3), axis=0).astype(int)
            fill_rgb = (int(fbgr[2]), int(fbgr[1]), int(fbgr[0]))
        else:
            fill_rgb = (255, 255, 255)

        border_rgb = (40, 40, 40)
        if not is_borderless:
            rim_pts = []
            for yy in (max(0, y), min(h - 1, y + bh - 1)):
                rim_pts.append(img[yy, x : x + bw])
            for xx in (max(0, x), min(w - 1, x + bw - 1)):
                rim_pts.append(img[y : y + bh, xx])
            if rim_pts:
                rim_arr = np.concatenate(rim_pts, axis=0)
                if rim_arr.ndim == 2 and rim_arr.shape[0] > 0:
                    d_rim = np.linalg.norm(rim_arr.astype(np.float32) - np.array([fill_rgb[2], fill_rgb[1], fill_rgb[0]], dtype=np.float32), axis=1)
                    dark = rim_arr[d_rim > 24]
                    if dark.size > 0:
                        bbgr = np.median(dark, axis=0).astype(int)
                        border_rgb = (int(bbgr[2]), int(bbgr[1]), int(bbgr[0]))

        lp = 2 if n.get("is_dashed") else int(n.get("line_pattern", 1))
        nodes.append(
            ShapeNode(
                id=nid,
                shape_type=st,
                x=x,
                y=y,
                w=bw,
                h=bh,
                text=str(n.get("text", "")).strip(),
                fill_rgb=fill_rgb,
                border_rgb=border_rgb,
                is_dashed=(lp == 2),
                angle_deg=float(n.get("angle_deg", 0.0)),
                line_pattern=lp,
                is_borderless=is_borderless,
                tab_label=str(n.get("tab_label", "")).strip(),
            )
        )

    OfflineFlowchartAnalyzer._build_hierarchy(nodes)
    for n in nodes:
        if n.has_children:
            n.vert_align = 0

    # Crop non-primitive graphics directly from raw_bgr as borderless PNGs
    tmp_dir = Path(tempfile.gettempdir()) / "flowchart_visio_icons"
    tmp_dir.mkdir(exist_ok=True)
    next_id = max((n.id for n in nodes), default=0) + 1
    if extract_icons:
        for g_idx, g in enumerate(parsed.get("graphics", []) or [], start=1):
            gx, gy, gw, gh = _parse_bbox(g, 8.0, 8.0)
            gx = max(0, gx)
            gy = max(0, gy)
            gx2, gy2 = min(w, gx + gw), min(h, gy + gh)
            if gx2 <= gx + 4 or gy2 <= gy + 4:
                continue
            crop = img[gy:gy2, gx:gx2]
            diff_bg = np.linalg.norm(crop.astype(np.float32) - bg_color.astype(np.float32), axis=2)
            pts = np.argwhere(diff_bg > 22)
            if pts.ndim == 2 and pts.shape[0] >= 10:
                py1 = max(0, int(np.min(pts[:, 0])) - 2)
                py2 = min(crop.shape[0], int(np.max(pts[:, 0])) + 3)
                px1 = max(0, int(np.min(pts[:, 1])) - 2)
                px2 = min(crop.shape[1], int(np.max(pts[:, 1])) + 3)
                crop = crop[py1:py2, px1:px2]
                gx, gy = gx + px1, gy + py1
            if crop.size == 0:
                continue
            g_file = tmp_dir / f"vlm_graphic_{next_id}_{g_idx}.png"
            cv2.imwrite(str(g_file), crop)
            nodes.append(
                ShapeNode(
                    id=next_id,
                    shape_type="graphic",
                    x=gx,
                    y=gy,
                    w=crop.shape[1],
                    h=crop.shape[0],
                    text=str(g.get("label", "")).strip(),
                    is_borderless=True,
                    icons=[
                        IconGraphic(
                            x=gx,
                            y=gy,
                            w=crop.shape[1],
                            h=crop.shape[0],
                            png_path=str(g_file),
                        )
                    ],
                )
            )
            next_id += 1

    # Pass-2 zoomed RapidOCR fallback on empty non-container boxes
    if RapidOCR is not None:
        empty_nodes = [n for n in nodes if not n.text and not n.has_children and n.shape_type not in ("circle", "bullseye", "bar", "graphic")]
        if empty_nodes:
            try:
                ocr_inst = RapidOCR()
                for n in empty_nodes:
                    rx1, ry1 = max(0, n.x + 2), max(0, n.y + 2)
                    rx2, ry2 = min(w, n.x + n.w - 2), min(h, n.y + n.h - 2)
                    if rx2 - rx1 < 12 or ry2 - ry1 < 10:
                        continue
                    sub = img[ry1:ry2, rx1:rx2]
                    fbgr = (int(n.fill_rgb[2]), int(n.fill_rgb[1]), int(n.fill_rgb[0]))
                    up = cv2.resize(sub, (sub.shape[1] * 3, sub.shape[0] * 3), interpolation=cv2.INTER_LANCZOS4)
                    padded = cv2.copyMakeBorder(up, 16, 16, 16, 16, cv2.BORDER_CONSTANT, value=fbgr)
                    res, _ = ocr_inst(padded)
                    if res:
                        texts = [str(it[1]).strip() for it in res if len(it) >= 3 and float(it[2]) >= 0.45 and str(it[1]).strip()]
                        if texts:
                            n.text = " ".join(texts)
            except Exception:
                pass

    # Build edges with polyline waypoints & sampled stroke color
    node_map = {n.id: n for n in nodes}
    edges: List[EdgeLink] = []
    raw_edges = (
        parsed.get("edges")
        or parsed.get("connections")
        or parsed.get("arrows")
        or []
    )
    for e in raw_edges:
        src_id = int(e.get("src_id", 0))
        dst_id = int(e.get("dst_id", 0))
        raw_wps = e.get("waypoints_pct", []) or []
        wps: List[Tuple[int, int]] = []
        for wp in raw_wps:
            if isinstance(wp, (list, tuple)) and len(wp) >= 2:
                wps.append(
                    (
                        max(0, min(w - 1, int(round(float(wp[0]) / 100.0 * w)))),
                        max(0, min(h - 1, int(round(float(wp[1]) / 100.0 * h)))),
                    )
                )
        line_rgb = (40, 40, 40)
        sample_pts = wps
        if not sample_pts and src_id in node_map and dst_id in node_map:
            sn, dn = node_map[src_id], node_map[dst_id]
            sample_pts = [(int(sn.cx), int(sn.cy)), (int(dn.cx), int(dn.cy))]
        if len(sample_pts) >= 2:
            mid_x = max(0, min(w - 1, (sample_pts[0][0] + sample_pts[-1][0]) // 2))
            mid_y = max(0, min(h - 1, (sample_pts[0][1] + sample_pts[-1][1]) // 2))
            patch = img[max(0, mid_y - 4) : min(h, mid_y + 5), max(0, mid_x - 4) : min(w, mid_x + 5)]
            if patch.size > 0:
                d_bg = np.linalg.norm(patch.astype(np.float32) - bg_color.astype(np.float32), axis=2)
                fg = patch[d_bg > 25]
                if fg.size > 0:
                    bgr_m = np.median(fg, axis=0).astype(int)
                    line_rgb = (int(bgr_m[2]), int(bgr_m[1]), int(bgr_m[0]))
        edges.append(
            EdgeLink(
                src_id=src_id,
                dst_id=dst_id,
                label=str(e.get("label", "")).strip(),
                waypoints=wps,
                line_rgb=line_rgb,
                line_pattern=int(e.get("line_pattern", 1)),
                has_end_arrow=bool(e.get("has_end_arrow", True)),
                has_start_arrow=bool(e.get("has_start_arrow", False)),
            )
        )

    graph = DiagramGraph(img_w=w, img_h=h, nodes=nodes, edges=edges)
    if debug_out_path:
        OfflineFlowchartAnalyzer._save_debug_image(img, graph, debug_out_path)
    return graph


OLLAMA_JSON_SCHEMA = {
    "type": "object",
    "properties": {
        "nodes": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "integer"},
                    "shape_type": {
                        "type": "string",
                        "enum": [
                            "process", "rounded_rect", "terminator", "decision",
                            "hexagon", "cylinder", "data", "note", "package",
                            "circle", "bullseye", "bar", "graphic",
                        ],
                    },
                    "bbox_2d": {
                        "type": "array",
                        "items": {"type": "number"},
                        "minItems": 4,
                        "maxItems": 4,
                    },
                    "text": {"type": "string"},
                    "is_dashed": {"type": "boolean"},
                },
                "required": ["id", "shape_type", "bbox_2d", "text"],
            },
        },
        "edges": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "src_id": {"type": "integer"},
                    "dst_id": {"type": "integer"},
                    "label": {"type": "string"},
                },
                "required": ["src_id", "dst_id", "label"],
            },
        },
        "graphics": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "bbox_2d": {
                        "type": "array",
                        "items": {"type": "number"},
                        "minItems": 4,
                        "maxItems": 4,
                    },
                    "label": {"type": "string"},
                },
                "required": ["bbox_2d", "label"],
            },
        },
    },
    "required": ["nodes", "edges", "graphics"],
}


def analyze_with_vlm(
    image_path: str,
    provider: str = "ollama",
    model: str = "moondream:latest",
    api_key: str = "",
    extract_icons: bool = True,
    debug_out_path: Optional[str] = None,
    log_fn=None,
    ollama_max_dim: int = 640,
) -> DiagramGraph:
    """
    Universal VLM + OpenCV Precision Hybrid analyzer supporting:
    - 'ollama' (100% offline local VLM)
    - 'gemini' (Google Gemini Vision API via GEMINI_API_KEY)
    - 'openai' (OpenAI Vision API via OPENAI_API_KEY)
    """
    raw_img = cv2.imread(image_path, cv2.IMREAD_UNCHANGED)
    img = OfflineFlowchartAnalyzer._ensure_bgr(raw_img, image_path)

    prov = (provider or "ollama").strip().lower()
    if prov == "ollama":
        oll_model = model.strip() or "moondream:latest"
        emit = log_fn if log_fn is not None else print
        ih, iw = img.shape[:2]

        # Fast local RapidOCR pass on full-res image -> 0-1000 [x1, y1, x2, y2, text] hints
        ocr_hints = []
        if RapidOCR is not None:
            try:
                ocr_res, _ = RapidOCR()(img)
                if ocr_res:
                    for item in ocr_res[:60]:
                        if not isinstance(item, (list, tuple)) or len(item) < 3:
                            continue
                        poly, txt, sc = item[0], str(item[1]).strip(), float(item[2])
                        if sc < 0.45 or not txt:
                            continue
                        pts = np.asarray(poly, dtype=np.float32)
                        if pts.ndim == 2 and pts.shape[0] >= 2 and pts.shape[1] >= 2:
                            x1_k = int(round(float(np.min(pts[:, 0])) / max(1, iw) * 1000.0))
                            y1_k = int(round(float(np.min(pts[:, 1])) / max(1, ih) * 1000.0))
                            x2_k = int(round(float(np.max(pts[:, 0])) / max(1, iw) * 1000.0))
                            y2_k = int(round(float(np.max(pts[:, 1])) / max(1, ih) * 1000.0))
                            ocr_hints.append([x1_k, y1_k, x2_k, y2_k, txt])
            except Exception:
                pass

        max_dim = max(256, int(ollama_max_dim))
        if max(ih, iw) > max_dim:
            sc = float(max_dim) / float(max(ih, iw))
            vlm_img = cv2.resize(
                img,
                (max(1, int(round(iw * sc))), max(1, int(round(ih * sc)))),
                interpolation=cv2.INTER_AREA,
            )
        else:
            vlm_img = img
        ok_enc, enc_buf = cv2.imencode(".jpg", vlm_img, [int(cv2.IMWRITE_JPEG_QUALITY), 80])
        if not ok_enc:
            raise RuntimeError("Failed to encode image for Ollama VLM.")
        b64_ollama = base64.b64encode(enc_buf.tobytes()).decode("utf-8")

        compact_prompt = (
            "Extract all diagram shapes, arrows, and icons as JSON with 0-1000 bbox_2d [x1,y1,x2,y2].\n"
            'Example: {"nodes":[{"id":1,"shape_type":"terminator","bbox_2d":[400,50,600,120],"text":"Start"},'
            '{"id":2,"shape_type":"process","bbox_2d":[380,200,620,290],"text":"Run"}],'
            '"edges":[{"src_id":1,"dst_id":2,"label":""}],"graphics":[]}\n'
            f"OCR_HINTS[x1,y1,x2,y2,text]:{json.dumps(ocr_hints, separators=(',', ':'))}"
        )

        def _call_ollama_stream(use_schema: bool) -> str:
            prompt_text = (
                f"{compact_prompt} /no_think"
                if "qwen3" in oll_model.lower()
                else compact_prompt
            )
            body = {
                "model": oll_model,
                "prompt": prompt_text,
                "images": [b64_ollama],
                "stream": True,
                "think": False,
                "keep_alive": "15m",
                "options": {
                    "temperature": 0.0,
                    "num_ctx": 2048,
                    "num_predict": 1600,
                    "num_thread": max(2, os.cpu_count() or 4),
                },
            }
            if use_schema:
                body["format"] = OLLAMA_JSON_SCHEMA
            req = urllib.request.Request(
                "http://127.0.0.1:11434/api/generate",
                data=json.dumps(body).encode("utf-8"),
                headers={"Content-Type": "application/json"},
            )
            emit("   Waiting for Ollama to load model & encode image...")
            chunks: List[str] = []
            think_chunks: List[str] = []
            total_chars = 0
            start_t = time.monotonic()
            last_log_t = start_t
            try:
                with urllib.request.urlopen(req, timeout=600) as resp:
                    for raw_line in resp:
                        line = raw_line.decode("utf-8", errors="replace").strip()
                        if not line:
                            continue
                        chunk = json.loads(line)
                        piece = chunk.get("response", "")
                        if piece:
                            chunks.append(piece)
                            total_chars += len(piece)
                        elif chunk.get("thinking"):
                            think_chunks.append(chunk["thinking"])
                        now_t = time.monotonic()
                        if now_t - last_log_t >= 5.0:
                            elapsed = max(0.1, now_t - start_t)
                            tok_rate = (total_chars / 4.0) / elapsed
                            emit(
                                f"   Ollama streaming: {elapsed:.1f}s, {total_chars} chars (~{tok_rate:.1f} tok/s)..."
                            )
                            last_log_t = now_t
                        if chunk.get("done"):
                            break
            except (urllib.error.URLError, ConnectionRefusedError, socket.timeout, TimeoutError, OSError) as exc:
                err_str = str(exc)
                reason = getattr(exc, "reason", exc)
                if (
                    isinstance(exc, (socket.timeout, TimeoutError))
                    or isinstance(reason, (socket.timeout, TimeoutError))
                    or "timed out" in err_str.lower()
                ):
                    raise TimeoutError(
                        "Ollama timed out while processing the image on CPU. "
                        "Try a smaller/faster vision model or switch Engine to 'opencv'."
                    ) from exc
                if "10061" in err_str or "refused" in err_str.lower() or isinstance(
                    reason, ConnectionRefusedError
                ):
                    raise ConnectionError(
                        "Ollama is not running locally (http://127.0.0.1:11434 is unreachable). "
                        "Please start Ollama (e.g. run 'ollama serve') or switch Engine to 'opencv' "
                        "to use the built-in offline engine."
                    ) from exc
                raise ConnectionError(
                    f"Could not connect to local Ollama at http://127.0.0.1:11434 ({exc}). "
                    "Start Ollama or switch Engine to 'opencv' to use the built-in offline engine."
                ) from exc
            return "".join(chunks) or "".join(think_chunks)

        raw_text = _call_ollama_stream(use_schema=True)
        try:
            parsed = _extract_json_from_vlm(raw_text or "{}")
        except Exception:
            parsed = {}
        n_parsed = len(
            parsed.get("nodes") or parsed.get("shapes") or parsed.get("boxes") or parsed.get("elements") or []
        )
        e_parsed = len(
            parsed.get("edges") or parsed.get("connections") or parsed.get("arrows") or []
        )
        emit(f"   Ollama streamed {len(raw_text)} chars -> parsed {n_parsed} nodes, {e_parsed} edges.")

        if n_parsed == 0:
            emit(f"   Ollama returned 0 nodes (raw[:400]={raw_text[:400]!r}); retrying plain-text...")
            raw_text = _call_ollama_stream(use_schema=False)
            try:
                parsed = _extract_json_from_vlm(raw_text or "{}")
            except Exception:
                parsed = {}
            n_parsed = len(
                parsed.get("nodes") or parsed.get("shapes") or parsed.get("boxes") or parsed.get("elements") or []
            )
            e_parsed = len(
                parsed.get("edges") or parsed.get("connections") or parsed.get("arrows") or []
            )
            emit(f"   Ollama retry streamed {len(raw_text)} chars -> parsed {n_parsed} nodes, {e_parsed} edges.")
    elif prov == "gemini":
        with open(image_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("utf-8")
        ext = Path(image_path).suffix.lower()
        mime_type = "image/png" if ext == ".png" else ("image/webp" if ext == ".webp" else "image/jpeg")
        key = (api_key or os.environ.get("GEMINI_API_KEY", "")).strip()
        if not key:
            raise ValueError("Gemini API key required (set GEMINI_API_KEY or pass --api-key).")
        gem_model = model.strip() if "gemini" in (model or "").lower() else "gemini-2.5-flash"
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{gem_model}:generateContent?key={key}"
        payload = json.dumps(
            {
                "contents": [
                    {
                        "parts": [
                            {"text": VLM_UNIVERSAL_PROMPT},
                            {"inlineData": {"mimeType": mime_type, "data": b64}},
                        ]
                    }
                ],
                "generationConfig": {"responseMimeType": "application/json"},
            }
        ).encode("utf-8")
        req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=180) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        cand_txt = data["candidates"][0]["content"]["parts"][0]["text"]
        parsed = _extract_json_from_vlm(cand_txt)
    elif prov == "openai":
        key = (api_key or os.environ.get("OPENAI_API_KEY", "")).strip()
        if not key:
            raise ValueError("OpenAI API key required (set OPENAI_API_KEY or pass --api-key).")
        oai_model = model.strip() if any(k in (model or "").lower() for k in ("gpt", "o1", "o3", "o4")) else "gpt-4o-mini"
        payload = json.dumps(
            {
                "model": oai_model,
                "response_format": {"type": "json_object"},
                "messages": [
                    {
                        "role": "user",
                        "content": [
                            {"type": "text", "text": VLM_UNIVERSAL_PROMPT},
                            {"type": "image_url", "image_url": {"url": f"data:{mime_type};base64,{b64}"}},
                        ],
                    }
                ],
            }
        ).encode("utf-8")
        req = urllib.request.Request(
            "https://api.openai.com/v1/chat/completions",
            data=payload,
            headers={"Content-Type": "application/json", "Authorization": f"Bearer {key}"},
        )
        with urllib.request.urlopen(req, timeout=180) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        cand_txt = data["choices"][0]["message"]["content"]
        parsed = _extract_json_from_vlm(cand_txt)
    else:
        raise ValueError(f"Unsupported VLM provider: {provider}")

    return _refine_vlm_graph_with_opencv(
        img, parsed, extract_icons=extract_icons, debug_out_path=debug_out_path
    )


def analyze_with_local_ollama(image_path: str, model: str = "qwen2.5vl") -> DiagramGraph:
    return analyze_with_vlm(image_path, provider="ollama", model=model)


# ==============================================================================
# STAGE 2: HYBRID VISIO (.vsdx) GENERATOR (Visio COM + Pure Python .vsdx Engine)
# ==============================================================================

class VisioDiagramBuilder:
    STENCIL_CANDIDATES = ["BASFLO_M.VSSX", "BASFLO_U.VSSX", "BASFLO_M.VSS", "BASFLO_U.VSS"]
    MASTER_MAP = {
        "process": ["Process"],
        "rounded_rect": ["Process"],
        "terminator": ["Start/End", "Terminator"],
        "decision": ["Decision"],
        "hexagon": ["Preparation", "Decision", "Process"],
        "cylinder": ["Database", "Stored data", "Direct data", "Process"],
        "data": ["Data"],
        "document": ["Document"],
        "note": ["Annotation", "Document", "Process"],
        "package": ["Process"],
        "circle": ["On-page reference", "Circle"],
        "bullseye": ["On-page reference", "Circle"],
        "bar": ["Process"],
    }

    def build_vsdx(self, graph: DiagramGraph, output_vsdx_path: str) -> str:
        """
        Try Microsoft Visio COM automation first; if Visio desktop is not installed
        or COM initialization fails, automatically fall back to the Pure Python .vsdx engine.
        Returns the engine name used ("Microsoft Visio COM" or "Pure Python .vsdx Engine").
        """
        if win32com is not None and pythoncom is not None:
            try:
                self._build_via_com(graph, output_vsdx_path)
                return "Microsoft Visio COM"
            except Exception:
                pass

        self._build_pure_python_vsdx(graph, output_vsdx_path)
        return "Pure Python .vsdx Engine"

    def _build_via_com(self, graph: DiagramGraph, output_vsdx_path: str) -> None:
        if win32com is None or pythoncom is None:
            raise RuntimeError("pywin32 install aagala. Run: pip install pywin32")

        co_init = False
        visio = None
        doc = None
        stencil = None
        try:
            pythoncom.CoInitialize()
            co_init = True
            visio = win32com.client.DispatchEx("Visio.Application")
            visio.Visible = False
            visio.AlertResponse = 1  # Suppress popup dialogs

            doc = visio.Documents.Add("")
            page = doc.Pages.Item(1)

            # Open Basic Flowchart Shapes stencil in background (visOpenRO=2 + visOpenHidden=64 = 66)
            for st_name in self.STENCIL_CANDIDATES:
                try:
                    stencil = visio.Documents.OpenEx(st_name, 66)
                    break
                except Exception:
                    continue
            if stencil is None:
                raise RuntimeError("Visio Basic Flowchart stencil (BASFLO_M.VSSX / BASFLO_U.VSSX) kidaikala.")

            # Scale pixels -> Visio inches cleanly (max ~10.5 in wide, auto-fit page height)
            target_width_in = 10.0
            scale = target_width_in / max(1, graph.img_w)
            margin_in = 0.75
            page_w_in = max(8.5, graph.img_w * scale + margin_in * 2)
            page_h_in = max(11.0, graph.img_h * scale + margin_in * 2)

            page.PageSheet.CellsU("PageWidth").FormulaU = f"{page_w_in:.3f} in"
            page.PageSheet.CellsU("PageHeight").FormulaU = f"{page_h_in:.3f} in"

            # Enable clean right-angle connector routing on page
            try:
                page.PageSheet.CellsU("RouteStyle").FormulaU = "1"  # Right-angle
                page.PageSheet.CellsU("LineRouteExt").FormulaU = "1"
            except Exception:
                pass

            # Drop all shapes in Z-order: largest outer containers first, smallest inner boxes last
            visio_shapes = {}
            sorted_nodes = sorted(graph.nodes, key=lambda n: n.w * n.h, reverse=True)
            for node in sorted_nodes:
                st = (node.shape_type or "process").lower()
                vis_x = margin_in + node.cx * scale
                # CRITICAL: Invert Y-axis (Image is top-left, Visio is bottom-left!)
                vis_y = page_h_in - (margin_in + node.cy * scale)
                min_w_in = 0.12 if st in ("circle", "bullseye", "bar", "graphic") else 0.45
                min_h_in = 0.10 if st in ("circle", "bullseye", "bar", "graphic") else 0.30
                vis_w = max(min_w_in, node.w * scale)
                vis_h = max(min_h_in, node.h * scale)

                if st == "graphic" and node.icons and node.icons[0].png_path and os.path.exists(node.icons[0].png_path):
                    try:
                        g_shp = page.Import(node.icons[0].png_path)
                        g_shp.CellsU("Width").FormulaU = f"{vis_w:.3f} in"
                        g_shp.CellsU("Height").FormulaU = f"{vis_h:.3f} in"
                        g_shp.CellsU("PinX").FormulaU = f"{vis_x:.3f} in"
                        g_shp.CellsU("PinY").FormulaU = f"{vis_y:.3f} in"
                        g_shp.CellsU("LinePattern").FormulaU = "0"
                        g_shp.CellsU("FillPattern").FormulaU = "0"
                        visio_shapes[node.id] = g_shp
                    except Exception:
                        pass
                    continue

                master = self._get_master(stencil, st)
                shp = page.Drop(master, vis_x, vis_y)
                shp.CellsU("Width").FormulaU = f"{vis_w:.3f} in"
                shp.CellsU("Height").FormulaU = f"{vis_h:.3f} in"
                shp.Text = node.text
                if abs(node.angle_deg) > 0.5:
                    try:
                        shp.CellsU("Angle").FormulaU = f"{node.angle_deg:.2f} deg"
                    except Exception:
                        pass

                # Apply sampled fill color if distinct from pure white
                r, g, b = node.fill_rgb
                if not (r > 245 and g > 245 and b > 245):
                    shp.CellsU("FillForegnd").FormulaU = f"RGB({r},{g},{b})"
                    shp.CellsU("FillPattern").FormulaU = "1"
                br, bg, bb = node.border_rgb
                shp.CellsU("LineColor").FormulaU = f"RGB({br},{bg},{bb})"
                lp = 0 if node.is_borderless else (2 if (node.is_dashed and node.line_pattern == 1) else node.line_pattern)
                try:
                    shp.CellsU("LinePattern").FormulaU = str(lp)
                    shp.CellsU("LineWeight").FormulaU = f"{max(0.5, node.line_weight_pt):.2f} pt"
                except Exception:
                    pass

                # Smart text alignment, proportional font size, and container padding margins
                node_pt = max(7.0, min(13.0, float(node.font_pt)))
                try:
                    shp.CellsU("Char.Size").FormulaU = f"{node_pt:.1f} pt"
                    shp.CellsU("VerticalAlign").FormulaU = str(node.vert_align)
                    shp.CellsU("Para.HorzAlign").FormulaU = str(node.horz_align)
                    if node.has_children:
                        shp.CellsU("TopMargin").FormulaU = "6 pt"
                        shp.CellsU("BottomMargin").FormulaU = "6 pt"
                        shp.CellsU("LeftMargin").FormulaU = "8 pt"
                        shp.CellsU("RightMargin").FormulaU = "8 pt"
                except Exception:
                    pass

                # Embed all detected icons inside leaf box at exact coordinates
                for icon in node.icons:
                    if icon.png_path and os.path.exists(icon.png_path):
                        try:
                            icon_shp = page.Import(icon.png_path)
                            ic_w = max(0.08, icon.w * scale)
                            ic_h = max(0.08, icon.h * scale)
                            ic_x = margin_in + (icon.x + icon.w * 0.5) * scale
                            ic_y = page_h_in - (margin_in + (icon.y + icon.h * 0.5) * scale)
                            icon_shp.CellsU("Width").FormulaU = f"{ic_w:.3f} in"
                            icon_shp.CellsU("Height").FormulaU = f"{ic_h:.3f} in"
                            icon_shp.CellsU("PinX").FormulaU = f"{ic_x:.3f} in"
                            icon_shp.CellsU("PinY").FormulaU = f"{ic_y:.3f} in"
                            icon_shp.CellsU("LinePattern").FormulaU = "0"
                            icon_shp.CellsU("FillPattern").FormulaU = "0"
                        except Exception:
                            pass

                visio_shapes[node.id] = shp

            # Drop floating / sub-label borderless transparent text shapes
            rect_master = self._get_master(stencil, "process")
            for ts in graph.text_shapes:
                try:
                    t_shp = page.Drop(
                        rect_master,
                        margin_in + (ts.x + ts.w * 0.5) * scale,
                        page_h_in - (margin_in + (ts.y + ts.h * 0.5) * scale),
                    )
                    t_shp.CellsU("Width").FormulaU = f"{max(0.2, ts.w * scale):.3f} in"
                    t_shp.CellsU("Height").FormulaU = f"{max(0.15, ts.h * scale):.3f} in"
                    t_shp.CellsU("FillPattern").FormulaU = "0"
                    t_shp.CellsU("LinePattern").FormulaU = "0"
                    t_shp.CellsU("VerticalAlign").FormulaU = str(ts.vert_align)
                    t_shp.CellsU("Para.HorzAlign").FormulaU = str(ts.horz_align)
                    t_shp.CellsU("Char.Size").FormulaU = f"{ts.font_pt:.1f} pt"
                    tr, tg, tb_c = ts.rgb
                    t_shp.CellsU("Char.Color").FormulaU = f"RGB({tr},{tg},{tb_c})"
                    t_shp.Text = ts.text
                except Exception:
                    pass

            # Drop Dynamic Connectors with true Dynamic Glue to PinX
            conn_master = self._get_master(stencil, "connector", fallback_names=["Dynamic connector"])
            for edge in graph.edges:
                if edge.src_id not in visio_shapes or edge.dst_id not in visio_shapes:
                    continue
                src_shp = visio_shapes[edge.src_id]
                dst_shp = visio_shapes[edge.dst_id]

                conn = page.Drop(conn_master, 0, 0)
                conn.CellsU("BeginX").GlueTo(src_shp.CellsU("PinX"))
                conn.CellsU("EndX").GlueTo(dst_shp.CellsU("PinX"))
                conn.CellsU("EndArrow").FormulaU = "4" if edge.has_end_arrow else "0"
                conn.CellsU("BeginArrow").FormulaU = "4" if edge.has_start_arrow else "0"
                lr, lg, lb = edge.line_rgb
                conn.CellsU("LineColor").FormulaU = f"RGB({lr},{lg},{lb})"
                conn.CellsU("LinePattern").FormulaU = str(max(1, edge.line_pattern))
                conn.CellsU("LineWeight").FormulaU = "1 pt"
                if edge.label:
                    conn.Text = edge.label

            abs_out = os.path.abspath(output_vsdx_path)
            Path(abs_out).parent.mkdir(parents=True, exist_ok=True)
            doc.SaveAs(abs_out)
        finally:
            if doc is not None:
                try:
                    doc.Close()
                except Exception:
                    pass
            if stencil is not None:
                try:
                    stencil.Close()
                except Exception:
                    pass
            if visio is not None:
                try:
                    visio.Quit()
                except Exception:
                    pass
            if co_init:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    @staticmethod
    def _sanitize_xml_text(text: str) -> str:
        """Strip XML-illegal control characters and escape XML special characters."""
        if not text:
            return ""
        cleaned = "".join(
            ch for ch in text if ch in ("\t", "\n", "\r") or ord(ch) >= 0x20
        )
        return escape(cleaned)

    @staticmethod
    def _rgb_to_hex(rgb: Tuple[int, int, int]) -> str:
        r, g, b = (max(0, min(255, int(c))) for c in rgb)
        return f"#{r:02X}{g:02X}{b:02X}"

    @staticmethod
    def _contrast_text_hex(rgb: Tuple[int, int, int]) -> str:
        r, g, b = rgb
        luminance = 0.299 * r + 0.587 * g + 0.114 * b
        return "#FFFFFF" if luminance < 140 else "#000000"

    @staticmethod
    def _build_shape_geometry_xml(
        shape_type: str, w: float, h: float, is_borderless: bool = False
    ) -> str:
        st = (shape_type or "process").lower()
        no_line_v = "1" if is_borderless else "0"
        header = (
            '      <Section N="Geometry" IX="0">\n'
            '        <Cell N="NoFill" V="0"/>\n'
            f'        <Cell N="NoLine" V="{no_line_v}"/>\n'
            '        <Cell N="NoShow" V="0"/>\n'
            '        <Cell N="NoSnap" V="0"/>\n'
            '        <Cell N="NoQuickDrag" V="0"/>\n'
        )
        footer = "      </Section>\n"

        if st in ("circle", "bullseye"):
            cx, cy = w * 0.5, h * 0.5
            rows = (
                f'        <Row T="Ellipse" IX="1">\n'
                f'          <Cell N="X" V="{cx:.4f}" F="Width*0.5"/>\n'
                f'          <Cell N="Y" V="{cy:.4f}" F="Height*0.5"/>\n'
                f'          <Cell N="A" V="{w:.4f}" F="Width*1"/>\n'
                f'          <Cell N="B" V="{cy:.4f}" F="Height*0.5"/>\n'
                f'          <Cell N="C" V="{cx:.4f}" F="Width*0.5"/>\n'
                f'          <Cell N="D" V="{h:.4f}" F="Height*1"/>\n'
                f'        </Row>\n'
            )
            return header + rows + footer

        if st == "decision":
            pts = [
                (0.5, 0.0),
                (1.0, 0.5),
                (0.5, 1.0),
                (0.0, 0.5),
                (0.5, 0.0),
            ]
        elif st == "hexagon":
            pts = [
                (0.15, 0.0),
                (0.85, 0.0),
                (1.0, 0.5),
                (0.85, 1.0),
                (0.15, 1.0),
                (0.0, 0.5),
                (0.15, 0.0),
            ]
        elif st == "data":
            pts = [
                (0.0, 0.0),
                (0.85, 0.0),
                (1.0, 1.0),
                (0.15, 1.0),
                (0.0, 0.0),
            ]
        elif st == "note":
            fold_in = min(0.22 * w, 0.22 * h, 0.22)
            fx = fold_in / max(1e-4, w)
            fy = fold_in / max(1e-4, h)
            x_fold = w * (1.0 - fx)
            y_fold = h * (1.0 - fy)
            pts = [
                (0.0, 0.0),
                (1.0, 0.0),
                (1.0, 1.0 - fy),
                (1.0 - fx, 1.0),
                (0.0, 1.0),
                (0.0, 0.0),
            ]
            rows_list = []
            for idx, (px_f, py_f) in enumerate(pts, start=1):
                r_type = "MoveTo" if idx == 1 else "LineTo"
                rows_list.append(
                    f'        <Row T="{r_type}" IX="{idx}">\n'
                    f'          <Cell N="X" V="{px_f * w:.4f}" F="Width*{px_f:.4f}"/>\n'
                    f'          <Cell N="Y" V="{py_f * h:.4f}" F="Height*{py_f:.4f}"/>\n'
                    f'        </Row>\n'
                )
            crease = (
                '      <Section N="Geometry" IX="1">\n'
                '        <Cell N="NoFill" V="1"/>\n'
                f'        <Cell N="NoLine" V="{no_line_v}"/>\n'
                '        <Cell N="NoShow" V="0"/>\n'
                f'        <Row T="MoveTo" IX="1"><Cell N="X" V="{x_fold:.4f}"/><Cell N="Y" V="{h:.4f}"/></Row>\n'
                f'        <Row T="LineTo" IX="2"><Cell N="X" V="{x_fold:.4f}"/><Cell N="Y" V="{y_fold:.4f}"/></Row>\n'
                f'        <Row T="LineTo" IX="3"><Cell N="X" V="{w:.4f}"/><Cell N="Y" V="{y_fold:.4f}"/></Row>\n'
                '      </Section>\n'
            )
            return header + "".join(rows_list) + footer + crease
        elif st == "cylinder":
            ry = min(h * 0.14, w * 0.25)
            body_rows = (
                f'        <Row T="MoveTo" IX="1"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="{h - ry:.4f}"/></Row>\n'
                f'        <Row T="LineTo" IX="2"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="{ry:.4f}"/></Row>\n'
                f'        <Row T="ArcTo" IX="3"><Cell N="X" V="{w:.4f}" F="Width*1"/><Cell N="Y" V="{ry:.4f}"/><Cell N="A" V="{-ry:.4f}"/></Row>\n'
                f'        <Row T="LineTo" IX="4"><Cell N="X" V="{w:.4f}" F="Width*1"/><Cell N="Y" V="{h - ry:.4f}"/></Row>\n'
                f'        <Row T="ArcTo" IX="5"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="{h - ry:.4f}"/><Cell N="A" V="{ry:.4f}"/></Row>\n'
            )
            rim_sec = (
                '      <Section N="Geometry" IX="1">\n'
                '        <Cell N="NoFill" V="1"/>\n'
                f'        <Cell N="NoLine" V="{no_line_v}"/>\n'
                '        <Cell N="NoShow" V="0"/>\n'
                f'        <Row T="MoveTo" IX="1"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="{h - ry:.4f}"/></Row>\n'
                f'        <Row T="ArcTo" IX="2"><Cell N="X" V="{w:.4f}" F="Width*1"/><Cell N="Y" V="{h - ry:.4f}"/><Cell N="A" V="{-ry:.4f}"/></Row>\n'
                '      </Section>\n'
            )
            return header + body_rows + footer + rim_sec
        elif st == "package":
            tab_h = min(0.24, max(0.14, h * 0.14))
            tab_w = min(w * 0.45, max(0.45, w * 0.34))
            body_rows = (
                '        <Row T="MoveTo" IX="1"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="0" F="Height*0"/></Row>\n'
                f'        <Row T="LineTo" IX="2"><Cell N="X" V="{w:.4f}" F="Width*1"/><Cell N="Y" V="0" F="Height*0"/></Row>\n'
                f'        <Row T="LineTo" IX="3"><Cell N="X" V="{w:.4f}" F="Width*1"/><Cell N="Y" V="{h - tab_h:.4f}"/></Row>\n'
                f'        <Row T="LineTo" IX="4"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="{h - tab_h:.4f}"/></Row>\n'
                '        <Row T="LineTo" IX="5"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="0" F="Height*0"/></Row>\n'
            )
            tab_sec = (
                '      <Section N="Geometry" IX="1">\n'
                '        <Cell N="NoFill" V="0"/>\n'
                f'        <Cell N="NoLine" V="{no_line_v}"/>\n'
                '        <Cell N="NoShow" V="0"/>\n'
                f'        <Row T="MoveTo" IX="1"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="{h - tab_h:.4f}"/></Row>\n'
                f'        <Row T="LineTo" IX="2"><Cell N="X" V="{tab_w:.4f}"/><Cell N="Y" V="{h - tab_h:.4f}"/></Row>\n'
                f'        <Row T="LineTo" IX="3"><Cell N="X" V="{tab_w:.4f}"/><Cell N="Y" V="{h:.4f}" F="Height*1"/></Row>\n'
                f'        <Row T="LineTo" IX="4"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="{h:.4f}" F="Height*1"/></Row>\n'
                f'        <Row T="LineTo" IX="5"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="{h - tab_h:.4f}"/></Row>\n'
                '      </Section>\n'
            )
            return header + body_rows + footer + tab_sec
        elif st == "document":
            base_y = 0.12 * h
            amp = 0.10 * h
            rows = (
                f'        <Row T="MoveTo" IX="1">\n'
                f'          <Cell N="X" V="0" F="Width*0"/>\n'
                f'          <Cell N="Y" V="{h:.4f}" F="Height*1"/>\n'
                f'        </Row>\n'
                f'        <Row T="LineTo" IX="2">\n'
                f'          <Cell N="X" V="{w:.4f}" F="Width*1"/>\n'
                f'          <Cell N="Y" V="{h:.4f}" F="Height*1"/>\n'
                f'        </Row>\n'
                f'        <Row T="LineTo" IX="3">\n'
                f'          <Cell N="X" V="{w:.4f}" F="Width*1"/>\n'
                f'          <Cell N="Y" V="{base_y:.4f}" F="Height*0.12"/>\n'
                f'        </Row>\n'
                f'        <Row T="ArcTo" IX="4">\n'
                f'          <Cell N="X" V="{0.5 * w:.4f}" F="Width*0.5"/>\n'
                f'          <Cell N="Y" V="{base_y:.4f}" F="Height*0.12"/>\n'
                f'          <Cell N="A" V="{amp:.4f}" F="Height*0.10"/>\n'
                f'        </Row>\n'
                f'        <Row T="ArcTo" IX="5">\n'
                f'          <Cell N="X" V="0" F="Width*0"/>\n'
                f'          <Cell N="Y" V="{base_y:.4f}" F="Height*0.12"/>\n'
                f'          <Cell N="A" V="{-amp:.4f}" F="Height*-0.10"/>\n'
                f'        </Row>\n'
                f'        <Row T="LineTo" IX="6">\n'
                f'          <Cell N="X" V="0" F="Width*0"/>\n'
                f'          <Cell N="Y" V="{h:.4f}" F="Height*1"/>\n'
                f'        </Row>\n'
            )
            return header + rows + footer
        else:
            # process, rounded_rect, terminator, bar (rounded_rect / terminator use Shape Rounding cell)
            pts = [
                (0.0, 0.0),
                (1.0, 0.0),
                (1.0, 1.0),
                (0.0, 1.0),
                (0.0, 0.0),
            ]

        rows_list = []
        for idx, (fx, fy) in enumerate(pts, start=1):
            row_type = "MoveTo" if idx == 1 else "LineTo"
            vx, vy = fx * w, fy * h
            rows_list.append(
                f'        <Row T="{row_type}" IX="{idx}">\n'
                f'          <Cell N="X" V="{vx:.4f}" F="Width*{fx:g}"/>\n'
                f'          <Cell N="Y" V="{vy:.4f}" F="Height*{fy:g}"/>\n'
                f'        </Row>\n'
            )
        return header + "".join(rows_list) + footer

    @staticmethod
    def _snap_connector_endpoints(
        src: Tuple[float, float, float, float],
        dst: Tuple[float, float, float, float],
    ) -> Tuple[float, float, float, float, bool]:
        """
        Given (cx, cy, w, h) in Visio inches for src and dst shapes,
        return (begin_x, begin_y, end_x, end_y, is_horizontal_start).
        """
        sx, sy, sw, sh = src
        dx, dy, dw, dh = dst
        vx, vy = dx - sx, dy - sy
        if abs(vx) >= abs(vy):
            if vx >= 0:
                return sx + sw * 0.5, sy, dx - dw * 0.5, dy, True
            return sx - sw * 0.5, sy, dx + dw * 0.5, dy, True
        if vy >= 0:
            return sx, sy + sh * 0.5, dx, dy - dh * 0.5, False
        return sx, sy - sh * 0.5, dx, dy + dh * 0.5, False

    def _build_pure_python_vsdx(self, graph: DiagramGraph, output_vsdx_path: str) -> None:
        """
        Pure Python Open Packaging Conventions (OPC) .vsdx generator using only
        built-in zipfile and xml.sax.saxutils.escape (no Microsoft Visio required).
        """
        target_width_in = 10.0
        scale = target_width_in / max(1, graph.img_w)
        margin_in = 0.75
        page_w_in = max(8.5, graph.img_w * scale + margin_in * 2)
        page_h_in = max(11.0, graph.img_h * scale + margin_in * 2)

        now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

        content_types_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n'
            '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n'
            '  <Default Extension="xml" ContentType="application/xml"/>\n'
            '  <Default Extension="png" ContentType="image/png"/>\n'
            '  <Override PartName="/docProps/core.xml" '
            'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>\n'
            '  <Override PartName="/docProps/app.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>\n'
            '  <Override PartName="/visio/document.xml" '
            'ContentType="application/vnd.ms-visio.drawing.main+xml"/>\n'
            '  <Override PartName="/visio/pages/pages.xml" '
            'ContentType="application/vnd.ms-visio.pages+xml"/>\n'
            '  <Override PartName="/visio/pages/page1.xml" '
            'ContentType="application/vnd.ms-visio.page+xml"/>\n'
            '</Types>\n'
        )

        root_rels_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
            '  <Relationship Id="rId1" '
            'Type="http://schemas.microsoft.com/visio/2010/relationships/document" '
            'Target="visio/document.xml"/>\n'
            '  <Relationship Id="rId2" '
            'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
            'Target="docProps/core.xml"/>\n'
            '  <Relationship Id="rId3" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" '
            'Target="docProps/app.xml"/>\n'
            '</Relationships>\n'
        )

        core_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<cp:coreProperties '
            'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" '
            'xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
            '  <dc:title>Flowchart Diagram</dc:title>\n'
            '  <dc:creator>Flowchart to Visio Converter</dc:creator>\n'
            '  <cp:lastModifiedBy>Flowchart to Visio Converter</cp:lastModifiedBy>\n'
            f'  <dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>\n'
            f'  <dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>\n'
            '</cp:coreProperties>\n'
        )

        app_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Properties '
            'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">\n'
            '  <Application>Microsoft Visio</Application>\n'
            '  <ScaleCrop>false</ScaleCrop>\n'
            '  <LinksUpToDate>false</LinksUpToDate>\n'
            '  <SharedDoc>false</SharedDoc>\n'
            '  <HyperlinksChanged>false</HyperlinksChanged>\n'
            '  <AppVersion>16.0000</AppVersion>\n'
            '</Properties>\n'
        )

        document_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<VisioDocument xmlns="http://schemas.microsoft.com/office/visio/2012/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xml:space="preserve">\n'
            '  <DocumentProperties>\n'
            '    <Creator>Flowchart to Visio Converter</Creator>\n'
            '  </DocumentProperties>\n'
            '  <DocumentSettings TopPage="0" DefaultTextStyle="0" DefaultLineStyle="0" '
            'DefaultFillStyle="0" DefaultGuideStyle="0"/>\n'
            '  <Colors>\n'
            '    <ColorEntry IX="0" RGB="#000000"/>\n'
            '    <ColorEntry IX="1" RGB="#FFFFFF"/>\n'
            '    <ColorEntry IX="2" RGB="#FF0000"/>\n'
            '    <ColorEntry IX="3" RGB="#00FF00"/>\n'
            '    <ColorEntry IX="4" RGB="#0000FF"/>\n'
            '  </Colors>\n'
            '  <FaceNames>\n'
            '    <FaceName ID="1" Name="Calibri" UnicodeRanges="-536859905 -1073732485 9 0" '
            'CharSets="536871423 0" Panos="2 15 5 2 2 2 4 3 2 4" Flags="325"/>\n'
            '    <FaceName ID="2" Name="Segoe UI" UnicodeRanges="-469750017 -1073683329 9 0" '
            'CharSets="536871423 0" Panos="2 11 5 2 4 2 4 2 2 3" Flags="325"/>\n'
            '  </FaceNames>\n'
            '  <StyleSheets>\n'
            '    <StyleSheet ID="0" Name="Normal" NameU="Normal">\n'
            '      <Cell N="EnableLineProps" V="1"/>\n'
            '      <Cell N="EnableFillProps" V="1"/>\n'
            '      <Cell N="EnableTextProps" V="1"/>\n'
            '      <Cell N="HideForApply" V="0"/>\n'
            '      <Cell N="LineWeight" V="0.01388888888888889" U="PT" F="1 pt"/>\n'
            '      <Cell N="LineColor" V="#282828"/>\n'
            '      <Cell N="LinePattern" V="1"/>\n'
            '      <Cell N="FillForegnd" V="#FFFFFF"/>\n'
            '      <Cell N="FillBkgnd" V="#FFFFFF"/>\n'
            '      <Cell N="FillPattern" V="1"/>\n'
            '      <Section N="Character">\n'
            '        <Row IX="0">\n'
            '          <Cell N="Font" V="1"/>\n'
            '          <Cell N="Color" V="#000000"/>\n'
            '          <Cell N="Size" V="0.1388888888888889" U="PT" F="10 pt"/>\n'
            '        </Row>\n'
            '      </Section>\n'
            '      <Section N="Paragraph">\n'
            '        <Row IX="0">\n'
            '          <Cell N="HorzAlign" V="1"/>\n'
            '        </Row>\n'
            '      </Section>\n'
            '    </StyleSheet>\n'
            '  </StyleSheets>\n'
            '</VisioDocument>\n'
        )

        document_rels_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
            '  <Relationship Id="rId1" '
            'Type="http://schemas.microsoft.com/visio/2010/relationships/pages" '
            'Target="pages/pages.xml"/>\n'
            '</Relationships>\n'
        )

        pages_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Pages xmlns="http://schemas.microsoft.com/office/visio/2012/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xml:space="preserve">\n'
            f'  <Page ID="0" NameU="Page-1" Name="Page-1" ViewScale="-1" '
            f'ViewCenterX="{page_w_in * 0.5:.4f}" ViewCenterY="{page_h_in * 0.5:.4f}">\n'
            '    <PageSheet LineStyle="0" FillStyle="0" TextStyle="0">\n'
            f'      <Cell N="PageWidth" V="{page_w_in:.4f}"/>\n'
            f'      <Cell N="PageHeight" V="{page_h_in:.4f}"/>\n'
            '      <Cell N="ShdwOffsetX" V="0.1181102362204724"/>\n'
            '      <Cell N="ShdwOffsetY" V="-0.1181102362204724"/>\n'
            '      <Cell N="PageScale" V="1" U="IN_F"/>\n'
            '      <Cell N="DrawingScale" V="1" U="IN_F"/>\n'
            '      <Cell N="DrawingSizeType" V="0"/>\n'
            '      <Cell N="DrawingScaleType" V="0"/>\n'
            '      <Cell N="InhibitSnap" V="0"/>\n'
            '      <Cell N="PageLockReplace" V="0" U="BOOL"/>\n'
            '      <Cell N="PageLockDuplicate" V="0" U="BOOL"/>\n'
            '      <Cell N="UIVisibility" V="0"/>\n'
            '      <Cell N="RouteStyle" V="1"/>\n'
            '      <Cell N="LineRouteExt" V="1"/>\n'
            '    </PageSheet>\n'
            '    <Rel r:id="rId1"/>\n'
            '  </Page>\n'
            '</Pages>\n'
        )

        pages_rels_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
            '  <Relationship Id="rId1" '
            'Type="http://schemas.microsoft.com/visio/2010/relationships/page" '
            'Target="page1.xml"/>\n'
            '</Relationships>\n'
        )

        shapes_xml: List[str] = []
        connects_xml: List[str] = []
        media_items: List[Tuple[str, str, bytes]] = []  # (zip_path, rel_id, png_bytes)
        node_geom: Dict[int, Tuple[int, float, float, float, float]] = {}
        next_shape_id = 1
        next_img_idx = 1

        # 1. Build 2D editable shapes sorted by area descending (containers behind child boxes)
        sorted_nodes = sorted(graph.nodes, key=lambda n: n.w * n.h, reverse=True)
        for node in sorted_nodes:
            shape_id = next_shape_id
            next_shape_id += 1

            st = (node.shape_type or "process").lower()
            vis_x = margin_in + node.cx * scale
            vis_y = page_h_in - (margin_in + node.cy * scale)  # Invert Y: top-left -> bottom-left
            min_w_in = 0.12 if st in ("circle", "bullseye", "bar", "graphic") else 0.45
            min_h_in = 0.10 if st in ("circle", "bullseye", "bar", "graphic") else 0.30
            vis_w = max(min_w_in, node.w * scale)
            vis_h = max(min_h_in, node.h * scale)
            node_geom[node.id] = (shape_id, vis_x, vis_y, vis_w, vis_h)

            if st == "graphic" and node.icons and node.icons[0].png_path and os.path.exists(node.icons[0].png_path):
                try:
                    png_bytes = Path(node.icons[0].png_path).read_bytes()
                    img_num = next_img_idx
                    next_img_idx += 1
                    rid = f"rId{img_num}"
                    media_items.append((f"visio/media/image{img_num}.png", rid, png_bytes))
                    shapes_xml.append(
                        f'    <Shape ID="{shape_id}" NameU="Graphic.{shape_id}" Name="Graphic.{shape_id}" '
                        f'Type="Foreign">\n'
                        f'      <Cell N="PinX" V="{vis_x:.4f}"/>\n'
                        f'      <Cell N="PinY" V="{vis_y:.4f}"/>\n'
                        f'      <Cell N="Width" V="{vis_w:.4f}"/>\n'
                        f'      <Cell N="Height" V="{vis_h:.4f}"/>\n'
                        f'      <Cell N="LocPinX" V="{vis_w * 0.5:.4f}" F="Width*0.5"/>\n'
                        f'      <Cell N="LocPinY" V="{vis_h * 0.5:.4f}" F="Height*0.5"/>\n'
                        '      <Cell N="Angle" V="0"/>\n'
                        '      <Cell N="FlipX" V="0"/>\n'
                        '      <Cell N="FlipY" V="0"/>\n'
                        '      <Cell N="ResizeMode" V="0"/>\n'
                        '      <Cell N="NoLine" V="1"/>\n'
                        '      <Cell N="NoFill" V="1"/>\n'
                        '      <Cell N="ImgOffsetX" V="0" F="ImgWidth*0"/>\n'
                        '      <Cell N="ImgOffsetY" V="0" F="ImgHeight*0"/>\n'
                        f'      <Cell N="ImgWidth" V="{vis_w:.4f}" F="Width*1"/>\n'
                        f'      <Cell N="ImgHeight" V="{vis_h:.4f}" F="Height*1"/>\n'
                        '      <Cell N="LinePattern" V="0"/>\n'
                        '      <Cell N="FillPattern" V="0"/>\n'
                        '      <ForeignData ForeignType="Bitmap" CompressionType="PNG">\n'
                        f'        <Rel r:id="{rid}"/>\n'
                        '      </ForeignData>\n'
                        '    </Shape>\n'
                    )
                    continue
                except OSError:
                    pass

            shape_name = escape(f"{st}.{shape_id}", {'"': "&quot;"})

            r, g, b = node.fill_rgb
            if r > 245 and g > 245 and b > 245:
                fill_hex = "#FFFFFF"
                text_hex = "#000000"
            else:
                fill_hex = self._rgb_to_hex(node.fill_rgb)
                text_hex = self._contrast_text_hex(node.fill_rgb)
            line_hex = self._rgb_to_hex(node.border_rgb)
            if node.is_borderless:
                line_pattern = 0
            elif node.is_dashed and node.line_pattern == 1:
                line_pattern = 2
            else:
                line_pattern = max(0, int(node.line_pattern))
            lw_pt = max(0.5, float(node.line_weight_pt))
            lw_in = lw_pt / 72.0
            angle_rad = math.radians(float(node.angle_deg)) if abs(node.angle_deg) > 0.5 else 0.0

            rounding_cell = ""
            if st == "terminator":
                rounding_val = min(vis_h * 0.5, vis_w * 0.25)
                rounding_cell = (
                    f'      <Cell N="Rounding" V="{rounding_val:.4f}" '
                    f'F="MIN(Height*0.5,Width*0.25)"/>\n'
                )
            elif st == "rounded_rect":
                rounding_val = min(vis_h, vis_w) * 0.14
                rounding_cell = (
                    f'      <Cell N="Rounding" V="{rounding_val:.4f}"/>\n'
                )

            geom_section = self._build_shape_geometry_xml(
                st, vis_w, vis_h, is_borderless=bool(node.is_borderless)
            )
            conn_section = (
                '      <Section N="Connection">\n'
                '        <Row IX="0">\n'
                f'          <Cell N="X" V="{vis_w * 0.5:.4f}" F="Width*0.5"/>\n'
                f'          <Cell N="Y" V="{vis_h:.4f}" F="Height*1"/>\n'
                '          <Cell N="DirX" V="0"/>\n'
                '          <Cell N="DirY" V="1"/>\n'
                '          <Cell N="Type" V="0"/>\n'
                '          <Cell N="AutoGen" V="0"/>\n'
                '        </Row>\n'
                '        <Row IX="1">\n'
                f'          <Cell N="X" V="{vis_w:.4f}" F="Width*1"/>\n'
                f'          <Cell N="Y" V="{vis_h * 0.5:.4f}" F="Height*0.5"/>\n'
                '          <Cell N="DirX" V="1"/>\n'
                '          <Cell N="DirY" V="0"/>\n'
                '          <Cell N="Type" V="0"/>\n'
                '          <Cell N="AutoGen" V="0"/>\n'
                '        </Row>\n'
                '        <Row IX="2">\n'
                f'          <Cell N="X" V="{vis_w * 0.5:.4f}" F="Width*0.5"/>\n'
                '          <Cell N="Y" V="0" F="Height*0"/>\n'
                '          <Cell N="DirX" V="0"/>\n'
                '          <Cell N="DirY" V="-1"/>\n'
                '          <Cell N="Type" V="0"/>\n'
                '          <Cell N="AutoGen" V="0"/>\n'
                '        </Row>\n'
                '        <Row IX="3">\n'
                '          <Cell N="X" V="0" F="Width*0"/>\n'
                f'          <Cell N="Y" V="{vis_h * 0.5:.4f}" F="Height*0.5"/>\n'
                '          <Cell N="DirX" V="-1"/>\n'
                '          <Cell N="DirY" V="0"/>\n'
                '          <Cell N="Type" V="0"/>\n'
                '          <Cell N="AutoGen" V="0"/>\n'
                '        </Row>\n'
                '      </Section>\n'
            )

            esc_text = self._sanitize_xml_text(node.text)
            text_xml = (
                f'      <Text><cp IX="0"/><pp IX="0"/>{esc_text}</Text>\n'
                if esc_text
                else ""
            )

            node_pt = max(7.0, min(13.0, float(node.font_pt)))
            node_font_in = node_pt / 72.0
            margin_xml = ""
            if node.has_children:
                vm_in = 6.0 / 72.0
                hm_in = 8.0 / 72.0
                margin_xml = (
                    f'      <Cell N="TopMargin" V="{vm_in:.6f}" U="PT" F="6 pt"/>\n'
                    f'      <Cell N="BottomMargin" V="{vm_in:.6f}" U="PT" F="6 pt"/>\n'
                    f'      <Cell N="LeftMargin" V="{hm_in:.6f}" U="PT" F="8 pt"/>\n'
                    f'      <Cell N="RightMargin" V="{hm_in:.6f}" U="PT" F="8 pt"/>\n'
                )

            shapes_xml.append(
                f'    <Shape ID="{shape_id}" NameU="{shape_name}" Name="{shape_name}" '
                f'Type="Shape" LineStyle="0" FillStyle="0" TextStyle="0">\n'
                f'      <Cell N="PinX" V="{vis_x:.4f}"/>\n'
                f'      <Cell N="PinY" V="{vis_y:.4f}"/>\n'
                f'      <Cell N="Width" V="{vis_w:.4f}"/>\n'
                f'      <Cell N="Height" V="{vis_h:.4f}"/>\n'
                f'      <Cell N="LocPinX" V="{vis_w * 0.5:.4f}" F="Width*0.5"/>\n'
                f'      <Cell N="LocPinY" V="{vis_h * 0.5:.4f}" F="Height*0.5"/>\n'
                f'      <Cell N="Angle" V="{angle_rad:.6f}"/>\n'
                '      <Cell N="FlipX" V="0"/>\n'
                '      <Cell N="FlipY" V="0"/>\n'
                '      <Cell N="ResizeMode" V="0"/>\n'
                '      <Cell N="ObjType" V="1"/>\n'
                f'{rounding_cell}'
                f'      <Cell N="FillForegnd" V="{fill_hex}"/>\n'
                f'      <Cell N="FillBkgnd" V="{fill_hex}"/>\n'
                '      <Cell N="FillPattern" V="1"/>\n'
                f'      <Cell N="LineColor" V="{line_hex}"/>\n'
                f'      <Cell N="LineWeight" V="{lw_in:.6f}" U="PT" F="{lw_pt:.2f} pt"/>\n'
                f'      <Cell N="LinePattern" V="{line_pattern}"/>\n'
                f'      <Cell N="VerticalAlign" V="{node.vert_align}"/>\n'
                f'{margin_xml}'
                '      <Section N="Character">\n'
                '        <Row IX="0">\n'
                '          <Cell N="Font" V="1"/>\n'
                f'          <Cell N="Color" V="{text_hex}"/>\n'
                f'          <Cell N="Size" V="{node_font_in:.6f}" U="PT" F="{node_pt:.1f} pt"/>\n'
                '        </Row>\n'
                '      </Section>\n'
                '      <Section N="Paragraph">\n'
                '        <Row IX="0">\n'
                f'          <Cell N="HorzAlign" V="{node.horz_align}"/>\n'
                '        </Row>\n'
                '      </Section>\n'
                f'{geom_section}'
                f'{conn_section}'
                f'{text_xml}'
                '    </Shape>\n'
            )

            # UML End node: concentric filled inner circle
            if st == "bullseye":
                inner_id = next_shape_id
                next_shape_id += 1
                iw = max(0.06, vis_w * 0.58)
                ih = max(0.06, vis_h * 0.58)
                inner_geom = self._build_shape_geometry_xml("circle", iw, ih, is_borderless=True)
                shapes_xml.append(
                    f'    <Shape ID="{inner_id}" NameU="bullseye_dot.{inner_id}" Name="bullseye_dot.{inner_id}" '
                    f'Type="Shape" LineStyle="0" FillStyle="0" TextStyle="0">\n'
                    f'      <Cell N="PinX" V="{vis_x:.4f}"/>\n'
                    f'      <Cell N="PinY" V="{vis_y:.4f}"/>\n'
                    f'      <Cell N="Width" V="{iw:.4f}"/>\n'
                    f'      <Cell N="Height" V="{ih:.4f}"/>\n'
                    f'      <Cell N="LocPinX" V="{iw * 0.5:.4f}" F="Width*0.5"/>\n'
                    f'      <Cell N="LocPinY" V="{ih * 0.5:.4f}" F="Height*0.5"/>\n'
                    '      <Cell N="ObjType" V="1"/>\n'
                    f'      <Cell N="FillForegnd" V="{line_hex}"/>\n'
                    f'      <Cell N="FillBkgnd" V="{line_hex}"/>\n'
                    '      <Cell N="FillPattern" V="1"/>\n'
                    '      <Cell N="LinePattern" V="0"/>\n'
                    f'{inner_geom}'
                    '    </Shape>\n'
                )

            # UML Package: optional top-left tab label
            if st == "package" and node.tab_label:
                tab_id = next_shape_id
                next_shape_id += 1
                tab_h = min(0.24, max(0.14, vis_h * 0.14))
                tab_w = min(vis_w * 0.45, max(0.45, vis_w * 0.34))
                tab_cx = (vis_x - vis_w * 0.5) + tab_w * 0.5
                tab_cy = (vis_y + vis_h * 0.5) - tab_h * 0.5
                esc_tab = self._sanitize_xml_text(node.tab_label)
                shapes_xml.append(
                    f'    <Shape ID="{tab_id}" NameU="PackageTab.{tab_id}" Name="PackageTab.{tab_id}" '
                    f'Type="Shape" LineStyle="0" FillStyle="0" TextStyle="0">\n'
                    f'      <Cell N="PinX" V="{tab_cx:.4f}"/>\n'
                    f'      <Cell N="PinY" V="{tab_cy:.4f}"/>\n'
                    f'      <Cell N="Width" V="{tab_w:.4f}"/>\n'
                    f'      <Cell N="Height" V="{tab_h:.4f}"/>\n'
                    f'      <Cell N="LocPinX" V="{tab_w * 0.5:.4f}" F="Width*0.5"/>\n'
                    f'      <Cell N="LocPinY" V="{tab_h * 0.5:.4f}" F="Height*0.5"/>\n'
                    '      <Cell N="FillPattern" V="0"/><Cell N="LinePattern" V="0"/>\n'
                    f'      <Section N="Character"><Row IX="0"><Cell N="Color" V="{text_hex}"/><Cell N="Size" V="0.1111" U="PT" F="8 pt"/></Row></Section>\n'
                    f'      <Text><cp IX="0"/>{esc_tab}</Text>\n'
                    '    </Shape>\n'
                )

            # Emit embedded PNG icons right after their parent shape so they render on top
            for icon in node.icons:
                if not icon.png_path or not os.path.exists(icon.png_path):
                    continue
                try:
                    png_bytes = Path(icon.png_path).read_bytes()
                except OSError:
                    continue

                icon_id = next_shape_id
                next_shape_id += 1
                img_num = next_img_idx
                next_img_idx += 1
                rid = f"rId{img_num}"
                media_items.append((f"visio/media/image{img_num}.png", rid, png_bytes))

                ic_x = margin_in + (icon.x + icon.w * 0.5) * scale
                ic_y = page_h_in - (margin_in + (icon.y + icon.h * 0.5) * scale)
                ic_w = max(0.08, icon.w * scale)
                ic_h = max(0.08, icon.h * scale)

                shapes_xml.append(
                    f'    <Shape ID="{icon_id}" NameU="Icon.{icon_id}" Name="Icon.{icon_id}" '
                    f'Type="Foreign">\n'
                    f'      <Cell N="PinX" V="{ic_x:.4f}"/>\n'
                    f'      <Cell N="PinY" V="{ic_y:.4f}"/>\n'
                    f'      <Cell N="Width" V="{ic_w:.4f}"/>\n'
                    f'      <Cell N="Height" V="{ic_h:.4f}"/>\n'
                    f'      <Cell N="LocPinX" V="{ic_w * 0.5:.4f}" F="Width*0.5"/>\n'
                    f'      <Cell N="LocPinY" V="{ic_h * 0.5:.4f}" F="Height*0.5"/>\n'
                    '      <Cell N="Angle" V="0"/>\n'
                    '      <Cell N="FlipX" V="0"/>\n'
                    '      <Cell N="FlipY" V="0"/>\n'
                    '      <Cell N="ResizeMode" V="0"/>\n'
                    '      <Cell N="NoLine" V="1"/>\n'
                    '      <Cell N="NoFill" V="1"/>\n'
                    '      <Cell N="ImgOffsetX" V="0" F="ImgWidth*0"/>\n'
                    '      <Cell N="ImgOffsetY" V="0" F="ImgHeight*0"/>\n'
                    f'      <Cell N="ImgWidth" V="{ic_w:.4f}" F="Width*1"/>\n'
                    f'      <Cell N="ImgHeight" V="{ic_h:.4f}" F="Height*1"/>\n'
                    '      <Cell N="LinePattern" V="0"/>\n'
                    '      <Cell N="FillPattern" V="0"/>\n'
                    '      <ForeignData ForeignType="Bitmap" CompressionType="PNG">\n'
                    f'        <Rel r:id="{rid}"/>\n'
                    '      </ForeignData>\n'
                    '    </Shape>\n'
                )

        # 2. Build borderless transparent editable text shapes (sub-labels & floating legends)
        for ts in graph.text_shapes:
            esc_ts = self._sanitize_xml_text(ts.text)
            if not esc_ts:
                continue
            ts_id = next_shape_id
            next_shape_id += 1
            tx = margin_in + (ts.x + ts.w * 0.5) * scale
            ty = page_h_in - (margin_in + (ts.y + ts.h * 0.5) * scale)
            tw = max(0.25, ts.w * scale)
            th = max(0.16, ts.h * scale)
            ts_hex = self._rgb_to_hex(ts.rgb)
            font_in = ts.font_pt / 72.0

            shapes_xml.append(
                f'    <Shape ID="{ts_id}" NameU="Text.{ts_id}" Name="Text.{ts_id}" '
                f'Type="Shape" LineStyle="0" FillStyle="0" TextStyle="0">\n'
                f'      <Cell N="PinX" V="{tx:.4f}"/>\n'
                f'      <Cell N="PinY" V="{ty:.4f}"/>\n'
                f'      <Cell N="Width" V="{tw:.4f}"/>\n'
                f'      <Cell N="Height" V="{th:.4f}"/>\n'
                f'      <Cell N="LocPinX" V="{tw * 0.5:.4f}" F="Width*0.5"/>\n'
                f'      <Cell N="LocPinY" V="{th * 0.5:.4f}" F="Height*0.5"/>\n'
                '      <Cell N="Angle" V="0"/>\n'
                '      <Cell N="ObjType" V="1"/>\n'
                '      <Cell N="FillPattern" V="0"/>\n'
                '      <Cell N="LinePattern" V="0"/>\n'
                f'      <Cell N="VerticalAlign" V="{ts.vert_align}"/>\n'
                '      <Section N="Character">\n'
                '        <Row IX="0">\n'
                '          <Cell N="Font" V="1"/>\n'
                f'          <Cell N="Color" V="{ts_hex}"/>\n'
                f'          <Cell N="Size" V="{font_in:.6f}" U="PT" F="{ts.font_pt:.1f} pt"/>\n'
                '        </Row>\n'
                '      </Section>\n'
                '      <Section N="Paragraph">\n'
                '        <Row IX="0">\n'
                f'          <Cell N="HorzAlign" V="{ts.horz_align}"/>\n'
                '        </Row>\n'
                '      </Section>\n'
                '      <Section N="Geometry" IX="0">\n'
                '        <Cell N="NoFill" V="1"/>\n'
                '        <Cell N="NoLine" V="1"/>\n'
                '        <Cell N="NoShow" V="0"/>\n'
                '        <Cell N="NoSnap" V="0"/>\n'
                '        <Cell N="NoQuickDrag" V="0"/>\n'
                '        <Row T="MoveTo" IX="1"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="0" F="Height*0"/></Row>\n'
                f'        <Row T="LineTo" IX="2"><Cell N="X" V="{tw:.4f}" F="Width*1"/><Cell N="Y" V="0" F="Height*0"/></Row>\n'
                f'        <Row T="LineTo" IX="3"><Cell N="X" V="{tw:.4f}" F="Width*1"/><Cell N="Y" V="{th:.4f}" F="Height*1"/></Row>\n'
                f'        <Row T="LineTo" IX="4"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="{th:.4f}" F="Height*1"/></Row>\n'
                '        <Row T="LineTo" IX="5"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="0" F="Height*0"/></Row>\n'
                '      </Section>\n'
                f'      <Text><cp IX="0"/><pp IX="0"/>{esc_ts}</Text>\n'
                '    </Shape>\n'
            )

        # 3. Build 1D editable connector shapes + <Connects> glue records
        for edge in graph.edges:
            has_src = edge.src_id in node_geom
            has_dst = edge.dst_id in node_geom
            if not has_src or (not has_dst and edge.dst_point is None):
                continue
            src_id, sx, sy, sw, sh = node_geom[edge.src_id]

            conn_id = next_shape_id
            next_shape_id += 1

            if edge.waypoints and len(edge.waypoints) >= 2:
                vis_pts = [
                    (margin_in + wx_px * scale, page_h_in - (margin_in + wy_px * scale))
                    for wx_px, wy_px in edge.waypoints
                ]
                bx, by = vis_pts[0]
                ex, ey = vis_pts[-1]
                x0 = min(p[0] for p in vis_pts)
                y0 = min(p[1] for p in vis_pts)
                x1 = max(p[0] for p in vis_pts)
                y1 = max(p[1] for p in vis_pts)
                cw = max(0.01, x1 - x0)
                ch = max(0.01, y1 - y0)
                pin_x = (x0 + x1) * 0.5
                pin_y = (y0 + y1) * 0.5
                way_pts = [(vx - x0, vy - y0) for vx, vy in vis_pts]
            elif edge.dst_point is not None:
                ex = margin_in + edge.dst_point[0] * scale
                ey = page_h_in - (margin_in + edge.dst_point[1] * scale)
                bx, by, _, _, horiz_start = self._snap_connector_endpoints(
                    (sx, sy, sw, sh), (ex, ey, 0.02, 0.02)
                )
                x0, y0 = min(bx, ex), min(by, ey)
                cw = max(0.01, abs(ex - bx))
                ch = max(0.01, abs(ey - by))
                pin_x = (bx + ex) * 0.5
                pin_y = (by + ey) * 0.5
                lx1, ly1 = bx - x0, by - y0
                lx2, ly2 = ex - x0, ey - y0
                if abs(ex - bx) > 0.05 and abs(ey - by) > 0.05:
                    way_pts = (
                        [(lx1, ly1), (lx2, ly1), (lx2, ly2)]
                        if horiz_start
                        else [(lx1, ly1), (lx1, ly2), (lx2, ly2)]
                    )
                else:
                    way_pts = [(lx1, ly1), (lx2, ly2)]
            else:
                dst_id, dx, dy, dw, dh = node_geom[edge.dst_id]
                bx, by, ex, ey, horiz_start = self._snap_connector_endpoints(
                    (sx, sy, sw, sh), (dx, dy, dw, dh)
                )
                x0, y0 = min(bx, ex), min(by, ey)
                cw = max(0.01, abs(ex - bx))
                ch = max(0.01, abs(ey - by))
                pin_x = (bx + ex) * 0.5
                pin_y = (by + ey) * 0.5
                lx1, ly1 = bx - x0, by - y0
                lx2, ly2 = ex - x0, ey - y0
                if abs(ex - bx) > 0.05 and abs(ey - by) > 0.05:
                    if horiz_start:
                        way_pts = [(lx1, ly1), (cw * 0.5, ly1), (cw * 0.5, ly2), (lx2, ly2)]
                    else:
                        way_pts = [(lx1, ly1), (lx1, ch * 0.5), (lx2, ch * 0.5), (lx2, ly2)]
                else:
                    way_pts = [(lx1, ly1), (lx2, ly2)]

            conn_rows = []
            for r_idx, (wx, wy) in enumerate(way_pts, start=1):
                r_type = "MoveTo" if r_idx == 1 else "LineTo"
                conn_rows.append(
                    f'        <Row T="{r_type}" IX="{r_idx}">\n'
                    f'          <Cell N="X" V="{wx:.4f}"/>\n'
                    f'          <Cell N="Y" V="{wy:.4f}"/>\n'
                    '        </Row>\n'
                )

            esc_label = self._sanitize_xml_text(edge.label)
            label_xml = (
                f'      <Text><cp IX="0"/><pp IX="0"/>{esc_label}</Text>\n'
                if esc_label
                else ""
            )

            if edge.label_pos is not None:
                l_vis_x = margin_in + edge.label_pos[0] * scale
                l_vis_y = page_h_in - (margin_in + edge.label_pos[1] * scale)
                txt_pin_x = l_vis_x - x0
                txt_pin_y = l_vis_y - y0
                txt_x_xml = f'      <Cell N="TxtPinX" V="{txt_pin_x:.4f}"/>\n'
                txt_y_xml = f'      <Cell N="TxtPinY" V="{txt_pin_y:.4f}"/>\n'
            else:
                txt_x_xml = f'      <Cell N="TxtPinX" V="{cw * 0.5:.4f}" F="Width*0.5"/>\n'
                txt_y_xml = f'      <Cell N="TxtPinY" V="{ch * 0.5:.4f}" F="Height*0.5"/>\n'

            e_line_hex = self._rgb_to_hex(edge.line_rgb)
            e_lp = max(1, int(edge.line_pattern))
            end_arrow_v = "4" if edge.has_end_arrow else "0"
            begin_arrow_v = "4" if edge.has_start_arrow else "0"

            shapes_xml.append(
                f'    <Shape ID="{conn_id}" NameU="Dynamic connector.{conn_id}" '
                f'Name="Dynamic connector.{conn_id}" Type="Shape" '
                f'LineStyle="0" FillStyle="0" TextStyle="0">\n'
                f'      <Cell N="PinX" V="{pin_x:.4f}"/>\n'
                f'      <Cell N="PinY" V="{pin_y:.4f}"/>\n'
                f'      <Cell N="Width" V="{cw:.4f}"/>\n'
                f'      <Cell N="Height" V="{ch:.4f}"/>\n'
                f'      <Cell N="LocPinX" V="{cw * 0.5:.4f}" F="Width*0.5"/>\n'
                f'      <Cell N="LocPinY" V="{ch * 0.5:.4f}" F="Height*0.5"/>\n'
                '      <Cell N="Angle" V="0"/>\n'
                '      <Cell N="ObjType" V="2"/>\n'
                f'      <Cell N="BeginX" V="{bx:.4f}"/>\n'
                f'      <Cell N="BeginY" V="{by:.4f}"/>\n'
                f'      <Cell N="EndX" V="{ex:.4f}"/>\n'
                f'      <Cell N="EndY" V="{ey:.4f}"/>\n'
                f'      <Cell N="BeginArrow" V="{begin_arrow_v}"/>\n'
                '      <Cell N="BeginArrowSize" V="2"/>\n'
                f'      <Cell N="EndArrow" V="{end_arrow_v}"/>\n'
                '      <Cell N="EndArrowSize" V="2"/>\n'
                '      <Cell N="ShapeRouteStyle" V="1"/>\n'
                '      <Cell N="FillPattern" V="0"/>\n'
                f'      <Cell N="LineColor" V="{e_line_hex}"/>\n'
                '      <Cell N="LineWeight" V="0.01388888888888889" U="PT" F="1 pt"/>\n'
                f'      <Cell N="LinePattern" V="{e_lp}"/>\n'
                f'{txt_x_xml}'
                f'{txt_y_xml}'
                '      <Section N="Character">\n'
                '        <Row IX="0">\n'
                '          <Cell N="Font" V="1"/>\n'
                '          <Cell N="Color" V="#000000"/>\n'
                '          <Cell N="Size" V="0.125" U="PT" F="9 pt"/>\n'
                '        </Row>\n'
                '      </Section>\n'
                '      <Section N="Paragraph">\n'
                '        <Row IX="0">\n'
                '          <Cell N="HorzAlign" V="1"/>\n'
                '        </Row>\n'
                '      </Section>\n'
                '      <Section N="Geometry" IX="0">\n'
                '        <Cell N="NoFill" V="1"/>\n'
                '        <Cell N="NoLine" V="0"/>\n'
                '        <Cell N="NoShow" V="0"/>\n'
                '        <Cell N="NoSnap" V="0"/>\n'
                '        <Cell N="NoQuickDrag" V="0"/>\n'
                + "".join(conn_rows)
                + '      </Section>\n'
                f'{label_xml}'
                '    </Shape>\n'
            )

            connects_xml.append(
                f'    <Connect FromSheet="{conn_id}" FromCell="BeginX" FromPart="9" '
                f'ToSheet="{src_id}" ToCell="PinX" ToPart="3"/>\n'
            )
            if has_dst and edge.dst_point is None:
                dst_id = node_geom[edge.dst_id][0]
                connects_xml.append(
                    f'    <Connect FromSheet="{conn_id}" FromCell="EndX" FromPart="12" '
                    f'ToSheet="{dst_id}" ToCell="PinX" ToPart="3"/>\n'
                )

        page1_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<PageContents xmlns="http://schemas.microsoft.com/office/visio/2012/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xml:space="preserve">\n'
            '  <Shapes>\n'
            + "".join(shapes_xml)
            + '  </Shapes>\n'
            + (
                '  <Connects>\n' + "".join(connects_xml) + '  </Connects>\n'
                if connects_xml
                else '  <Connects/>\n'
            )
            + '</PageContents>\n'
        )

        page1_rels_items = "".join(
            f'  <Relationship Id="{rid}" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            f'Target="../{zpath.split("visio/", 1)[1]}"/>\n'
            for zpath, rid, _ in media_items
        )
        page1_rels_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
            f'{page1_rels_items}'
            '</Relationships>\n'
        )

        abs_out = os.path.abspath(output_vsdx_path)
        Path(abs_out).parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(abs_out, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types_xml)
            zf.writestr("_rels/.rels", root_rels_xml)
            zf.writestr("docProps/core.xml", core_xml)
            zf.writestr("docProps/app.xml", app_xml)
            zf.writestr("visio/document.xml", document_xml)
            zf.writestr("visio/_rels/document.xml.rels", document_rels_xml)
            zf.writestr("visio/pages/pages.xml", pages_xml)
            zf.writestr("visio/pages/_rels/pages.xml.rels", pages_rels_xml)
            zf.writestr("visio/pages/page1.xml", page1_xml)
            if media_items:
                zf.writestr("visio/pages/_rels/page1.xml.rels", page1_rels_xml)
                for zpath, _, png_bytes in media_items:
                    zf.writestr(zpath, png_bytes)

    def _get_master(self, stencil, shape_type: str, fallback_names: Optional[List[str]] = None):
        names = fallback_names if fallback_names else self.MASTER_MAP.get(shape_type, ["Process"])
        for name in names:
            try:
                return stencil.Masters.ItemU(name)
            except Exception:
                continue
        return stencil.Masters.ItemU("Process")


# ==============================================================================
# BATCH CONVERSION PIPELINE
# ==============================================================================

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"}


def convert_path(
    input_path: str,
    output_dir: Optional[str] = None,
    use_ollama: bool = False,
    ollama_model: str = "moondream:latest",
    extract_icons: bool = False,
    save_debug: bool = True,
    mode: str = "auto",
    engine: str = "auto",
    api_key: str = "",
    ollama_max_dim: int = 640,
    log_fn=print,
) -> None:
    inp = Path(input_path)
    if inp.is_file():
        files = [inp]
        out_base = Path(output_dir) if output_dir else inp.parent
    elif inp.is_dir():
        files = sorted([p for p in inp.iterdir() if p.suffix.lower() in IMAGE_EXTS])
        out_base = Path(output_dir) if output_dir else inp / "visio_output"
    else:
        raise FileNotFoundError(f"Path kidaikala: {input_path}")

    if not files:
        log_fn("Indha folder-la PNG/JPEG images edhuvum illa.")
        return

    eff_engine = (engine or "auto").strip().lower()
    if use_ollama and eff_engine == "auto":
        eff_engine = "ollama"
    if eff_engine == "auto":
        if api_key.strip() or os.environ.get("GEMINI_API_KEY"):
            eff_engine = "gemini"
        elif os.environ.get("OPENAI_API_KEY"):
            eff_engine = "openai"
        else:
            eff_engine = "opencv"

    out_base.mkdir(parents=True, exist_ok=True)
    analyzer = OfflineFlowchartAnalyzer() if eff_engine == "opencv" else None
    builder = VisioDiagramBuilder()

    for idx, img_file in enumerate(files, start=1):
        graph = None
        log_fn(f"[{idx}/{len(files)}] Analyzing: {img_file.name} (engine={eff_engine}, mode={mode}) ...")
        try:
            debug_path = str(out_base / f"{img_file.stem}_debug.png") if save_debug else None
            if eff_engine in ("ollama", "gemini", "openai"):
                graph = analyze_with_vlm(
                    str(img_file),
                    provider=eff_engine,
                    model=ollama_model,
                    api_key=api_key,
                    extract_icons=extract_icons,
                    debug_out_path=debug_path,
                    log_fn=log_fn,
                    ollama_max_dim=ollama_max_dim,
                )
                if not graph or not graph.nodes:
                    if (engine or "auto").strip().lower() == "auto":
                        log_fn("   WARNING: VLM returned 0 shapes; falling back to OpenCV engine...")
                        graph = OfflineFlowchartAnalyzer().analyze(
                            str(img_file),
                            extract_icons=extract_icons,
                            debug_out_path=debug_path,
                            mode=mode,
                        )
                    else:
                        raise RuntimeError(f"{eff_engine} returned 0 shapes after retry.")
            else:
                graph = analyzer.analyze(
                    str(img_file),
                    extract_icons=extract_icons,
                    debug_out_path=debug_path,
                    mode=mode,
                )

            out_vsdx = out_base / f"{img_file.stem}.vsdx"
            log_fn(
                f"   Detected {len(graph.nodes)} shapes, {len(graph.edges)} connectors. Building .vsdx..."
            )
            engine_used = builder.build_vsdx(graph, str(out_vsdx))
            log_fn(f"   Saved via {engine_used} -> {out_vsdx}")
        except ConnectionError as exc:
            log_fn(f"   OLLAMA ERROR: {exc}")
            return
        except Exception as exc:
            tb_list = traceback.extract_tb(exc.__traceback__)
            loc = ""
            if tb_list:
                last = tb_list[-1]
                loc = f" (in {last.name}() at line {last.lineno})"
            log_fn(f"   ERROR on {img_file.name}: {exc}{loc}")

    log_fn("\nAll tasks completed!")


# ==============================================================================
# DESKTOP GUI (Launches automatically when running .exe without arguments)
# ==============================================================================

def launch_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext

    root = tk.Tk()
    root.title("Universal Diagram to Editable Visio (.vsdx) Converter")
    root.geometry("680x560")
    root.resizable(False, False)

    in_var = tk.StringVar()
    out_var = tk.StringVar()
    icons_var = tk.BooleanVar(value=True)
    debug_var = tk.BooleanVar(value=True)
    mode_var = tk.StringVar(value="auto")
    engine_var = tk.StringVar(value="auto")
    model_var = tk.StringVar(value="moondream:latest")
    apikey_var = tk.StringVar(value="")

    def pick_file():
        p = filedialog.askopenfilename(
            title="Select Diagram Image",
            filetypes=[("Images", "*.png *.jpg *.jpeg *.bmp *.webp")],
        )
        if p:
            in_var.set(p)

    def pick_folder():
        p = filedialog.askdirectory(title="Select Folder of Diagram Images")
        if p:
            in_var.set(p)

    def pick_out():
        p = filedialog.askdirectory(title="Select Output Folder")
        if p:
            out_var.set(p)

    def log(msg: str):
        log_box.configure(state="normal")
        log_box.insert(tk.END, msg + "\n")
        log_box.see(tk.END)
        log_box.configure(state="disabled")

    def start_conversion():
        src = in_var.get().strip()
        if not src:
            messagebox.showwarning("Missing Input", "First oru image illa folder select pannu.")
            return
        btn_run.configure(state="disabled", text="Converting...")

        def worker():
            try:
                convert_path(
                    input_path=src,
                    output_dir=out_var.get().strip() or None,
                    ollama_model=model_var.get().strip() or "qwen2.5vl",
                    extract_icons=icons_var.get(),
                    save_debug=debug_var.get(),
                    mode=mode_var.get(),
                    engine=engine_var.get(),
                    api_key=apikey_var.get().strip(),
                    log_fn=lambda m: root.after(0, log, m),
                )
            except Exception as e:
                root.after(0, log, f"FATAL ERROR: {e}")
            finally:
                root.after(0, lambda: btn_run.configure(state="normal", text="Convert to Editable .vsdx"))

        threading.Thread(target=worker, daemon=True).start()

    frm = tk.Frame(root, padx=14, pady=12)
    frm.pack(fill="both", expand=True)

    tk.Label(frm, text="Input Image or Folder:", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w")
    tk.Entry(frm, textvariable=in_var, width=56).grid(row=1, column=0, padx=(0, 6))
    tk.Button(frm, text="Image...", command=pick_file, width=9).grid(row=1, column=1, padx=2)
    tk.Button(frm, text="Folder...", command=pick_folder, width=9).grid(row=1, column=2)

    tk.Label(frm, text="Output Folder (Optional):", font=("Segoe UI", 10, "bold")).grid(
        row=2, column=0, sticky="w", pady=(10, 0)
    )
    tk.Entry(frm, textvariable=out_var, width=56).grid(row=3, column=0, padx=(0, 6))
    tk.Button(frm, text="Browse...", command=pick_out, width=20).grid(row=3, column=1, columnspan=2)

    opts = tk.Frame(frm)
    opts.grid(row=4, column=0, columnspan=3, sticky="w", pady=(12, 4))
    tk.Checkbutton(opts, text="Extract & Embed Icons", variable=icons_var).pack(side="left", padx=(0, 12))
    tk.Checkbutton(opts, text="Save Debug Preview (_debug.png)", variable=debug_var).pack(side="left", padx=(0, 12))

    mode_frm = tk.Frame(frm)
    mode_frm.grid(row=5, column=0, columnspan=3, sticky="w", pady=(2, 4))
    tk.Label(mode_frm, text="Diagram Mode:", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 8))
    tk.Radiobutton(mode_frm, text="Auto", variable=mode_var, value="auto").pack(side="left", padx=(0, 8))
    tk.Radiobutton(mode_frm, text="Flowchart", variable=mode_var, value="flowchart").pack(side="left", padx=(0, 8))
    tk.Radiobutton(mode_frm, text="Architecture", variable=mode_var, value="architecture").pack(side="left")

    ai_frm = tk.Frame(frm)
    ai_frm.grid(row=6, column=0, columnspan=3, sticky="w", pady=(2, 10))
    tk.Label(ai_frm, text="Engine:", font=("Segoe UI", 9, "bold")).pack(side="left")
    tk.OptionMenu(ai_frm, engine_var, "auto", "opencv", "ollama", "gemini", "openai").pack(side="left", padx=(4, 10))
    tk.Label(ai_frm, text="Model:").pack(side="left")
    tk.Entry(ai_frm, textvariable=model_var, width=14).pack(side="left", padx=(3, 10))
    tk.Label(ai_frm, text="API Key:").pack(side="left")
    tk.Entry(ai_frm, textvariable=apikey_var, width=18, show="*").pack(side="left", padx=3)

    btn_run = tk.Button(
        frm,
        text="Convert to Editable .vsdx",
        command=start_conversion,
        bg="#0066cc",
        fg="white",
        font=("Segoe UI", 10, "bold"),
        height=2,
    )
    btn_run.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(0, 10))

    log_box = scrolledtext.ScrolledText(frm, height=13, state="disabled", font=("Consolas", 9))
    log_box.grid(row=8, column=0, columnspan=3, sticky="nsew")

    log(
        "Ready. Supports OpenCV Offline, Local Ollama VLM, or Gemini/OpenAI VLM + Pure Python .vsdx Engine."
    )
    root.mainloop()


# ==============================================================================
# CLI ENTRYPOINT
# ==============================================================================

def main():
    if len(sys.argv) == 1:
        launch_gui()
        return

    parser = argparse.ArgumentParser(description="Convert Flowchart/Architecture/UML PNG/JPEG to Editable Visio (.vsdx)")
    parser.add_argument("input", help="Path to a single image or a folder of images")
    parser.add_argument("-o", "--output", default=None, help="Output folder path")
    parser.add_argument("--icons", action="store_true", help="Detect and embed inner icons")
    parser.add_argument("--no-debug", action="store_true", help="Disable debug overlay image")
    parser.add_argument(
        "--mode",
        choices=["auto", "flowchart", "architecture"],
        default="auto",
        help="Diagram detection mode: auto, flowchart, or architecture (default: auto)",
    )
    parser.add_argument(
        "--engine",
        choices=["auto", "opencv", "ollama", "gemini", "openai"],
        default="auto",
        help="Analysis engine: auto, opencv, ollama, gemini, or openai (default: auto)",
    )
    parser.add_argument("--api-key", default="", help="Optional API key for gemini/openai engines")
    parser.add_argument("--ollama", action="store_true", help="Use local Ollama vision model instead of OpenCV")
    parser.add_argument("--model", default="moondream:latest", help="VLM model name (default: moondream:latest)")
    parser.add_argument(
        "--ollama-max-dim",
        type=int,
        default=640,
        help="Max image dimension (px) sent to Ollama VLM (default: 640)",
    )
    args = parser.parse_args()

    convert_path(
        input_path=args.input,
        output_dir=args.output,
        use_ollama=args.ollama,
        ollama_model=args.model,
        extract_icons=args.icons,
        save_debug=not args.no_debug,
        mode=args.mode,
        engine=args.engine,
        api_key=args.api_key,
        ollama_max_dim=args.ollama_max_dim,
    )


if __name__ == "__main__":
    main()