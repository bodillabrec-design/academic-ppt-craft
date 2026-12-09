#!/usr/bin/env python3
"""
extract_paper_assets.py — Extract high-resolution figures, captions, and aspect-ratio metadata from academic PDFs.
Features:
  1. Extracts embedded raster figures (filtering out tiny journal icons/logos), purifies near-white backgrounds
     (RGB >= 246 -> #FFFFFF) so figures blend seamlessly onto pure-white slides, and auto-trims excess blank margins.
  2. Supports high-DPI vector region cropping (--crop page:x0,y0,x1,y1 in normalized 0..1 page coordinates)
     for compound vector figures (e.g. Matplotlib/TikZ multi-panel figures inside PDFs).
  3. Scans all pages for Figure/Table captions (Fig., Figure, Table, 图, 表) and writes `assets_manifest.json`
     with exact pixel dimensions, aspect_ratio (w/h), and layout orientation tag (`wide_strip`, `landscape`, `square`, `portrait`).
"""
import argparse
import hashlib
import io
import json
import os
import re
from typing import Dict, List
import fitz
from PIL import Image, ImageChops

CAPTION_RE = re.compile(
    r"^\s*((?:Fig\.|Figure|TABLE|Table)\s*\d+|(?:图|表)\s*\d+)[\s.:：\-—]*(.{4,260})",
    re.IGNORECASE,
)


def strip_corner_sublabel(im: Image.Image, near_white: int = 246) -> Image.Image:
    """Detect and whiten isolated stray top-left sub-panel index glyphs (e.g. 'a.', 'b.', 'd.') separated by a white moat."""
    rgb = im.convert("RGB")
    w, h = rgb.size
    if w < 120 or h < 80:
        return rgb
    max_cw = min(72, int(w * 0.12))
    max_ch = min(40, int(h * 0.18))
    px = rgb.load()

    def is_dark(x: int, y: int) -> bool:
        r, g, b = px[x, y]
        return r < near_white or g < near_white or b < near_white

    # Look for a horizontal white moat row (>=3px high) below top-left glyph cluster and a vertical white moat column (>=4px wide) to its right
    moat_y = None
    has_top_ink = False
    for y in range(max_ch):
        row_ink = any(is_dark(x, y) for x in range(max_cw))
        if row_ink:
            has_top_ink = True
        elif has_top_ink and y + 2 < max_ch:
            if all(not is_dark(x, yy) for yy in range(y, y + 3) for x in range(max_cw)):
                moat_y = y
                break
    if moat_y is None:
        return rgb

    moat_x = None
    has_left_ink = False
    for x in range(max_cw):
        col_ink = any(is_dark(x, y) for y in range(moat_y))
        if col_ink:
            has_left_ink = True
        elif has_left_ink and x + 3 < max_cw:
            if all(not is_dark(xx, y) for xx in range(x, x + 4) for y in range(moat_y)):
                moat_x = x
                break
    if moat_x is None:
        return rgb

    out = rgb.copy()
    opx = out.load()
    for yy in range(moat_y):
        for xx in range(moat_x):
            opx[xx, yy] = (255, 255, 255)
    return out


def purify_and_trim_white(im: Image.Image, near_white: int = 246, pad_px: int = 8, strip_corner: bool = False) -> Image.Image:
    rgb = im.convert("RGB")
    if strip_corner:
        rgb = strip_corner_sublabel(rgb, near_white=near_white)
    arr_bytes = bytearray(rgb.tobytes())
    # Snap near-white gray background pixels (>= near_white) to pure #FFFFFF
    for idx in range(0, len(arr_bytes), 3):
        if arr_bytes[idx] >= near_white and arr_bytes[idx + 1] >= near_white and arr_bytes[idx + 2] >= near_white:
            arr_bytes[idx] = 255
            arr_bytes[idx + 1] = 255
            arr_bytes[idx + 2] = 255
    clean = Image.frombytes("RGB", rgb.size, bytes(arr_bytes))
    bg = Image.new("RGB", clean.size, (255, 255, 255))
    diff = ImageChops.difference(clean, bg)
    bbox = diff.getbbox()
    if bbox:
        x0 = max(0, bbox[0] - pad_px)
        y0 = max(0, bbox[1] - pad_px)
        x1 = min(clean.width, bbox[2] + pad_px)
        y1 = min(clean.height, bbox[3] + pad_px)
        clean = clean.crop((x0, y0, x1, y1))
    return clean


def classify_aspect(ar: float) -> str:
    if ar >= 2.1:
        return "wide_strip"    # Best for RES-02 stacked sequences or full-width lower panel
    if ar >= 1.18:
        return "landscape"     # Best for RES-01, METH-01/02, RQ-01
    if ar >= 0.82:
        return "square"        # Best for 3-column or 4-pillar cards (BG-01, ARCH-02, METH-03)
    return "portrait"          # Best for narrow side column


def process_pdf(pdf_path: str, out_dir: str, min_dim: int = 180, dpi: int = 300, crops: List[str] = None, strip_corner: bool = True) -> Dict:
    os.makedirs(out_dir, exist_ok=True)
    img_dir = os.path.join(out_dir, "figures")
    os.makedirs(img_dir, exist_ok=True)

    doc = fitz.open(pdf_path)
    seen_hashes = set()
    figures = []
    captions = []

    for p_idx in range(len(doc)):
        page = doc[p_idx]
        pnum = p_idx + 1

        # 1. Extract Figure/Table captions from text blocks
        for blk in page.get_text("blocks"):
            txt = " ".join(blk[4].split())
            m = CAPTION_RE.match(txt)
            if m:
                captions.append({
                    "page": pnum,
                    "label": m.group(1).strip(),
                    "caption": txt[:320],
                    "bbox_norm": [
                        round(blk[0] / page.rect.width, 4),
                        round(blk[1] / page.rect.height, 4),
                        round(blk[2] / page.rect.width, 4),
                        round(blk[3] / page.rect.height, 4),
                    ],
                })

        # 2. Extract embedded raster images
        for img_idx, info in enumerate(page.get_images(full=True), 1):
            xref = info[0]
            base = doc.extract_image(xref)
            raw = base["image"]
            digest = hashlib.sha1(raw).hexdigest()[:12]
            if digest in seen_hashes:
                continue
            im = Image.open(io.BytesIO(raw))
            if im.width < min_dim or im.height < min_dim:
                continue
            seen_hashes.add(digest)
            clean = purify_and_trim_white(im)
            if clean.width < min_dim * 0.7 or clean.height < min_dim * 0.7:
                continue
            ar = round(clean.width / float(clean.height), 3)
            fn = f"p{pnum:02d}_img{img_idx:02d}.png"
            fpath = os.path.join(img_dir, fn)
            clean.save(fpath, dpi=(dpi, dpi))
            figures.append({
                "id": f"p{pnum}_img{img_idx}",
                "source": "embedded",
                "page": pnum,
                "path": os.path.abspath(fpath),
                "width_px": clean.width,
                "height_px": clean.height,
                "aspect_ratio": ar,
                "orientation": classify_aspect(ar),
            })

    # 3. Optional high-DPI vector region crops: format "page:x0,y0,x1,y1[:name]"
    for c_idx, spec in enumerate(crops or [], 1):
        parts = spec.split(":")
        pnum = int(parts[0])
        coords = [float(v) for v in parts[1].split(",")]
        cname = parts[2] if len(parts) > 2 else f"crop_{c_idx:02d}"
        page = doc[pnum - 1]
        pw, ph = page.rect.width, page.rect.height
        clip = fitz.Rect(coords[0] * pw, coords[1] * ph, coords[2] * pw, coords[3] * ph)
        pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72.0, dpi / 72.0), clip=clip, alpha=False)
        im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        clean = purify_and_trim_white(im, strip_corner=strip_corner)
        ar = round(clean.width / float(clean.height), 3)
        fn = f"p{pnum:02d}_{cname}.png"
        fpath = os.path.join(img_dir, fn)
        clean.save(fpath, dpi=(dpi, dpi))
        figures.append({
            "id": cname,
            "source": "vector_crop",
            "page": pnum,
            "path": os.path.abspath(fpath),
            "width_px": clean.width,
            "height_px": clean.height,
            "aspect_ratio": ar,
            "orientation": classify_aspect(ar),
        })

    manifest = {
        "pdf_path": os.path.abspath(pdf_path),
        "page_count": len(doc),
        "title_preview": " ".join(doc[0].get_text("text").split()[:35]) if len(doc) > 0 else "",
        "captions": captions,
        "figures": figures,
    }
    manifest_path = os.path.join(out_dir, "assets_manifest.json")
    with open(manifest_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
    return manifest


def main():
    ap = argparse.ArgumentParser(description="Extract figures, captions, and aspect ratios from academic PDFs.")
    ap.add_argument("pdf", help="Input paper .pdf path")
    ap.add_argument("out_dir", help="Output directory for extracted figures and assets_manifest.json")
    ap.add_argument("--min-dim", type=int, default=180, help="Minimum pixel dimension to keep embedded images")
    ap.add_argument("--dpi", type=int, default=300, help="Render DPI for vector region crops")
    ap.add_argument("--crop", action="append", default=[], help="Vector crop 'page:x0,y0,x1,y1[:name]' (0..1 coords)")
    ap.add_argument("--keep-corner-label", action="store_true", help="Keep isolated top-left a./b./c. sub-label glyphs on --crop")
    args = ap.parse_args()

    m = process_pdf(args.pdf, args.out_dir, min_dim=args.min_dim, dpi=args.dpi, crops=args.crop, strip_corner=not args.keep_corner_label)
    print(f"Extracted {len(m['figures'])} figures and {len(m['captions'])} captions from {m['page_count']} pages -> {args.out_dir}/assets_manifest.json")


if __name__ == "__main__":
    main()
