#!/usr/bin/env python3
"""
extract_theme.py — Measure slide geometry, dominant brand palette, font hierarchy, and master logos
from any user-provided reference .pptx and export a reusable Theme JSON file.
"""
import argparse
import json
import os
import posixpath
import zipfile
from collections import Counter
import xml.etree.ElementTree as ET

EMU_PER_IN = 914400.0
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def is_chromatic_brand_color(hex_val: str) -> bool:
    if len(hex_val) != 6:
        return False
    r, g, b = int(hex_val[0:2], 16), int(hex_val[2:4], 16), int(hex_val[4:6], 16)
    # Exclude near-white, near-black, and pure neutral grays
    if max(r, g, b) > 240 and min(r, g, b) > 225:
        return False
    if max(r, g, b) < 35:
        return False
    if max(r, g, b) - min(r, g, b) < 22:
        return False
    return True


def inspect_reference_pptx(pptx_path: str, out_json: str, logo_dir: str = None) -> dict:
    colors = Counter()
    cn_fonts = Counter()
    en_fonts = Counter()
    font_sizes = Counter()
    extracted_logos = []

    with zipfile.ZipFile(pptx_path, "r") as z:
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        sz = pres.find(f"{{{NS_P}}}sldSz")
        w_in = round(int(sz.attrib["cx"]) / EMU_PER_IN, 3)
        h_in = round(int(sz.attrib["cy"]) / EMU_PER_IN, 3)

        for fn in z.namelist():
            if (fn.startswith("ppt/slides/slide") or fn.startswith("ppt/slideMasters/slideMaster")) and fn.endswith(".xml"):
                root = ET.fromstring(z.read(fn))
                for el in root.iter():
                    tag = el.tag.split("}")[-1]
                    if tag == "srgbClr" and "val" in el.attrib:
                        hx = el.attrib["val"].upper()
                        if is_chromatic_brand_color(hx):
                            colors[hx] += 1
                    elif tag == "ea" and "typeface" in el.attrib and not el.attrib["typeface"].startswith("+"):
                        cn_fonts[el.attrib["typeface"]] += 1
                    elif tag == "latin" and "typeface" in el.attrib and not el.attrib["typeface"].startswith("+"):
                        en_fonts[el.attrib["typeface"]] += 1
                    elif tag == "rPr" and "sz" in el.attrib:
                        pt = round(int(el.attrib["sz"]) / 100.0, 1)
                        if 8.0 <= pt <= 48.0:
                            font_sizes[pt] += 1

        if logo_dir:
            os.makedirs(logo_dir, exist_ok=True)
            for mfn in sorted(n for n in z.namelist() if n.startswith("ppt/slideMasters/_rels/") and n.endswith(".rels")):
                m_owner = posixpath.dirname(posixpath.dirname(mfn))
                for rel in ET.fromstring(z.read(mfn)):
                    tgt = rel.attrib.get("Target", "")
                    if "media/" in tgt:
                        resolved = posixpath.normpath(posixpath.join(m_owner, tgt)).lstrip("/")
                        if resolved in z.namelist():
                            out_p = os.path.join(logo_dir, posixpath.basename(resolved))
                            with open(out_p, "wb") as lf:
                                lf.write(z.read(resolved))
                            extracted_logos.append(os.path.abspath(out_p))

    top_clrs = [c for c, _ in colors.most_common(6)]
    primary = top_clrs[0] if top_clrs else "02549D"
    accent = next((c for c in top_clrs[1:] if c[:2] != primary[:2]), "C00000")

    theme_spec = {
        "name": os.path.splitext(os.path.basename(pptx_path))[0],
        "slide_width_in": w_in,
        "slide_height_in": h_in,
        "primary": primary,
        "accent": accent,
        "ink": "000000",
        "body": "000000",
        "surface": "FFFFFF",
        "frame_border": "000000",
        "font_cn": cn_fonts.most_common(1)[0][0] if cn_fonts else "Microsoft YaHei",
        "font_en": en_fonts.most_common(1)[0][0] if en_fonts else "Arial",
        "font_serif": "Times New Roman",
        "measured_top_colors": colors.most_common(8),
        "measured_top_font_sizes_pt": font_sizes.most_common(10),
        "master_logos": extracted_logos,
    }
    if out_json:
        os.makedirs(os.path.dirname(os.path.abspath(out_json)), exist_ok=True)
        with open(out_json, "w", encoding="utf-8") as f:
            json.dump(theme_spec, f, ensure_ascii=False, indent=2)
    return theme_spec


def main():
    ap = argparse.ArgumentParser(description="Extract Theme JSON & master logos from a reference .pptx.")
    ap.add_argument("pptx", help="Reference .pptx file path")
    ap.add_argument("--out", default="extracted_theme.json", help="Output Theme JSON file")
    ap.add_argument("--logos-dir", default=None, help="Optional directory to extract slideMaster logo images")
    args = ap.parse_args()

    spec = inspect_reference_pptx(args.pptx, args.out, logo_dir=args.logos_dir)
    print(f"Extracted theme '{spec['name']}': primary=#{spec['primary']}, accent=#{spec['accent']}, "
          f"fonts=({spec['font_cn']} / {spec['font_en']}) -> {args.out}")


if __name__ == "__main__":
    main()
