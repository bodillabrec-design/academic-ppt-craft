#!/usr/bin/env python3
"""
render_slides.py — High-fidelity sandbox-safe PPTX -> PNG slide renderer & contact-sheet builder.
Uses LibreOffice (`soffice`) if installed; otherwise renders OOXML (master/layout inheritance, theme colors,
nested <p:grpSp>, <a:srcRect> crops, tables, and block-arrow/plus SVG connectors) via Headless Chrome + PyMuPDF.
"""
import argparse
import base64
import colorsys
import io
import os
import posixpath
import shutil
import subprocess
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from html import escape
from PIL import Image, ImageDraw
try:
    import fitz
except ImportError:
    fitz = None

EMU = 914400.0
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def find_soffice():
    for c in [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
        "/usr/bin/libreoffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
    ]:
        if c and os.path.exists(c):
            return c
    return None


def find_browser():
    for c in [
        os.environ.get("CHROME_BIN"),
        shutil.which("google-chrome"),
        shutil.which("google-chrome-stable"),
        shutil.which("chromium"),
        shutil.which("chromium-browser"),
        shutil.which("microsoft-edge"),
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    ]:
        if c and os.path.exists(c):
            return c
    return None


def pdf_pages_to_pngs(pdf_path: str, out_dir: str, dpi: int, page_numbers=None) -> list:
    """Rasterize PDF pages (1-based `page_numbers` list or None for all) using PyMuPDF (`fitz`) or `pdftoppm`."""
    if fitz is not None:
        doc = fitz.open(pdf_path)
        mat = fitz.Matrix(dpi / 72.0, dpi / 72.0)
        saved = []
        if page_numbers is None:
            for idx in range(len(doc)):
                out_png = os.path.join(out_dir, f"slide_p{idx + 1:02d}.png")
                doc[idx].get_pixmap(matrix=mat, alpha=False).save(out_png)
                saved.append(out_png)
        else:
            for i, pnum in enumerate(page_numbers):
                out_png = os.path.join(out_dir, f"slide_p{pnum:02d}.png")
                doc[i].get_pixmap(matrix=mat, alpha=False).save(out_png)
                saved.append(out_png)
        return saved

    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm:
        raise RuntimeError("Install PyMuPDF (`pip install pymupdf`) or `poppler-utils` (`pdftoppm`) to render PNG slides.")
    tmp_pref = os.path.join(out_dir, "_ppm_tmp")
    subprocess.run([pdftoppm, "-png", "-r", str(dpi), pdf_path, tmp_pref], check=True)
    raw = sorted(f for f in os.listdir(out_dir) if f.startswith("_ppm_tmp") and f.endswith(".png"))
    saved = []
    if page_numbers is None:
        for idx, fn in enumerate(raw):
            out_png = os.path.join(out_dir, f"slide_p{idx + 1:02d}.png")
            os.replace(os.path.join(out_dir, fn), out_png)
            saved.append(out_png)
    else:
        for i, fn in enumerate(raw):
            if i < len(page_numbers):
                out_png = os.path.join(out_dir, f"slide_p{page_numbers[i]:02d}.png")
                os.replace(os.path.join(out_dir, fn), out_png)
                saved.append(out_png)
            else:
                os.remove(os.path.join(out_dir, fn))
    return saved


def get_rels_map(z: zipfile.ZipFile, owner_fn: str) -> dict:
    d = posixpath.dirname(owner_fn)
    b = posixpath.basename(owner_fn)
    rfn = posixpath.join(d, "_rels", b + ".rels")
    if rfn not in z.namelist():
        return {}
    out = {}
    for el in ET.fromstring(z.read(rfn)):
        rid = el.attrib.get("Id", "")
        tgt = el.attrib.get("Target", "")
        if tgt and el.attrib.get("TargetMode") != "External":
            out[rid] = posixpath.normpath(posixpath.join(d, tgt)).lstrip("/")
    return out


def parse_theme_colors(z: zipfile.ZipFile, theme_fn: str) -> dict:
    colors = {
        "dk1": "000000", "lt1": "FFFFFF", "dk2": "02549D", "lt2": "F8FAFC",
        "accent1": "02549D", "accent2": "C00000", "accent3": "0F766E",
        "accent4": "4338CA", "accent5": "0369A1", "accent6": "B45309",
    }
    if not theme_fn or theme_fn not in z.namelist():
        return colors
    root = ET.fromstring(z.read(theme_fn))
    clr_scheme = root.find(f".//{{{NS_A}}}clrScheme")
    if clr_scheme is not None:
        for child in clr_scheme:
            name = child.tag.split("}")[-1]
            srgb = child.find(f"{{{NS_A}}}srgbClr")
            sys_clr = child.find(f"{{{NS_A}}}sysClr")
            if srgb is not None and "val" in srgb.attrib:
                colors[name] = srgb.attrib["val"].upper()
            elif sys_clr is not None:
                colors[name] = sys_clr.attrib.get("lastClr", "000000").upper()
    return colors


def apply_color_mods(hex_clr: str, clr_el) -> str:
    hex_clr = hex_clr.lstrip("#")
    if len(hex_clr) != 6:
        hex_clr = "000000"
    r, g, b = int(hex_clr[0:2], 16) / 255.0, int(hex_clr[2:4], 16) / 255.0, int(hex_clr[4:6], 16) / 255.0
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    alpha = 1.0
    for mod in clr_el:
        mtag = mod.tag.split("}")[-1]
        val = int(mod.attrib.get("val", "100000")) / 100000.0
        if mtag == "lumMod":
            l *= val
        elif mtag == "lumOff":
            l += val
        elif mtag == "tint":
            r, g, b = r * val + (1 - val), g * val + (1 - val), b * val + (1 - val)
            h, l, s = colorsys.rgb_to_hls(r, g, b)
        elif mtag == "shade":
            r, g, b = r * val, g * val, b * val
            h, l, s = colorsys.rgb_to_hls(r, g, b)
        elif mtag == "alpha":
            alpha = val
    r, g, b = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l)), max(0.0, min(1.0, s)))
    ri, gi, bi = int(round(r * 255)), int(round(g * 255)), int(round(b * 255))
    return f"rgba({ri},{gi},{bi},{alpha:.3f})" if alpha < 0.999 else f"#{ri:02X}{gi:02X}{bi:02X}"


def resolve_color(parent_el, theme_map: dict, default_css="transparent") -> str:
    if parent_el is None:
        return default_css
    srgb = parent_el.find(f"{{{NS_A}}}srgbClr")
    if srgb is not None:
        return apply_color_mods(srgb.attrib.get("val", "000000"), srgb)
    sch = parent_el.find(f"{{{NS_A}}}schemeClr")
    if sch is not None:
        base = theme_map.get(sch.attrib.get("val", "tx1"), theme_map.get("dk1", "000000"))
        return apply_color_mods(base, sch)
    return default_css


def arrow_svg_pts(prst: str, w: float, h: float) -> str:
    if prst == "downArrow":
        return f"{w*0.26:.1f},0 {w*0.74:.1f},0 {w*0.74:.1f},{h*0.54:.1f} {w:.1f},{h*0.54:.1f} {w*0.5:.1f},{h:.1f} 0,{h*0.54:.1f} {w*0.26:.1f},{h*0.54:.1f}"
    if prst == "rightArrow":
        return f"0,{h*0.26:.1f} {w*0.54:.1f},{h*0.26:.1f} {w*0.54:.1f},0 {w:.1f},{h*0.5:.1f} {w*0.54:.1f},{h:.1f} {w*0.54:.1f},{h*0.74:.1f} 0,{h*0.74:.1f}"
    if prst == "leftArrow":
        return f"{w:.1f},{h*0.26:.1f} {w*0.46:.1f},{h*0.26:.1f} {w*0.46:.1f},0 0,{h*0.5:.1f} {w*0.46:.1f},{h:.1f} {w*0.46:.1f},{h*0.74:.1f} {w:.1f},{h*0.74:.1f}"
    if prst == "notchedRightArrow":
        return f"0,{h*0.22:.1f} {w*0.62:.1f},{h*0.22:.1f} {w*0.62:.1f},0 {w:.1f},{h*0.5:.1f} {w*0.62:.1f},{h:.1f} {w*0.62:.1f},{h*0.78:.1f} 0,{h*0.78:.1f} {w*0.18:.1f},{h*0.5:.1f}"
    if prst == "plus":
        return (
            f"{w*0.34:.1f},0 {w*0.66:.1f},0 {w*0.66:.1f},{h*0.34:.1f} {w:.1f},{h*0.34:.1f} "
            f"{w:.1f},{h*0.66:.1f} {w*0.66:.1f},{h*0.66:.1f} {w*0.66:.1f},{h:.1f} {w*0.34:.1f},{h:.1f} "
            f"{w*0.34:.1f},{h*0.66:.1f} 0,{h*0.66:.1f} 0,{h*0.34:.1f} {w*0.34:.1f},{h*0.34:.1f}"
        )
    return ""


def render_via_chrome(pptx_path: str, out_dir: str, selected=None, dpi: int = 200) -> list:
    with zipfile.ZipFile(pptx_path, "r") as z, tempfile.TemporaryDirectory(prefix="ppt_chrome_") as tmpd:
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        sz = pres.find(f"{{{NS_P}}}sldSz")
        cx_emu, cy_emu = int(sz.attrib["cx"]), int(sz.attrib["cy"])
        sw_px, sh_px = cx_emu / EMU * 96.0, cy_emu / EMU * 96.0
        sw_in, sh_in = cx_emu / EMU, cy_emu / EMU
        root_tf = (0.0, 0.0, sw_px, sh_px, 0, 0, cx_emu, cy_emu)

        uri_cache = {}
        def get_uri(mfn: str, crop=(0, 0, 0, 0)):
            key = (mfn, crop)
            if key in uri_cache:
                return uri_cache[key]
            if not mfn or mfn not in z.namelist():
                return ""
            ext = posixpath.splitext(mfn)[1].lower()
            if ext in (".mp4", ".avi", ".mov", ".wmv", ".mp3", ".wav"):
                return ""
            raw = z.read(mfn)
            if ext == ".svg":
                uri_cache[key] = "data:image/svg+xml;base64," + base64.b64encode(raw).decode("ascii")
                return uri_cache[key]
            try:
                im = Image.open(io.BytesIO(raw))
                im.load()
            except Exception:
                inp = os.path.join(tmpd, posixpath.basename(mfn))
                outp = inp + ".png"
                with open(inp, "wb") as f:
                    f.write(raw)
                try:
                    subprocess.run(["/usr/bin/sips", "-s", "format", "png", inp, "--out", outp],
                                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, check=True)
                    im = Image.open(outp)
                    im.load()
                except Exception:
                    return ""
            cl, ct, cr, cb = crop
            if any(v != 0 for v in crop):
                w0, h0 = im.size
                im = im.crop((
                    max(0, int(w0 * cl / 100000.0)), max(0, int(h0 * ct / 100000.0)),
                    min(w0, int(w0 * (1 - cr / 100000.0))), min(h0, int(h0 * (1 - cb / 100000.0)))
                ))
            buf = io.BytesIO()
            im.convert("RGBA" if im.mode in ("RGBA", "LA") else "RGB").save(buf, format="PNG")
            uri_cache[key] = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode("ascii")
            return uri_cache[key]

        def map_box(ox, oy, ew, eh, tf):
            gx, gy, gw, gh, chx, chy, chw, chh = tf
            sx = gw / chw if chw else 96.0 / EMU
            sy = gh / chh if chh else 96.0 / EMU
            return gx + (ox - chx) * sx, gy + (oy - chy) * sy, ew * sx, eh * sy

        def render_tx(txb, tmap, snum, def_sz=18.0, def_clr="#000000"):
            if txb is None:
                return ""
            ps = []
            for p in txb.findall(f"{{{NS_A}}}p"):
                ppr = p.find(f"{{{NS_A}}}pPr")
                al = {"l": "left", "ctr": "center", "r": "right", "just": "justify"}.get(
                    ppr.attrib.get("algn", "l") if ppr is not None else "l", "left"
                )
                mb, lh, pl, ti, bu = "0px", "1.20", "0px", "0px", ""
                if ppr is not None:
                    sa = ppr.find(f"{{{NS_A}}}spcAft/{{{NS_A}}}spcPts")
                    if sa is not None:
                        mb = f"{int(sa.attrib.get('val', '0')) / 100.0 * 1.333:.1f}px"
                    ls = ppr.find(f"{{{NS_A}}}lnSpc/{{{NS_A}}}spcPct")
                    if ls is not None:
                        lh = f"{int(ls.attrib.get('val', '120000')) / 100000.0:.2f}"
                    if "marL" in ppr.attrib:
                        pl = f"{int(ppr.attrib['marL']) / EMU * 96.0:.1f}px"
                    if "indent" in ppr.attrib:
                        ti = f"{int(ppr.attrib['indent']) / EMU * 96.0:.1f}px"
                    bc = ppr.find(f"{{{NS_A}}}buChar")
                    if bc is not None and ppr.find(f"{{{NS_A}}}buNone") is None:
                        bclr = resolve_color(ppr.find(f"{{{NS_A}}}buClr"), tmap, def_clr)
                        bu = f'<span style="color:{bclr};display:inline-block;width:15px;text-indent:0;">{escape(bc.attrib.get("char", "•"))}</span>'
                runs = [bu] if bu else []
                for ch in p:
                    tag = ch.tag.split("}")[-1]
                    if tag == "br":
                        runs.append("<br/>")
                    elif tag in ("r", "fld"):
                        rpr = ch.find(f"{{{NS_A}}}rPr")
                        t_el = ch.find(f"{{{NS_A}}}t")
                        txt = str(snum) if (tag == "fld" and "slidenum" in ch.attrib.get("type", "").lower()) else (t_el.text if t_el is not None and t_el.text else "")
                        sz = int(rpr.attrib["sz"]) / 100.0 if (rpr is not None and "sz" in rpr.attrib) else def_sz
                        b = rpr is not None and rpr.attrib.get("b") in ("1", "true")
                        it = rpr is not None and rpr.attrib.get("i") in ("1", "true")
                        bl = int(rpr.attrib.get("baseline", "0")) if rpr is not None else 0
                        if bl != 0:
                            sz *= 0.68
                        sf = rpr.find(f"{{{NS_A}}}solidFill") if rpr is not None else None
                        clr = resolve_color(sf, tmap, def_clr) if sf is not None else def_clr
                        ff = []
                        for fe in (rpr.find(f"{{{NS_A}}}latin") if rpr is not None else None,
                                   rpr.find(f"{{{NS_A}}}ea") if rpr is not None else None):
                            if fe is not None and "typeface" in fe.attrib and not fe.attrib["typeface"].startswith("+"):
                                ff.append(f"'{fe.attrib['typeface']}'")
                        ff.extend(["'PingFang SC'", "'Microsoft YaHei'", "sans-serif"])
                        va = "super" if bl > 0 else ("sub" if bl < 0 else "baseline")
                        runs.append(
                            f'<span style="font-size:{sz*1.333:.2f}px;color:{clr};font-family:{",".join(ff)};'
                            f'font-weight:{"700" if b else "400"};font-style:{"italic" if it else "normal"};vertical-align:{va};">{escape(txt)}</span>'
                        )
                ps.append(f'<div style="text-align:{al};margin-bottom:{mb};line-height:{lh};padding-left:{pl};text-indent:{ti};">{"".join(runs)}</div>')
            return "".join(ps)

        def render_tree(tree, rels, tmap, tf, snum, skip_ph=False):
            items = []
            if tree is None:
                return items
            for el in tree:
                tag = el.tag.split("}")[-1]
                if skip_ph and el.find(f".//{{{NS_P}}}ph") is not None:
                    continue
                if tag == "grpSp":
                    gxf = el.find(f"{{{NS_P}}}grpSpPr/{{{NS_A}}}xfrm")
                    if gxf is None:
                        continue
                    off, ext, choff, chext = gxf.find(f"{{{NS_A}}}off"), gxf.find(f"{{{NS_A}}}ext"), gxf.find(f"{{{NS_A}}}chOff"), gxf.find(f"{{{NS_A}}}chExt")
                    if None in (off, ext, choff, chext):
                        continue
                    gx, gy, gw, gh = map_box(int(off.attrib["x"]), int(off.attrib["y"]), int(ext.attrib["cx"]), int(ext.attrib["cy"]), tf)
                    items.extend(render_tree(el, rels, tmap, (gx, gy, gw, gh, int(choff.attrib["x"]), int(choff.attrib["y"]), int(chext.attrib["cx"]), int(chext.attrib["cy"])), snum, skip_ph))
                    continue
                xfrm = el.find(f"{{{NS_P}}}spPr/{{{NS_A}}}xfrm")
                if xfrm is None:
                    xfrm = el.find(f"{{{NS_P}}}xfrm")
                if xfrm is None:
                    continue
                off, ext = xfrm.find(f"{{{NS_A}}}off"), xfrm.find(f"{{{NS_A}}}ext")
                if off is None or ext is None:
                    continue
                x, y, w, h = map_box(int(off.attrib.get("x", "0")), int(off.attrib.get("y", "0")), int(ext.attrib.get("cx", "0")), int(ext.attrib.get("cy", "0")), tf)

                if tag == "sp":
                    sppr = el.find(f"{{{NS_P}}}spPr")
                    prst_el = sppr.find(f"{{{NS_A}}}prstGeom") if sppr is not None else None
                    prst = prst_el.attrib.get("prst", "rect") if prst_el is not None else "rect"
                    sf = sppr.find(f"{{{NS_A}}}solidFill") if sppr is not None else None
                    bg = resolve_color(sf, tmap, "transparent") if (sppr is not None and sppr.find(f"{{{NS_A}}}noFill") is None) else "transparent"

                    pts = arrow_svg_pts(prst, w, h)
                    if pts:
                        items.append(
                            f'<svg style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;height:{h:.1f}px;overflow:visible;">'
                            f'<polygon points="{pts}" fill="{bg}"/></svg>'
                        )
                        continue
                    ln = sppr.find(f"{{{NS_A}}}ln") if sppr is not None else None
                    bdr = "none"
                    if ln is not None and ln.find(f"{{{NS_A}}}noFill") is None:
                        lc = resolve_color(ln.find(f"{{{NS_A}}}solidFill"), tmap, "")
                        if lc:
                            lw = max(0.9, int(ln.attrib.get("w", "12700")) / 12700.0 * 1.333)
                            bst = "dashed" if ln.find(f"{{{NS_A}}}prstDash") is not None else "solid"
                            bdr = f"{lw:.1f}px {bst} {lc}"
                    rad = "50%" if prst == "ellipse" else ("0px" if prst != "roundRect" else f"{min(w, h) * 0.14:.1f}px")
                    if prst == "roundRect" and prst_el is not None:
                        gd = prst_el.find(f".//{{{NS_A}}}gd")
                        if gd is not None and "val" in gd.attrib.get("fmla", ""):
                            rad = f"{min(w, h) * min(0.5, int(gd.attrib['fmla'].split()[-1]) / 100000.0):.1f}px"
                    txb = el.find(f"{{{NS_P}}}txBody")
                    bpr = txb.find(f"{{{NS_A}}}bodyPr") if txb is not None else None
                    jc = {"t": "flex-start", "ctr": "center", "b": "flex-end"}.get(bpr.attrib.get("anchor", "t") if bpr is not None else "t", "flex-start")
                    pl = int(bpr.attrib.get("lIns", "0")) / EMU * 96.0 if bpr is not None else 0
                    pr = int(bpr.attrib.get("rIns", "0")) / EMU * 96.0 if bpr is not None else 0
                    pt_v = int(bpr.attrib.get("tIns", "0")) / EMU * 96.0 if bpr is not None else 0
                    pb = int(bpr.attrib.get("bIns", "0")) / EMU * 96.0 if bpr is not None else 0
                    items.append(
                        f'<div style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{max(1.0,w):.1f}px;height:{max(1.0,h):.1f}px;'
                        f'background:{bg};border:{bdr};border-radius:{rad};padding:{pt_v:.1f}px {pr:.1f}px {pb:.1f}px {pl:.1f}px;'
                        f'display:flex;flex-direction:column;justify-content:{jc};box-sizing:border-box;">{render_tx(txb, tmap, snum)}</div>'
                    )
                elif tag == "cxnSp":
                    ln = el.find(f".//{{{NS_A}}}ln")
                    clr = resolve_color(ln.find(f"{{{NS_A}}}solidFill") if ln is not None else None, tmap, "#000000")
                    lw = max(1.0, int(ln.attrib.get("w", "12700")) / 12700.0 * 1.333) if ln is not None else 1.2
                    dash = 'stroke-dasharray="5,4"' if (ln is not None and ln.find(f"{{{NS_A}}}prstDash") is not None) else ""
                    lx1, lx2 = (w, 0.0) if xfrm.attrib.get("flipH") == "1" else (0.0, w)
                    ly1, ly2 = (h, 0.0) if xfrm.attrib.get("flipV") == "1" else (0.0, h)
                    has_tail = ln is not None and ln.find(f"{{{NS_A}}}tailEnd") is not None
                    mid = f"mk_{snum}_{int(x*10)}_{int(y*10)}"
                    defs = f'<defs><marker id="{mid}" markerWidth="7" markerHeight="7" refX="5.5" refY="3.5" orient="auto-start-reverse"><path d="M0,0.5 L6.5,3.5 L0,6.5 z" fill="{clr}"/></marker></defs>' if has_tail else ""
                    mend = f'marker-end="url(#{mid})"' if has_tail else ""
                    items.append(
                        f'<svg style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{max(1.0,w):.1f}px;height:{max(1.0,h):.1f}px;overflow:visible;">'
                        f'{defs}<line x1="{lx1:.1f}" y1="{ly1:.1f}" x2="{lx2:.1f}" y2="{ly2:.1f}" stroke="{clr}" stroke-width="{lw:.1f}" {dash} {mend}/></svg>'
                    )
                elif tag == "pic":
                    blip = el.find(f".//{{{NS_A}}}blip")
                    rid = blip.attrib.get(f"{{{NS_R}}}embed", "") if blip is not None else ""
                    sr = el.find(f"{{{NS_P}}}blipFill/{{{NS_A}}}srcRect")
                    crop = (int(sr.attrib.get("l", 0)), int(sr.attrib.get("t", 0)), int(sr.attrib.get("r", 0)), int(sr.attrib.get("b", 0))) if sr is not None else (0, 0, 0, 0)
                    uri = get_uri(rels.get(rid, ""), crop)
                    if uri:
                        items.append(f'<img src="{uri}" style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;height:{h:.1f}px;object-fit:contain;"/>')
                elif tag == "graphicFrame":
                    tbl = el.find(f".//{{{NS_A}}}tbl")
                    if tbl is not None:
                        cols = [int(c.attrib["w"]) / EMU * 96.0 for c in tbl.findall(f"{{{NS_A}}}tblGrid/{{{NS_A}}}gridCol")]
                        trs = []
                        for tr in tbl.findall(f"{{{NS_A}}}tr"):
                            rh = int(tr.attrib.get("h", "300000")) / EMU * 96.0
                            tds = []
                            for ci, tc in enumerate(tr.findall(f"{{{NS_A}}}tc")):
                                tcpr = tc.find(f"{{{NS_A}}}tcPr")
                                bg = resolve_color(tcpr.find(f"{{{NS_A}}}solidFill") if tcpr is not None else None, tmap, "#FFFFFF")
                                bdrs = []
                                for stg, cssk in (("lnT", "border-top"), ("lnB", "border-bottom"), ("lnL", "border-left"), ("lnR", "border-right")):
                                    le = tcpr.find(f"{{{NS_A}}}{stg}") if tcpr is not None else None
                                    if le is not None and le.find(f"{{{NS_A}}}noFill") is None:
                                        lc = resolve_color(le.find(f"{{{NS_A}}}solidFill"), tmap, "#000000")
                                        lw = max(0.8, int(le.attrib.get("w", "12700")) / 12700.0 * 1.333)
                                        bdrs.append(f"{cssk}:{lw:.1f}px solid {lc}")
                                    else:
                                        bdrs.append(f"{cssk}:none")
                                tds.append(f'<td style="width:{cols[ci]:.1f}px;height:{rh:.1f}px;background:{bg};{";".join(bdrs)};padding:3px 7px;vertical-align:middle;box-sizing:border-box;">{render_tx(tc.find(f"{{{NS_A}}}txBody"), tmap, snum, def_sz=14.0)}</td>')
                            trs.append(f"<tr>{''.join(tds)}</tr>")
                        items.append(f'<table style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;border-collapse:collapse;">{"".join(trs)}</table>')
            return items

        pres_rels = get_rels_map(z, "ppt/presentation.xml")
        sld_ids = pres.find(f"{{{NS_P}}}sldIdLst").findall(f"{{{NS_P}}}sldId")
        slide_divs, slide_nums = [], []

        for idx, sld_el in enumerate(sld_ids, 1):
            if selected is not None and idx not in selected:
                continue
            sfn = pres_rels[sld_el.attrib[f"{{{NS_R}}}id"]]
            sroot = ET.fromstring(z.read(sfn))
            srels = get_rels_map(z, sfn)
            lfn = next((v for v in srels.values() if "slideLayouts/" in v), None)
            lroot = ET.fromstring(z.read(lfn)) if (lfn and lfn in z.namelist()) else None
            lrels = get_rels_map(z, lfn) if lfn else {}
            mfn = next((v for v in lrels.values() if "slideMasters/" in v), None)
            mroot = ET.fromstring(z.read(mfn)) if (mfn and mfn in z.namelist()) else None
            mrels = get_rels_map(z, mfn) if mfn else {}
            tfn = next((v for v in mrels.values() if "theme/" in v), "ppt/theme/theme1.xml")
            tcolors = parse_theme_colors(z, tfn)
            tmap = dict(tcolors, bg1=tcolors["lt1"], tx1=tcolors["dk1"], bg2=tcolors["lt2"], tx2=tcolors["dk2"])

            layers = []
            if sroot.attrib.get("showMasterSp", "1") != "0":
                if mroot is not None and (lroot is None or lroot.attrib.get("showMasterSp", "1") != "0"):
                    layers.extend(render_tree(mroot.find(f".//{{{NS_P}}}spTree"), mrels, tmap, root_tf, idx, skip_ph=True))
                if lroot is not None:
                    layers.extend(render_tree(lroot.find(f".//{{{NS_P}}}spTree"), lrels, tmap, root_tf, idx, skip_ph=True))
            layers.extend(render_tree(sroot.find(f".//{{{NS_P}}}spTree"), srels, tmap, root_tf, idx, skip_ph=False))
            slide_divs.append(f'<div class="slide">{"".join(layers)}</div>')
            slide_nums.append(idx)

        html = (
            f'<!DOCTYPE html><html><head><meta charset="utf-8"><style>'
            f'@page {{ size: {sw_in:.4f}in {sh_in:.4f}in; margin: 0; }}'
            f'* {{ box-sizing: border-box; margin: 0; padding: 0; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}'
            f'html, body {{ background: #FFFFFF; }}'
            f'.slide {{ position: relative; width: {sw_px:.1f}px; height: {sh_px:.1f}px; background: #FFFFFF; overflow: hidden; page-break-after: always; break-after: page; }}'
            f'</style></head><body>{"".join(slide_divs)}</body></html>'
        )
        hp, pdfp = os.path.join(tmpd, "deck.html"), os.path.join(tmpd, "deck.pdf")
        with open(hp, "w", encoding="utf-8") as f:
            f.write(html)
        browser = find_browser()
        if not browser:
            raise RuntimeError("Neither LibreOffice (`soffice`) nor a headless browser (Chrome/Chromium/Edge) was found.")
        prof_dir = os.path.join(tmpd, "chrome_profile")
        subprocess.run([browser, "--headless=new", f"--user-data-dir={prof_dir}", "--no-sandbox",
                        "--disable-gpu", f"--print-to-pdf={pdfp}", "--no-pdf-header-footer",
                        "file:///" + hp.lstrip("/").replace("\\", "/")],
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return pdf_pages_to_pngs(pdfp, out_dir, dpi, page_numbers=slide_nums)


def main():
    ap = argparse.ArgumentParser(description="Render PPTX slides to high-res PNGs (+ optional contact sheet).")
    ap.add_argument("pptx", help="Input .pptx file path")
    ap.add_argument("out_dir", help="Output directory for PNG slides")
    ap.add_argument("--pages", default=None, help="Comma-separated 1-based slide numbers")
    ap.add_argument("--dpi", type=int, default=200)
    ap.add_argument("--contact-sheet", action="store_true", help="Also build 2x5 overview contact sheet PNGs")
    args = ap.parse_args()

    os.makedirs(args.out_dir, exist_ok=True)
    selected = {int(x.strip()) for x in args.pages.split(",") if x.strip()} if args.pages else None

    soffice = find_soffice()
    if soffice:
        with tempfile.TemporaryDirectory(prefix="ppt_render_") as tmpd:
            subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmpd, args.pptx], check=True)
            pdf = os.path.join(tmpd, os.path.splitext(os.path.basename(args.pptx))[0] + ".pdf")
            all_pngs = pdf_pages_to_pngs(pdf, args.out_dir, args.dpi, page_numbers=None)
            if selected is not None:
                saved = []
                for idx, p in enumerate(all_pngs, 1):
                    if idx in selected:
                        saved.append(p)
                    elif os.path.exists(p):
                        os.remove(p)
            else:
                saved = all_pngs
    else:
        saved = render_via_chrome(args.pptx, args.out_dir, selected=selected, dpi=args.dpi)

    if args.contact_sheet and saved:
        cols, rows, tw, th, pad = 2, 5, 800, 450, 16
        for s_i in range(0, len(saved), cols * rows):
            chunk = saved[s_i:s_i + cols * rows]
            r_used = (len(chunk) + cols - 1) // cols
            sheet = Image.new("RGB", (cols * (tw + pad) + pad, r_used * (th + 28 + pad) + pad), (241, 245, 249))
            draw = ImageDraw.Draw(sheet)
            for j, pp in enumerate(chunk):
                c_i, r_i = j % cols, j // cols
                ox, oy = pad + c_i * (tw + pad), pad + r_i * (th + 28 + pad)
                draw.rectangle([ox - 1, oy + 21, ox + tw + 1, oy + 23 + th], outline=(148, 163, 184), width=1)
                draw.text((ox + 4, oy + 3), os.path.basename(pp), fill=(15, 23, 42))
                sheet.paste(Image.open(pp).resize((tw, th), Image.Resampling.LANCZOS), (ox, oy + 22))
            sheet.save(os.path.join(args.out_dir, f"contact_sheet_{s_i // (cols * rows) + 1}.png"), quality=92)

    print(f"Rendered {len(saved)} slides into {args.out_dir}")


if __name__ == "__main__":
    main()
