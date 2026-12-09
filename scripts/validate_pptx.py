#!/usr/bin/env python3
"""Strict Microsoft PowerPoint OOXML / OPC Validator & Slide Density Auditor."""
import os
import posixpath
import sys
import zipfile
import xml.etree.ElementTree as ET
from typing import List, Tuple

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def validate_pptx(path: str, allow_embedded_fonts: bool = False) -> Tuple[List[str], List[str], dict]:
    errors: List[str] = []
    warnings: List[str] = []
    stats = {}

    if not os.path.exists(path):
        return [f"[IO] File not found: {path}"], warnings, stats

    with zipfile.ZipFile(path, "r") as z:
        names = set(z.namelist())

        # 1. Embedded font check
        fnt_blobs = sorted(n for n in names if n.startswith("ppt/fonts/") and not n.endswith("/"))
        if fnt_blobs and not allow_embedded_fonts:
            errors.append(f"[FONTS] Unexpected embedded font blobs (may trigger read-only popup): {fnt_blobs}")

        # 2. Well-formed XML check
        parsed = {}
        for fn in names:
            if fn.endswith(".xml") or fn.endswith(".rels"):
                try:
                    parsed[fn] = ET.fromstring(z.read(fn))
                except ET.ParseError as e:
                    errors.append(f"[XML] Malformed XML in {fn}: {e}")

        # 3. Relationships integrity check (targets exist + no dangling rIds in owner XML)
        for rel_fn, rel_root in parsed.items():
            if not rel_fn.endswith(".rels"):
                continue
            rel_dir = posixpath.dirname(rel_fn)
            owner_dir = posixpath.dirname(rel_dir) if rel_dir.endswith("_rels") else rel_dir
            owner_xml = posixpath.join(owner_dir, posixpath.basename(rel_fn)[:-5]) if rel_dir.endswith("_rels") else ""

            valid_rids = set()
            for rel in rel_root:
                rid = rel.attrib.get("Id", "")
                tgt = rel.attrib.get("Target", "")
                mode = rel.attrib.get("TargetMode", "")
                valid_rids.add(rid)
                if mode == "External" or not tgt:
                    continue
                resolved = posixpath.normpath(posixpath.join(owner_dir, tgt)).lstrip("/")
                if resolved not in names:
                    errors.append(f"[REL] Broken target '{tgt}' (resolved '{resolved}') in {rel_fn}")

            if owner_xml in parsed:
                owner_root = parsed[owner_xml]
                for el in owner_root.iter():
                    for k, v in el.attrib.items():
                        if k.startswith(f"{{{NS_R}}}") and v not in valid_rids:
                            tag = el.tag.split("}")[-1]
                            errors.append(f"[REL] Dangling id='{v}' in {owner_xml} (<{tag}>)")

        # 4. Slide-level strict PowerPoint checks
        slide_fns = sorted(
            [n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
            key=lambda s: int(s.split("slide")[-1].split(".")[0]),
        )
        for sfn in slide_fns:
            root = parsed.get(sfn)
            if root is None:
                continue
            sbase = posixpath.basename(sfn)

            # Unique cNvPr id per slide
            seen_ids = set()
            for cnv in root.findall(f".//{{{NS_P}}}cNvPr"):
                cid = cnv.attrib.get("id")
                if cid in seen_ids:
                    errors.append(f"[ID] Duplicate cNvPr id='{cid}' in {sbase}")
                seen_ids.add(cid)

            # ext / chExt non-negative cx, cy
            for tag in ("ext", "chExt"):
                for el in root.findall(f".//{{{NS_A}}}{tag}"):
                    if set(el.attrib.keys()) != {"cx", "cy"}:
                        errors.append(f"[XFRM] Invalid attrs on <a:{tag}> in {sbase}: {el.attrib}")
                    else:
                        if int(el.attrib["cx"]) < 0 or int(el.attrib["cy"]) < 0:
                            errors.append(f"[XFRM] Negative extent on <a:{tag}> in {sbase}: {el.attrib}")

            # Table style check
            for tbl_pr in root.findall(f".//{{{NS_A}}}tblPr"):
                if tbl_pr.find(f"{{{NS_A}}}tableStyleId") is None:
                    errors.append(f"[TBL] Missing <a:tableStyleId> inside <a:tblPr> in {sbase}")
                elif "ppt/tableStyles.xml" not in names:
                    errors.append(f"[PACKAGE] {sbase} uses <a:tableStyleId> but ppt/tableStyles.xml is missing from archive")

            # Soft text density check
            texts = [t.text for t in root.findall(f".//{{{NS_A}}}t") if t.text]
            words = sum(len(t.split()) for t in texts)
            stats[sbase.replace(".xml", "")] = words
            if words > 110:
                warnings.append(f"[DENSITY] {sbase}: ~{words} words (>110); consider tightening copy.")

        # 5. Master, NotesMaster, NotesSlide & Package-level PowerPoint repair-trigger checks
        for req_part in ("ppt/presProps.xml", "ppt/viewProps.xml", "ppt/tableStyles.xml"):
            if req_part not in names:
                errors.append(f"[PACKAGE] Missing standard PowerPoint part '{req_part}' (can trigger repair dialog)")

        sm_root = parsed.get("ppt/slideMasters/slideMaster1.xml")
        if sm_root is not None and sm_root.find(f"{{{NS_P}}}txStyles") is None:
            errors.append("[SLIDE_MASTER] ppt/slideMasters/slideMaster1.xml missing required <p:txStyles>")

        nm_root = parsed.get("ppt/notesMasters/notesMaster1.xml")
        nm_ph_types = set()
        if nm_root is not None:
            if nm_root.find(f"{{{NS_P}}}notesStyle") is None:
                errors.append("[NOTES_MASTER] ppt/notesMasters/notesMaster1.xml missing <p:notesStyle>")
            for sp in nm_root.findall(f".//{{{NS_P}}}sp"):
                ph = sp.find(f".//{{{NS_P}}}ph")
                xfrm = sp.find(f".//{{{NS_A}}}xfrm")
                if ph is not None and xfrm is not None:
                    nm_ph_types.add(ph.attrib.get("type", "body"))

        for nfn in sorted(n for n in names if n.startswith("ppt/notesSlides/notesSlide") and n.endswith(".xml")):
            nroot = parsed.get(nfn)
            if nroot is None:
                continue
            if nroot.find(f"{{{NS_P}}}clrMapOvr") is None:
                errors.append(f"[NOTES_SLIDE] {nfn} missing <p:clrMapOvr>")
            for sp in nroot.findall(f".//{{{NS_P}}}sp"):
                ph = sp.find(f".//{{{NS_P}}}ph")
                xfrm = sp.find(f".//{{{NS_A}}}xfrm")
                if ph is not None and xfrm is None:
                    ptype = ph.attrib.get("type", "body")
                    if ptype not in nm_ph_types:
                        errors.append(
                            f"[NOTES_SLIDE] {nfn} placeholder type='{ptype}' has empty <p:spPr/> with no matching geometry on notesMaster1.xml (triggers PowerPoint repair!)"
                        )

    return errors, warnings, stats


def main():
    if len(sys.argv) < 2:
        print("Usage: python3 validate_pptx.py <deck.pptx> [--allow-fonts]")
        sys.exit(2)
    path = sys.argv[1]
    allow_fonts = "--allow-fonts" in sys.argv[2:]
    errs, warns, stats = validate_pptx(path, allow_embedded_fonts=allow_fonts)
    if stats:
        print("Words per slide:", ", ".join(f"{k}:{v}" for k, v in stats.items()))
    for w in warns:
        print("WARN ", w)
    if errs:
        for e in errs:
            print("ERROR", e)
        print(f"FAILED: {len(errs)} strict OOXML error(s) found.")
        sys.exit(1)
    size = os.path.getsize(path)
    print(f"PASSED: {os.path.basename(path)} ({size:,} bytes) — 0 OOXML errors.")


if __name__ == "__main__":
    main()
