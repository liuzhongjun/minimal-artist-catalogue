#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build a minimal artist catalogue DOCX.

Rules implemented (see references/format-spec.md):
- one artwork per page, separated by next-page section breaks
- landscape A4 section for wide artworks (width/height > 1.2), portrait otherwise
- original full-resolution image bytes, aspect-ratio-preserving fit to page text area
- centered footer: {PAGE} field in the biography section, Roman numerals I, II, ... on artwork pages
- French-first bilingual captions with original Chinese title on the line below
"""

import argparse
import copy
import functools
import hashlib
import io
import json
import os
import re
import sys
import tempfile
import unicodedata
import zipfile

from PIL import Image, ImageOps
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

PORTRAIT = dict(page_w=21.0, page_h=29.7, ml=2.0, mr=2.0, mt=1.8, mb=1.8,
                max_w=17.0, max_h=23.6)
LANDSCAPE = dict(page_w=29.7, page_h=21.0, ml=1.8, mr=1.8, mt=1.5, mb=1.5,
                 max_w=26.1, max_h=15.0)
LANDSCAPE_RATIO = 1.2
FOOTER_DISTANCE_CM = 1.0


def to_roman(n):
    table = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
             (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
             (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
    out = []
    for value, symbol in table:
        while n >= value:
            out.append(symbol)
            n -= value
    return "".join(out)


def strip_marks(text):
    """Ensure no punctuation at either end of a title (incl. quotes, brackets, periods)."""
    text = text.replace("\xa0", " ")
    text = text.replace("«", "").replace("»", "").replace("《", "").replace("》", "")
    text = re.sub(r" {2,}", " ", text).strip()
    # 末尾尺寸括号改为逗号引出，避免标题以右括号结尾
    text = re.sub(r"\s*\(([^()]*\d+\s*×\s*\d+\s*cm)\)\s*$", r", \1", text)
    while text and (unicodedata.category(text[0]).startswith("P") or text[0] in "«»《》（）()"):
        text = text[1:].lstrip()
    while text and (unicodedata.category(text[-1]).startswith("P") or text[-1] in "«»《》（）()"):
        text = text[:-1].rstrip()
    return text


def set_font(run, family, size, east_asia=None, italic=False):
    run.font.name = family
    run.font.size = Pt(size)
    run.font.italic = italic
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), family)
    rFonts.set(qn("w:hAnsi"), family)
    if east_asia:
        rFonts.set(qn("w:eastAsia"), east_asia)


def add_para(doc, text, family="Times New Roman", size=11, align=WD_ALIGN_PARAGRAPH.LEFT,
             east_asia=None, space_before=0, space_after=0, first_line_indent=0,
             line_spacing=None, keep_with_next=False, page_break_before=False, italic=False):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.first_line_indent = Pt(first_line_indent)
    pf.keep_with_next = keep_with_next
    pf.page_break_before = page_break_before
    if line_spacing is not None:
        pf.line_spacing = line_spacing
    if text:
        set_font(p.add_run(text), family, size, east_asia, italic)
    return p


def setup_section(section, spec):
    section.orientation = WD_ORIENT.LANDSCAPE if spec is LANDSCAPE else WD_ORIENT.PORTRAIT
    section.page_width = Cm(spec["page_w"])
    section.page_height = Cm(spec["page_h"])
    section.left_margin = Cm(spec["ml"])
    section.right_margin = Cm(spec["mr"])
    section.top_margin = Cm(spec["mt"])
    section.bottom_margin = Cm(spec["mb"])
    section.footer_distance = Cm(FOOTER_DISTANCE_CM)
    section.different_first_page_header_footer = False


def add_page_field(paragraph):
    run = paragraph.add_run()
    set_font(run, "Times New Roman", 9.5)
    for tag, attr, val in [("w:fldChar", "w:fldCharType", "begin"),
                           ("w:instrText", None, " PAGE "),
                           ("w:fldChar", "w:fldCharType", "separate")]:
        el = OxmlElement(tag)
        if attr:
            el.set(qn(attr), val)
        else:
            el.set(qn("xml:space"), "preserve")
            el.text = val
        run._r.append(el)
    t = OxmlElement("w:t")
    t.text = "1"
    run._r.append(t)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(end)


def set_footer(section, roman_code=None):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.text = ""
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    if roman_code is None:
        add_page_field(p)
    else:
        set_font(p.add_run(roman_code), "Times New Roman", 10)


@functools.lru_cache(maxsize=256)
def _true_size_cached(path, mtime_ns, size):
    with Image.open(path) as im:
        return ImageOps.exif_transpose(im).size


def true_size(image_path):
    """Pixel size after applying EXIF orientation, cached per file state."""
    path = os.path.abspath(image_path)
    st = os.stat(path)
    return _true_size_cached(path, st.st_mtime_ns, st.st_size)


def normalize_image(image_path):
    """Bake EXIF rotation into pixels; cache by source identity, never collide by basename."""
    with Image.open(image_path) as im:
        if im.getexif().get(274) in (None, 1):
            return image_path
    path = os.path.abspath(image_path)
    st = os.stat(path)
    key = hashlib.sha256(f"{path}|{st.st_mtime_ns}|{st.st_size}".encode("utf-8")).hexdigest()[:16]
    out_dir = os.path.join(tempfile.gettempdir(), "minimal_catalogue_norm", key)
    out = os.path.join(out_dir, "normalized.jpg")
    if os.path.isfile(out):
        return out
    with Image.open(image_path) as im:
        fixed = ImageOps.exif_transpose(im)
    os.makedirs(out_dir, exist_ok=True)
    fixed.save(out, "JPEG", quality=95, subsampling=0, optimize=True)
    return out


def is_landscape(image_path, forced=None):
    if forced is not None:
        return bool(forced)
    wpx, hpx = true_size(image_path)
    return wpx / hpx > LANDSCAPE_RATIO


def add_picture_fit(doc, image_path, spec):
    wpx, hpx = true_size(image_path)
    scale = min(spec["max_w"] / wpx, spec["max_h"] / hpx)
    p = add_para(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER,
                 space_before=4, space_after=4, keep_with_next=True)
    p.add_run().add_picture(image_path, width=Cm(wpx * scale), height=Cm(hpx * scale))
    return p


def load_bio(config):
    """Return paragraphs as plain strings or lists of run dicts ({text, italic})."""
    if config.get("bio_paragraphs"):
        return list(config["bio_paragraphs"])
    if config.get("bio_docx"):
        src = Document(config["bio_docx"])
        return [p.text for p in src.paragraphs if p.text.strip()]
    return []


XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _text_run(rPr, text):
    r = OxmlElement("w:r")
    if rPr is not None:
        r.append(copy.deepcopy(rPr))
    t = OxmlElement("w:t")
    t.set(XML_SPACE, "preserve")
    t.text = text
    r.append(t)
    return r


def insert_name_zh(paragraph, name_fr, name_zh):
    """Insert the Chinese name after the first French name, even when the name spans runs."""
    runs = list(paragraph.runs)
    full = "".join(r.text for r in runs)
    pos = full.find(name_fr)
    if pos < 0:
        return False
    end = pos + len(name_fr)
    offset = 0
    for i, run in enumerate(runs):
        length = len(run.text)
        if offset < end <= offset + length:
            tail = run.text[end - offset:]
            following = "".join(r.text for r in runs[i + 1:])
            after_text = tail + following
            rPr = run._r.find(qn("w:rPr"))
            run.text = run.text[:end - offset].rstrip(" ") + " "

            r_zh = _text_run(rPr, name_zh)
            if rPr is not None:
                zh_rPr = r_zh.find(qn("w:rPr"))
                rFonts = zh_rPr.find(qn("w:rFonts")) if zh_rPr is not None else None
                if rFonts is None:
                    rFonts = OxmlElement("w:rFonts")
                    if zh_rPr is None:
                        zh_rPr = OxmlElement("w:rPr")
                        r_zh.insert(0, zh_rPr)
                    zh_rPr.insert(0, rFonts)
                for key in ("w:ascii", "w:hAnsi", "w:eastAsia"):
                    rFonts.set(qn(key), "SimSun")
            run._r.addnext(r_zh)

            anchor = r_zh
            needs_space = bool(after_text) and not after_text.startswith(" ")
            if needs_space:
                r_sp = _text_run(rPr, " ")
                r_zh.addnext(r_sp)
                anchor = r_sp
            if tail:
                r_tail = _text_run(rPr, tail.lstrip(" ") if needs_space else tail)
                anchor.addnext(r_tail)
            return True
        offset += length
    return False


def build(config, output):
    doc = Document()
    setup_section(doc.sections[0], PORTRAIT)

    # Main title: French only (no Chinese counterpart)
    add_para(doc, config.get("title_fr", ""), size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=12, space_after=12)

    portrait = config.get("portrait")
    if portrait:
        add_para(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER)
        add_picture_fit(doc, normalize_image(portrait["image"]), PORTRAIT)
        if portrait.get("caption_fr"):
            add_para(doc, portrait["caption_fr"], size=11, align=WD_ALIGN_PARAGRAPH.CENTER,
                     space_before=6, space_after=12)

    annotated = False
    name_fr = config.get("name_fr")
    name_zh = config.get("name_zh")
    for item in load_bio(config):
        if isinstance(item, list):
            p = add_para(doc, "", size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         space_before=6, space_after=6, first_line_indent=22)
            for rd in item:
                r = p.add_run(rd["text"])
                set_font(r, rd.get("family", "Times New Roman"), rd.get("size", 11),
                         rd.get("east_asia"), rd.get("italic", False))
            text = "".join(rd["text"] for rd in item)
        else:
            text = item
            p = add_para(doc, text, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         space_before=6, space_after=6, first_line_indent=22)
        if not annotated and name_fr and name_zh and name_fr in text:
            annotated = insert_name_zh(p, name_fr, name_zh)

    # Title page (independent page, 4 centered lines; sectPr must land after year)
    p_artist = add_para(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER,
                        space_before=96, space_after=24, page_break_before=True)
    if name_fr:
        set_font(p_artist.add_run(name_fr + " "), "Times New Roman", 14)
    if name_zh:
        set_font(p_artist.add_run(name_zh), "SimSun", 12, east_asia="SimSun")
    add_para(doc, config.get("section_fr", ""), size=14,
             align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0)
    if config.get("section_zh"):
        add_para(doc, config["section_zh"], family="SimSun", size=12,
                 align=WD_ALIGN_PARAGRAPH.CENTER, east_asia="SimSun",
                 space_before=0, space_after=24)
    if config.get("year"):
        add_para(doc, str(config["year"]), size=12,
                 align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0)

    works = config.get("works", [])
    assert works, "works must not be empty"
    for idx, work in enumerate(works):
        image = normalize_image(work["image"])
        land = is_landscape(image, work.get("landscape"))
        spec = LANDSCAPE if land else PORTRAIT
        code = work.get("roman") or to_roman(idx + 1)
        sec = doc.add_section(WD_SECTION.NEW_PAGE)
        setup_section(sec, spec)
        set_footer(sec, code)
        add_picture_fit(doc, image, spec)
        add_para(doc, strip_marks(work["fr"]), size=10.5,
                 align=WD_ALIGN_PARAGRAPH.CENTER, italic=True, keep_with_next=True)
        if work.get("zh"):
            add_para(doc, strip_marks(work["zh"]), family="SimSun", size=10.5,
                     align=WD_ALIGN_PARAGRAPH.CENTER, east_asia="SimSun")
        if work.get("medium"):
            add_para(doc, work["medium"], size=10.5,
                     align=WD_ALIGN_PARAGRAPH.CENTER, italic=False)

    set_footer(doc.sections[0], None)
    doc.save(output)
    return validate(output, len(works) + (1 if portrait else 0), config)


def validate(path, expected_images, config=None):
    """Return one report covering every statically decidable acceptance check."""
    checks = []

    def check(name, ok, detail=""):
        checks.append(dict(name=name, status="pass" if ok else "fail", detail=str(detail)))
        return bool(ok)

    with zipfile.ZipFile(path) as z:
        check("zip_integrity", z.testzip() is None)
    doc = Document(path)
    shapes = doc.inline_shapes
    check("image_count", len(shapes) == expected_images,
          f"got {len(shapes)}, expected {expected_images}")
    works = (config or {}).get("works", [])
    expected_sections = 1 + len(works)
    check("section_count", len(doc.sections) == expected_sections,
          f"got {len(doc.sections)}, expected {expected_sections}")

    max_err = 0.0
    for i, sh in enumerate(shapes):
        rid = sh._inline.graphic.graphicData.pic.blipFill.blip.embed
        blob = doc.part.related_parts[rid].blob
        with Image.open(io.BytesIO(blob)) as im:
            raw_ratio = im.size[0] / im.size[1]
        err = abs(raw_ratio - sh.width / sh.height) / raw_ratio
        max_err = max(max_err, err)
        check(f"aspect_ratio_{i + 1}", err < 0.003, f"{err:.4%}")

    footers = ["".join(p.text for p in s.footer.paragraphs) for s in doc.sections]
    check("bio_footer_page_field", bool(footers) and footers[0].strip() == "1",
          footers[0] if footers else "")
    expected_codes = [w.get("roman") or to_roman(i + 1) for i, w in enumerate(works)]
    check("roman_footers", footers[1:] == expected_codes,
          f"got {footers[1:]}, expected {expected_codes}")

    for i, work in enumerate(works):
        sec = doc.sections[i + 1] if i + 1 < len(doc.sections) else None
        if sec is not None and work.get("image"):
            wpx, hpx = true_size(work["image"])
            forced = work.get("landscape")
            land = bool(forced) if forced is not None else wpx / hpx > LANDSCAPE_RATIO
            spec = LANDSCAPE if land else PORTRAIT
            check(f"orientation_{i + 1}",
                  abs(sec.page_width.cm - spec["page_w"]) < 0.01
                  and abs(sec.page_height.cm - spec["page_h"]) < 0.01,
                  f"{sec.page_width.cm:.2f} x {sec.page_height.cm:.2f} cm")

    paragraphs = doc.paragraphs
    for i, work in enumerate(works):
        fr = strip_marks(work["fr"])
        hits = [p for p in paragraphs if p.text.strip() == fr]
        check(f"title_{i + 1}_present", bool(hits), f"matches {len(hits)}")
        check(f"title_{i + 1}_no_edge_marks", bool(hits) and all(
            p.text.strip() == strip_marks(p.text.strip()) for p in hits), fr)
        check(f"title_{i + 1}_italic", bool(hits) and all(
            bool(r.italic) for p in hits for r in p.runs if r.text.strip()), fr)
        if work.get("zh"):
            zh = strip_marks(work["zh"])
            zh_hits = [p for p in paragraphs if p.text.strip() == zh]
            check(f"zh_{i + 1}_upright", bool(zh_hits) and not any(
                bool(r.italic) for p in zh_hits for r in p.runs if r.text.strip()), zh)
        if work.get("medium"):
            med_hits = [p for p in paragraphs if p.text.strip() == work["medium"]]
            check(f"medium_{i + 1}_upright", bool(med_hits) and not any(
                bool(r.italic) for p in med_hits for r in p.runs if r.text.strip()),
                work["medium"])

    chinese_paragraphs = [p.text for p in paragraphs if re.search(r"[\u4e00-\u9fff]", p.text)]
    warnings = []
    if os.path.isfile(os.path.splitext(path)[0] + ".pdf"):
        warnings.append("同名 PDF 已存在；本技能从不生成 PDF，可能是既有旧文件，请人工核对后再分发")
    return dict(images=len(shapes), sections=len(doc.sections), footers=footers,
                max_aspect_error=f"{max_err:.4%}", chinese_paragraphs=chinese_paragraphs,
                checks=checks, warnings=warnings)


def main():
    ap = argparse.ArgumentParser(description="Build a minimal artist catalogue DOCX")
    ap.add_argument("--config", required=True, help="path to JSON configuration")
    ap.add_argument("--output", required=True, help="path to output .docx")
    args = ap.parse_args()
    with open(args.config, encoding="utf-8") as f:
        config = json.load(f)
    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    result = build(config, args.output)
    print("OK:", json.dumps(result, ensure_ascii=False))
    failed = [c["name"] for c in result["checks"] if c["status"] != "pass"]
    if failed:
        print("FAILED_CHECKS:", ", ".join(failed))
        sys.exit(2)


if __name__ == "__main__":
    main()
