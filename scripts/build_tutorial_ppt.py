# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0.2,<2", "pillow>=10.1", "pywin32>=306; sys_platform == 'win32'"]
# ///
"""Validate, build and render editable hands-on software tutorial decks."""

import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from copy import deepcopy
from functools import lru_cache
from itertools import groupby
from pathlib import Path
from uuid import uuid4

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.parts.slide import SlidePart
from pptx.util import Inches, Pt

from win_gui_helper import Parser

ROOT = Path(__file__).resolve().parents[1]
WIDTH, HEIGHT = 40 / 3, 7.5
NAVY, GOLD, WHITE = "162B50", "F5CB1E", "FFFFFF"
INK, SLATE, RED = "1E293B", "475569", "E52521"
BODY = (.42, 1.12, WIDTH - .84, 5.60)
BADGES = "①②③④⑤"
CJK = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff]")
TOKENS = re.compile(r"[A-Za-z0-9_]+|\s+|[^\s]")
PREFIX = re.compile(r"^【[^】]+】|^[^：:]{1,34}[:：]")
DEFAULT_TERMS = (
    "File", "Open", "Save As", "Export", "OK", "Cancel", "Browse", "Apply",
    "Add Data", "Connect To Folder", "Open Attribute Table", "Select By Attributes",
    "Export Data", "Spatial Analyst", "Extract by Mask", "Reclassify", "Unique",
    "CGCS2000_Albers", "Add to Favorites", "Symbol Selector", "Data Frame",
    "Layout View", "Page and Print Setup", "Graticule", "North Arrow", "Scale Bar",
    "Legend", "Export Map", "Stretched", "Unique Values", "Align", "Group",
)
ALIASES = {
    "course_overview": "overview", "map_showcase": "showcase",
    "data_structure": "directory_rules", "data_portals": "table", "pitfalls_table": "table",
    "assignment": "two_column", "cnlucc_grdc_ref": "image_bullets",
    "cnlucc_table_1": "merged_table", "cnlucc_table_2": "merged_table",
}
KINDS = {"cover", "divider", "overview", "step", "showcase", "directory_rules",
         "table", "two_column", "image_bullets", "merged_table", "closing"}
TEXT_FIELDS = {"title", "subtitle", "meta", "number", "module", "step_id", "image", "tip",
               "heading", "left_title", "right_title", "closing_banner", "tree_title", "rules_title"}
LIST_FIELDS = {"bullets", "specs", "steps", "tree_lines", "rules", "left_items", "right_items",
               "items", "headers", "objectives"}
REQUIRED = {"divider": ("number",), "step": ("step_id", "image", "steps"),
            "image_bullets": ("image", "bullets"), "showcase": ("image",),
            "directory_rules": ("tree_lines", "rules"),
            "two_column": ("left_title", "left_items", "right_title", "right_items"),
            "table": ("headers", "rows"), "merged_table": ("headers", "rows"),
            "closing": ("items",)}
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def require(condition, message):
    if not condition:
        raise ValueError(message)


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def write_json(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def text(value):
    return isinstance(value, str) and bool(value.strip())


def text_list(value):
    return isinstance(value, list) and bool(value) and all(map(text, value))


def kind_of(entry):
    return ALIASES.get(entry["kind"], entry["kind"])


def resolve_image(value, base):
    return (base / Path(value.replace("\\", "/"))).resolve()


def legacy_tables(path):
    rows = read_json(path)
    codes = ("一级编号", "一级名称", "二级编号", "二级名称", "含义")
    require(isinstance(rows, list) and all(isinstance(row, dict) for row in rows),
            "CNLUCC JSON must be an array of class objects.")
    secondary = [row for row in rows if row.get(codes[2])]
    for row in secondary:
        require(all(text(row.get(key)) for key in codes), "Invalid CNLUCC secondary row.")
    names = {row[codes[0]]: row[codes[1]] for row in secondary}
    groups = {}
    for index, first_codes in enumerate(("1234", "56"), 1):
        group = [[f"{r[codes[0]]} {r[codes[1]]}", r[codes[2]], r[codes[3]], r[codes[4]]]
                 for r in secondary if r[codes[0]] in first_codes]
        groups[f"cnlucc_table_{index}"] = dict(
            headers=["一级大类", "二级代码", "二级名称", "官方含义说明"], rows=group,
            column_widths=[1.35, .95, 1.65, 8.56],
        )
    swatches = ["EBD68E", "2E7D63", "9EC788", "4A90C8", "D95F59", "C4BFB6"]
    groups["cnlucc_table_2"]["swatches"] = [
        {"label": f"{code} {names[code]}", "color": shade}
        for code, shade in zip("123456", swatches) if code in names
    ]
    return groups


def validate(args):
    issues = []
    assets = {}
    slides = []
    meta = {}
    try:
        document = read_json(args.content)
        require(isinstance(document, dict), "Deck JSON must be an object.")
        meta = document.get("deck_meta", {})
        slides = document.get("slides")
        require(isinstance(meta, dict), "deck_meta must be an object.")
        require(isinstance(slides, list) and slides, "slides must be a nonempty array.")
        legacy = legacy_tables(args.cnlucc_json) if args.cnlucc_json else {}
    except Exception as exc:
        return meta, [], assets, [str(exc)]

    for key, test in (("title", text), ("subtitle", text), ("footer_text", text),
                      ("meta_lines", text_list), ("language", text),
                      ("highlight_terms", lambda v: isinstance(v, list) and all(map(text, v)))):
        if key in meta and not test(meta[key]):
            issues.append(f"deck_meta.{key} has an invalid value.")
    base = args.base_dir or args.content.parent
    seen_steps = set()
    source_images = {}
    for index, entry in enumerate(slides, 1):
        def issue(message):
            issues.append(f"Slide {index}: {message}")

        if not isinstance(entry, dict) or not text(entry.get("kind")) or kind_of(entry) not in KINDS:
            issue("kind must be one of the documented slide kinds.")
            continue
        name, kind = entry["kind"], kind_of(entry)
        if name.startswith("cnlucc_table_"):
            if name not in legacy:
                issue(f"{name} requires --cnlucc-json.")
                continue
            entry = {**entry, **legacy[name]}
            slides[index-1] = entry
        for key in ("title", *REQUIRED.get(kind, ())):
            if key not in entry:
                issue(f"missing {key}.")
        for key in TEXT_FIELDS & entry.keys():
            if not text(entry[key]):
                issue(f"{key} must be a nonempty string.")
        for key in LIST_FIELDS & entry.keys():
            if not text_list(entry[key]):
                issue(f"{key} must be a nonempty array of strings.")
        if kind == "overview" and "bullets" not in entry:
            issue("overview requires bullets.")
        if kind == "showcase" and not ("specs" in entry or "bullets" in entry):
            issue("showcase requires specs or bullets.")
        if kind == "step" and text(entry.get("step_id")):
            step = entry["step_id"]
            if not re.fullmatch(r"S[0-9]{2,}", step) or step in seen_steps:
                issue("step_id must be a unique identifier such as S01.")
            seen_steps.add(step)
        if kind in {"table", "merged_table"} and text_list(entry.get("headers")):
            count = len(entry["headers"])
            rows = entry.get("rows")
            if not isinstance(rows, list) or not rows or any(
                not text_list(row) or len(row) != count for row in rows
            ):
                issue("rows must have one nonempty string per header.")
            widths = entry.get("column_widths")
            if widths is not None and (not isinstance(widths, list) or len(widths) != count or
                    not all(type(w) in (int, float) and math.isfinite(w) and w > 0 for w in widths)):
                issue("column_widths must have one positive number per header.")
        if "swatches" in entry:
            colors = entry["swatches"]
            if not isinstance(colors, list) or not colors or any(
                not isinstance(item, dict) or not text(item.get("label"))
                or not text(item.get("color")) or not re.fullmatch(r"#?[A-Fa-f0-9]{6}", item["color"])
                for item in colors
            ):
                issue("swatches must contain label and six-digit hex color values.")
        if text(entry.get("image")):
            try:
                path = resolve_image(entry["image"], base)
                if path not in source_images:
                    with Image.open(path) as image:
                        size = image.size
                        image.verify()
                    with Image.open(path) as image:
                        image.load()
                    source_images[path] = size
                assets[index] = (path, source_images[path])
            except Exception as exc:
                issue(f"image {entry['image']!r} cannot be decoded: {exc}")
    return meta, slides, assets, issues


def resolve_template(args):
    if args.template:
        require(args.template.is_file(), f"Explicit template does not exist: {args.template}")
        return args.template, "explicit"
    if not args.no_local_template:
        override = os.getenv("SOFTWARE_TUTORIAL_PPT_TEMPLATE")
        if override and Path(override).expanduser().is_file():
            return Path(override).expanduser(), "environment"
        local = Path.home() / ".config/software-tutorial-ppt/local_template.pptx"
        if local.is_file():
            return local, "private local"
    return ROOT / "assets/default_academic_template.pptx", "bundled"


def clone_slide(presentation, source):
    """Clone native slide XML within its package and remap copied relationships."""
    xml = deepcopy(source._element)
    xml.attrib.pop("show", None)
    package = source.part.package
    part = SlidePart(package.next_partname("/ppt/slides/slide%d.xml"),
                     source.part.content_type, package, xml)
    rels = {}
    for rel in source.part.rels.values():
        if rel.reltype in (RT.NOTES_SLIDE, RT.COMMENTS, RT.SLIDE):
            continue
        target = rel.target_ref if rel.is_external else rel.target_part
        rels[rel.rId] = part.relate_to(target, rel.reltype, rel.is_external)
    for node in list(xml.iter()):
        if node.tag.endswith("}creationId") and "val" in node.attrib:
            node.set("val", str(uuid4().int & 0xFFFFFFFF))
        elif node.tag.endswith("}creationId") and "id" in node.attrib:
            node.set("id", "{" + str(uuid4()).upper() + "}")
        for attribute, value in list(node.attrib.items()):
            if not attribute.startswith(REL_NS):
                continue
            if value in rels:
                node.set(attribute, rels[value])
            elif node.tag.endswith(("}hlinkClick", "}hlinkMouseOver")):
                node.getparent().remove(node)
            else:
                raise ValueError(f"Unsupported archetype relationship {value} at {node.tag}.")
    rid = presentation.part.relate_to(part, RT.SLIDE)
    presentation.slides._sldIdLst.add_sldId(rid)
    return part.slide


def fill(obj, hex_color):
    obj.fill.solid()
    obj.fill.fore_color.rgb = RGBColor.from_string(hex_color)


def rectangle(slide, name, box, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(Inches, box))
    shape.name = name
    fill(shape, color)
    shape.line.fill.background()
    # A fresh auto shape inherits a theme effect, including a shadow in Office.
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)
    return shape


@lru_cache(maxsize=32)
def font_path(family, bold):
    windows = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
    if family == "Microsoft YaHei":
        names = [windows / ("msyhbd.ttc" if bold else "msyh.ttc"),
                 Path("/usr/share/fonts/opentype/noto") / f"NotoSansCJK-{'Bold' if bold else 'Regular'}.ttc",
                 "/System/Library/Fonts/PingFang.ttc"]
    elif family == "Consolas":
        names = [windows / ("consolab.ttf" if bold else "consola.ttf"), "DejaVuSansMono.ttf"]
    else:
        names = [windows / ("arialbd.ttf" if bold else "arial.ttf"),
                 f"/System/Library/Fonts/Supplemental/Arial{' Bold' if bold else ''}.ttf",
                 f"/usr/share/fonts/truetype/liberation2/LiberationSans-{'Bold' if bold else 'Regular'}.ttf"]
    for name in names:
        if Path(name).is_file():
            return str(name)
    return f"DejaVuSans{'-Bold' if bold else ''}.ttf"


@lru_cache(maxsize=128)
def metric_font(size, family, bold):
    try:
        return ImageFont.truetype(font_path(family, bold), round(size * 4))
    except OSError:
        return ImageFont.load_default(size=round(size * 4))


def measure(line, size, family, bold):
    font = metric_font(size, family, bold)
    if CJK.search(line) and "DejaVu" in font_path(family, bold):
        return sum(size if CJK.match(ch) else font.getlength(ch) / 4 for ch in line)
    return font.getlength(line) / 4


def line_count(line, width, size, family, bold):
    if measure(line, size, family, bold) <= width:
        return 1
    loaded, lines = 0, 1
    for token in TOKENS.findall(line):
        length = measure(token, size, family, bold)
        if loaded + length <= width:
            loaded += length
        elif token.isspace():
            continue
        elif length <= width:
            loaded = length
            lines += 1
        else:
            spans = max(1, math.ceil(length / width))
            lines += spans - (not loaded)
            loaded = length - (spans-1) * width
    return lines


def choose_size(lines, box, start, minimum, family, bold, wrap, spacing, after, padding):
    width = box[0] * 72 - (padding[0] + padding[2]) * 72
    height = box[1] * 72 - (padding[1] + padding[3]) * 72
    for half_points in range(round(start * 2), math.ceil(minimum * 2)-1, -1):
        size = half_points / 2
        if not wrap and any(measure(line, size, family, bold) > width * .98 for line in lines):
            continue
        count = (sum(line_count(line, width * .94, size, family, bold) for line in lines)
                 if wrap else len(lines))
        font = metric_font(size, family, bold)
        ascent, descent = font.getmetrics()
        leading = max(1.10, (ascent + descent) / font.size)
        # The bounds include one ink-height line plus leading between lines.
        if size * leading * (1 + (count-1)*spacing) + (len(lines)-1)*after <= height * .99:
            return size
    raise ValueError(f"Text exceeds its frame at {minimum:g} pt: {lines[0][:75]!r}. Split or reflow it.")


def write_text(frame, content, size, box, *, minimum=9, color=INK, bold=False, family=None,
               align=PP_ALIGN.LEFT, middle=False, wrap=True, padding=(0, 0, 0, 0),
               after=0, spacing=1.18, emphasis=None, east_asian=None):
    lines = content.split("\n") if isinstance(content, str) else [
        line for paragraph in content for line in paragraph.split("\n")
    ]
    cjk = any(CJK.search(line) for line in lines)
    family = family or ("Microsoft YaHei" if cjk else "Arial")
    east_asian = east_asian or "Microsoft YaHei"
    size = choose_size(lines, box, size, minimum, family if not cjk or family != "Consolas"
                       else east_asian, bold or emphasis is not None, wrap, spacing, after, padding)
    frame.clear()
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = wrap
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE if middle else MSO_ANCHOR.TOP
    frame.margin_left, frame.margin_top, frame.margin_right, frame.margin_bottom = map(Inches, padding)
    for i, line in enumerate(lines):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.alignment = align
        prop = p._p.get_or_add_pPr()
        prop.set("hangingPunct", "0")
        prop.set("marL", "0")
        prop.set("indent", "0")
        bullet = prop.find("{http://schemas.openxmlformats.org/drawingml/2006/main}buNone")
        if bullet is None:
            # clear paragraph formatting inherited from a template slot
            for child in list(prop):
                if child.tag.split("}")[-1].startswith("bu"):
                    prop.remove(child)
            prop.insert_element_before(OxmlElement("a:buNone"), "a:tabLst", "a:defRPr", "a:extLst")
        p.space_before = Pt(0)
        p.space_after = Pt(after if i < len(lines)-1 else 0)
        p.line_spacing = spacing
        offset = 0
        matches = emphasis.finditer(line) if emphasis else ()
        for match in matches:
            add_run(p, line[offset:match.start()], family, east_asian, size, color, bold, cjk)
            add_run(p, match.group(), family, east_asian, size,
                    RED if match.group() in BADGES else NAVY, True, cjk)
            offset = match.end()
        add_run(p, line[offset:], family, east_asian, size, color, bold, cjk)


def add_run(p, value, family, east_asian, size, color, bold, cjk):
    if not value:
        return
    run = p.add_run()
    run.text = value
    run.font.name = family
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    props = run._r.get_or_add_rPr()
    props.set("lang", "zh-CN" if cjk else "en-US")
    face = OxmlElement("a:ea")
    face.set("typeface", east_asian)
    props.append(face)


def named(slide, name):
    return next((shape for shape in slide.shapes if shape.name.casefold() == name.casefold()), None)


def text_slot(slide, name, fallback=None):
    candidate = named(slide, name)
    if candidate is None and fallback:
        candidate = named(slide, fallback) if isinstance(fallback, str) else fallback
    return candidate if candidate is not None and candidate.has_text_frame else None


class Layout:
    def __init__(self, presentation, deck_meta):
        self.sx = presentation.slide_width.inches / WIDTH
        self.sy = presentation.slide_height.inches / HEIGHT
        self.scale = min(self.sx, self.sy)
        self.meta = deck_meta
        self.zh = deck_meta.get("language", "").casefold().startswith("zh") or (
            "language" not in deck_meta and CJK.search(deck_meta.get("title", ""))
        )
        terms = sorted(set(deck_meta.get("highlight_terms", DEFAULT_TERMS)), key=len, reverse=True)
        ui = (r"|(?<![A-Za-z0-9_])(?:" + "|".join(map(re.escape, terms))
              + r")(?![A-Za-z0-9_])") if terms else ""
        # ASCII boundaries allow English UI names adjacent to Chinese instructions.
        self.emphasis = re.compile(f"[{BADGES}]" + ui, re.IGNORECASE)

    def label(self, english, chinese):
        return chinese if self.zh else english

    def box(self, box):
        x, y, w, h = box
        return x * self.sx, y * self.sy, w * self.sx, h * self.sy

    def text(self, slide, name, box, value, size, *, slot=None, use_geometry=True, **style):
        natural = self.box(box)
        shape = slot
        if shape is None:
            shape = slide.shapes.add_textbox(*map(Inches, natural))
            shape.name = name
        elif not use_geometry:
            shape.left, shape.top, shape.width, shape.height = map(Inches, natural)
        scale = self.scale
        style["minimum"] = min(size, style.get("minimum", 9)) * scale
        style["after"] = style.get("after", 0) * scale
        write_text(shape.text_frame, value, size * scale,
                   (shape.width.inches, shape.height.inches), **style)
        return shape

    def rule(self, slide, name, box, color):
        return rectangle(slide, name, self.box(box), color)

    def image(self, slide, asset, box):
        path, (pixels_w, pixels_h) = asset
        x, y, width, height = self.box(box)
        ratio = min(width / pixels_w, height / pixels_h)
        w, h = pixels_w * ratio, pixels_h * ratio
        picture = slide.shapes.add_picture(str(path), *map(Inches, (x+(width-w)/2, y+(height-h)/2, w, h)))
        picture.name = path.name
        picture.line.color.rgb = RGBColor.from_string("CBD5E1")
        picture.line.width = Pt(.5)


def make_template(path):
    ppt = Presentation()
    ppt.slide_width, ppt.slide_height = Inches(WIDTH), Inches(HEIGHT)
    ppt.core_properties.author = "software-tutorial-ppt contributors"
    ppt.core_properties.title = "Default academic tutorial template"
    ppt.core_properties.last_modified_by = ""
    design = Layout(ppt, {})
    cover, divider, body = [ppt.slides.add_slide(ppt.slide_layouts[6]) for _ in range(3)]
    for slide in (cover, divider, body):
        fill(slide.background, WHITE)
    design.rule(cover, "Cover top bar", (0, 0, WIDTH, .36), NAVY)
    design.rule(cover, "Cover top accent", (11.6, 0, WIDTH-11.6, .36), GOLD)
    for slide in (cover, divider):
        design.rule(slide, "Footer bar", (0, 6.75, WIDTH, .75), NAVY)
        design.rule(slide, "Footer accent", (10.8, 6.75, WIDTH-10.8, .75), GOLD)
    design.text(cover, "Tutorial cover title", (1, 1.98, 11.33, 1.15), "Tutorial title", 38,
                color=NAVY, bold=True, middle=True)
    design.rule(divider, "Section ribbon", (1.45, 0, 1.85, 3.30), NAVY)
    design.rule(divider, "Section ribbon cap", (1.45, 3.25, 1.85, .05), GOLD)
    design.text(divider, "Tutorial section number", (1.45, 1.43, 1.85, 1.60), "01", 68,
                color=WHITE, bold=True, middle=True, align=PP_ALIGN.CENTER, wrap=False)
    design.text(divider, "Tutorial divider title", (4.10, 2.05, 8.42, 1.26), "Section title", 31,
                color=NAVY, bold=True, middle=True)
    design.rule(body, "Content header", (0, 0, WIDTH, .95), NAVY)
    design.rule(body, "Header accent", (0, .95, WIDTH, .04), GOLD)
    design.rule(body, "Content footer", (0, 6.85, WIDTH, .65), NAVY)
    design.rule(body, "Page number block", (10.80, 6.85, WIDTH-10.80, .65), GOLD)
    design.text(body, "Tutorial content title", (.44, .11, 9.90, .70), "Slide title", 26,
                color=WHITE, bold=True, middle=True)
    save_deck(ppt, path, 3)


def cover(design, slide, entry, legacy):
    slot = text_slot(slide, "Tutorial cover title", "文本框 1" if legacy else slide.shapes.title)
    design.text(slide, "Tutorial cover title", (1, 1.98, 11.33, 1.15), entry["title"], 38,
                slot=slot, use_geometry=not legacy, color=NAVY, bold=True,
                align=PP_ALIGN.CENTER, middle=True, minimum=18)
    subtitle = entry.get("subtitle", design.meta.get("subtitle"))
    if subtitle:
        design.text(slide, "Tutorial cover subtitle", (.90, 3.16, 11.53, .75), subtitle, 18,
                    slot=text_slot(slide, "Tutorial cover subtitle"), color=SLATE,
                    align=PP_ALIGN.CENTER, middle=True)
    lines = list(dict.fromkeys(entry.get("meta", "").splitlines() + design.meta.get("meta_lines", [])))
    if lines:
        design.text(slide, "Tutorial cover metadata", (1, 4.08, 11.33, 1.54), lines, 13,
                    slot=text_slot(slide, "Tutorial cover metadata"), color=SLATE,
                    align=PP_ALIGN.CENTER, after=5)


def divider(design, slide, entry, legacy):
    number = text_slot(slide, "Tutorial section number", "文本框 8" if legacy else None)
    title = text_slot(slide, "Tutorial divider title", "文本框 2" if legacy else slide.shapes.title)
    design.text(slide, "Tutorial section number", (1.45, 1.43, 1.85, 1.60), entry["number"], 68,
                slot=number, use_geometry=not legacy, color=WHITE if number is not None else NAVY,
                bold=True, middle=True, align=PP_ALIGN.CENTER, minimum=24, wrap=False)
    title_width = title.width.inches if title is not None and not legacy else 8.42 * design.sx
    family = "Microsoft YaHei" if CJK.search(entry["title"]) else "Arial"
    wrap = any(measure(line, 22 * design.scale, family, True) > title_width * 72 * .98
               for line in entry["title"].split("\n"))
    design.text(slide, "Tutorial divider title", (4.10, 2.05, 8.42, 1.26), entry["title"], 31,
                slot=title, use_geometry=not legacy, color=NAVY, bold=True, middle=True,
                minimum=15, wrap=wrap)
    objectives = ([entry["subtitle"]] if "subtitle" in entry else []) + entry.get("objectives", [])
    if objectives:
        design.text(slide, "Tutorial divider subtitle", (4.10, 3.38, 8.42, 2.15), objectives, 16,
                    slot=text_slot(slide, "Tutorial divider subtitle"), color=SLATE, after=6)


def chrome(design, slide, entry, index, total, default_chrome):
    module = entry.get("module")
    title_box = (.44, .11, 9.90 if module else WIDTH-.88, .70)
    title = text_slot(slide, "Tutorial content title", slide.shapes.title)
    design.text(slide, "Tutorial content title", title_box, entry["title"], 25,
                slot=title, use_geometry=bool(module) or not default_chrome,
                color=WHITE if default_chrome else NAVY, bold=True, middle=True, minimum=14,
                wrap=False)
    if module:
        design.text(slide, "Tutorial module", (10.48, .19, 2.39, .52), module, 11.5,
                    slot=text_slot(slide, "Tutorial module"), color=GOLD if default_chrome else SLATE,
                    bold=True, align=PP_ALIGN.RIGHT, middle=True)
    footer = design.meta.get("footer_text")
    if footer:
        design.text(slide, "Tutorial footer", (.44, 6.96, 9.80, .41), footer, 10.5,
                    slot=text_slot(slide, "Tutorial footer"), color=WHITE if default_chrome else SLATE,
                    middle=True, wrap=False)
    design.text(slide, "Tutorial page", (10.84, 6.96, 2.04, .41), f"{index} / {total}", 12,
                slot=text_slot(slide, "Tutorial page"), color=NAVY, bold=True,
                align=PP_ALIGN.RIGHT, middle=True, wrap=False)


def heading(design, slide, box, label):
    x, y, w, _ = box
    design.text(slide, label, (x, y, w, .36), label, 13.5,
                color=NAVY, bold=True, middle=True, wrap=False)
    design.rule(slide, label + " rule", (x, y+.40, w, .009), "CBD5E1")


def content_canvas(design, slide, entry, kind):
    x, y, w, h = BODY
    marker = named(slide, "Tutorial content area")
    if marker is not None:
        x, y, w, h = (marker.left.inches / design.sx, marker.top.inches / design.sy,
                      marker.width.inches / design.sx, marker.height.inches / design.sy)
        marker._element.getparent().remove(marker._element)
    require(x >= 0 and y >= 0 and x+w <= WIDTH+.001 and y+h <= HEIGHT+.001,
            "Tutorial content area extends off the slide.")
    if "tip" in entry:
        tip_height = .73 if kind == "step" else .64
        h -= tip_height + .12
        design.rule(slide, "Tip rule", (x, y+h+.075, w, .01), "CBD5E1")
        design.text(slide, "Tip", (x, y+h+.12, w, tip_height), entry["tip"], 11.5,
                    color=SLATE, middle=True, emphasis=PREFIX)
    return x, y, w, h


def render_body(design, slide, entry, asset):
    kind = kind_of(entry)
    x, y, w, h = content_canvas(design, slide, entry, kind)
    gap = .22
    if kind in {"step", "overview", "showcase", "image_bullets"}:
        if kind == "step":
            title = entry["step_id"] + "  " + design.label("Instructions", "操作步骤")
            items, ratio, size, emphasis = entry["steps"], .64, 13, design.emphasis
        else:
            titles = {"overview": ("Learning objectives", "课程核心目标"),
                      "showcase": ("Result checklist", "成图规格与验收清单"),
                      "image_bullets": ("Reference", "参考要点")}
            title = design.label(*titles[kind])
            items = entry.get("specs", entry.get("bullets"))
            ratio, size, emphasis = .57, 14, PREFIX
        lw = w * ratio if asset else -gap
        rx, rw = x+lw+gap, w-lw-gap
        if asset:
            design.image(slide, asset, (x, y, lw, h))
        heading(design, slide, (rx, y, rw, h), entry.get("heading", title))
        design.text(slide, "Instructions" if kind == "step" else "Reference points",
                    (rx, y+.50, rw, h-.50), items, size, minimum=9.5, after=5, emphasis=emphasis)
    elif kind in {"two_column", "directory_rules"}:
        directory = kind == "directory_rules"
        columns = (
            (entry.get("tree_title", design.label("Workspace folders", "数据目录树")), entry["tree_lines"]),
            (entry.get("rules_title", design.label("Workspace rules", "操作规则")), entry["rules"]),
        ) if directory else ((entry["left_title"], entry["left_items"]),
                             (entry["right_title"], entry["right_items"]))
        col_w = (w-gap) / 2
        for i, (label, items) in enumerate(columns):
            col_x = x+i*(col_w+gap)
            heading(design, slide, (col_x, y, col_w, h), label)
            monospace = directory and i == 0
            design.text(slide, "Directory" if monospace else "Checklist",
                        (col_x, y+.50, col_w, h-.50), items, 11 if monospace else 14,
                        family="Consolas" if monospace else None, after=2 if monospace else 7,
                        emphasis=None if monospace else PREFIX)
    elif kind in {"table", "merged_table"}:
        swatches = entry.get("swatches", [])
        native_table(design, slide, entry, (x, y, w, h-(.65 if swatches else 0)))
        if swatches:
            pitch = w / len(swatches)
            for i, swatch in enumerate(swatches):
                color = swatch["color"].lstrip("#").upper()
                box = (x+i*pitch, y+h-.55, pitch, .47)
                shape = design.rule(slide, "Map class", box, color)
                red, green, blue = (int(color[j:j+2], 16) for j in (0, 2, 4))
                ink = WHITE if .299*red + .587*green + .114*blue < 135 else INK
                design.text(slide, "Map class", box, swatch["label"], 11, slot=shape, color=ink,
                            align=PP_ALIGN.CENTER, middle=True, bold=True)
    else:
        result_w = w*.53 if asset else 0
        if asset:
            design.image(slide, asset, (x+result_w+gap, y, w-result_w-gap, h))
        text_w = result_w if asset else w
        banner_h = .75 if "closing_banner" in entry else 0
        design.text(slide, "Closing checklist", (x, y+.06, text_w, h-banner_h-.12),
                    entry["items"], 16, after=10, emphasis=PREFIX)
        if banner_h:
            design.text(slide, "Closing message", (x, y+h-banner_h, text_w, banner_h),
                        entry["closing_banner"], 17, bold=True, color=NAVY, middle=True)


def cell_rule(cell, side, color, width):
    properties = cell._tc.get_or_add_tcPr()
    line = OxmlElement(f"a:ln{side}")
    line.set("w", str(Pt(width)))
    solid = OxmlElement("a:solidFill")
    rgb = OxmlElement("a:srgbClr")
    rgb.set("val", color)
    solid.append(rgb)
    line.append(solid)
    properties.insert_element_before(line, "a:cell3D", "a:noFill", "a:solidFill", "a:extLst")


def native_table(design, slide, entry, box):
    headers, rows = entry["headers"], entry["rows"]
    widths = entry.get("column_widths")
    if widths is None:
        widths = {"data_portals": [2.24, 3.30, 2.70, 4.27],
                  "pitfalls_table": [3.02, 3.57, 5.92]}.get(entry["kind"])
        if widths is None or len(widths) != len(headers):
            widths = [1] * len(headers)
    merge_first = kind_of(entry) == "merged_table"
    _, _, width, height = design.box(box)
    dense = len(rows) >= 10
    header_h = (.30 if dense else .43) * design.sy
    row_h = (height-header_h) / len(rows)
    frame = slide.shapes.add_table(len(rows)+1, len(headers), *map(Inches, design.box(box)))
    frame.name = "Reference table"
    table = frame.table
    table.first_row = table.horz_banding = False
    for column, weight in zip(table.columns, widths):
        column.width = Inches(width*weight/sum(widths))
    for index, row in enumerate(table.rows):
        row.height = Inches(row_h if index else header_h)
    merges = {}
    if merge_first:
        for _, group in groupby(enumerate(rows, 1), key=lambda pair: pair[1][0]):
            indices = [i for i, _ in group]
            if len(indices) > 1:
                table.cell(indices[0], 0).merge(table.cell(indices[-1], 0))
                merges[indices[0]] = len(indices)
    for r, values in enumerate([headers, *rows]):
        for c, value in enumerate(values):
            cell = table.cell(r, c)
            fill(cell, WHITE if r%2 else "F7F9FC")
            cell_rule(cell, "T", NAVY if r <= 1 else "DEE5EF", .75 if r <= 1 else .35)
            if r == len(rows) or (c == 0 and r+merges.get(r, 1)-1 == len(rows)):
                cell_rule(cell, "B", NAVY, .75)
            if cell.is_spanned:
                continue
            cell_height = header_h if r == 0 else row_h * (merges.get(r, 1) if c == 0 else 1)
            size = (9.5 if dense else 12) * design.scale
            pad_y = (.018 if dense else .045) * design.scale
            write_text(cell.text_frame, value, size, (table.columns[c].width.inches, cell_height),
                       minimum=8.5*design.scale, color=NAVY if r == 0 else INK,
                       bold=r == 0 or (merge_first and c == 0), middle=True,
                       align=PP_ALIGN.CENTER if merge_first and c < 2 else PP_ALIGN.LEFT,
                       padding=(.06, pad_y, .06, pad_y), spacing=1.14)


def save_deck(presentation, output, count):
    output.parent.mkdir(parents=True, exist_ok=True)
    # Use a sibling temporary file so a failed save leaves an existing output intact.
    with tempfile.TemporaryDirectory(dir=output.parent, prefix=".pptx-") as folder:
        candidate = Path(folder) / output.name
        presentation.save(candidate)
        require(len(Presentation(candidate).slides) == count, "Saved deck has an incorrect slide count.")
        candidate.replace(output)


def build(args, meta, slides, assets):
    template, source = resolve_template(args)
    protected = [template, args.content, *(asset[0] for asset in assets.values())]
    if args.cnlucc_json:
        protected.append(args.cnlucc_json)
    require(args.output.resolve() not in {path.resolve() for path in protected},
            "Output must be separate from the template and input files.")
    ppt = Presentation(template)
    count = len(ppt.slides)
    require(count > 0, "The template contains no archetype slides.")
    original_ids = list(ppt.slides._sldIdLst)
    indices = (args.cover_slide, args.divider_slide, args.content_slide)
    defaults = (1, min(2, count), 5 if count == 8 else min(3, count))
    indices = tuple(default if override is None else override for override, default in zip(indices, defaults))
    require(all(1 <= index <= count for index in indices), f"Archetypes must be in the range 1–{count}.")
    archetypes = dict(zip(("cover", "divider", "body"), [ppt.slides[i-1] for i in indices]))
    design = Layout(ppt, meta)
    legacy = count == 8 and named(archetypes["cover"], "文本框 1") is not None
    bar = (named(archetypes["body"], "Content header") is not None
           or (legacy and named(archetypes["body"], "Rectangle 1") is not None))
    for index, entry in enumerate(slides, 1):
        kind = kind_of(entry)
        try:
            slide = clone_slide(ppt, archetypes.get(kind, archetypes["body"]))
            if kind == "cover":
                cover(design, slide, entry, legacy)
            elif kind == "divider":
                divider(design, slide, entry, legacy)
            else:
                chrome(design, slide, entry, index, len(slides), bar)
                render_body(design, slide, entry, assets.get(index))
        except Exception as exc:
            raise ValueError(f"Slide {index} ({entry['kind']}): {exc}") from exc
    for slide_id in original_ids:
        ppt.part.drop_rel(slide_id.rId)
        ppt.slides._sldIdLst.remove(slide_id)
    # Archetype sections/custom shows retain references to the original slides.
    for element in list(ppt._element.iter()):
        if element.tag.endswith(("}sectionLst", "}custShowLst")):
            element.getparent().remove(element)
    ppt.core_properties.title = meta.get("title", slides[0]["title"])
    save_deck(ppt, args.output, len(slides))
    print(f"Built {len(slides)} slides using {source} template → {args.output}")


def visible_line_extents(shape):
    """Ignore trailing whitespace when PowerPoint reports the aggregate ink width."""
    text_range = shape.TextFrame.TextRange
    for index in range(1, text_range.Length + 1):
        line = text_range.Lines(index, 1)
        raw = line.Text
        length = line.Length - (len(raw) - len(raw.rstrip()))
        if length > 0:
            glyphs = line.Characters(1, length)
            yield glyphs.BoundLeft, glyphs.BoundWidth
        if line.Start + line.Length > text_range.Length:
            break


def bounds_error(shape, cell=False):
    frame = shape.TextFrame2
    if not frame.HasText:
        return None
    text_range = frame.TextRange
    left, top, width, height = shape.Left, shape.Top, shape.Width, shape.Height
    cap_w = width - frame.MarginLeft - frame.MarginRight
    cap_h = height - frame.MarginTop - frame.MarginBottom
    tolerance = .8
    error_h = text_range.BoundHeight - cap_h
    x1, x2 = text_range.BoundLeft, text_range.BoundLeft + text_range.BoundWidth
    error_w = text_range.BoundWidth - cap_w
    if error_w > tolerance or (not cell and (x1 < left - tolerance or x2 > left + width + tolerance)):
        ink = list(visible_line_extents(shape))
        if ink:
            error_w = max(line_width for _, line_width in ink) - cap_w
            x1 = min(line_left for line_left, _ in ink)
            x2 = max(line_left + line_width for line_left, line_width in ink)
    if error_w > tolerance or error_h > tolerance:
        return f"text exceeds width/height by {max(0, error_w):.1f}/{max(0, error_h):.1f} pt"
    if not cell:
        y1, y2 = text_range.BoundTop, text_range.BoundTop + text_range.BoundHeight
        if (x1 < left - tolerance or x2 > left + width + tolerance
                or y1 < top - tolerance or y2 > top + height + tolerance):
            return "rendered text extends outside its shape"
    return None


def audit_shapes(shapes, slide):
    for shape in shapes:
        if shape.Type == 6:  # msoGroup
            yield from audit_shapes(shape.GroupItems, slide)
        elif shape.HasTable:
            table = shape.Table
            seen = set()
            for row in range(1, table.Rows.Count + 1):
                for column in range(1, table.Columns.Count + 1):
                    cell = table.Cell(row, column).Shape
                    geometry = (cell.Left, cell.Top, cell.Width, cell.Height)
                    if geometry in seen:
                        continue
                    seen.add(geometry)
                    problem = bounds_error(cell, cell=True)
                    if problem:
                        yield f"Slide {slide}, {shape.Name} row {row} column {column}: {problem}"
        elif shape.HasTextFrame:
            problem = bounds_error(shape)
            if problem:
                yield f"Slide {slide}, {shape.Name}: {problem}"


def render_powerpoint(path, paths, size):
    if sys.platform != "win32":
        return None
    try:
        import win32com.client
        from pywintypes import com_error
    except ImportError:
        return None
    try:
        app = win32com.client.Dispatch("PowerPoint.Application")
    except com_error as exc:
        # REGDB_E_CLASSNOTREG means desktop PowerPoint is unavailable.
        if exc.hresult in (-2147221164, -2147221005):
            return None
        raise
    owns_app = app.Presentations.Count == 0
    previous_alerts = app.DisplayAlerts
    deck = None
    problems = []
    try:
        app.DisplayAlerts = 2  # ppAlertsAll, including repair prompts
        deck = app.Presentations.Open(str(path.resolve()), -1, 0, 0)
        require(deck.Slides.Count == len(paths), "PowerPoint opened an unexpected number of slides.")
        for index, png in enumerate(paths, 1):
            slide = deck.Slides(index)
            problems.extend(audit_shapes(slide.Shapes, index))
            slide.Export(str(png.resolve()), "PNG", *size)
    finally:
        try:
            if deck is not None:
                deck.Close()
        finally:
            app.DisplayAlerts = previous_alerts
            if owns_app and app.Presentations.Count == 0:
                app.Quit()
    return problems


def run_renderer(command):
    result = subprocess.run(command, capture_output=True, text=True, errors="replace", timeout=300)
    require(result.returncode == 0, (result.stderr or result.stdout).strip() or
            f"{Path(command[0]).name} exited with status {result.returncode}.")


def render_libreoffice(path, paths, size, folder):
    office = shutil.which("soffice") or shutil.which("libreoffice")
    if office is None:
        mac_office = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
        if mac_office.is_file():
            office = str(mac_office)
    poppler = shutil.which("pdftoppm")
    require(office and poppler, "Install PowerPoint or add LibreOffice and pdftoppm to PATH.")
    with tempfile.TemporaryDirectory(dir=folder, prefix=".render-") as scratch:
        work = Path(scratch).resolve()
        profile = work / "office-profile"
        run_renderer([office, f"-env:UserInstallation={profile.as_uri()}", "--headless",
                      "--convert-to", "pdf", "--outdir", str(work), str(path.resolve())])
        pdf = work / (path.stem + ".pdf")
        require(pdf.is_file(), "LibreOffice did not generate a PDF.")
        run_renderer([poppler, "-png", "-scale-to-x", str(size[0]), "-scale-to-y", str(size[1]),
                      str(pdf), str(work / "page")])
        pages = sorted(work.glob("page-*.png"), key=lambda page: int(page.stem.rsplit("-", 1)[1]))
        require(len(pages) == len(paths), f"Rendered {len(pages)} pages, expected {len(paths)}.")
        for page, output in zip(pages, paths):
            page.replace(output)


def contact_sheets(paths, folder):
    cell_w, cell_h = 520, 318
    names = []
    for offset in range(0, len(paths), 9):
        sheet = Image.new("RGB", (cell_w * 3, cell_h * 3), "#E2E8F0")
        draw = ImageDraw.Draw(sheet)
        for local, png in enumerate(paths[offset:offset+9]):
            col, row = local % 3, local // 3
            x, y = col*cell_w, row*cell_h
            with Image.open(png) as image:
                image.thumbnail((cell_w-16, cell_h-26), Image.Resampling.LANCZOS)
                sheet.paste(image, (x+(cell_w-image.width)//2, y+6))
            draw.text((x+8, y+cell_h-17), f"Slide {offset+local+1:02}", fill="#162B50")
        path = folder / f"contact_sheet_{offset//9+1:02}.png"
        sheet.save(path)
        names.append(path.name)
    return names


def export_qa(args):
    size = args.width, args.height
    require(min(size) > 0, "Render dimensions must be positive.")
    count = len(Presentation(args.pptx).slides)
    require(count > 0, "The deck contains no slides.")
    args.output_dir.mkdir(parents=True, exist_ok=True)
    paths = [args.output_dir / f"slide_{index:02}.png" for index in range(1, count+1)]
    problems = render_powerpoint(args.pptx, paths, size)
    renderer = "PowerPoint COM"
    if problems is None:
        renderer = "LibreOffice + pdftoppm"
        render_libreoffice(args.pptx, paths, size, args.output_dir)
    for path in paths:
        with Image.open(path) as image:
            require(image.size == size, f"{path.name} has dimensions {image.size}, expected {size}.")
            image.verify()
    sheets = contact_sheets(paths, args.output_dir) if args.contact_sheets else []
    write_json(args.output_dir / "qa_summary.json",
               dict(slides=count, renderer=renderer, width=size[0], height=size[1],
                    pngs=[path.name for path in paths], contact_sheets=sheets,
                    text_bounds_checked=problems is not None, text_bounds_errors=problems))
    require(not problems, f"{len(problems or [])} text bounds issues. See qa_summary.json.")
    print(f"Exported {count} slides via {renderer} → {args.output_dir}")


def main():
    try:
        parser = Parser(description=__doc__)
        commands = parser.add_subparsers(dest="command", required=True)
        make = commands.add_parser("make-default-template")
        make.add_argument("--output", type=Path, required=True)
        validate_cmd = commands.add_parser("validate-schema")
        validate_cmd.add_argument("--output", type=Path, default=Path("_qa/schema_validation.json"))
        build_cmd = commands.add_parser("build")
        build_cmd.add_argument("--output", type=Path, required=True)
        build_cmd.add_argument("--template", type=Path)
        build_cmd.add_argument("--no-local-template", action="store_true")
        for role in ("cover", "divider", "content"):
            build_cmd.add_argument(f"--{role}-slide", type=int, metavar="N")
        for command in (build_cmd, validate_cmd):
            command.add_argument("--content", type=Path, required=True)
            command.add_argument("--base-dir", type=Path)
            command.add_argument("--cnlucc-json", type=Path)
        export = commands.add_parser("export-qa")
        export.add_argument("--pptx", type=Path, required=True)
        export.add_argument("--output-dir", type=Path, required=True)
        export.add_argument("--width", type=int, default=1600)
        export.add_argument("--height", type=int, default=900)
        export.add_argument("--contact-sheets", action="store_true")
        args = parser.parse_args()
        if args.command == "make-default-template":
            make_template(args.output)
            print(f"Saved three slide archetypes → {args.output}")
        elif args.command == "export-qa":
            export_qa(args)
        else:
            meta, slides, assets, issues = validate(args)
            if args.command == "validate-schema":
                protected = [args.content, args.cnlucc_json, *(asset[0] for asset in assets.values())]
                require(args.output.resolve() not in {path.resolve() for path in protected if path},
                        "Validation report must be separate from the inputs.")
                write_json(args.output, dict(valid=not issues, slides=len(slides), errors=issues))
                require(not issues, f"{len(issues)} validation errors. See {args.output}.")
                print(f"Validated {len(slides)} slides → {args.output}")
            else:
                require(not issues, f"{issues[0]}" if issues else "")
                build(args, meta, slides, assets)
        return 0
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
