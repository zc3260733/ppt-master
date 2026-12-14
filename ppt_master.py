"""Generate editable PowerPoint decks with a shared master and named layouts."""

import argparse
import json
import os
import re
from html import escape
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import ZIP_DEFLATED, ZipFile

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006"
NS = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"'
W, H = 12192000, 6858000
FONT = "Aptos"
CJK_FONT = "Microsoft YaHei"
COLORS = {
    "dk1": "142C42", "lt1": "FFFFFF", "dk2": "405970", "lt2": "F0F5F8",
    "accent1": "00777A", "accent2": "2E638A", "accent3": "497A61",
    "accent4": "A56432", "accent5": "665B85", "accent6": "A14F58",
    "hlink": "006F80", "folHlink": "665B85",
}
COLOR_MAP = (
    'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" '
    + " ".join(f'{key}="{key}"' for key in COLORS if key.startswith(("accent", "hlink", "fol")))
)
# Each field defines its PowerPoint placeholder and geometry in inches.
TITLE = ("title", "title", (0.75, 0.66, 11.83, 0.85), 30)
LAYOUTS = {
    "cover": ("封面", "title", (
        ("title", "ctrTitle", (0.75, 2.05, 11.83, 1.35), 42),
        ("subtitle", "subTitle", (0.75, 3.62, 11.83, 0.9), 22),
    )),
    "section": ("章节页", "secHead", (
        ("title", "title", (0.75, 2.65, 11.83, 1.35), 38),
        ("subtitle", "body", (0.75, 4.05, 11.83, 0.9), 20),
    )),
    "content": ("标题与正文", "obj", (
        TITLE, ("bullets", "body", (0.75, 1.95, 11.83, 4.55), 22),
    )),
    "columns": ("双栏对照", "twoObj", (
        TITLE,
        ("left_heading", "body", (0.75, 1.92, 5.54, 0.52), 22),
        ("left", "body", (0.75, 2.65, 5.54, 3.8), 19),
        ("right_heading", "body", (7.04, 1.92, 5.54, 0.52), 22),
        ("right", "body", (7.04, 2.65, 5.54, 3.8), 19),
    )),
}
LIST_FIELDS = {"bullets", "left", "right"}
GROUP_ROOT = (
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
    '</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
    '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/>'
    '<a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
)
INHERIT_MAP = "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"


def validate_deck(deck):
    """Reject unknown fields and data that cannot be represented in XML."""
    if not isinstance(deck, dict) or set(deck) != {"slides"}:
        raise ValueError("根对象必须只包含 slides")
    slides = deck["slides"]
    if not isinstance(slides, list) or not slides:
        raise ValueError("slides 必须是非空数组")
    for num, slide in enumerate(slides, 1):
        layout = slide.get("layout") if isinstance(slide, dict) else None
        if not isinstance(layout, str) or layout not in LAYOUTS:
            raise ValueError(f"第 {num} 页的 layout 无效")
        fields = {field[0] for field in LAYOUTS[layout][2]}
        if set(slide) != fields | {"layout"}:
            raise ValueError(f"第 {num} 页需要字段 {', '.join(sorted(fields))} 和 layout")
        for key in fields:
            value = slide[key]
            if key in LIST_FIELDS and (not isinstance(value, list) or not value):
                raise ValueError(f"第 {num} 页的 {key} 应为非空字符串数组")
            values = value if key in LIST_FIELDS else [value]
            for line in values:
                if (not isinstance(line, str) or not line.strip()
                        or re.search(r"[\x00-\x1f\ud800-\udfff\ufffe\uffff]", line)):
                    raise ValueError(f"第 {num} 页的 {key} 含空文本、换行或非法字符")
    return slides


def xml_part(tag, content, attributes=""):
    return f'<p:{tag} {NS}{attributes}>{content}</p:{tag}>'


def common_slide(shapes, name=""):
    return f'<p:cSld name="{escape(name, quote=True)}"><p:spTree>{GROUP_ROOT}{shapes}</p:spTree></p:cSld>'


def transform(box):
    x, y, width, height = (round(v * 914400) for v in box)
    return f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{width}" cy="{height}"/></a:xfrm>'


def rectangle(shape_id, name, box):
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="{name}"/>'
        f'<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{transform(box)}'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'
        '<a:ln><a:noFill/></a:ln></p:spPr></p:sp>'
    )


def placeholder(field, index, content=None):
    key, ph_type, box, size = field
    is_layout = content is None
    paragraphs = "<a:p/>"
    formatting = "<a:lstStyle/>"
    geometry = "<p:spPr/>"
    if is_layout:
        bold = "1" if key == "title" or key.endswith("_heading") else "0"
        color = "accent1" if key.endswith("_heading") else "tx1"
        bullet = (
            '<a:buChar char="•"/>' if key in LIST_FIELDS else "<a:buNone/>"
        )
        indent = ' marL="285750" indent="-228600"' if key in LIST_FIELDS else ""
        formatting = (
            f'<a:lstStyle><a:lvl1pPr algn="l"{indent}>'
            '<a:spcAft><a:spcPts val="1000"/></a:spcAft>'
            f'{bullet}<a:defRPr sz="{size * 100}" b="{bold}">'
            f'<a:solidFill><a:schemeClr val="{color}"/></a:solidFill>'
            '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/>'
            '</a:defRPr></a:lvl1pPr></a:lstStyle>'
        )
        geometry = f"<p:spPr>{transform(box)}</p:spPr>"
    else:
        lines = content if key in LIST_FIELDS else [content]
        paragraphs = "".join(
            f'<a:p><a:r><a:rPr lang="zh-CN"/><a:t xml:space="preserve">{escape(line)}</a:t></a:r></a:p>'
            for line in lines
        )
    props = (
        'lIns="0" tIns="0" rIns="0" bIns="0" wrap="square" anchor="t"><a:normAutofit/></a:bodyPr>'
        if is_layout else "/>"
    )
    body = f"<a:bodyPr {props}" if is_layout else "<a:bodyPr/>"
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{index + 2}" name="{key}"/>'
        f'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        f'<p:nvPr><p:ph type="{ph_type}" idx="{index}"/></p:nvPr></p:nvSpPr>'
        f'{geometry}<p:txBody>{body}{formatting}{paragraphs}</p:txBody></p:sp>'
    )


def theme():
    colors = "".join(f'<a:{role}><a:srgbClr val="{color}"/></a:{role}>'
                     for role, color in COLORS.items())
    font_set = (f'<a:latin typeface="{FONT}"/><a:ea typeface="{CJK_FONT}"/>'
                f'<a:cs typeface="{FONT}"/><a:font script="Hans" typeface="{CJK_FONT}"/>')
    solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    lines = "".join(f'<a:ln w="{width}">{solid}<a:prstDash val="solid"/></a:ln>'
                    for width in (6350, 12700, 19050))
    return (
        f'<a:theme xmlns:a="{A}" name="PPT Master"><a:themeElements>'
        f'<a:clrScheme name="PPT Master">{colors}</a:clrScheme>'
        f'<a:fontScheme name="PPT Master"><a:majorFont>{font_set}</a:majorFont>'
        f'<a:minorFont>{font_set}</a:minorFont></a:fontScheme>'
        f'<a:fmtScheme name="PPT Master"><a:fillStyleLst>{solid * 3}</a:fillStyleLst>'
        f'<a:lnStyleLst>{lines}</a:lnStyleLst>'
        f'<a:effectStyleLst>{"<a:effectStyle><a:effectLst/></a:effectStyle>" * 3}'
        f'</a:effectStyleLst><a:bgFillStyleLst>{solid * 3}</a:bgFillStyleLst>'
        '</a:fmtScheme></a:themeElements></a:theme>'
    )


def relationships(items):
    body = "".join(
        f'<Relationship Id="rId{idx}" Type="{R}/{kind}" Target="{target}"/>'
        for idx, (kind, target) in enumerate(items, 1)
    )
    return f'<Relationships xmlns="{PKG}/relationships">{body}</Relationships>'


def build_parts(slides):
    parts = {}
    types = {}

    def put(path, kind, data, rels=()):
        parts[path] = data
        if kind:
            types[path] = kind
        if rels:
            base, name = path.rsplit("/", 1)
            parts[f"{base}/_rels/{name}.rels"] = relationships(rels)

    parts["_rels/.rels"] = relationships([("officeDocument", "ppt/presentation.xml")])
    layout_ids = {key: idx for idx, key in enumerate(LAYOUTS, 1)}
    slides_ids = "".join(f'<p:sldId id="{255 + idx}" r:id="rId{idx + 1}"/>'
                         for idx in range(1, len(slides) + 1))
    put("ppt/presentation.xml", "presentationml.presentation.main", xml_part(
        "presentation", '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/>'
        f'</p:sldMasterIdLst><p:sldIdLst>{slides_ids}</p:sldIdLst>'
        f'<p:sldSz cx="{W}" cy="{H}"/><p:notesSz cx="6858000" cy="9144000"/>'
    ), [("slideMaster", "slideMasters/slideMaster1.xml")]
        + [("slide", f"slides/slide{idx}.xml") for idx in range(1, len(slides) + 1)])

    master_layout_ids = "".join(f'<p:sldLayoutId id="{2147483648 + idx}" r:id="rId{idx}"/>'
                                 for idx in layout_ids.values())
    branding = rectangle(2, "Master accent", (0, 0, 13.3333333333, 0.12))
    put("ppt/slideMasters/slideMaster1.xml", "presentationml.slideMaster", xml_part(
        "sldMaster", common_slide(branding, "PPT Master") + f"<p:clrMap {COLOR_MAP}/>"
        f"<p:sldLayoutIdLst>{master_layout_ids}</p:sldLayoutIdLst>"
        "<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>"
    ), [("slideLayout", f"../slideLayouts/slideLayout{idx}.xml") for idx in layout_ids.values()]
        + [("theme", "../theme/theme1.xml")])
    put("ppt/theme/theme1.xml", "theme", theme())

    for key, (name, layout_type, fields) in LAYOUTS.items():
        idx = layout_ids[key]
        shapes = "".join(placeholder(field, pos) for pos, field in enumerate(fields))
        put(f"ppt/slideLayouts/slideLayout{idx}.xml", "presentationml.slideLayout", xml_part(
            "sldLayout", common_slide(shapes, name) + INHERIT_MAP,
            f' type="{layout_type}" preserve="1"'
        ), [("slideMaster", "../slideMasters/slideMaster1.xml")])

    for idx, slide in enumerate(slides, 1):
        layout = slide["layout"]
        shapes = "".join(placeholder(field, pos, slide[field[0]])
                         for pos, field in enumerate(LAYOUTS[layout][2]))
        put(f"ppt/slides/slide{idx}.xml", "presentationml.slide", xml_part(
            "sld", common_slide(shapes) + INHERIT_MAP
        ), [("slideLayout", f"../slideLayouts/slideLayout{layout_ids[layout]}.xml")])

    overrides = "".join(
        f'<Override PartName="/{path}" ContentType="application/vnd.openxmlformats-officedocument.{kind}+xml"/>'
        for path, kind in types.items()
    )
    parts["[Content_Types].xml"] = (
        f'<Types xmlns="{PKG}/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f'{overrides}</Types>'
    )
    return parts


def write_deck(path, slides):
    if path.suffix.lower() != ".pptx":
        raise ValueError("输出文件须使用 .pptx 后缀")
    parts = build_parts(slides)
    temporary = None
    try:
        with NamedTemporaryFile(dir=path.parent, suffix=".tmp", delete=False) as handle:
            temporary = Path(handle.name)
            with ZipFile(handle, "w", ZIP_DEFLATED) as archive:
                for name, data in parts.items():
                    archive.writestr(name, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + data)
        os.replace(temporary, path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="演示文稿 JSON")
    parser.add_argument("output", type=Path, help="输出 PowerPoint 文件")
    args = parser.parse_args()
    try:
        deck = json.loads(args.input.read_text(encoding="utf-8-sig"))
        write_deck(args.output, validate_deck(deck))
    except (OSError, ValueError) as error:
        parser.exit(2, f"错误：{error}\n")
    print(args.output)


if __name__ == "__main__":
    main()
