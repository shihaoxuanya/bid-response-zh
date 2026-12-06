"""Learn the typography of an ordinary body paragraph in its original Word template."""
from collections import Counter
from copy import deepcopy
import unicodedata

from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree


P_KEYS = ("adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
          "mirrorIndents", "jc", "textAlignment")
R_KEYS = ("rFonts", "snapToGrid", "sz", "szCs")
FONT_CHANNELS = (("ascii", "asciiTheme"), ("hAnsi", "hAnsiTheme"),
                 ("eastAsia", "eastAsiaTheme"), ("cs", "cstheme", "csTheme"))
INDENT_CHANNELS = (("left", "leftChars", "start", "startChars"),
                   ("right", "rightChars", "end", "endChars"),
                   ("firstLine", "firstLineChars", "hanging", "hangingChars"))
SPACING_CHANNELS = (("before", "beforeLines"), ("after", "afterLines"))
PROPERTY_CHANNELS = {"rFonts": FONT_CHANNELS, "ind": INDENT_CHANNELS, "spacing": SPACING_CHANNELS}
EMPHASIS = ("b", "bCs", "i", "iCs", "strike", "dstrike", "caps", "smallCaps",
            "u", "highlight", "vertAlign", "vanish", "em", "shd")
PAGE_FLAGS = {"keepNext": False, "keepLines": False, "pageBreakBefore": False, "widowControl": True}


def word(name):
    return qn("w:" + name)


def chain(style):
    parents = []
    seen = set()
    while style is not None and style.style_id not in seen:
        parents.append(style.element)
        seen.add(style.style_id)
        style = style.base_style
    return reversed(parents)


def properties(styles, style, part):
    defaults = styles.element.find(word("docDefaults"))
    if defaults is not None:
        default = defaults.find(word(part + "Default") + "/" + word(part))
        if default is not None:
            yield default
    for ancestor in chain(style):
        node = ancestor.find(word(part))
        if node is not None:
            yield node


def merge_values(values, node, keys):
    if node is None:
        return
    for name in keys:
        child = node.find(word(name))
        if child is None:
            continue
        attrs = values.setdefault(name, {})
        # E.g. direct first-line indentation replaces an inherited hanging indent;
        # a concrete Western face replaces a lower-level theme for that channel.
        for channel in PROPERTY_CHANNELS.get(name, ()):
            if any(word(k) in child.attrib for k in channel):
                for k in channel:
                    attrs.pop(word(k), None)
        attrs.update(child.attrib)


def values_for(layers, keys):
    values = {}
    for props in layers:
        merge_values(values, props, keys)
    return values


def visible_runs(paragraph):
    field_depth = 0
    for run in paragraph._p.iter(word("r")):
        if next(run.iterancestors(word("p")), None) is not paragraph._p:
            continue  # A text box has its own paragraphs.
        if any(next(run.iterancestors(word(tag)), None) is not None
               for tag in ("fldSimple", "del", "moveFrom")):
            continue
        markers = [e.get(word("fldCharType")) for e in run.findall(word("fldChar"))]
        if markers:
            field_depth = max(0, field_depth + markers.count("begin") - markers.count("end"))
            continue
        if not field_depth and run.find(word("t")) is not None:
            yield run


def emphasized(layers):
    for props in layers:
        if props is None:
            continue
        for tag in EMPHASIS:
            el = props.find(word(tag))
            if el is not None and el.get(word("val")) not in ("0", "false", "off", "none", "baseline"):
                return True
    return False


def representative_fonts(document, paragraph, inherited):
    groups = {}
    weights = {key: Counter() for key in ("any", "western", "eastAsia", "cs")}
    for run in visible_runs(paragraph):
        if next(run.iterancestors(word("hyperlink")), None) is not None:
            continue
        rp = run.find(word("rPr"))
        style_id = rp.find(word("rStyle")) if rp is not None else None
        layers = []
        if style_id is not None:
            character = document.styles.get_by_id(style_id.get(word("val")), WD_STYLE_TYPE.CHARACTER)
            layers.extend(s.find(word("rPr")) for s in chain(character))
        layers.append(rp)
        if emphasized(layers):
            continue
        text = "".join(t.text or "" for t in run.findall(word("t")))
        visible = [c for c in text if not c.isspace()]
        if visible:
            values = deepcopy(inherited)
            for props in layers:
                merge_values(values, props, R_KEYS)
            key = tuple((k, tuple(sorted(v.items()))) for k, v in sorted(values.items()))
            groups[key] = values
            weights["any"][key] += len(visible)
            for c in visible:
                if c.isalnum():
                    script = ("cs" if unicodedata.bidirectional(c) in ("R", "AL", "AN")
                              else "eastAsia" if unicodedata.east_asian_width(c) in ("W", "F") else "western")
                    weights[script][key] += 1
    if not groups:
        return deepcopy(inherited)
    common = groups[weights["any"].most_common(1)[0][0]]
    selected = deepcopy(common)
    for channel, script in zip(FONT_CHANNELS, ("western", "western", "eastAsia", "cs")):
        if not weights[script]:
            continue
        source = groups[weights[script].most_common(1)[0][0]]
        for k in channel:
            attr = word(k)
            if attr in source.get("rFonts", {}):
                selected.setdefault("rFonts", {})[attr] = source["rFonts"][attr]
            elif "rFonts" in selected:
                selected["rFonts"].pop(attr, None)
        if script == "cs" and "szCs" in source:
            selected["szCs"] = source["szCs"]
    return selected


def residual(layers, controlled):
    """Avoid reusing a matching-looking style with unrelated numbering, borders or emphasis."""
    excluded = {word(key) for key in controlled}
    values = {}
    for props in layers:
        for item in props:
            if item.tag not in excluded:
                values[item.tag] = etree.tostring(item, method="c14n", exclusive=True)
    return values


def build_profile(document, exemplar, overrides=None):
    """Return an existing or derived self-continuing ParagraphStyle in this document."""
    if exemplar.part is not document.part or not exemplar.text.strip():
        raise ValueError("正文参照须为当前文档正文内有文字的段落")
    base = exemplar.style
    styles = document.styles
    base_p = list(properties(styles, base, "pPr"))
    base_r = list(properties(styles, base, "rPr"))
    inherited_p = values_for(base_p, P_KEYS)
    inherited_r = values_for(base_r, R_KEYS)
    wanted_p = deepcopy(inherited_p)
    merge_values(wanted_p, exemplar._p.pPr, P_KEYS)
    wanted_r = representative_fonts(document, exemplar, inherited_r)
    if overrides is not None:
        ppr, rpr = overrides
        merge_values(wanted_p, ppr, P_KEYS)
        merge_values(wanted_r, rpr, R_KEYS)
    other_p, other_r = residual(base_p, P_KEYS), residual(base_r, R_KEYS)
    for candidate in [base, *styles]:
        if candidate.type != WD_STYLE_TYPE.PARAGRAPH or candidate.next_paragraph_style.style_id != candidate.style_id:
            continue
        if candidate.style_id != base.style_id and candidate.builtin and not candidate.style_id.startswith("BodyText"):
            continue
        p_layers = list(properties(styles, candidate, "pPr"))
        r_layers = list(properties(styles, candidate, "rPr"))
        if (values_for(p_layers, P_KEYS) == wanted_p and values_for(r_layers, R_KEYS) == wanted_r
                and residual(p_layers, P_KEYS) == other_p and residual(r_layers, R_KEYS) == other_r):
            return candidate
    name = "响应正文"
    index = 1
    while name in styles:
        index += 1
        name = f"响应正文 {index}"
    style = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = base
    style.next_paragraph_style = style
    style.quick_style = True
    for props, keys, wanted, inherited in (
        (style.element.get_or_add_pPr(), P_KEYS, wanted_p, inherited_p),
        (style.element.get_or_add_rPr(), R_KEYS, wanted_r, inherited_r),
    ):
        for key in keys:
            if key in wanted and wanted[key] != inherited.get(key):
                item = OxmlElement("w:" + key)
                item.attrib.update(wanted[key])
                props.append(item)
    return style


def remove_overrides(props, names):
    if props is not None:
        for key in names:
            for node in props.findall(word(key)):
                props.remove(node)


def pagination(styles, style):
    values = dict(PAGE_FLAGS)
    for props in properties(styles, style, "pPr"):
        for flag in values:
            item = props.find(word(flag))
            if item is not None:
                values[flag] = item.get(word("val")) not in ("0", "false", "off")
    return values


def character_overrides(styles, style_id, wanted):
    """Neutralize only a character style's competing font/size; retain its identity."""
    char = styles.get_by_id(style_id, WD_STYLE_TYPE.CHARACTER)
    got = deepcopy(wanted)
    for entry in chain(char):
        merge_values(got, entry.find(word("rPr")), R_KEYS)
    overrides = {}
    for key in R_KEYS:
        if got.get(key) == wanted.get(key):
            continue
        if key == "rFonts":
            fonts = wanted.get(key, {})
            channels = (*FONT_CHANNELS, ("hint",))
            local = {}
            for channel in channels:
                attrs = [word(k) for k in channel]
                target = {k: fonts[k] for k in attrs if k in fonts}
                actual = {k: got[key][k] for k in attrs if k in got[key]}
                if target != actual:
                    if not target:
                        raise ValueError(f"字符样式 {style_id} 指定了 {channel[0]}，参照正文未定义对应字体属性")
                    local.update(target)
            if local:
                overrides[key] = local
        elif key in wanted:
            overrides[key] = wanted[key]
        else:
            raise ValueError(f"字符样式 {style_id} 指定了 {key}，参照正文未定义对应属性")
    return overrides


def apply_profile(paragraph, style):
    """Apply typography only; retain paragraph structure, field results and inline semantics."""
    styles = paragraph.part.document.styles
    if styles.element is not style.element.getparent():
        raise ValueError("正文样式和目标段落须属于同一文档")
    previous = pagination(styles, paragraph.style)
    following = pagination(styles, style)
    wanted = values_for(properties(styles, style, "rPr"), R_KEYS)
    fixes = {}
    runs = list(visible_runs(paragraph))
    for run in runs:
        rp = run.find(word("rPr"))
        char = rp.find(word("rStyle")) if rp is not None else None
        if char is not None:
            key = char.get(word("val"))
            if key not in fixes:
                fixes[key] = character_overrides(styles, key, wanted)
    paragraph.style = style
    props = paragraph._p.get_or_add_pPr()
    # Preserve an inherited pagination exception while switching paragraph styles.
    for flag, value in previous.items():
        if value != following[flag] and props.find(word(flag)) is None:
            getattr(props, "get_or_add_" + flag)().val = value
    remove_overrides(props, P_KEYS)
    remove_overrides(props.find(word("rPr")), R_KEYS)
    for run in runs:
        rp = run.find(word("rPr"))
        remove_overrides(rp, R_KEYS)
        char = rp.find(word("rStyle")) if rp is not None else None
        if char is not None:
            for key, attrs in fixes[char.get(word("val"))].items():
                if key == "szCs":
                    item = OxmlElement("w:szCs")
                    rp.insert_element_before(item, "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd",
                                             "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:lang", "w:rPrChange")
                else:
                    item = getattr(rp, "get_or_add_" + key)()
                item.attrib.update(attrs)
    return paragraph
