"""読者の PC の書体を選ぶ CSS と、テーマが指定した用途のフォントとライセンス。"""

from collections import defaultdict
from io import BytesIO
from pathlib import Path
from struct import error as StructError
from unicodedata import category

from fontTools import subset
from fontTools.ttLib import TTFont, TTLibError
from tinycss2.serializer import serialize_string_value

_GENERIC = set(
    "serif sans-serif monospace cursive fantasy system-ui ui-serif ui-sans-serif ui-monospace ui-rounded math emoji fangsong".split()
)


def stack(theme, family):
    names = theme["fonts"][family]
    values = [name if name.lower() in _GENERIC else f'"{serialize_string_value(name)}"' for name in names]
    if family in theme["font_files"]:
        values.insert(0, f'"slidekit-{family}"')
    return ", ".join(values)


def _subset(font, needed, family, weight):
    options = subset.Options()
    options.name_IDs = ["*"]
    options.name_languages = ["*"]
    options.name_legacy = True
    options.drop_tables.append("FFTM")
    subsetter = subset.Subsetter(options=options)
    subsetter.populate(unicodes=map(ord, needed))
    subsetter.subset(font)

    # 変更した書体の識別名を置き換え、著作権やライセンスの記録は原文のまま残す。
    name = f"slidekit-{family}"
    style = weight.title()
    full = f"{name} {style}"
    postscript = f"{name}-{style}"
    names = {
        1: name,
        2: style,
        3: postscript,
        4: full,
        6: postscript,
        16: name,
        17: style,
        18: full,
        21: name,
        22: style,
        25: name,
    }
    table = font["name"]
    for record in table.names:
        if record.nameID in names:
            table.setName(names[record.nameID], record.nameID, record.platformID, record.platEncID, record.langID)
    if "CFF " in font:
        cff = font["CFF "].cff
        cff.fontNames[0] = postscript
        cff.topDictIndex[0].FamilyName = name
        cff.topDictIndex[0].FullName = full
    font.flavor = "woff"
    output = BytesIO()
    font.save(output)
    return output.getvalue()


def bundle(project, usage, files, report):
    theme = project.theme["html"]
    base = Path(project.config["theme"]).parent
    css = []
    for family, spec in theme["font_files"].items():
        try:
            source = project.resolve_input(base / spec["license"])
            files[f"assets/fonts/{family}-license{source.suffix}"] = source.read_bytes()
        except (OSError, ValueError) as error:
            report("html_font_missing", f"{family} のライセンスを読み込めません: {error}")
            continue
        for weight in ("regular", "bold"):
            if weight not in spec:
                continue
            targets = defaultdict(set)
            for (used_family, bold, section, element), chars in usage.items():
                used_weight = "bold" if bold and "bold" in spec else "regular"
                if used_family == family and used_weight == weight:
                    targets[section, element].update(chars)
            try:
                source = project.resolve_input(base / spec[weight])
                with TTFont(source, recalcTimestamp=False) as font:
                    cmap = font.getBestCmap() or {}
                    for (section, element), chars in targets.items():
                        missing = sorted(
                            c for c in chars if ord(c) not in cmap and not c.isspace() and category(c) != "Cf"
                        )
                        if missing:
                            report(
                                "html_missing_glyph",
                                f"{family}.{weight} にない文字: {''.join(missing)}",
                                section,
                                element,
                                characters=missing,
                                family=family,
                                weight=weight,
                            )
                    if theme["subset_fonts"] and family != "math":
                        data = _subset(font, set().union(*targets.values()), family, weight)
                        extension = "woff"
                    else:
                        data = source.read_bytes()
                        extension = font.flavor or ("otf" if font.sfntVersion == "OTTO" else "ttf")
                path = f"fonts/{family}-{weight}.{extension}"
                files["assets/" + path] = data
                css_weight = "700" if weight == "bold" else "400"
                css.append(f'@font-face{{font-family:"slidekit-{family}";src:url("{path}");font-weight:{css_weight}}}')
            except (ValueError, OSError, TTLibError, StructError, EOFError, KeyError) as error:
                report("html_font_missing", f"{family}.{weight} のフォントを読み込めません: {error}")
    return "\n".join(css)
