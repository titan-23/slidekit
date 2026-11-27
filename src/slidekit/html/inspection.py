"""ブラウザーの計測記録（CSS ピクセル）から診断を作る。"""

from collections import defaultdict
import re

from ..validators import make_diagnostic
from .browser import page_height


def _outside(rect, bound, axis):
    length = "w" if axis == "x" else "h"
    return rect[axis] < bound[axis] - 1 or rect[axis] + rect[length] > bound[axis] + bound[length] + 1


def _contrast(css, background):
    if not css or not background:
        return None
    match = re.fullmatch(r"rgba?\(([\d.,\s]+)\)", css)
    if not match:
        return None
    values = [float(v) for v in match[1].split(",")]
    alpha = values[3] if len(values) == 4 else 1
    color = [a * alpha + b * (1 - alpha) for a, b in zip(values[:3], background)]

    def luminance(rgb):
        channels = [v / 255 for v in rgb]
        return sum(
            w * (v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4)
            for w, v in zip((0.2126, 0.7152, 0.0722), channels)
        )

    light, dark = sorted((luminance(color), luminance(background)), reverse=True)
    return (light + 0.05) / (dark + 0.05)


def diagnose(measurement, theme, locations, numbers):
    """保存済みの layout.json からも同じ診断を作れる。numbers は選択したページだけを含む。"""
    issues = []

    def report(code, message, item, **values):
        sid = item.get("section")
        if sid is not None and sid not in numbers:
            return
        eid = item.get("element") or sid
        location = locations.get(eid)
        if location:
            values["location"] = location
        issues.append(
            make_diagnostic(
                code,
                message,
                scope="html",
                slide_id=sid,
                slide_number=numbers.get(sid),
                element_id=eid,
                observations=values,
            )
        )

    body = measurement["page"]["body"]
    height = page_height(theme)
    for section in measurement.get("sections", ()):
        excess = max(
            section.get("scroll_height", 0) - section.get("client_height", 0),
            section.get("content_bottom", 0) - section.get("inner_bottom", 0),
        )
        if section.get("free") or excess <= 1:
            continue
        # 下端が最も低い識別子付きの要素を、直す箇所の手がかりとして示す。
        lowest = max(
            (e for e in measurement["elements"] if e.get("section") == section["id"] and e.get("id") != section["id"]),
            key=lambda e: e["rect"]["y"] + e["rect"]["h"],
            default=None,
        )
        report(
            "html_page_overflow",
            f"内容がページの高さを {excess:.0f} px 超えています",
            {"section": section["id"], "element": lowest.get("element") if lowest else None},
            excess_px=excess,
            page_height_px=section["rect"]["h"],
        )
    for item in measurement["elements"]:
        r = item["rect"]
        # ページの枠は本文の幅の外側に広がる（browser.py の PANEL_OUTSET）。枠そのものは対象にしない。
        panel = item["tag"] == "section" and item.get("id") is not None and item.get("id") == item.get("section")
        if not panel and not item["scroll"] and _outside(r, body, "x"):
            report("html_overflow", "本文の幅を超えています", item, rect=r, body=body)
        if item["tag"] in ("figure", "table", "pre", "svg", "img") and r["h"] > height + 1:
            report("html_print_split", "印刷用紙 1 枚に収まりません", item, height_px=r["h"], available_px=height)

    lines = defaultdict(list)
    for item in measurement["texts"]:
        size = item["size"]
        if not item.get("script") and size < theme["min_font_size_px"] - 0.01:
            report(
                "html_small_text",
                f"文字サイズが {size:.1f} px です",
                item,
                size_px=size,
                min_px=theme["min_font_size_px"],
            )
        for line in item["lines"]:
            r = line["rect"]
            if not item.get("scroll") and _outside(r, body, "x"):
                report("html_overflow", "文字が本文の幅を超えています", item, line=line, body=body)
            for clip in item["clips"]:
                if any(clip[a] and _outside(r, clip["rect"], a) for a in ("x", "y")):
                    report("html_text_clipped", "文字が表示範囲で切れています", item, line=line, clip=clip)
                    break
            threshold = 3 if size >= 24 or (size >= 56 / 3 and item["weight"] >= 700) else 4.5
            ratio = _contrast(item["color"], line.get("background"))
            if ratio is not None and ratio < threshold:
                report(
                    "html_low_contrast",
                    f"文字と背景のコントラスト比が {ratio:.2f} です",
                    item,
                    line=line,
                    color=item["color"],
                    ratio=ratio,
                    minimum=threshold,
                )
            lines[item["section"]].append((r, item, line["text"]))

    for group in lines.values():
        active = []
        for r, item, text in sorted(group, key=lambda entry: entry[0]["y"]):
            active = [v for v in active if v[0]["y"] + v[0]["h"] > r["y"] + 1]
            for other, owner, previous in active:
                if item["owner"] == owner["owner"]:
                    continue
                if item.get("formula") is not None and item.get("formula") == owner.get("formula"):
                    continue
                w = min(r["x"] + r["w"], other["x"] + other["w"]) - max(r["x"], other["x"])
                h = min(r["y"] + r["h"], other["y"] + other["h"]) - max(r["y"], other["y"])
                if w > 1 and h > max(1, 0.2 * min(r["h"], other["h"])):
                    report(
                        "html_text_overlap",
                        "別の要素の文字が重なっています",
                        item,
                        other_element=owner["element"],
                        other_location=locations.get(owner["element"]),
                        text=text,
                        other=previous,
                        intersection_px=[w, h],
                        rect=r,
                        other_rect=other,
                    )
            active.append((r, item, text))

    for event in measurement["assets"]:
        report("html_asset_failed", "素材を読み込めません", event, event=event)
    for event in measurement["errors"]:
        report("html_script_error", "JavaScript の実行に失敗しました", event, event=event)
    for event in measurement["external"]:
        report("html_external_request", "外部への通信を検出しました", event, event=event)
    for role, data in measurement["fonts"].items():
        if role not in theme["font_files"] and not data["available"] and data["candidates"] != [data["generic"]]:
            report(
                "html_font_unavailable",
                f"{role} の候補書体を確認できません",
                {},
                role=role,
                candidates=data["candidates"],
            )
    unchecked = defaultdict(list)
    for item in measurement["unchecked"]:
        unchecked[item["section"]].append(item)
    for sid, items in unchecked.items():
        kinds = "、".join(sorted({i["tag"] for i in items}))
        report("html_unchecked", f"目視で確認する範囲（{kinds}）", {"section": sid}, targets=items)
    return issues
