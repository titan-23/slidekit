"""等倍の画面画像をページごとに切り出し、同じ画素から背景色と一覧画像を求める。"""

import math
from pathlib import Path
import tempfile

from PIL import Image

from ..evidence import pixel_digest
from ..renderers import RendererError
from .browser import TILE_HEIGHT


def picture(image, directory, name):
    path = directory / name
    image.save(path)
    return {"path": path, "pixel_hash": pixel_digest(image.width, image.height, image.tobytes())}


def render(browser, index, measurement, numbers, directory, overview):
    page = measurement["page"]
    width = page["width"]
    height = max(1, math.ceil(page["document_height"]))
    stride = min(page["height"], TILE_HEIGHT)
    directory.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="slidekit-screen-") as tmp:
        tiles = []
        for y in range(0, height, stride):
            path = Path(tmp) / f"{y}.png"
            browser.run(
                index, ["--screenshot=" + browser.filename(path)], width, stride, f"?sk-states=all&sk-offset={y}"
            )
            with Image.open(path) as shot:
                if shot.width != width or shot.height < min(stride, height):
                    raise RendererError("ブラウザーの画像寸法が計測値と異なります")
                image = shot.crop((0, 0, width, min(height - y, stride))).convert("RGB")
                image.save(path)
            tiles.append((y, y + image.height, path))
        return crop_tiles(tiles, measurement, numbers, directory, overview)


def crop_tiles(tiles, measurement, numbers, directory, overview):
    width = measurement["page"]["width"]

    def crop(top, bottom):
        image = Image.new("RGB", (width, bottom - top), "white")
        for y, end, path in tiles:
            first, last = max(top, y), min(bottom, end)
            if first < last:
                with Image.open(path) as tile:
                    image.paste(tile.crop((0, first - y, width, last - y)), (0, first - top))
        return image

    pictures, contacts = {}, []
    selected_spans = []
    for section in measurement["sections"]:
        sid = section["id"]
        if sid not in numbers:
            continue
        rect = section["rect"]
        top = max(0, math.floor(rect["y"]))
        bottom = max(top + 1, math.ceil(rect["y"] + rect["h"]))
        selected_spans.append((top, bottom))
        image = crop(top, bottom)
        pictures[sid] = picture(image, directory, f"section-{numbers[sid]:03}.png")
    # 行の背景には、実際の画像の文字領域で最も多い色を使う。アンチエイリアスの中間色も原画像から読む。
    for y, end, path in tiles:
        with Image.open(path) as image:
            for item in measurement["texts"]:
                for line in item["lines"]:
                    r = line["rect"]
                    middle = r["y"] + r["h"] / 2
                    if not y <= middle < end:
                        continue
                    bounds = (
                        max(0, math.floor(r["x"])),
                        max(0, math.floor(r["y"] - y)),
                        min(width, math.ceil(r["x"] + r["w"])),
                        min(image.height, math.ceil(r["y"] + r["h"] - y)),
                    )
                    if bounds[0] < bounds[2] and bounds[1] < bounds[3]:
                        patch = image.crop(bounds)
                        colors = patch.getcolors(patch.width * patch.height)
                        line["background"] = list(max(colors)[1])
    if overview:
        if len(selected_spans) == len(measurement["sections"]):
            spans = [(0, tiles[-1][1])]
        else:
            spans = selected_spans
        # 全体の場合は表紙とページの間の余白も含める。一部の場合は選んだページを順に並べる。
        pieces = []
        used = 0
        for start, stop in spans:
            while start < stop:
                height = min(TILE_HEIGHT - used, stop - start)
                pieces.append(crop(start, start + height))
                start += height
                used += height
                if used == TILE_HEIGHT or (start == stop and stop == spans[-1][1]):
                    image = Image.new("RGB", (width, used))
                    top = 0
                    for piece in pieces:
                        image.paste(piece, (0, top))
                        top += piece.height
                    scale = min(1, 480 / width)
                    image = image.resize((round(width * scale), max(1, round(used * scale))), Image.Resampling.LANCZOS)
                    contacts.append(picture(image, directory, f"contact-{len(contacts)+1:03}.png"))
                    pieces = []
                    used = 0
    return pictures, contacts
