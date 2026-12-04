# /// script
# requires-python = ">=3.10"
# dependencies = ["pillow>=10.1", "pywin32>=306; sys_platform == 'win32'"]
# ///
"""Capture a full visible Windows window or annotate an existing PNG."""

import argparse
import json
import math
import os
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont, ImageGrab

from win_gui_helper import (Parser, check_foreground, check_uncovered, is_maximized, select_window,
                            visible_bounds, windows_context)

RED = "#E52521"
STROKE = 5
RADIUS = 21


def capture(args):
    with windows_context() as (gui, user):
        if args.screen:
            if args.require_foreground:
                raise ValueError("--require-foreground needs a specific window.")
            return ImageGrab.grab(all_screens=True), None
        hwnd = select_window(gui, args.hwnd, args.title_contains, args.window_title)
        if not is_maximized(gui, hwnd) or gui.IsIconic(hwnd):
            raise ValueError("Maximize the application window before capture.")
        if args.require_foreground:
            check_foreground(gui, hwnd)
            check_uncovered(gui, hwnd)
        bounds = visible_bounds(gui, hwnd)
        left, top, width, height = (user.GetSystemMetrics(i) for i in (76, 77, 78, 79))
        x0, y0, x1, y1 = bounds
        if not (left <= x0 < x1 <= left + width and top <= y0 < y1 <= top + height):
            raise ValueError("The full visible window must fit within the virtual desktop.")
        raw = ImageGrab.grab(bbox=bounds, all_screens=True)
        if args.require_foreground:
            check_foreground(gui, hwnd)
            check_uncovered(gui, hwnd)
            if bounds != visible_bounds(gui, hwnd):
                raise ValueError("The target moved during capture.")
        return raw, hwnd


def badge_font():
    candidates = [Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts/arialbd.ttf",
                  Path("/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
                  "DejaVuSans-Bold.ttf",
                  Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")]
    for candidate in candidates:
        try:
            return ImageFont.truetype(str(candidate), 29)
        except OSError:
            continue
    return ImageFont.load_default(size=29)


def intersects(first, second):
    return (first[0] <= second[2] and second[0] <= first[2]
            and first[1] <= second[3] and second[1] <= first[3])


def badge_position(box, radius, size, excluded):
    left, top, right, bottom = box
    width, height = size
    if min(width, height) < 2 * radius + 1:
        raise ValueError("Badge does not fit inside the image.")
    distance = radius + 4
    clamp_x = min(max(left, radius), width - radius - 1)
    clamp_y = min(max(top, radius), height - radius - 1)
    candidates = [(left - distance, clamp_y), (clamp_x, top - distance),
                  (right + distance, clamp_y), (clamp_x, bottom + distance)]
    for x, y in candidates:
        bounds = (x - radius, y - radius, x + radius, y + radius)
        if (0 <= bounds[0] and 0 <= bounds[1] and bounds[2] < width
                and bounds[3] < height and not any(intersects(bounds, item) for item in excluded)):
            return x, y, bounds
    raise ValueError(f"No clear badge position near box {box}. Move the box or split the capture.")


def draw_arrow(draw, coords):
    x1, y1, x2, y2 = coords
    dx, dy = x2 - x1, y2 - y1
    length = math.hypot(dx, dy)
    if not length:
        raise ValueError("An arrow needs two distinct endpoints.")
    ux, uy = dx / length, dy / length
    head = min(20, length)
    bx, by = x2 - head * ux, y2 - head * uy
    spread = head * .45
    draw.line(coords, fill=RED, width=STROKE)
    draw.polygon([(x2, y2), (round(bx - spread * uy), round(by + spread * ux)),
                  (round(bx + spread * uy), round(by - spread * ux))], fill=RED)


def draw_annotations(source, boxes, arrows):
    result = source.convert("RGBA" if "A" in source.getbands() or "transparency" in source.info else "RGB")
    draw = ImageDraw.Draw(result)
    width, height = result.size
    excluded = [tuple(box[1:]) for box in boxes]
    numbers = set()
    for number, left, top, right, bottom in boxes:
        if number < 1 or number in numbers:
            raise ValueError("Box numbers must be positive and unique.")
        numbers.add(number)
        if not (0 <= left < right < width and 0 <= top < bottom < height):
            raise ValueError(f"Box {(left, top, right, bottom)} falls outside {result.size}.")
        draw.rectangle((left, top, right, bottom), outline=RED, width=STROKE)
    for x1, y1, x2, y2 in arrows:
        if not (0 <= x1 < width and 0 <= x2 < width and 0 <= y1 < height and 0 <= y2 < height):
            raise ValueError(f"Arrow {(x1, y1, x2, y2)} falls outside {result.size}.")
        draw_arrow(draw, (x1, y1, x2, y2))
    if boxes:
        font = badge_font()
    for number, *box in boxes:
        label = str(number)
        x0, y0, x1, y1 = draw.textbbox((0, 0), label, font=font)
        radius = max(RADIUS, math.ceil(math.hypot(x1 - x0, y1 - y0) / 2) + 4)
        x, y, bounds = badge_position(tuple(box), radius, result.size, excluded)
        excluded.append(bounds)
        draw.ellipse(bounds, fill=RED, outline="white", width=2)
        draw.text((x - (x0 + x1) / 2, y - (y0 + y1) / 2), label, fill="white", font=font)
    return result


def self_test():
    source = Image.new("RGB", (1280, 720), "#E9EDF4")
    result = draw_annotations(source, [(1, 140, 140, 540, 290), (2, 12, 360, 180, 605)],
                              [(550, 290, 665, 349)])
    red = (229, 37, 33)
    # Check the left badge, top-placement fallback, uninterrupted stroke and untouched field.
    if (result.size != source.size or result.getpixel((105, 140)) != red
            or result.getpixel((30, 325)) != red
            or any(result.getpixel((300, y)) != red for y in range(140, 145))
            or result.getpixel((300, 145)) != source.getpixel((300, 145))
            or result.getpixel((18, 380)) != source.getpixel((18, 380))
            or result.getpixel((1279, 719)) != source.getpixel((1279, 719))):
        raise ValueError("Annotation self-test failed.")
    return result


def add_annotations(parser):
    parser.add_argument("--box", nargs=5, type=int, action="append", default=[],
                        metavar=("N", "L", "T", "R", "B"))
    parser.add_argument("--arrow", nargs=4, type=int, action="append", default=[],
                        metavar=("X1", "Y1", "X2", "Y2"))


def distinct_paths(*paths):
    resolved = [path.resolve() for path in paths if path is not None]
    if len(resolved) != len(set(resolved)):
        raise ValueError("Input, raw, annotated and manifest paths must be distinct.")


def save_png(image, path):
    path.parent.mkdir(parents=True, exist_ok=True)
    image.save(path, "PNG")


def main():
    try:
        parser = Parser(description=__doc__)
        commands = parser.add_subparsers(dest="command", required=True)
        live = commands.add_parser("capture")
        selector = live.add_mutually_exclusive_group(required=True)
        selector.add_argument("--hwnd", type=lambda value: int(value, 0))
        selector.add_argument("--window-title")
        selector.add_argument("--title-contains")
        selector.add_argument("--screen", action="store_true")
        live.add_argument("--require-foreground", action="store_true")
        live.add_argument("--raw-output", type=Path, required=True)
        live.add_argument("--manifest-entry", type=Path)
        add_annotations(live)
        annotate = commands.add_parser("annotate")
        annotate.add_argument("--input", type=Path, required=True)
        add_annotations(annotate)
        test = commands.add_parser("self-test")
        for command in (live, annotate, test):
            command.add_argument("--output", type=Path, required=True)
        args = parser.parse_args()
        if args.command == "capture":
            distinct_paths(args.raw_output, args.output, args.manifest_entry)
            raw, hwnd = capture(args)
            result = draw_annotations(raw, args.box, args.arrow)
            save_png(raw, args.raw_output)
            if args.manifest_entry:
                args.manifest_entry.parent.mkdir(parents=True, exist_ok=True)

                def manifest_path(path):
                    try:
                        return Path(os.path.relpath(path, args.manifest_entry.parent)).as_posix()
                    except ValueError:
                        return path.resolve().as_posix()

                entry = dict(hwnd=hwnd, raw=manifest_path(args.raw_output),
                             annotated=manifest_path(args.output), width=raw.width,
                             height=raw.height, boxes=args.box, arrows=args.arrow)
        elif args.command == "annotate":
            distinct_paths(args.input, args.output)
            with Image.open(args.input) as image:
                if image.format != "PNG":
                    raise ValueError("--input must be a PNG.")
                result = draw_annotations(image, args.box, args.arrow)
        else:
            result = self_test()
        save_png(result, args.output)
        if args.command == "capture" and args.manifest_entry:
            args.manifest_entry.write_text(json.dumps(entry, ensure_ascii=False, indent=2) + "\n",
                                           encoding="utf-8")
        print(f"Saved {result.width} × {result.height} PNG → {args.output}")
        return 0
    except (Exception, AssertionError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
