"""Fast parallel keyframe extractor and auto-wrapping Chinese+English chart annotator."""
import argparse
import concurrent.futures
import json
import math
import os
import subprocess
import time
import imageio_ffmpeg
from PIL import Image, ImageDraw, ImageFont

FONT_BOLD = r"C:\Windows\Fonts\msyhbd.ttc"
FONT_REG = r"C:\Windows\Fonts\msyh.ttc"


def parse_ts_to_sec(ts: str) -> float:
    parts = [float(p) for p in ts.split(":")]
    if len(parts) == 2:
        return parts[0] * 60 + parts[1]
    if len(parts) == 3:
        return parts[0] * 3600 + parts[1] * 60 + parts[2]
    return parts[0]


def fmt_sec(sec: float) -> str:
    sec = max(0.0, sec)
    h = int(sec // 3600)
    m = int((sec % 3600) // 60)
    s = sec % 60
    return f"{h:02d}:{m:02d}:{s:05.2f}"


def extract_one(ffmpeg: str, video: str, ts_str: str, out_path: str, crop=None):
    cmd = [ffmpeg, "-y", "-ss", ts_str, "-i", video, "-frames:v", "1", "-q:v", "2", out_path]
    p = subprocess.run(cmd, capture_output=True, text=True)
    if p.returncode != 0:
        raise RuntimeError(f"ffmpeg failed for {out_path}: {p.stderr[-300:]}")
    if crop:
        im = Image.open(out_path)
        im.crop(tuple(crop)).save(out_path)
    return out_path, os.path.getsize(out_path)


def cmd_extract(spec_path: str):
    t0 = time.perf_counter()
    with open(spec_path, "r", encoding="utf-8") as f:
        spec = json.load(f)
    ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()
    video = spec["video"]
    out_dir = spec["out_dir"]
    os.makedirs(out_dir, exist_ok=True)

    tasks = []
    for item in spec["shots"]:
        base_sec = parse_ts_to_sec(item["ts"])
        spread = item.get("spread", [])
        if spread:
            stem, ext = os.path.splitext(item["name"])
            for offset in spread:
                tag = f"p{offset}" if offset >= 0 else f"m{abs(offset)}"
                out_path = os.path.join(out_dir, f"{stem}_{tag}{ext}")
                tasks.append((fmt_sec(base_sec + offset), out_path, item.get("crop")))
        else:
            out_path = os.path.join(out_dir, item["name"])
            tasks.append((fmt_sec(base_sec), out_path, item.get("crop")))

    with concurrent.futures.ThreadPoolExecutor(max_workers=min(8, len(tasks) or 1)) as pool:
        futs = [pool.submit(extract_one, ffmpeg, video, ts, p, c) for ts, p, c in tasks]
        for fut in concurrent.futures.as_completed(futs):
            path, size = fut.result()
            print(f"OK: {os.path.basename(path)} ({size // 1024} KB)")

    # Optional: build a compact contact sheet of all extracted frames for quick inspection
    if spec.get("contact_sheet"):
        cols = spec.get("sheet_cols", 3)
        tw, th = 640, 360
        ordered = [p for _, p, _ in tasks]
        rows = math.ceil(len(ordered) / cols)
        sheet = Image.new("RGB", (cols * tw, rows * th), (240, 244, 248))
        draw = ImageDraw.Draw(sheet)
        font = ImageFont.truetype(FONT_BOLD, 18)
        for idx, p in enumerate(ordered):
            im = Image.open(p).resize((tw, th), Image.Resampling.LANCZOS)
            r, c = divmod(idx, cols)
            sheet.paste(im, (c * tw, r * th))
            label = f"{os.path.basename(p)} [{tasks[idx][0]}]"
            draw.rectangle([c * tw + 6, r * th + 6, c * tw + 6 + int(font.getlength(label)) + 16, r * th + 34], fill=(22, 42, 74))
            draw.text((c * tw + 14, r * th + 9), label, fill=(255, 235, 120), font=font)
        sheet.save(spec["contact_sheet"], quality=88)
        print(f"SHEET: {spec['contact_sheet']}")

    print(f"Extracted {len(tasks)} frames in {time.perf_counter() - t0:.2f}s")


def wrap_text(text: str, font: ImageFont.FreeTypeFont, max_width: int) -> list[str]:
    """Wrap CJK + Latin text accurately using pixel width so cards never overflow."""
    lines = []
    for raw_line in text.split("\n"):
        cur = ""
        for ch in raw_line:
            test = cur + ch
            if font.getlength(test) <= max_width:
                cur = test
            else:
                if cur:
                    lines.append(cur)
                cur = ch
        if cur:
            lines.append(cur)
    return lines


def draw_arrow(draw: ImageDraw.ImageDraw, start, end, color, width=3):
    draw.line([start, end], fill=color, width=width)
    angle = math.atan2(end[1] - start[1], end[0] - start[0])
    head_len = 12
    p1 = (end[0] + head_len * math.cos(angle + math.pi * 0.82), end[1] + head_len * math.sin(angle + math.pi * 0.82))
    p2 = (end[0] + head_len * math.cos(angle - math.pi * 0.82), end[1] + head_len * math.sin(angle - math.pi * 0.82))
    draw.polygon([end, p1, p2], fill=color)


def hex_to_rgb(h: str) -> tuple[int, int, int]:
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def cmd_annotate(spec_path: str):
    t0 = time.perf_counter()
    with open(spec_path, "r", encoding="utf-8") as f:
        spec = json.load(f)

    f_title = ImageFont.truetype(FONT_BOLD, 24)
    f_label = ImageFont.truetype(FONT_BOLD, 18)
    f_sub = ImageFont.truetype(FONT_REG, 15)

    for diag in spec["diagrams"]:
        im = Image.open(diag["src"])
        if diag.get("crop"):
            im = im.crop(tuple(diag["crop"]))
        scale = float(diag.get("scale", 1.0))
        cw, ch = int(im.width * scale), int(im.height * scale)
        if scale != 1.0:
            im = im.resize((cw, ch), Image.Resampling.LANCZOS)

        panel_w = int(diag.get("panel_width", 460))
        top_pad = 58
        card_x = 18
        card_w = panel_w - 36
        text_max_w = card_w - 30

        # Precompute card heights for automatic spacing
        cards = diag["cards"]
        rendered_cards = []
        for card in cards:
            desc_lines = wrap_text(card["desc"], f_sub, text_max_w)
            card_h = 44 + len(desc_lines) * 22 + 10
            rendered_cards.append((card, desc_lines, card_h))

        total_cards_h = sum(h for _, _, h in rendered_cards) + max(0, len(rendered_cards) - 1) * 16
        canvas_h = max(top_pad + ch + 20, top_pad + total_cards_h + 30)
        canvas_w = panel_w + cw + 20

        canvas = Image.new("RGB", (canvas_w, canvas_h), (255, 255, 255))
        canvas.paste(im, (panel_w, top_pad))
        d = ImageDraw.Draw(canvas)

        # Header
        d.rectangle([0, 0, canvas_w, 46], fill=(22, 42, 74))
        d.text((20, 9), diag["title"], fill=(255, 255, 255), font=f_title)
        d.rectangle([panel_w, top_pad, panel_w + cw, top_pad + ch], outline=(200, 208, 220), width=2)

        def map_pt(pt):
            return (int(panel_w + pt[0] * scale), int(top_pad + pt[1] * scale))

        # Optional dashed helper lines on chart
        for dl in diag.get("dashed_lines", []):
            col = hex_to_rgb(dl["color"])
            p1, p2 = map_pt(dl["start"]), map_pt(dl["end"])
            steps = max(1, int(math.hypot(p2[0] - p1[0], p2[1] - p1[1]) / 10))
            for i in range(0, steps, 2):
                t1, t2 = i / steps, min(1.0, (i + 1) / steps)
                a = (p1[0] + (p2[0] - p1[0]) * t1, p1[1] + (p2[1] - p1[1]) * t1)
                b = (p1[0] + (p2[0] - p1[0]) * t2, p1[1] + (p2[1] - p1[1]) * t2)
                d.line([a, b], fill=col, width=2)

        # Distribute cards vertically across available height
        avail_h = canvas_h - top_pad - 24
        gap = max(14, (avail_h - sum(h for _, _, h in rendered_cards)) // max(1, len(rendered_cards)))
        cur_y = top_pad + 10
        for card, desc_lines, card_h in rendered_cards:
            by = int(card.get("y", cur_y))
            col = hex_to_rgb(card["color"])
            d.rounded_rectangle([card_x, by, card_x + card_w, by + card_h], radius=8, fill=(248, 250, 252), outline=col, width=2)
            d.rectangle([card_x, by, card_x + 8, by + card_h], fill=col)
            d.text((card_x + 18, by + 10), card["title"], fill=col, font=f_label)
            for li, ltxt in enumerate(desc_lines):
                d.text((card_x + 18, by + 39 + li * 22), ltxt, fill=(45, 55, 72), font=f_sub)
            if card.get("target"):
                draw_arrow(d, (card_x + card_w, by + card_h // 2), map_pt(card["target"]), col, width=3)
            cur_y = by + card_h + gap

        os.makedirs(os.path.dirname(diag["out"]), exist_ok=True)
        canvas.save(diag["out"])
        print(f"ANNOTATED: {diag['out']} ({canvas_w}x{canvas_h})")

    print(f"Rendered {len(spec['diagrams'])} annotated diagrams in {time.perf_counter() - t0:.2f}s")


def main():
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="cmd", required=True)
    p1 = sub.add_parser("extract")
    p1.add_argument("spec")
    p2 = sub.add_parser("annotate")
    p2.add_argument("spec")
    args = parser.parse_args()
    if args.cmd == "extract":
        cmd_extract(args.spec)
    elif args.cmd == "annotate":
        cmd_annotate(args.spec)


if __name__ == "__main__":
    main()
