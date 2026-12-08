"""Generate the neutral Quick Answer icons (16/32/64/80 px PNG) with only the stdlib.

Design: slate-blue rounded square with three white "text lines" (the last one shorter),
i.e. a generic "written answer" glyph. No text, no logos.

Usage:  python addin/tools/make_icons.py
"""
import os
import struct
import zlib

BG = (47, 84, 130)       # slate blue
FG = (255, 255, 255)     # white lines
SIZES = (16, 32, 64, 80)
OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets")


def coverage(px, py, size):
    """Return (alpha_of_shape, is_line) for a pixel centre, with 4x4 supersampling."""
    radius = size * 0.2
    inside = 0
    line_hits = 0
    samples = 4
    for sy in range(samples):
        for sx in range(samples):
            x = px + (sx + 0.5) / samples
            y = py + (sy + 0.5) / samples
            # rounded-square test
            cx = min(max(x, radius), size - radius)
            cy = min(max(y, radius), size - radius)
            if (x - cx) ** 2 + (y - cy) ** 2 <= radius ** 2:
                inside += 1
                if in_line(x, y, size):
                    line_hits += 1
    total = samples * samples
    return inside / total, line_hits / total


def in_line(x, y, size):
    left = size * 0.22
    thickness = max(size * 0.1, 1.5)
    rows = (
        (size * 0.28, size * 0.78),
        (size * 0.46, size * 0.78),
        (size * 0.64, size * 0.58),
    )
    for top, right in rows:
        if left <= x <= right and top <= y <= top + thickness:
            return True
    return False


def make_png(size):
    raw = bytearray()
    for py in range(size):
        raw.append(0)  # filter type 0
        for px in range(size):
            a, line = coverage(px, py, size)
            if a == 0:
                raw.extend((0, 0, 0, 0))
                continue
            # blend line colour over background within the shape
            t = line / a if a else 0
            r = round(BG[0] * (1 - t) + FG[0] * t)
            g = round(BG[1] * (1 - t) + FG[1] * t)
            b = round(BG[2] * (1 - t) + FG[2] * t)
            raw.extend((r, g, b, round(255 * a)))

    def chunk(tag, data):
        c = struct.pack(">I", len(data)) + tag + data
        return c + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0)  # 8-bit RGBA
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr)
            + chunk(b"IDAT", zlib.compress(bytes(raw), 9)) + chunk(b"IEND", b""))


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    for s in SIZES:
        path = os.path.join(OUT_DIR, "icon-%d.png" % s)
        with open(path, "wb") as f:
            f.write(make_png(s))
        print("wrote", os.path.normpath(path))


if __name__ == "__main__":
    main()
