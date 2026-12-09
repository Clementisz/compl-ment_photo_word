import struct, zlib, sys

def png(path, w, h, pixel_fn):
    raw = b""
    for y in range(h):
        raw += b"\x00"
        for x in range(w):
            r, g, b, a = pixel_fn(x, y)
            raw += bytes((r, g, b, a))
    def chunk(tag, data):
        c = tag + data
        return struct.pack(">I", len(data)) + c + struct.pack(">I", zlib.crc32(c) & 0xFFFFFFFF)
    ihdr = struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0)
    data = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b"")
    with open(path, "wb") as f:
        f.write(data)

BG = (26, 79, 156, 255)
FG = (255, 255, 255, 255)
CLEAR = (0, 0, 0, 0)

def icon(x, y, w, h):
    s = w / 80.0
    fx, fy = x / s, y / s
    r = w * 0.16
    in_corner = True
    corners = [(r, r), (w - r, r), (r, h - r), (w - r, h - r)]
    for cx, cy in corners:
        if ((fx - cx) ** 2 + (fy - cy) ** 2) > r * r:
            if (fx < cx) == (fx < w / 2) and (fy < cy) == (fy < h / 2):
                in_corner = False
    if not in_corner and not (r <= fx <= w - r or r <= fy <= h - r):
        return CLEAR
    m = 14.0
    fx0, fy0, fx1, fy1 = m, m + 6, w - m, h - m - 2
    if fx0 <= fx <= fx1 and fy0 <= fy <= fy1:
        t = 4.0
        on_border = fx - fx0 < t or fx1 - fx < t or fy - fy0 < t or fy1 - fy < t
        if on_border:
            return FG
        dx = (fx - fx0) / (fx1 - fx0)
        dy = (fy - fy0) / (fy1 - fy0)
        if 0.14 < dx < 0.34 and dy > 0.60 - 0.28 * (1 - abs(dx - 0.24) / 0.10):
            return FG
        if dx >= 0.38 and dy > 1.0 - (dx - 0.38) * 1.1 - 0.02:
            return FG
        if 0.66 < dx < 0.82 and 0.18 < dy < 0.34:
            return FG
        return BG
    return CLEAR

for size, path in ((80, "/workspace/word-insert-photos/assets/icon-80.png"), (32, "/workspace/word-insert-photos/assets/icon-32.png"), (16, "/workspace/word-insert-photos/assets/icon-16.png")):
    png(path, size, size, lambda x, y, s=size: icon(x, y, s, s))
print("ok")
