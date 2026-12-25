"""Pictures on the terminal: two colored dots in every character cell."""

import struct
import zlib

BIG = 40 << 20          # dots; more is not worth the wait


def dots(data, w, h):
    """The picture as h rows of w (r, g, b, opaque) dots, or None if it cannot be read."""
    try:
        got = _png(data) if data[:4] == b"\x89PNG" else None
        size, rows = got if got else _pillow(data, w, h)
        if rows is None:
            return None
        W, H = size
        return [[rows(x * W // w, y * H // h) for x in range(w)] for y in range(h)]
    except (ValueError, IndexError, KeyError, struct.error, zlib.error, OSError):
        return None


def _pillow(data, w, h):
    """Other formats: with Pillow, if it is installed."""
    try:
        import io
        from PIL import Image
    except ImportError:
        return None, None
    im = Image.open(io.BytesIO(data))
    if im.size[0] * im.size[1] > BIG:
        return None, None
    im = im.convert("RGBA").resize((w, h))
    px = im.load()
    return (w, h), lambda x, y: px[x, y][:3] + (px[x, y][3] > 127,)


def _png(data):
    """((width, height), dot(x, y)) of an ordinary PNG."""
    at, packed, colors, clear = 8, [], b"", b""
    while at + 8 <= len(data):
        n, kind = struct.unpack(">I4s", data[at:at + 8])
        body = data[at + 8:at + 8 + n]
        at += n + 12
        if kind == b"IHDR":
            W, H, depth, color, _c, _f, laced = struct.unpack(">IIBBBBB", body)
        elif kind == b"PLTE":
            colors = body
        elif kind == b"tRNS":
            clear = body
        elif kind == b"IDAT":
            packed.append(body)
        elif kind == b"IEND":
            break
    if laced or W * H > BIG or not W or not H or depth not in (1, 2, 4, 8, 16):
        return None
    channels = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}[color]
    line = (W * channels * depth + 7) // 8
    step = max(1, channels * depth // 8)
    z = zlib.decompressobj()
    raw = z.decompress(b"".join(packed), (line + 1) * H)
    prev, rows = bytearray(line), []
    for y in range(H):
        kind = raw[y * (line + 1)]
        cur = bytearray(raw[y * (line + 1) + 1:(y + 1) * (line + 1)])
        if len(cur) < line:
            raise ValueError
        if kind == 1:
            for i in range(step, line):
                cur[i] = (cur[i] + cur[i - step]) & 255
        elif kind == 2:
            cur = bytearray((a + b) & 255 for a, b in zip(cur, prev))
        elif kind == 3:
            for i in range(line):
                cur[i] = (cur[i] + ((cur[i - step] if i >= step else 0) + prev[i]) // 2) & 255
        elif kind == 4:
            for i in range(line):
                a, b, c = (cur[i - step], prev[i], prev[i - step]) if i >= step else (0, prev[i], 0)
                p = a + b - c
                pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
                cur[i] = (cur[i] + (a if pa <= pb and pa <= pc else b if pb <= pc else c)) & 255
        rows.append(cur)
        prev = cur

    def dot(x, y):
        row = rows[y]
        if depth < 8:
            v = row[x * depth // 8] >> (8 - depth - x * depth % 8) & ((1 << depth) - 1)
            if color == 0:
                v = v * 255 // ((1 << depth) - 1)
                return v, v, v, True
            return tuple(colors[v * 3:v * 3 + 3]) + (v >= len(clear) or clear[v] > 127,)
        i = x * channels * depth // 8
        k = depth // 8
        if color == 3:
            v = row[i]
            return tuple(colors[v * 3:v * 3 + 3]) + (v >= len(clear) or clear[v] > 127,)
        if color in (0, 4):
            return row[i], row[i], row[i], color == 0 or row[i + k] > 127
        return row[i], row[i + k], row[i + 2 * k], color == 2 or row[i + 3 * k] > 127
    return (W, H), dot
