"""Charts drawn with characters, and as SVG for export.

On the screen every series has its own color and its own filling or marker, so a chart can be read
without colors, printed and pasted into a text. Only characters of the CP437 set are used.
"""

import html
import math

from ded.i18n import _
from ded.textutil import display_width

from .numfmt import show
from .widgets import pad

# colors of the series on the screen, in a fixed order (names from sheet.COLORS)
SLOTS = ["blue", "yellow", "cyan", "magenta", "green", "red", "gray", "white"]
FILLS = "█▓▒░█▓▒░"
MARKS = "■♦•○▲▼◊□"
HEX = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
TEXT, MUTED = None, -1          # besides the numbers of series


def kind_names():
    return {"column": _("Columns"), "bar": _("Bars"), "line": _("Lines"), "area": _("Areas"), "pie": _("Shares (pie)")}


def ticks(lo, hi, n):
    """Round numbers that cover lo..hi, at most n steps."""
    if lo == hi:
        lo, hi = min(lo, 0), max(hi, 0)
        if lo == hi:
            hi = 1
    raw = (hi - lo) / max(1, n)
    power = 10 ** math.floor(math.log10(raw))
    step = next(m * power for m in (1, 2, 2.5, 5, 10, 20) if m * power >= raw * 0.9999)
    first, last = math.floor(lo / step + 1e-9), math.ceil(hi / step - 1e-9)
    return [float("%.12g" % (i * step)) for i in range(first, last + 1)]


def label(v):
    """A short number for an axis or a bar."""
    for size, name in ((1e12, _("T")), (1e9, _("B")), (1e6, _("M")), (1e4, _("K"))):
        if abs(v) >= size:
            size = 1e3 if size == 1e4 else size
            return show(float("%.4g" % (v / size)))[0] + name
    return show(float("%.6g" % v), None, 9)[0]


class Canvas:
    def __init__(self, w, h):
        self.w, self.h = w, h
        self.rows = [[(" ", TEXT)] * w for _i in range(h)]

    def put(self, y, x, text, slot=TEXT):
        for ch in text:
            if 0 <= y < self.h and 0 <= x < self.w:
                self.rows[y][x] = (ch, slot)
            wide = display_width(ch)
            if wide == 2 and 0 <= y < self.h and x + 1 < self.w:
                self.rows[y][x + 1] = ("", slot)
            x += max(1, wide)

    def segments(self):
        """For drawing: [[(text, slot), ...] for each line]."""
        out = []
        for row in self.rows:
            line = []
            for ch, slot in row:
                if line and line[-1][1] == slot:
                    line[-1][0].append(ch)
                else:
                    line.append([[ch], slot])
            out.append([("".join(t), s) for t, s in line])
        return out

    def text(self):
        return "\n".join("".join(ch for ch, _s in row).rstrip() for row in self.rows)


def draw(kind, title, cats, series, w, h):
    """A Canvas with the chart. series: [(name, [number or None])]."""
    cv = Canvas(w, h)
    top = 0
    if title:
        cv.put(0, max(0, (w - display_width(title)) // 2), title)
        top = 1
    vals = [v for _n, s in series for v in s if v is not None]
    if not vals:
        cv.put(h // 2, 2, _("There are no numbers to show"))
        return cv
    if kind == "pie":
        _shares(cv, top, cats, series[0])
        return cv
    series = series[:len(SLOTS)]
    marks = MARKS if kind == "line" else FILLS
    if len(series) > 1:
        x = 1
        for i, (name, _v) in enumerate(series):
            name = pad(name, min(display_width(name), 24))
            if x + display_width(name) + 4 > w and x > 1:
                break
            cv.put(top, x, marks[i], i)
            cv.put(top, x + 2, name)
            x += display_width(name) + 4
        top += 1
    if kind == "bar":
        _bars(cv, top, cats, series, vals)
    else:
        _plot(cv, top, kind, cats, series, vals)
    return cv


def _bars(cv, top, cats, series, vals):
    room = cv.h - top
    per = len(series)
    gap = 1 if len(cats) * (per + 1) - 1 <= room else 0
    shown = max(1, min(len(cats), (room + gap) // (per + gap)))
    lw = min(max(display_width(c) for c in cats[:shown]), max(6, cv.w // 3))
    lo, hi = min(0, min(vals)), max(0, max(vals))
    space = max(4, cv.w - lw - 3 - max(len(label(v)) for v in vals) * (2 if lo < 0 else 1) - 1)
    unit = space / ((hi - lo) or 1)
    zero = lw + 2 + int(round(-lo * unit)) + (max(len(label(v)) for v in vals) + 1 if lo < 0 else 0)
    y = top
    for i in range(shown):
        for k, (_n, v) in enumerate(series):
            if k == 0:
                cv.put(y, 0, pad(cats[i], lw))
            cv.put(y, zero - 1, "│", MUTED)
            x = v[i] if i < len(v) else None
            if x is not None:
                half = int(round(abs(x) * unit * 2))
                body = FILLS[k] * (half // 2) + ("▌" if half % 2 and x > 0 and FILLS[k] == "█" else "")
                if x >= 0:
                    cv.put(y, zero, body, k)
                    cv.put(y, zero + len(body) + (1 if body else 0), label(x))
                else:
                    cv.put(y, zero - 1 - len(body), body, k)
                    cv.put(y, zero - 2 - len(body) - len(label(x)), label(x))
            y += 1
        y += gap
    if shown < len(cats):
        cv.put(cv.h - 1, 0, pad(_("... and %d more") % (len(cats) - shown), cv.w), MUTED)


def _shares(cv, top, cats, one):
    """Shares of a whole. A round pie cannot be read in a terminal, bars can."""
    pairs = [(c, v) for c, v in zip(cats, one[1]) if v is not None and v > 0]
    total = math.fsum(v for _c, v in pairs)
    if not total:
        cv.put(cv.h // 2, 2, _("Shares need numbers above zero"))
        return
    room = cv.h - top
    if len(pairs) > room:
        rest = math.fsum(v for _c, v in pairs[room - 1:])
        pairs = pairs[:room - 1] + [(_("Other"), rest)]
    gap = 1 if len(pairs) * 2 - 1 <= room else 0
    lw = min(max(display_width(c) for c, _v in pairs), max(6, cv.w // 3))
    space = cv.w - lw - 18
    y = top
    for i, (c, v) in enumerate(pairs):
        n = max(1, int(round(v / total * space)))
        slot = i % len(SLOTS)
        cv.put(y, 0, pad(c, lw))
        cv.put(y, lw + 1, "█" * n, slot)
        cv.put(y, lw + 1 + n, "░" * (space - n), MUTED)
        cv.put(y, lw + 2 + space, show(v / total, "0.0%")[0].rjust(6) + "  " + label(v))
        y += 1 + gap


def _plot(cv, top, kind, cats, series, vals):
    lo, hi = min(vals), max(vals)
    if kind != "line" or lo > 0 and lo < hi * 0.6:
        lo = min(0, lo)                 # columns always grow from zero
    hi = max(0, hi) if kind != "line" else hi
    height = cv.h - top - 2             # below: the axis and the names
    if height < 3:
        cv.put(top, 0, _("Window too small"))
        return
    marks = ticks(lo, hi, max(2, min(height // 2, 6)))
    lo, hi = marks[0], marks[-1]
    lw = max(len(label(t)) for t in marks)
    x0 = lw + 2
    width = cv.w - x0 - 1
    base = top + height

    def row(v):
        """Half lines above the bottom."""
        return (v - lo) / (hi - lo) * height * 2
    for t in marks:
        y = base - int(round(row(t) / 2))
        y = min(max(y, top), base)
        cv.put(y, 0, label(t).rjust(lw))
        cv.put(y, lw + 1, "┤", MUTED)
        cv.put(y, x0, "─" * width, MUTED)
    for y in range(top, base + 1):
        if cv.rows[y][lw + 1][0] == " ":
            cv.put(y, lw + 1, "│", MUTED)
    n = len(cats)
    if kind == "column":
        centers = _columns(cv, x0, width, base, row, n, series, lo)
    else:
        centers = _lines(cv, kind, x0, width, base, row, n, series)
    # names of the points: all that fit without touching
    end = -1
    y = base + 1
    step = max(1, math.ceil(n / max(1, len(centers))))
    slot = (centers[1] - centers[0]) if len(centers) > 1 else width
    longest = max([display_width(c) for c in cats] or [1])
    every = max(1, math.ceil((min(longest, 12) + 1) / max(slot, 0.01)))
    for i in range(0, len(centers), every):
        name = cats[i * step]
        name = pad(name, min(display_width(name), max(int(slot * every) - 1, 1)))
        x = int(centers[i]) - display_width(name) // 2
        x = max(0, min(x, cv.w - display_width(name)))
        if x > end:
            cv.put(y, x, name)
            end = x + display_width(name)


def _columns(cv, x0, width, base, row, n, series, lo):
    per = len(series)
    slot = width / n
    bar = max(1, int((slot - 1) / per))
    if slot < per:                      # more columns than places: join neighbours
        return _lines(cv, "area", x0, width, base, row, n, series)
    bar = min(bar, 12)
    zero = int(round(row(0)))
    centers = []
    for i in range(n):
        mid = x0 + slot * i + slot / 2
        left = int(mid - bar * per / 2)
        centers.append(mid)
        for k, (_n, v) in enumerate(series):
            x = v[i] if i < len(v) else None
            if x is None:
                continue
            a, b = sorted((zero, int(round(row(x)))))
            if a == b and x:
                b += 1
            for half in range(a // 2, (b + 1) // 2):
                low, high = a <= half * 2, b >= half * 2 + 2
                ch = FILLS[k] if low and high else "▄" if low else "▀"
                gap = 1 if bar > 2 and per > 1 else 0
                cv.put(base - 1 - half, left + k * bar, ch * (bar - gap), k)
    return centers


def _lines(cv, kind, x0, width, base, row, n, series):
    slot = width / max(n, 1)
    centers = [x0 + slot * i + slot / 2 for i in range(n)]
    order = list(enumerate(series))
    if kind == "area":
        order.sort(key=lambda p: -math.fsum(abs(v) for v in p[1][1] if v is not None))
    for k, (_n, v) in order:
        pts = [(centers[i], x) for i, x in enumerate(v[:n]) if x is not None]
        for (xa, a), (xb, b) in zip(pts, pts[1:]):
            for x in range(int(xa), int(xb) + 1):
                t = (x - xa) / (xb - xa) if xb > xa else 0
                h = row(a + (b - a) * min(max(t, 0), 1))
                y = base - int(round(h / 2))
                if kind == "area":
                    for yy in range(max(y, 0), base):
                        cv.put(yy, x, FILLS[k], k)
                else:
                    cv.put(y, x, "·", k)
        if kind == "line":
            for x, val in pts:
                cv.put(base - int(round(row(val) / 2)), int(x), MARKS[k], k)
    return centers


# ---------------------------------------------------------------- SVG
def to_svg(chart, cats, series, w=720, h=360):
    """The chart as a picture for HTML. Every mark has a tooltip."""
    series = series[:len(HEX)]
    vals = [v for _n, s in series for v in s if v is not None]
    out = ['<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 %d %d" width="%d" height="%d" role="img" '
           'font-family="Calibri,Arial,sans-serif" font-size="12" fill="#191919">'
           '<rect width="100%%" height="100%%" fill="#ffffff"/>' % (w, h, w, h)]
    esc = html.escape
    out.append('<text x="%d" y="22" font-size="16" text-anchor="middle">%s</text>' % (w / 2, esc(chart.title)))
    if not vals:
        return "".join(out) + "</svg>"

    def tip(name, cat, v):
        return "<title>%s</title>" % esc(" · ".join(p for p in (name, cat, show(v)[0]) if p))
    if chart.kind == "pie":
        pairs = [(c, v) for c, v in zip(cats, series[0][1]) if v is not None and v > 0]
        if len(pairs) > 8:
            pairs = pairs[:7] + [(_("Other"), math.fsum(v for _c, v in pairs[7:]))]
        total = math.fsum(v for _c, v in pairs) or 1
        a, cx, cy, r = -math.pi / 2, 190, h / 2 + 12, min(h / 2 - 40, 150)
        for i, (c, v) in enumerate(pairs):
            b = a + v / total * 2 * math.pi
            if len(pairs) == 1:
                out.append('<circle cx="%g" cy="%g" r="%g" fill="%s">%s</circle>' % (cx, cy, r, HEX[0], tip("", c, v)))
            else:
                out.append('<path d="M%g %gL%.2f %.2fA%g %g 0 %d 1 %.2f %.2fZ" fill="%s" stroke="#ffffff" '
                           'stroke-width="2">%s</path>' % (
                               cx, cy, cx + r * math.cos(a), cy + r * math.sin(a), r, r, b - a > math.pi,
                               cx + r * math.cos(b), cy + r * math.sin(b), HEX[i], tip("", c, v)))
            a = b
            y = 60 + i * 24
            out.append('<rect x="400" y="%d" width="12" height="12" rx="2" fill="%s"/><text x="420" y="%d">%s - %s'
                       '</text>' % (y, HEX[i], y + 11, esc(c), esc(show(v / total, "0.0%")[0])))
        return "".join(out) + "</svg>"
    x = 60
    if len(series) > 1:
        for i, (name, _v) in enumerate(series):
            out.append('<rect x="%d" y="34" width="12" height="12" rx="2" fill="%s"/><text x="%d" y="44">%s</text>'
                       % (x, HEX[i], x + 17, esc(name)))
            x += 34 + 7 * len(name)
    lo, hi = min(0, min(vals)), max(0, max(vals))
    if chart.kind == "line" and min(vals) > 0.6 * max(vals):
        lo = min(vals)
    marks = ticks(lo, hi, 5)
    lo, hi = marks[0], marks[-1]
    flat = chart.kind == "bar"
    left = 20 + (min(180, 7 * max(len(c) for c in cats)) if flat else 7 * max(len(label(t)) for t in marks))
    top, right, bottom = 60, w - 40, h - 36
    n = len(cats)

    def pos(v):
        t = (v - lo) / (hi - lo)
        return left + t * (right - left) if flat else bottom - t * (bottom - top)
    for t in marks:
        p = pos(t)
        if flat:
            out.append('<line x1="%.1f" y1="%d" x2="%.1f" y2="%d" stroke="#e4e4e4"/><text x="%.1f" y="%d" fill="#666666" '
                       'text-anchor="middle">%s</text>' % (p, top, p, bottom, p, bottom + 18, label(t)))
        else:
            out.append('<line x1="%d" y1="%.1f" x2="%d" y2="%.1f" stroke="#e4e4e4"/><text x="%d" y="%.1f" fill="#666666" '
                       'text-anchor="end">%s</text>' % (left, p, right, p, left - 8, p + 4, label(t)))
    slot = ((bottom - top) if flat else (right - left)) / n
    every = max(1, math.ceil((16 if flat else 8 * min(12, max(len(c) for c in cats)) + 8) / slot))
    for i in range(0, n, every):
        c = cats[i] if len(cats[i]) <= 24 else cats[i][:23] + "…"
        if flat:
            out.append('<text x="%d" y="%.1f" text-anchor="end">%s</text>' % (left - 8, top + slot * (i + .5) + 4, esc(c)))
        else:
            out.append('<text x="%.1f" y="%d" text-anchor="middle">%s</text>' % (
                left + slot * (i + .5), bottom + 18, esc(c)))
    if chart.kind in ("column", "bar"):
        thick = min(24, max(1, slot * 0.8 / len(series) - 2))
        for k, (name, v) in enumerate(series):
            for i, x in enumerate(v):
                if x is None:
                    continue
                start = (top if flat else left) + slot * (i + .5) + (k - len(series) / 2) * (thick + 2) + 1
                a, b = sorted((pos(0), pos(x)))
                box = (a, start, b - a, thick) if flat else (start, a, thick, b - a)
                out.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" rx="%g" fill="%s">%s</rect>' % (
                    box + (min(3, thick / 3), HEX[k], tip(name if len(series) > 1 else "", cats[i], x))))
    else:
        for k, (name, v) in enumerate(series):
            pts = [(left + slot * (i + .5), pos(x), i, x) for i, x in enumerate(v) if x is not None]
            path = " ".join("%.1f,%.1f" % p[:2] for p in pts)
            if chart.kind == "area" and pts:
                out.append('<polygon points="%.1f,%.1f %s %.1f,%.1f" fill="%s" opacity="0.12"/>' % (
                    pts[0][0], pos(0), path, pts[-1][0], pos(0), HEX[k]))
            out.append('<polyline points="%s" fill="none" stroke="%s" stroke-width="2" stroke-linejoin="round" '
                       'stroke-linecap="round"/>' % (path, HEX[k]))
            for px, py, i, x in pts if n <= 60 else pts[-1:]:
                out.append('<circle cx="%.1f" cy="%.1f" r="4" fill="%s" stroke="#ffffff" stroke-width="2">%s</circle>'
                           % (px, py, HEX[k], tip(name if len(series) > 1 else "", cats[i], x)))
    return "".join(out) + "</svg>"
