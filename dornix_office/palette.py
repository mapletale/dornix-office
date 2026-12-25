"""ded's color themes and colors for cells, charts and calendars on top of them."""

import curses

from ded.themes import THEMES, Palette, to8

# color of letters and of a filling: by theme
_TEXT = {
    "modern": {"red": 203, "green": 114, "blue": 75, "yellow": 221, "cyan": 80, "magenta": 176, "gray": 245, "white": 255},
    "lexicon": {"red": 9, "green": 10, "blue": 14, "yellow": 11, "cyan": 14, "magenta": 13, "gray": 7, "white": 15},
    "light": {"red": 160, "green": 28, "blue": 25, "yellow": 130, "cyan": 30, "magenta": 90, "gray": 244, "white": 250},
    "terminal": {"red": 1, "green": 2, "blue": 4, "yellow": 3, "cyan": 6, "magenta": 5, "gray": 8, "white": 7},
}
_FILL = {
    "modern": {"red": 88, "green": 22, "blue": 24, "yellow": 94, "cyan": 23, "magenta": 53, "gray": 240, "white": 252},
    "lexicon": {"red": 1, "green": 2, "blue": 6, "yellow": 3, "cyan": 6, "magenta": 5, "gray": 7, "white": 7},
    "light": {"red": 224, "green": 194, "blue": 153, "yellow": 229, "cyan": 195, "magenta": 225, "gray": 252, "white": 255},
    "terminal": {"red": 1, "green": 2, "blue": 4, "yellow": 3, "cyan": 6, "magenta": 5, "gray": 7, "white": 7},
}


class OfficePalette(Palette):
    def apply(self, name, bold=False):
        super().apply(name, bold)
        self.bold = bold
        self._mixed = {}
        self._pairs = {}
        used = [curses.pair_number(a) for a in self.attrs.values()] if curses.has_colors() else [0]
        self._next = max(used) + 1

    def mix(self, color=None, fill=None, base="text"):
        """Letters of this color on this filling; None: as in the role "base"."""
        key = color, fill, base
        if key not in self._mixed:
            self._mixed[key] = self._make(color, fill, base)
        return self._mixed[key]

    def _make(self, color, fill, base):
        if color is None and fill is None or not curses.has_colors():
            return self[base] | (curses.A_REVERSE if fill and not curses.has_colors() else 0)
        theme = THEMES[self.name]["colors"]
        fg, bg, _flags = theme[base]
        if fill:
            bg = _FILL[self.name][fill]
            if self.name == "light" or fill == "white" or self.name in ("lexicon", "terminal") and bg in (2, 3, 6, 7):
                fg = 232 if self.name == "light" or curses.COLORS >= 256 and self.name == "modern" else 0
            else:
                fg = 255 if self.name == "modern" else 15
        if color:
            fg = _TEXT[self.name][color]
            if fill == "white" and self.name == "modern":
                fg = _TEXT["light"][color]
        attr = 0
        if curses.COLORS < 256:
            fg, bright = to8(fg, False)
            bg = to8(bg, True)[0]
            attr = curses.A_BOLD if bright else 0
        if fg == bg and fg >= 0:
            fg = 7 if to8(bg, True)[0] == 0 else 0
        n = self._pair(fg, bg)
        if n is None:
            return self[base]
        return attr | curses.color_pair(n)

    def _pair(self, fg, bg):
        """The number of the pair of colors, or None when there is no room for one more."""
        n = self._pairs.get((fg, bg))
        if n is None:
            if self._next >= min(curses.COLOR_PAIRS, 32000):
                return None
            n = self._next
            try:
                curses.init_pair(n, fg, bg)
            except curses.error:
                return None
            self._pairs[fg, bg] = n
            self._next += 1
        return n

    def icon(self, many, few):
        """many: (letters, background) as "RRGGBB"; few: the same in the 16 basic colors.
        The classic themes are made of basic colors, and so are their icons."""
        if not curses.has_colors():
            return self["text"] | curses.A_REVERSE
        if curses.COLORS >= 256 and self.name in ("modern", "light"):
            return self.rgb(*many)
        fg, bright = to8(few[0], False)
        n = self._pair(fg, few[1])
        return self["list_sel"] if n is None else curses.color_pair(n) | (curses.A_BOLD if bright else 0)

    def rgb(self, fg, bg, attr=0):
        """An attribute for two colors, each as "RRGGBB"."""
        if not curses.has_colors():
            return self["text"] | attr
        key = "rgb", fg, bg
        if key not in self._mixed:
            a, b, bold = near(fg), near(bg), 0
            if curses.COLORS < 256:
                a, bright = to8(a, False)
                b = to8(b, True)[0]
                bold = curses.A_BOLD if bright else 0
                if a == b:
                    a = 0 if b in (2, 3, 6, 7) else 7
            n = self._pair(a, b)
            if n is None:
                return self["text"] | attr
            self._mixed[key] = bold | curses.color_pair(n)
        return self._mixed[key] | attr


def near(color):
    """The closest of the 256 colors of a terminal to "RRGGBB"."""
    r, g, b = (int(color[i:i + 2], 16) for i in (0, 2, 4))
    steps = 0, 95, 135, 175, 215, 255
    cube = [min(range(6), key=lambda i: abs(steps[i] - v)) for v in (r, g, b)]
    gray = max(0, min(23, round(((r + g + b) / 3 - 8) / 10)))

    def far(x, y, z):
        return (x - r) ** 2 + (y - g) ** 2 + (z - b) ** 2
    if far(*[8 + 10 * gray] * 3) < far(*(steps[i] for i in cube)):
        return 232 + gray
    return 16 + 36 * cube[0] + 6 * cube[1] + cube[2]
