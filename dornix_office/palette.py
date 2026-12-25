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
        n = self._pairs.get((fg, bg))
        if n is None:
            if self._next >= min(curses.COLOR_PAIRS, 32000):
                return self[base]
            n = self._next
            try:
                curses.init_pair(n, fg, bg)
            except curses.error:
                return self[base]
            self._pairs[fg, bg] = n
            self._next += 1
        return attr | curses.color_pair(n)
