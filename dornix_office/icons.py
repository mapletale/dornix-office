"""Icons of the programs, drawn with characters that every terminal font has."""

import time

WIDTH = 7           # of a big icon, in columns; it is three lines high

# name: (three lines, small icon, letters and background for 256 colors, the same for the 8 basic ones)
_ICONS = {
    "writer": ((" ━━━━━ ", " ━━━   ", " ━━━━  "), "≡", ("ffffff", "0087d7"), (4, 7)),
    "sheets": (("┌──┬──┐", "├──┼──┤", "└──┴──┘"), "#", ("ffffff", "008700"), (15, 2)),
    "base": (("╒═════╕", "╞══■══╡", "╘═════╛"), "■", ("ffffff", "af5f00"), (0, 3)),
    "slides": (("┌─────┐", "│  ►  │", "└──┬──┘"), "►", ("ffffff", "d75f00"), (15, 1)),
    "calendar": (("┌┴───┴┐", "│  %2d │", "└─────┘"), "%2d", ("ffffff", "af0000"), (1, 7)),
    "contacts": (("  ▄▄▄  ", "  ▀▀▀  ", " ▄███▄ "), "☺", ("ffffff", "008787"), (0, 6)),
    "templates": (("┌────┐┐", "│ ── ││", "└────┘┘"), "+", ("ffffff", "5f5f87"), (0, 7)),
    "calc": ((" 7 8 + ", " 4 5 - ", " 1 0 = "), "=", ("ffffff", "585858"), (15, 0)),
    "read_book": (("╔══╦══╗", "║≡≡║≡≡║", "╚══╩══╝"), "║", ("ffffff", "870087"), (15, 5)),
}


def colors(pal, name):
    _big, _small, many, few = _ICONS[name]
    return pal.icon(many, few)


def draw(ui, y, x, name):
    """The big icon."""
    a = colors(ui.pal, name)
    for i, row in enumerate(_ICONS[name][0]):
        ui.put(y + i, x, row % time.localtime().tm_mday if "%" in row else row, a)


def draw_small(ui, y, x, name):
    """The icon in one line, four columns."""
    small = _ICONS[name][1]
    small = small % time.localtime().tm_mday + " " if "%" in small else " " + small + " "
    ui.put(y, x, small.rjust(4), colors(ui.pal, name))
