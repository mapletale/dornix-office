"""A real office process in a pseudo-terminal, its screen parsed by pyte."""

import json
import os
import select
import signal
import struct
import sys
import time

import pytest

pyte = pytest.importorskip("pyte")
if sys.platform == "win32":
    pytest.skip("no pty on Windows", allow_module_level=True)

import fcntl  # noqa: E402
import pty  # noqa: E402
import termios  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

KEYS = {"Esc": "\x1b", "Enter": "\r", "Tab": "\t", "S-Tab": "\x1b[Z", "Up": "\x1b[A", "Down": "\x1b[B", "Right": "\x1b[C",
        "Left": "\x1b[D", "Home": "\x1b[H", "End": "\x1b[F", "PgUp": "\x1b[5~", "PgDn": "\x1b[6~", "Ins": "\x1b[2~",
        "Del": "\x1b[3~", "Backspace": "\x7f", "F1": "\x1bOP", "F2": "\x1bOQ", "F3": "\x1bOR", "F4": "\x1bOS",
        "F5": "\x1b[15~", "F6": "\x1b[17~", "F7": "\x1b[18~", "F8": "\x1b[19~", "F9": "\x1b[20~", "F10": "\x1b[21~",
        "F11": "\x1b[23~", "F12": "\x1b[24~", "S-Up": "\x1b[1;2A", "S-Down": "\x1b[1;2B", "S-Right": "\x1b[1;2C",
        "S-Left": "\x1b[1;2D", "C-PgDn": "\x1b[6;5~", "C-PgUp": "\x1b[5;5~", "C-F6": "\x1b[17;5~", "S-F2": "\x1b[1;2Q",
        "S-F3": "\x1b[1;2R", "S-F4": "\x1b[1;2S", "S-F9": "\x1b[20;2~", "C-Home": "\x1b[1;5H", "C-End": "\x1b[1;5F",
        "S-F5": "\x1b[15;2~", "S-F7": "\x1b[18;2~", "Space": " "}


def seq(key):
    """F2, C-c, M-x and so on as bytes of a terminal; anything else is typed as it is."""
    if key in KEYS:
        return KEYS[key]
    if len(key) == 3 and key.startswith("C-"):
        return chr(ord(key[2].upper()) & 31)
    if len(key) == 3 and key.startswith("M-"):
        return "\x1b" + key[2]
    return key


class Screen(pyte.Screen):
    """pyte does not know the commands that scroll the text (SU and SD)."""

    def _scroll(self, n, line, move):
        x, y = self.cursor.x, self.cursor.y
        self.cursor.y = line
        for _i in range(n or 1):
            move()
        self.cursor.x, self.cursor.y = x, y

    def scroll_up(self, n=1):
        self._scroll(n, self.margins.bottom if self.margins else self.lines - 1, self.index)

    def scroll_down(self, n=1):
        self._scroll(n, self.margins.top if self.margins else 0, self.reverse_index)


class Stream(pyte.ByteStream):
    csi = dict(pyte.ByteStream.csi, S="scroll_up", T="scroll_down")
    events = pyte.ByteStream.events | {"scroll_up", "scroll_down"}


class Term:
    def __init__(self, tmp_path, *args, rows=24, cols=80, lang="en", term="xterm-256color", cfg=None, env=None):
        self.rows, self.cols, self.term = rows, cols, term
        folder = tmp_path / "cfg" / "ded"
        folder.mkdir(parents=True, exist_ok=True)
        conf = {"language": lang, "restore_session": False}
        conf.update(cfg or {})
        (folder / "config.json").write_text(json.dumps(conf), encoding="utf-8")
        (tmp_path / "tmp").mkdir(exist_ok=True)
        env = dict(os.environ, TERM=term, LANG="C.UTF-8", LC_ALL="C.UTF-8", HOME=str(tmp_path),
                   XDG_CONFIG_HOME=str(tmp_path / "cfg"), XDG_STATE_HOME=str(tmp_path / "state"),
                   XDG_DATA_HOME=str(tmp_path / "data"), TMPDIR=str(tmp_path / "tmp"),
                   PYTHONPATH=os.pathsep.join([ROOT] + [p for p in sys.path if p]), DED_DEBUG="1", ESCDELAY="25", **(env or {}))
        for name in ("WAYLAND_DISPLAY", "DISPLAY"):
            env.pop(name, None)
        self.exited = None
        self.pid, self.fd = pty.fork()
        if self.pid == 0:
            os.chdir(str(tmp_path))
            fcntl.ioctl(0, termios.TIOCSWINSZ, struct.pack("HHHH", rows, cols, 0, 0))
            os.execve(sys.executable, [sys.executable, "-m", "dornix_office"] + [str(a) for a in args], env)
        self.screen = Screen(cols, rows)
        self.stream = Stream(self.screen)
        end = time.time() + 20
        while time.time() < end and self.exited is None and not self.text().strip():
            self.pump(0.05)
        self.settle()

    def pump(self, t=0.05):
        end = time.time() + t
        while time.time() < end:
            if select.select([self.fd], [], [], 0.01)[0]:
                try:
                    data = os.read(self.fd, 65536)
                except OSError:
                    data = b""
                if not data:
                    break
                self.stream.feed(data)
        if self.exited is None:
            pid, status = os.waitpid(self.pid, os.WNOHANG)
            if pid:
                self.exited = status

    def settle(self, quiet=0.12):
        """Read until the program has nothing more to show."""
        end = time.time() + 10
        while time.time() < end and self.exited is None and select.select([self.fd], [], [], quiet)[0]:
            self.pump(0.02)

    def keys(self, *names):
        for n in names:
            os.write(self.fd, seq(n).encode("utf-8"))
            self.pump(0.02)
            self.settle(0.3 if n == "Esc" else 0.06)     # Esc and the next key together are Alt+key
        self.settle()
        return self

    def click(self, y, x):
        """A click with the mouse, in the encoding that the terminal description asks for."""
        import curses
        curses.setupterm(self.term, 1)
        new = (curses.tigetstr("kmous") or b"") == b"\x1b[<"
        for b, end in ((0, b"M"), (3, b"m")):
            os.write(self.fd, b"\x1b[<0;%d;%d" % (x + 1, y + 1) + end if new else
                     b"\x1b[M" + bytes([32 + b, 33 + x, 33 + y]))
            self.pump(0.02)
        self.settle()
        return self

    def text(self):
        return "\n".join(line.rstrip() for line in self.screen.display)

    def line(self, y):
        return self.screen.display[y].rstrip()

    def has(self, *needles):
        for n in needles:
            assert n in self.text(), "%r is not on the screen:\n%s" % (n, self.text())
        return self

    def lacks(self, needle):
        assert needle not in self.text(), "%r is on the screen:\n%s" % (needle, self.text())
        return self

    def wait_for(self, needle, timeout=20.0):
        end = time.time() + timeout
        while time.time() < end:
            if needle in self.text():
                self.settle()
                return self
            self.pump(0.1)
        raise AssertionError("%r is not on the screen:\n%s" % (needle, self.text()))

    def wait_exit(self, timeout=10.0):
        end = time.time() + timeout
        while time.time() < end and self.exited is None:
            self.pump(0.05)
        assert self.exited is not None, "still running:\n" + self.text()
        return self.exited

    def kill(self, num=signal.SIGKILL):
        if self.exited is None:
            os.kill(self.pid, num)
            end = time.time() + 5
            while self.exited is None and time.time() < end:
                self.pump(0.05)

    def close(self):
        self.kill()
        try:
            os.close(self.fd)
        except OSError:
            pass

    def __enter__(self):
        return self

    def __exit__(self, *_exc):
        self.close()
