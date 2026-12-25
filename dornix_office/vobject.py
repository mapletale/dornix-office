"""The text format shared by iCalendar and vCard: folded lines "NAME;PARAM=VALUE:VALUE"."""

import re

_NAME = re.compile(r"(?:([A-Za-z0-9-]+)\.)?([A-Za-z0-9-]+)")
_PARAM = re.compile(r";([A-Za-z0-9-]+)(?:=((?:\"[^\"]*\"|[^;:,\"])*(?:,(?:\"[^\"]*\"|[^;:,\"])*)*))?")


class Line:
    __slots__ = ("group", "name", "params", "value", "raw")

    def __init__(self, name, value, params=None, raw=None, group=""):
        self.name, self.value, self.params, self.raw, self.group = name, value, params or {}, raw, group

    def text(self):
        return self.raw if self.raw is not None else self.name + "".join(
            ";%s=%s" % (k, ",".join('"%s"' % v if re.search("[;:,]", v) else v for v in vs))
            for k, vs in self.params.items()) + ":" + self.value


def decode(data):
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return data.decode("utf-16", "replace")
    try:
        return data.decode("utf-8-sig")
    except UnicodeError:
        return data.decode("cp1251", "replace")


def unfold(text):
    """Whole lines again; also the soft line breaks of quoted-printable in vCard 2.1."""
    out = []
    for line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if out and line[:1] in (" ", "\t"):
            out[-1] += line[1:]
        elif out and out[-1].endswith("=") and "QUOTED-PRINTABLE" in out[-1].upper().partition(":")[0]:
            out[-1] = out[-1][:-1] + line
        else:
            out.append(line)
    return [ln for ln in out if ln.strip()]


def parse(line):
    """A Line, or None if this is not one."""
    m = _NAME.match(line)
    if not m:
        return None
    i, params = m.end(), {}
    while i < len(line) and line[i] == ";":
        p = _PARAM.match(line, i)
        if not p:
            return None
        key, value = p.group(1).upper(), p.group(2)
        if value is None:           # vCard 2.1: ;CELL instead of ;TYPE=CELL
            key, value = ("ENCODING", key) if key in ("QUOTED-PRINTABLE", "BASE64") else ("TYPE", key)
        params.setdefault(key, []).extend(v.strip('"') for v in re.findall(r'"[^"]*"|[^,]+', value))
        i = p.end()
    if line[i:i + 1] != ":":
        return None
    value = line[i + 1:]
    if "QUOTED-PRINTABLE" in (v.upper() for v in params.get("ENCODING", ())):
        import quopri
        charset = params.get("CHARSET", ["utf-8"])[0]
        try:
            value = quopri.decodestring(value.encode("latin-1", "replace")).decode(charset, "replace")
        except LookupError:
            value = quopri.decodestring(value.encode("latin-1", "replace")).decode("utf-8", "replace")
        value = value.replace("\r\n", "\n").replace("\n", "\\n")
    return Line(m.group(2).upper(), value, params, line, m.group(1) or "")


def fold(line):
    """No line longer than 75 bytes, and no character cut in two."""
    out, part, size = [], "", 0
    for ch in line:
        n = len(ch.encode("utf-8", "replace"))
        if size + n > 74:
            out.append(part)
            part, size = "", 1
        part += ch
        size += n
    return "\r\n ".join(out + [part])


def escape(text):
    return text.replace("\\", "\\\\").replace("\n", "\\n").replace(",", "\\,").replace(";", "\\;")


def unescape(text):
    return re.sub(r"\\(.)", lambda m: "\n" if m.group(1) in "nN" else m.group(1), text)


def split(value, sep):
    """Split at separators that are not escaped, and unescape the parts."""
    parts, part, i = [], "", 0
    while i < len(value):
        n = 2 if value[i] == "\\" else 1
        if value[i] == sep:
            parts.append(part)
            part = ""
        else:
            part += value[i:i + n]
        i += n
    return [unescape(p) for p in parts + [part]]


def components(lines):
    """[(NAME, [Line or (NAME, [...]), ...])] of the text; unfinished ones are closed at the end."""
    top = []
    stack = [("", top)]
    for text in lines:
        ln = parse(text)
        if ln is None:
            continue
        if ln.name == "BEGIN":
            comp = (ln.value.strip().upper(), [])
            stack[-1][1].append(comp)
            stack.append(comp)
        elif ln.name == "END":
            if len(stack) > 1:
                stack.pop()
        else:
            stack[-1][1].append(ln)
    return top


def write(component, out):
    name, content = component
    out.append("BEGIN:" + name)
    for item in content:
        if isinstance(item, tuple):
            write(item, out)
        else:
            out.append(item.text())
    out.append("END:" + name)
