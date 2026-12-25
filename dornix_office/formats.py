"""What a file really is, whatever its name says, and one way to read all kinds of them.

Files of the same family are first brought to one form: Word 2003 XML, flat OpenDocument, OpenOffice 1.x
and "strict" Office files become ordinary zipped documents. What we cannot read, LibreOffice
converts, if there is one.
"""

import base64
import collections
import functools
import hashlib
import io
import posixpath
import re
import zipfile
import zlib
from xml.etree import ElementTree as ET

from ded.i18n import _

from . import markup, oldfile
from .base import FormatError, ext_of

# extensions by program. The ones in the second line are opened with the help of LibreOffice
DOCUMENTS = (".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot", ".rtf", ".odt", ".ott", ".fodt", ".sxw", ".stw", ".wri", ".mht", ".mhtml", ".pdf")
OFFICE_DOCUMENTS = (".wps", ".wpd", ".wpt", ".hwp", ".pages", ".abw", ".zabw", ".lwp", ".cwk", ".sdw", ".602", ".mcw", ".uot")
TABLES = (".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xls", ".xlt", ".xla", ".xlw", ".ods", ".ots", ".fods", ".sxc", ".stc", ".csv", ".tsv", ".tab",
          ".slk", ".dif")
OFFICE_TABLES = (".wks", ".wk1", ".wk3", ".wk4", ".123", ".wb1", ".wb2", ".wb3", ".wq1", ".wq2", ".numbers", ".gnumeric", ".sdc", ".uos", ".et")
SLIDES = (".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm", ".ppt", ".pps", ".pot", ".odp", ".otp", ".fodp", ".sxi", ".sti")
OFFICE_SLIDES = (".key", ".sdd", ".uop", ".dps")
OFFICE = OFFICE_DOCUMENTS + OFFICE_TABLES + OFFICE_SLIDES
MAX_SIZE = 1 << 30
_ODF = "urn:oasis:names:tc:opendocument:xmlns:"


FAMILY = {"docx": "writer", "odt": "writer", "doc": "writer", "rtf": "writer", "pdf": "writer", "wri": "writer",
          "xlsx": "sheets", "xlsb": "sheets", "xls": "sheets", "ods": "sheets", "xml2003": "sheets", "slk": "sheets", "dif": "sheets",
          "pptx": "slides", "ppt": "slides", "odp": "slides"}


# program by extension
FILES = {".dxdb": "base", ".dbf": "base", ".ics": "calendar", ".vcf": "contacts"}
FILES.update({e: "sheets" for e in TABLES + OFFICE_TABLES})
FILES.update({e: "slides" for e in SLIDES + OFFICE_SLIDES})
_UNSURE = OFFICE + (".xml", ".doc", ".dot", ".xls", ".xlt", ".ppt", ".pps", ".pot", ".rtf", ".wri", ".slk", ".dif", ".mht", ".mhtml")


def about(path):
    """(program, is it a document that the text editor shows as Markdown): by the name, and by the
    content where names lie. The program is None if any text editor will do."""
    ext = ext_of(path)
    by_name = FILES.get(ext) or ("writer" if ext in DOCUMENTS + OFFICE_DOCUMENTS else None)
    try:
        with open(path, "rb") as f:
            head = f.read(8)
            known = head.startswith((oldfile.OLE[:4], b"PK\3\4", b"{\\rtf", b"%PDF-"))
            if not head or not (ext in _UNSURE or by_name is None and known):
                return by_name, by_name == "writer"
            data = head + f.read(MAX_SIZE)
    except OSError:
        return by_name, by_name == "writer" and ext in (".docx", ".odt", ".rtf")
    try:
        kind, _content = open_up(data, ext)
    except FormatError:                     # damaged or locked: the program will say so
        return by_name, by_name == "writer"
    if kind == "text" and ext not in (".xls", ".xlt"):
        return None, False                  # .dot of Graphviz, .key of a certificate
    if kind == "html" and ext in (".xml", "") or kind == "other" and by_name is None:
        return None, False
    program = FAMILY.get(kind, by_name)
    return program, program == "writer"


# ================================================================ passwords
class Locked(FormatError):
    """The file needs a password."""

    def __init__(self):
        super().__init__(_("The file is protected by a password: open it in the office"))


def is_locked(data):
    """Is it a file of Office or of LibreOffice that needs a password?"""
    if data[:4] == oldfile.OLE[:4]:
        return _ole_locked(data)
    if data[:2] == b"PK":
        try:
            z = zipfile.ZipFile(io.BytesIO(data))
            return "META-INF/manifest.xml" in z.namelist() and b"encryption-data" in z.read("META-INF/manifest.xml")
        except Exception:
            return False
    return data[:2] == b"\x09\x08" and _ole_locked(data)


def _ole_locked(data):
    names = {n.lower() for n in oldfile.names(data)}
    if "encryptedpackage" in names:
        return True
    if not names & {"worddocument", "workbook", "book", "powerpoint document"}:
        return False
    import msoffcrypto
    try:
        return bool(msoffcrypto.OfficeFile(io.BytesIO(data)).is_encrypted())
    except Exception:
        return False


def unlock(data, password):
    """The file without its password; None if the password is wrong."""
    if data[:2] == b"PK":
        return _unlock_odf(data, password)
    import msoffcrypto
    try:
        f = msoffcrypto.OfficeFile(io.BytesIO(data))
        out = io.BytesIO()
        if f.format == "ooxml":
            f.load_key(password=password, verify_password=True)
        else:
            f.load_key(password=password)
        f.decrypt(out)
        return out.getvalue()
    except msoffcrypto.exceptions.InvalidKeyError:
        return None
    except msoffcrypto.exceptions.DecryptionError as e:
        if "verif" in str(e).lower() or "password" in str(e).lower():
            return None
        raise FormatError(_("This kind of protection is not supported"))
    except Exception:
        raise FormatError(_("This kind of protection is not supported"))


def _unlock_odf(data, password):
    """OpenDocument: every part has its own key made from the password."""
    from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes
    try:
        from cryptography.hazmat.decrepit.ciphers.algorithms import Blowfish
        from cryptography.hazmat.decrepit.ciphers.modes import CFB
    except ImportError:
        from cryptography.hazmat.primitives.ciphers.algorithms import Blowfish
        from cryptography.hazmat.primitives.ciphers.modes import CFB
    z = zipfile.ZipFile(io.BytesIO(data))
    ns = "{%smanifest:1.0}" % _ODF
    parts = {}
    text = password.encode("utf-8")
    for entry in ET.fromstring(z.read("META-INF/manifest.xml")).iter(ns + "file-entry"):
        name, lock = entry.get(ns + "full-path"), entry.find(ns + "encryption-data")
        if lock is None:
            continue
        how, key = lock.find(ns + "algorithm"), lock.find(ns + "key-derivation")
        start = lock.find(ns + "start-key-generation")
        first = hashlib.sha256 if start is not None and "sha256" in start.get(ns + "start-key-generation-name", "").lower() else hashlib.sha1
        kind = how.get(ns + "algorithm-name", "").lower()
        iv, salt = base64.b64decode(how.get(ns + "initialisation-vector")), base64.b64decode(key.get(ns + "salt") or "")
        size = int(key.get(ns + "key-size") or 16)
        seed = first(text).digest()
        body = z.read(name)
        if "pbkdf2" in key.get(ns + "key-derivation-name", "").lower():
            secret = hashlib.pbkdf2_hmac("sha1", seed, salt, int(key.get(ns + "iteration-count") or 1024), size)
        else:
            attrs = {k.rpartition("}")[2]: v for k, v in key.attrib.items()}
            try:
                from cryptography.hazmat.primitives.kdf.argon2 import Argon2id
                secret = Argon2id(salt=salt, length=size, iterations=int(attrs["argon2-iterations"]), lanes=int(attrs["argon2-lanes"]),
                                  memory_cost=int(attrs["argon2-memory"])).derive(seed)
            except Exception:
                raise FormatError(_("This kind of protection is not supported"))
        if "gcm" in kind:
            from cryptography.hazmat.primitives.ciphers.aead import AESGCM
            try:
                plain = AESGCM(secret).decrypt(iv, body[len(iv):] if body.startswith(iv) else body, None)
            except Exception:
                return None
        elif "blowfish" in kind:
            d = Cipher(Blowfish(secret), CFB(iv)).decryptor()
            plain = d.update(body) + d.finalize()
        elif "cbc" in kind:
            d = Cipher(algorithms.AES(secret), modes.CBC(iv)).decryptor()
            plain = d.update(body) + d.finalize()
            pad = plain[-1] if plain else 0
            if 1 <= pad <= 16:          # the other bytes of the padding can be anything
                plain = plain[:-pad]
        else:
            raise FormatError(_("This kind of protection is not supported"))
        try:
            parts[name] = zlib.decompressobj(-15).decompress(plain)
        except zlib.error:
            return None
    if "encrypted-package" in parts:
        return parts["encrypted-package"]
    for n in z.namelist():
        if n not in parts and not n.endswith("/"):
            parts[n] = z.read(n)
    manifest = re.sub(rb"<manifest:encryption-data.*?</manifest:encryption-data>", b"", parts["META-INF/manifest.xml"], flags=re.S)
    parts["META-INF/manifest.xml"] = manifest
    return markup._zip(parts, "mimetype" if "mimetype" in parts else None)


# ================================================================ what is it?
# a plain text under one of these names is a damaged file
_ZIPPED = (".docx", ".docm", ".dotx", ".dotm", ".odt", ".ott", ".sxw", ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".ods", ".ots", ".sxc",
           ".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm", ".odp", ".otp", ".sxi")


def open_up(data, ext=""):
    """(kind, content): "docx", "odt", "xlsx", "xlsb", "ods", "pptx", "odp" with a zip file as bytes,
    "doc", "xls", "ppt", "rtf", "html", "pdf", "wri", "slk", "dif" with the bytes, "xml2003" with the tree,
    "text" or "other"."""
    if data[:8] == oldfile.OLE or data[:4] == oldfile.OLE[:4]:
        names = {n.lower() for n in oldfile.names(data)}
        if "encryptedpackage" in names:
            plain = unlock(data, "VelvetSweatshop")         # Excel's own password for "read only"
            if plain is None:
                raise Locked()
            return open_up(plain, ext)
        kind = "ppt" if "powerpoint document" in names and ext not in (".doc", ".xls") else \
            "doc" if "worddocument" in names else "xls" if names & {"workbook", "book"} else \
            "ppt" if "powerpoint document" in names else "other"
        if kind != "other" and _ole_locked(data):
            plain = unlock(data, "VelvetSweatshop")
            if plain is None:
                raise Locked()
            data = plain
        return kind, data
    if data[:2] == b"PK" or data[:512].find(b"PK\x03\x04") >= 0 and ext in (".docx", ".xlsx", ".pptx"):
        return _open_zip(data)
    head = data[:2048].lstrip(b"\xef\xbb\xbf \t\r\n\0")
    if head.startswith(b"{\\rt"):
        return "rtf", data
    if data[:1024].find(b"%PDF-") >= 0:
        return "pdf", data
    if data[:2] in (b"\x31\xbe", b"\x32\xbe") and data[2:4] == b"\0\0":
        return "wri", data
    if data[:2] in (b"\xdb\xa5", b"\x9b\xa5"):
        return "wri", data
    if data[:1] == b"\x09" and data[1:2] in (b"\0", b"\2", b"\4", b"\x08") and data[2:4] in (b"\4\0", b"\6\0", b"\x08\0", b"\x10\0"):
        return "xls", data
    if ext in (".slk", ".xls") and data[:3] in (b"ID;", b"ID\r", b"ID\n"):
        return "slk", data
    if ext in (".dif", ".xls") and re.match(rb"(\xef\xbb\xbf)?TABLE\r?\n\s*0\s*,\s*1", data):
        return "dif", data
    source = data
    if ext in (".csv", ".tsv", ".tab", ".txt"):
        return "text", data
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        source = data.decode("utf-16", "replace").encode("utf-8")
        head = source[:2048].lstrip(b"\xef\xbb\xbf \t\r\n")
    if head.startswith(b"<?xml") or head.startswith((b"<w:wordDocument", b"<Workbook", b"<office:document", b"<pkg:package", b"<ss:Workbook")):
        got = _open_xml(data if source is data else re.sub(rb"<\?xml.*?\?>", b"", source, count=1, flags=re.S))
        if got:
            return got
    if re.match(rb"\s*(From |MIME-Version:|Content-Type: multipart)", head, re.I) or b"\nMIME-Version:" in data[:2048]:
        return "html", data
    if re.search(rb"<(!doctype html|html|head|body|table|meta|style|div|p)[\s>]", head[:2048], re.I):
        return "html", data
    if ext in _ZIPPED or b"\0" in data[:1024] and data[:2] not in (b"\xff\xfe", b"\xfe\xff"):
        return "other", data
    return "text", data


_STRICT = b"http://purl.oclc.org/ooxml/"


def _strict(data):
    """The namespaces of ISO "strict" files as the usual ones."""
    return re.sub(rb"http://purl\.oclc\.org/ooxml/(\w+)/([\w/]+)", rb"http://schemas.openxmlformats.org/\1/2006/\2", data)


def _mended_zip(data):
    """A zip file that was cut off or damaged: everything that can still be read in it."""
    parts, at = {}, data.find(b"PK\3\4")
    while at >= 0 and len(parts) < 20000:
        head = data[at:at + 30]
        if len(head) < 30:
            break
        way, size, n, more = int.from_bytes(head[8:10], "little"), int.from_bytes(head[18:22], "little"), \
            int.from_bytes(head[26:28], "little"), int.from_bytes(head[28:30], "little")
        name = data[at + 30:at + 30 + n].decode("utf-8", "replace")
        start = at + 30 + n + more
        body = data[start:start + size] if way == 0 else b""
        if way == 8:
            try:
                body = zlib.decompressobj(-15).decompress(data[start:], 200 << 20)
            except zlib.error:
                body = b""
        if body and not name.endswith("/"):
            parts.setdefault(name, body)
        at = data.find(b"PK\3\4", max(start, at + 4))
    if not parts:
        raise FormatError(_("The file is damaged or is not a document"))
    return markup._zip(parts)


def _open_zip(data, mended=False):
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
        infos = z.infolist()
    except (zipfile.BadZipFile, OSError, ValueError, NotImplementedError):
        if mended:
            raise FormatError(_("The file is damaged or is not a document"))
        return _open_zip(_mended_zip(data), True)
    if sum(i.file_size for i in infos) > MAX_SIZE:
        raise FormatError(_("The file is too big"))
    names = {i.filename for i in infos}
    if any(i.flag_bits & 1 for i in infos):
        raise FormatError(_("The file is protected by a password of another program"))

    def read(name):
        try:
            return z.read(name)
        except Exception:
            raise FormatError(_("The file is damaged or is not a document"))
    if "content.xml" in names:
        if "META-INF/manifest.xml" in names and b"encryption-data" in read("META-INF/manifest.xml"):
            raise Locked()
        content = read("content.xml")
        if b"http://openoffice.org/2000/" in content:
            return _openoffice({n: read(n) for n in names if not n.endswith("/")})
        for kind, body in (("odt", b"office:text"), ("ods", b"office:spreadsheet"), ("odp", b"office:presentation")):
            if re.search(rb"<" + body + rb"[\s/>]", content):
                return kind, data
        return ("odp" if b"<office:drawing" in content else "other"), data
    # some programs write other separators and other letters in the names of the parts
    plain = {n.replace("\\", "/").lstrip("/"): n for n in names if not n.endswith("/")}
    types = next((n for n in plain if n.lower() == "[content_types].xml"), None)
    rels = next((n for n in plain if n.lower() == "_rels/.rels"), None)
    main = None
    if rels:
        try:
            for r in ET.fromstring(read(plain[rels])):
                if r.get("Type", "").endswith("/officeDocument"):
                    main = posixpath.normpath(r.get("Target", "").replace("\\", "/")).lstrip("/")
        except ET.ParseError:
            pass
    low = {n.lower(): n for n in plain}
    if main is None or main.lower() not in low:
        main = next((low[n] for n in ("word/document.xml", "xl/workbook.xml", "xl/workbook.bin", "ppt/presentation.xml") if n in low), None)
    if main is None:
        return "other", data
    main = low.get(main.lower(), main)
    content = read(plain[main])
    if main.lower().endswith(".bin"):
        return "xlsb", data
    m = re.search(rb"<(?:\w+:)?(document|workbook|presentation)[\s>]", content[:20000])
    kind = {b"document": "docx", b"workbook": "xlsx", b"presentation": "pptx"}.get(m.group(1)) if m else None
    if kind is None:
        return "other", data
    usual = {"docx": "word/document.xml", "xlsx": "xl/workbook.xml", "pptx": "ppt/presentation.xml"}[kind]
    strict = _STRICT in content
    listed = {}
    if types:
        for n in re.findall(rb'PartName\s*=\s*"/?([^"]+)"', read(plain[types])):
            listed[n.decode("utf-8", "replace").lower()] = n.decode("utf-8", "replace")
    if main == usual and not strict and types == "[Content_Types].xml" and all(k == v for k, v in plain.items()):
        return kind, data
    folder, usual_folder = posixpath.dirname(main), posixpath.dirname(usual)
    parts = {}
    for name, old in plain.items():
        body = read(old)
        if name.endswith((".xml", ".rels")):
            body = _strict(body) if strict or _STRICT in body else body
        new = "[Content_Types].xml" if name == types else "_rels/.rels" if name == rels else name
        if new == name:
            new = listed.get(name.lower(), name)
        if name == main:
            new = usual
        elif name == posixpath.join(folder, "_rels", posixpath.basename(main) + ".rels"):
            new = "%s/_rels/%s.rels" % (usual_folder, posixpath.basename(usual))
        if new in ("[Content_Types].xml", "_rels/.rels") and main != usual:
            body = body.replace(main.encode(), usual.encode())
        if new.lower().startswith("xl/_rels/workbook.xml"):
            new = "xl/_rels/workbook.xml.rels"
        if folder != usual_folder and new.startswith(folder + "/") and new != usual and folder:
            new = usual_folder + new[len(folder):]
            parts[name] = body
        parts[new] = body
    return kind, markup._zip(parts, "[Content_Types].xml" if "[Content_Types].xml" in parts else None)


def _open_xml(data):
    """Office documents that are one XML file."""
    head = data[:8192]
    if b"urn:schemas-microsoft-com:office:spreadsheet" in head and re.search(rb"<(\w+:)?Workbook[\s>]", head):
        return "xml2003", _tree(data)
    if b"schemas.microsoft.com/office/word/2003/wordml" in head:
        return "docx", _word2003(_tree(data))
    if b"schemas.microsoft.com/office/2006/xmlPackage" in head:
        return _open_zip(_flat_package(_tree(data)))
    if b"opendocument:xmlns:office" in head and re.search(rb"<office:document[\s>]", head):
        return _flat_odf(data)
    return None


def _tree(data):
    if len(data) > markup.MAX_XML or b"<!ENTITY" in data:
        raise FormatError(_("The file is damaged or is not a document"))
    try:
        return ET.fromstring(data)
    except ET.ParseError as e:
        data = re.sub(rb"&#x?0*(?:[0-8bcef]|1[0-9a-f]|[bcef]);", b"", data)         # Excel writes these against the rules
        try:
            return ET.fromstring(data)
        except ET.ParseError:
            raise FormatError(str(e))


def _flat_package(root):
    pkg = "{http://schemas.microsoft.com/office/2006/xmlPackage}"
    parts, types = {}, []
    for p in root.findall(pkg + "part"):
        name = p.get(pkg + "name", "").lstrip("/")
        body = p.find(pkg + "xmlData")
        raw = p.find(pkg + "binaryData")
        if body is not None and len(body):
            parts[name] = ET.tostring(body[0], encoding="utf-8")
        elif raw is not None:
            parts[name] = base64.b64decode(raw.text or "")
        else:
            continue
        types.append('<Override PartName="/%s" ContentType="%s"/>' % (markup._x(name), markup._x(p.get(pkg + "contentType", ""))))
    parts["[Content_Types].xml"] = ('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                                    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                                    '%s</Types>' % "".join(types))
    return markup._zip(parts, "[Content_Types].xml")


def _word2003(root):
    """Word 2003 XML is the ancestor of DOCX: most of it has only another namespace."""
    old, new = "{http://schemas.microsoft.com/office/word/2003/wordml}", "{%s}" % markup._W
    rel = "{%s}" % markup._R
    links, kinds, numbers = [], [], []

    def turn(el):
        for c in list(el):
            turn(c)
        if not isinstance(el.tag, str):
            return
        tag = el.tag[len(old):] if el.tag.startswith(old) else None
        if tag is None:
            if el.tag.endswith(("}sect", "}sub-section")):
                el.tag = new + "customXml"
            return
        tag = {"hlink": "hyperlink", "listPr": "numPr", "ilfo": "numId", "nfc": "numFmt", "listDef": "abstractNum", "list": "num",
               "ilst": "abstractNumId", "subSection": "customXml", "footnote": "footnoteReference", "endnote": "endnoteReference",
               "instrText": "instrText", "fldSimple": "fldSimple"}.get(tag, tag)
        attrs = {(new + k[len(old):] if k.startswith(old) else k): v for k, v in el.attrib.items()}
        el.attrib.clear()
        el.attrib.update(attrs)
        el.tag = new + tag
        if tag == "hyperlink" and el.get(new + "dest"):
            links.append(el.get(new + "dest"))
            el.set(rel + "id", "rId%d" % len(links))
        elif tag == "r" and el.find(new + "r") is not None:        # LibreOffice puts one into another
            el.tag = new + "smartTag"
        elif tag == "name" and "_20_" in el.get(new + "val", ""):
            el.set(new + "val", el.get(new + "val").replace("_20_", " "))
        elif tag == "numFmt":
            el.set(new + "val", {"23": "bullet", "255": "none", "4": "lowerLetter", "3": "upperLetter", "2": "lowerRoman",
                                 "1": "upperRoman"}.get(el.get(new + "val"), "decimal"))
        elif tag == "abstractNum":
            el.set(new + "abstractNumId", el.get(new + "listDefId", ""))
        elif tag == "num":
            el.set(new + "numId", el.get(new + "ilfo", ""))
        elif tag == "p":
            pr = el.find(new + "pPr")
            for wrong in list(pr) if pr is not None else ():
                if wrong.tag == new + "pStyle":         # the style is the first in DOCX
                    pr.remove(wrong)
                    pr.insert(0, wrong)
    turn(root)
    styles, lists, body = root.find(new + "styles"), root.find(new + "lists"), root.find(new + "body")
    if body is None:
        raise FormatError(_("The file is damaged or is not a document"))
    # lists take their levels from a definition; "ilfo" is their number
    del kinds, numbers

    def part(tag, inside):
        el = ET.Element(new + tag)
        el.extend(inside)
        return ET.tostring(el, encoding="utf-8")
    parts = {"word/document.xml": part("document", [body]),
             "word/_rels/document.xml.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
             % "".join('<Relationship Id="rId%d" Type="hyperlink" Target="%s" TargetMode="External"/>' % (i, markup._x(u).replace('"', "&quot;"))
                       for i, u in enumerate(links, 1))}
    if styles is not None:
        parts["word/styles.xml"] = part("styles", list(styles))
    if lists is not None:
        parts["word/numbering.xml"] = part("numbering", [e for e in lists if e.tag in (new + "abstractNum", new + "num")])
    title = next((e.text for e in root.iter("{urn:schemas-microsoft-com:office:office}Title")), None)
    if title:
        parts["docProps/core.xml"] = '<x xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>%s</dc:title></x>' % markup._x(title)
    return markup._zip(parts)


def _flat_odf(data):
    """One XML file with everything as a zip file with parts."""
    root = _tree(data)
    q = "{%s%%s:1.0}%%s" % _ODF
    body = root.find(q % ("office", "body"))
    kind = next((k for k, tag in (("odt", "text"), ("ods", "spreadsheet"), ("odp", "presentation"), ("odp", "drawing"))
                 if body is not None and body.find(q % ("office", tag)) is not None), None)
    if kind is None:
        return None
    parts = {}
    for el in root.iter():
        raw = el.find(q % ("office", "binary-data")) if len(el) else None
        if raw is not None and el.tag == q % ("drawing", "image"):
            try:
                body_ = base64.b64decode(raw.text or "")
            except ValueError:
                continue
            ext = {b"\x89P": "png", b"\xff\xd8": "jpg", b"GI": "gif"}.get(body_[:2], "bin")
            name = "Pictures/%d.%s" % (len(parts) + 1, ext)
            parts[name] = body_
            el.remove(raw)
            el.set("{http://www.w3.org/1999/xlink}href", name)
    xml = ET.tostring(root, encoding="utf-8")
    parts.update({"content.xml": xml, "styles.xml": xml, "meta.xml": xml,
                  "mimetype": "application/vnd.oasis.opendocument." + {"odt": "text", "ods": "spreadsheet", "odp": "presentation"}[kind]})
    return kind, markup._zip(parts, "mimetype")


_OO1 = {b"http://openoffice.org/2000/" + a: (_ODF + b).encode() for a, b in (
    (b"office", "office:1.0"), (b"style", "style:1.0"), (b"text", "text:1.0"), (b"table", "table:1.0"), (b"drawing", "drawing:1.0"),
    (b"datastyle", "datastyle:1.0"), (b"presentation", "presentation:1.0"), (b"chart", "chart:1.0"), (b"form", "form:1.0"),
    (b"script", "script:1.0"), (b"dr3d", "dr3d:1.0"), (b"meta", "meta:1.0"))}
_OO1.update({b"http://www.w3.org/1999/XSL/Format": (_ODF + "xsl-fo-compatible:1.0").encode(),
             b"http://www.w3.org/2000/svg": (_ODF + "svg-compatible:1.0").encode(), b"http://openoffice.org/2001/config": (_ODF + "config:1.0").encode()})


def _openoffice(parts):
    """Files of OpenOffice 1.x (SXW, SXC, SXI) as OpenDocument."""
    q = "{%s%%s:1.0}%%s" % _ODF
    kind = "odt"
    for name in ("content.xml", "styles.xml", "meta.xml"):
        body = parts.get(name)
        if body is None:
            continue
        for a in sorted(_OO1, key=len, reverse=True):
            body = body.replace(b'"' + a + b'"', b'"' + _OO1[a] + b'"')
        root = _tree(re.sub(rb"<!DOCTYPE[^>\[]*>", b"", body))
        if name == "content.xml":
            cls = root.get(q % ("office", "class")) or "text"
            kind = {"text": "odt", "text-global": "odt", "spreadsheet": "ods"}.get(cls, "odp")
            inner = root.find(q % ("office", "body"))
            if inner is not None:
                new = ET.Element(q % ("office", {"odt": "text", "ods": "spreadsheet", "odp": "presentation"}[kind]))
                new.extend(list(inner))
                for c in list(inner):
                    inner.remove(c)
                inner.append(new)
        for el in list(root.iter()):
            tag = el.tag if isinstance(el.tag, str) else ""
            if tag == q % ("style", "properties"):          # one element there, several here
                el.tag = q % ("style", "text-properties")
            elif tag == q % ("style", "style") or tag == q % ("style", "default-style"):
                for pr in el.findall(q % ("style", "properties")):
                    for sort in ("paragraph", "table-cell", "table-column", "table-row"):
                        ET.SubElement(el, q % ("style", sort + "-properties"), dict(pr.attrib))
                    under = pr.get(q % ("style", "text-underline"))
                    if under and under != "none":
                        pr.set(q % ("style", "text-underline-style"), "solid")
                    cross = pr.get(q % ("style", "text-crossing-out"))
                    if cross and cross != "none":
                        pr.set(q % ("style", "text-line-through-style"), "solid")
            elif tag in (q % ("text", "ordered-list"), q % ("text", "unordered-list")):
                el.tag = q % ("text", "list")
            elif tag == q % ("text", "footnote") or tag == q % ("text", "endnote"):
                el.tag = q % ("text", "note")
                for c in el:
                    c.tag = c.tag.replace("footnote-", "note-").replace("endnote-", "note-")
            elif tag == q % ("text", "h") and el.get(q % ("text", "level")):
                el.set(q % ("text", "outline-level"), el.get(q % ("text", "level")))
            elif tag == q % ("table", "sub-table"):
                el.tag = q % ("table", "table")
            for k in ("value", "value-type", "date-value", "time-value", "string-value", "boolean-value", "currency"):
                v = el.get(q % ("table", k))
                if v is not None:
                    el.set(q % ("office", k), v)
        parts[name] = ET.tostring(root, encoding="utf-8")
    # pictures of OpenOffice 1.x are named "#Pictures/..."
    parts["content.xml"] = parts["content.xml"].replace(b'"#Pictures/', b'"Pictures/')
    parts["mimetype"] = "application/vnd.oasis.opendocument." + {"odt": "text", "ods": "spreadsheet", "odp": "presentation"}[kind]
    return kind, markup._zip(parts, "mimetype")


# ================================================================ reading
def _or_office(read):
    """What our own reader cannot open, LibreOffice may."""
    @functools.wraps(read)
    def reader(data, ext="", *more):
        try:
            return read(data, ext, *more)
        except Locked:
            raise
        except Exception as e:          # a damaged file can break any reader in any way
            from ded.export import office_binary
            to = {"read_document": ".docx", "load_workbook": ".xlsx", "read_slides": ".pptx"}[read.__name__]
            if getattr(e, "final", False) or not data or not office_binary():
                raise
            try:
                plain = _by_office(data, ext, to)
            except FormatError:
                raise e
            return read(plain, to, *more)
    return reader


def _by_office(data, ext, to):
    from .shell import convert
    try:
        return convert(data, ext or ".bin", to)
    except FormatError as e:
        raise _final(_("The format of this file is unknown, or only LibreOffice can read it.") + "\n%s" % e)


def _final(text):
    """An error that LibreOffice cannot help with."""
    e = FormatError(text)
    e.final = True
    return e


def _wrong(kind, want):
    """A file of another program under a wrong name."""
    name = {"writer": _("Text"), "sheets": _("Sheets"), "slides": _("Slides")}.get(FAMILY.get(kind))
    if name and FAMILY.get(kind) != want:
        raise _final(_("This file belongs to another program of the office: %s") % name)


@_or_office
def read_document(data, ext=""):
    """(blocks, title, names of what is lost) of any document."""
    kind, content = open_up(data, ext)
    _wrong(kind, "writer")
    if kind in ("docx", "odt"):
        return markup.read_document(content)
    if kind == "doc":
        from . import doc97
        return doc97.read(content)
    if kind == "rtf":
        from . import rtf
        return rtf.read(content)
    if kind == "html":
        from . import webpage
        return webpage.read(content)
    if kind == "pdf":
        return read_pdf(content)
    if kind == "wri":
        from . import doc97
        got = doc97.read_plain(content)
        if got is not None:
            return got
    if kind == "text" and ext not in OFFICE:
        text = markup_text(content)
        return [("p", "", [(ln, "", None)]) for ln in re.split(r"\n\s*\n", text) if ln.strip()], "", []
    if not data:
        return [], "", []
    return markup.read_document(_by_office(content, ext, ".docx"))


def markup_text(data):
    from ded import encodings
    return encodings.decode(data)[0].lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")


def read_pdf(data):
    """The text of a PDF: there are only letters and places in it, so paragraphs are a guess."""
    import logging

    import pypdf
    logging.getLogger("pypdf").setLevel(logging.CRITICAL)
    try:
        pdf = pypdf.PdfReader(io.BytesIO(data))
        if pdf.is_encrypted and not pdf.decrypt(""):
            raise FormatError(_("The file is protected by a password of another program"))
        pages = []
        for page in pdf.pages:
            try:
                pages.append(_pdf_lines(page))
            except Exception:           # one page can be broken
                pages.append([])
        title = pdf.metadata.title if pdf.metadata else ""
    except FormatError:
        raise
    except Exception as e:
        raise FormatError(_("The file is damaged or is not a document") + "\n%s" % (str(e)[:200] or type(e).__name__))
    lines = [ln for p in pages for ln in p]
    if not lines:
        raise _final(_("There is no text in this PDF, only pictures of pages"))
    sizes = collections.Counter()
    for ln in lines:
        sizes[ln.size] += len(ln.text)
    usual = sizes.most_common(1)[0][0]
    big = sorted({ln.size for ln in lines if ln.size >= usual * 1.12 and len(ln.text) < 200}, reverse=True)
    levels = {size: min(i, 6) for i, size in enumerate(big, 1)}
    blocks = []
    for n, page in enumerate(pages):
        if n and blocks and blocks[-1] != ("page",):
            blocks.append(("page",))
        blocks += _pdf_blocks(page, levels, usual)
    while blocks and blocks[-1] == ("page",):
        blocks.pop()
    markup._tidy_depths(blocks)
    return blocks, str(title or "").strip(), [_("the look of the pages"), _("pictures")]


class _Line:
    def __init__(self, spans, size, x, y):
        self.spans, self.size, self.x, self.y = spans, size, x, y
        self.text = "".join(t for t, _m, _k in spans)


def _pdf_lines(page):
    lines, spans, where = [], [], []

    def end():
        if "".join(t for t, _m, _k in spans).strip():
            found = markup._join([(re.sub(r"[ \xa0]+", " ", t), m, k) for t, m, k in spans])
            found[0] = (found[0][0].lstrip(),) + found[0][1:]
            found[-1] = (found[-1][0].rstrip(),) + found[-1][1:]
            lines.append(_Line([x for x in found if x[0]], max(w[0] for w in where), where[0][1], where[0][2]))
        del spans[:], where[:]

    def part(text, cm, tm, font, size):
        name = str((font or {}).get("/BaseFont", ""))
        marks = "b" * bool(re.search("bold|black|heavy", name, re.I)) + "i" * bool(re.search("italic|oblique", name, re.I))
        scale = (abs(tm[3]) or abs(tm[1]) or 1) * (abs(cm[3]) or abs(cm[1]) or 1)
        for i, t in enumerate(re.split(r"\r\n|\r|\n", text)):
            if i:
                end()
            if t.strip():
                x, big = tm[4] * cm[0] + tm[5] * cm[2] + cm[4], size * scale
                if where and x - where[-1][3] > 2.5 * big:          # a column of a table
                    spans.append(("\t", "", None))
                where.append((round(big, 1), x, tm[4] * cm[1] + tm[5] * cm[3] + cm[5], x + len(t.strip()) * big * 0.55))
            if t:
                spans.append((_BAD_PDF.sub("", t), marks, None))
    page.extract_text(visitor_text=part)
    end()
    return lines


_BAD_PDF = re.compile("[\0-\x08\x0b-\x1f\ud800-\udfff\ufffe\uffff]")
_POINT = re.compile(r"([•●▪◦‣·■□○➢✓\uf0b7\uf0a7]|\d{1,3}[.)])\s+(?=\S)")


def _pdf_blocks(lines, levels, usual):
    long = sorted(len(ln.text) for ln in lines)
    wide = long[int(len(long) * 0.8)] if long else 0
    gaps = collections.Counter(round(a.y - b.y) for a, b in zip(lines, lines[1:]) if 0 < a.y - b.y < 4 * usual and len(a.text) > wide * 0.75)
    step = gaps.most_common(1)[0][0] if gaps and gaps.most_common(1)[0][1] > 1 else usual * 1.35
    places = []                 # where the points of lists begin, from the left
    for ln in lines:
        if _POINT.match(ln.text) and not any(abs(ln.x - x) < 6 for x in places):
            places.append(ln.x)
    places.sort()
    out, buf, rows = [], [], []

    def table():
        """Lines with places between their words: a table if there are several."""
        if len(rows) > 1 and len({len(r) for r in rows}) == 1:
            head = [[(t, m.replace("b", ""), k) for t, m, k in c] for c in rows[0]]
            out.append(("table", [head] + rows[1:], [""] * len(head)))
        else:
            out.extend(("p", "", [x for c in r for x in c + [("   ", "", None)]][:-1]) for r in rows)
        del rows[:]

    def flush():
        if not buf:
            return
        if rows:
            table()
        spans = []
        for ln in buf:
            if spans:
                t, m, k = spans[-1]
                if re.search(r"[^\W\d_][-\u2010\u00ad]$", t) and ln.text[:1].islower():
                    spans[-1] = (t[:-1], m, k)          # a word was divided
                else:
                    spans[-1] = (t + " ", m, k)
            spans += [(t.replace("\t", " "), m, k) for t, m, k in ln.spans]
        level = levels.get(buf[0].size)
        m = _POINT.match("".join(t for t, _m, _k in spans))
        if m and not level:
            left = m.end()
            while left:
                t, marks, k = spans.pop(0)
                if len(t) > left:
                    spans.insert(0, (t[left:], marks, k))
                left = max(0, left - len(t))
            mark = m.group(1)
            depth = min(range(len(places)), key=lambda i: abs(places[i] - buf[0].x)) if places else 0
            out.append(("li", min(depth, 5), int(mark[:-1]) if mark[0].isdigit() else None, markup._join(spans)))
        elif level:
            out.append(("h", level, markup._join([(t, m.replace("b", ""), k) for t, m, k in spans])))
        else:
            out.append(("p", "", markup._join(spans)))
        del buf[:]
    for ln in lines:
        if "\t" in ln.text and not _POINT.match(ln.text):
            flush()
            cells = [[]]
            for t, m, k in ln.spans:
                for i, piece in enumerate(t.split("\t")):
                    if i:
                        cells.append([])
                    if piece.strip():
                        cells[-1].append((piece.strip() if len(piece.strip()) > 1 else piece, m, k))
            if rows and len(rows[-1]) != len(cells):
                table()
            rows.append(cells)
            continue
        if buf:
            last = buf[-1]
            gap = last.y - ln.y
            if ln.size != last.size and (ln.size in levels or last.size in levels) or _POINT.match(ln.text) or gap > step * 1.3 or \
                    gap < 0 or abs(ln.x - last.x) > 60 or len(last.text) < wide * 0.6 and last.size not in levels:
                flush()
        buf.append(ln)
    flush()
    if rows:
        table()
    return out


@_or_office
def load_workbook(data, ext, book):
    """Fill the workbook from any file with tables."""
    from . import sheetio
    kind, content = open_up(data, ext)
    _wrong(kind, "sheets")
    lost = None
    if kind == "xlsx":
        z = zipfile.ZipFile(io.BytesIO(content))
        return sheetio.load_xlsx(book, content, set(z.namelist()), z)
    if kind == "ods":
        return sheetio.load_ods(book, zipfile.ZipFile(io.BytesIO(content)))
    if kind == "xlsb":
        from . import xlsb
        z = zipfile.ZipFile(io.BytesIO(content))
        lost = xlsb.load(book, z, z.namelist())
    elif kind == "xls":
        from . import xls97
        lost = xls97.load(book, content)
    elif kind == "html":
        from . import webpage
        lost = webpage.load_tables(book, content)
    elif kind in ("slk", "dif", "xml2003"):
        from . import gridfiles
        lost = {"slk": gridfiles.load_sylk, "dif": gridfiles.load_dif, "xml2003": gridfiles.load_xml2003}[kind](book, content)
    elif kind == "text" and ext not in OFFICE:
        return sheetio.load_csv(book, content, ext)
    else:
        content = _by_office(content, ext, ".xlsx")
        z = zipfile.ZipFile(io.BytesIO(content))
        return sheetio.load_xlsx(book, content, set(z.namelist()), z)
    book.lossy = ", ".join(sheetio._lost_name(k) for k in lost) if lost else False
    return None


@_or_office
def read_slides(data, ext=""):
    """(slides, pictures, theme, was it made by this program, what is lost)"""
    from . import deck
    kind, content = open_up(data, ext)
    _wrong(kind, "slides")
    if kind not in ("pptx", "ppt", "odp"):
        kind, content = "pptx", _by_office(content, ext, ".pptx")
    design = _("the design, places on the slide, animation, charts")
    if kind == "ppt":
        from . import ppt97
        slides, media = ppt97.read(content)
        return slides, media, "", False, design
    z = zipfile.ZipFile(io.BytesIO(content))
    if kind == "odp":
        slides, media = deck.read_odp(z)
        return slides, media, "", False, design
    slides, media, theme, own = deck.read_pptx(z, set(z.namelist()))
    return slides, media, theme, own, "" if own else design
