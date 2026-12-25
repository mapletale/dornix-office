"""The command line."""

import argparse
import os
import sys

from ded import config, encodings
from ded.i18n import _, set_language

from . import __version__, settings, tr


def main(argv=None):
    try:
        os.getcwd()
    except OSError:             # the folder was deleted while the shell was in it
        os.chdir(os.path.expanduser("~"))
    tr.install()
    set_language(settings.first_language() or config.load_config()["language"])
    from .shell import PROGRAMS, Office
    ap = argparse.ArgumentParser(
        prog="dornix", formatter_class=argparse.RawDescriptionHelpFormatter,
        description=_("Dornix Office - text, sheets, database, slides, calendar and contacts in the terminal."),
        epilog=_("Programs:") + "\n" + "\n".join("  %-10s %s" % (n, _(p[3])) for n, p in PROGRAMS.items()))
    ap.add_argument("files", nargs="*", metavar=_("[program] file"),
                    help=_("name of a program, files to open, or both; nothing - the home screen"))
    ap.add_argument("-e", "--encoding", help=_("file encoding (utf-8, cp1251, koi8-r, cp866 ...)"))
    ap.add_argument("-c", "--convert", metavar=_("NEW-FILE"),
                    help=_("convert the file without opening a window: dornix table.xlsx -c table.csv"))
    ap.add_argument("-V", "--version", action="version", version="Dornix Office " + __version__)
    args = ap.parse_args(argv)
    if args.encoding:
        try:
            args.encoding = encodings.normalize(args.encoding)
        except LookupError:
            ap.error(_("unknown encoding: %s") % args.encoding)
    files, program = args.files, None
    if files and files[0] in PROGRAMS and not os.path.exists(files[0]):
        program, files = files[0], files[1:]
    if args.convert:
        from .converter import run
        if len(files) != 1:
            ap.error(_("--convert needs one file"))
        sys.exit(run(files[0], args.convert))
    if not sys.stdin.isatty() or not sys.stdout.isatty():
        sys.stderr.write(_("dornix: a terminal is required") + "\n")
        sys.exit(1)
    Office(files, program, args).run()
    sys.stdout.flush()
    sys.stderr.flush()
    os._exit(0)
