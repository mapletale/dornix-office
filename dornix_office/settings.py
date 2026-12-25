"""Settings of the office itself. The theme, language, mouse and so on are shared with ded."""

import json
import os
import sys

from ded import config
from ded.buffer import write_private

DEFAULTS = {
    "currency": "",             # empty: by the interface language
    "decimal": "",              # "." or ","; empty: by the interface language
    "local_functions": True,    # =СУММ(A1:A5) instead of =SUM(A1:A5) in the Russian interface
    "first_weekday": 0,         # 0: Monday, 6: Sunday
    "reminders": True,
    "calendar": "",             # another calendar file, for example in a synchronised folder
    "contacts": "",
}


def _dir(windows, variable, home):
    if sys.platform == "win32":
        base = os.environ.get(windows) or os.path.expanduser("~")
    else:
        base = os.environ.get(variable) or os.path.expanduser(home)
    return os.path.join(base, "dornix-office")


def config_dir():
    return _dir("APPDATA", "XDG_CONFIG_HOME", "~/.config")


def data_dir():
    return _dir("APPDATA", "XDG_DATA_HOME", "~/.local/share")


def state_dir():
    return _dir("LOCALAPPDATA", "XDG_STATE_HOME", "~/.local/state")


def path():
    return os.path.join(config_dir(), "office.json")


def load():
    cfg = dict(DEFAULTS)
    try:
        with open(path(), encoding="utf-8-sig") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return cfg
    if isinstance(data, dict):
        for k, v in data.items():
            if k in DEFAULTS and type(v) is type(DEFAULTS[k]):
                cfg[k] = v
    if cfg["decimal"] not in ("", ".", ","):
        cfg["decimal"] = ""
    cfg["first_weekday"] %= 7
    return cfg


def save(cfg):
    try:
        os.makedirs(config_dir(), exist_ok=True)
        write_private(path(), json.dumps(cfg, ensure_ascii=False, indent=1).encode("utf-8"))
    except OSError:
        pass


def data_file(cfg, key, name):
    """Path of the personal calendar or address book."""
    return os.path.expanduser(cfg[key]) if cfg[key] else os.path.join(data_dir(), name)


def first_language():
    """On the very first start speak the language of the system, if we know it."""
    if os.path.exists(config.config_path()):
        return None
    names = [os.environ.get(n, "") for n in ("LC_ALL", "LC_MESSAGES", "LANG")]
    if sys.platform == "win32":
        try:
            import ctypes
            lang = ctypes.windll.kernel32.GetUserDefaultUILanguage() & 0x3ff
            names.insert(0, {0x19: "ru", 0x0c: "fr"}.get(lang, ""))
        except Exception:
            pass
    for name in names:
        if name:
            return name[:2] if name[:2] in ("ru", "fr") else None
    return None
