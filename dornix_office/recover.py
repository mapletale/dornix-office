"""Recovery copies of office documents.

ded keeps copies of unsaved text and knows which of them were left by a crash. Office documents
need the same, but in a folder of their own: ded must not offer a spreadsheet as a text. So this
is a second, separate instance of ded's module that looks into another folder.
"""

import importlib.util
import os

from . import settings

_spec = importlib.util.find_spec("ded.recovery")
_module = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(_module)
_module.folder = lambda: os.path.join(settings.state_dir(), "autosave")
_module._locks = lambda: os.path.join(settings.state_dir(), "running")

Copies = _module.Copies
