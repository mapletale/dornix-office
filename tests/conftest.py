import pytest

from ded import i18n
from dornix_office import tr

tr.install()


@pytest.fixture(autouse=True)
def english(monkeypatch, tmp_path):
    """Every test begins in English with an empty home folder."""
    for name in ("XDG_CONFIG_HOME", "XDG_DATA_HOME", "XDG_STATE_HOME", "APPDATA", "LOCALAPPDATA"):
        monkeypatch.setenv(name, str(tmp_path / name.lower()))
    i18n.set_language("en")
    yield
    i18n.set_language("en")
