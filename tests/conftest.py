import pytest

from drugtest_import import config


@pytest.fixture(autouse=True)
def isolated_config(tmp_path_factory, monkeypatch):
    """Never touch the real data folder or the system credential store (e.g. Windows Credential Manager)."""
    home = tmp_path_factory.mktemp("home")
    monkeypatch.setenv("DRUGTEST_HOME", str(home))
    for name in ("DRUGTEST_DB", "DRUGTEST_KEY", "DRUGTEST_UPLOADS"):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setattr(config, "_keyring", lambda: None)
    return home
