import os
import sys
import zipfile

import pytest

from drugtest_import import __main__ as entry
from drugtest_import import config, manage, web
from drugtest_import.crypto import Cipher, ConfigError, generate_key
from drugtest_import.forms import DRUG_TEST
from drugtest_import.storage import Database

PASSWORD = "a-long-test-password"


def run_setup(answers=("", "boss")):
    output, replies = [], iter(answers)
    code = manage.setup(ask=lambda prompt="": next(replies), ask_secret=lambda: PASSWORD, out=output.append)
    return code, "\n".join(output)


def test_data_folder_and_database_location(isolated_config, monkeypatch, tmp_path):
    assert config.data_dir() == str(isolated_config)
    assert config.db_path() == os.path.join(str(isolated_config), "drugtest.db")
    monkeypatch.delenv("DRUGTEST_HOME")
    monkeypatch.setattr(sys, "platform", "win32")
    monkeypatch.setenv("LOCALAPPDATA", r"C:\Users\Valued Customer\AppData\Local")
    folder = config.data_dir()  # outside the program folder, so never inside OneDrive
    assert folder.startswith(r"C:\Users\Valued Customer\AppData\Local") and folder.endswith("FormImport")
    monkeypatch.chdir(tmp_path)
    (tmp_path / "drugtest.db").write_bytes(b"")  # left in the program folder by an earlier version
    assert config.db_path() == str(tmp_path / "drugtest.db")
    monkeypatch.setenv("DRUGTEST_DB", "elsewhere.db")
    assert config.db_path() == str(tmp_path / "elsewhere.db")


def test_setup_creates_key_database_and_admin(isolated_config, monkeypatch):
    monkeypatch.setattr(manage, "check_ai", lambda: (True, "ready"))
    code, output = run_setup()
    assert code == 0 and "RECOVERY KEY" in output and "Created admin boss" in output
    key_file = isolated_config / "secret.key"
    assert key_file.exists()
    if os.name == "posix":
        assert oct(key_file.stat().st_mode & 0o777) == "0o600"
    key = key_file.read_text()
    assert key in output  # shown once so it can be written down
    db = config.open_database()
    assert db.get_user_by_name("boss")["role"] == "admin"
    db.close()
    code, output = run_setup(answers=())
    assert "Already set up" in output and "RECOVERY KEY" not in output


def test_setup_refuses_a_database_without_its_key(isolated_config):
    Database(str(isolated_config / "drugtest.db"), Cipher(generate_key())).close()
    with pytest.raises(ConfigError, match="set-key"):
        run_setup()


def test_set_key_checks_the_key_matches(isolated_config):
    key = generate_key()
    Database(config.db_path(), Cipher(key)).close()
    with pytest.raises(ConfigError):
        manage.set_key(ask_secret=lambda prompt="": generate_key(), out=lambda *a: None)
    manage.set_key(ask_secret=lambda prompt="": key, out=lambda *a: None)
    assert config.load_key() == key


def test_key_goes_to_the_credential_store_when_there_is_one(monkeypatch):
    stored = {}

    class FakeKeyring:
        @staticmethod
        def set_password(service, user, value):
            stored[(service, user)] = value

        @staticmethod
        def get_password(service, user):
            return stored.get((service, user))

    monkeypatch.setattr(config, "_keyring", lambda: FakeKeyring)
    key = generate_key()
    assert "credential store" in config.save_key(key)
    assert config.load_key() == key and not os.path.exists(os.path.join(config.data_dir(), "secret.key"))
    monkeypatch.setenv("DRUGTEST_KEY", "from-env-wins")
    assert config.load_key() == "from-env-wins"


def test_not_set_up_gives_next_step(capsys):
    with pytest.raises(ConfigError, match="Run setup first"):
        config.open_database()
    assert web.main([]) == 1
    assert "Run setup first" in capsys.readouterr().out
    assert entry.main(["list-forms"]) == 1


def test_backup_and_restore(isolated_config, monkeypatch, tmp_path):
    monkeypatch.setattr(manage, "check_ai", lambda: (True, "ready"))
    run_setup()
    db = config.open_database()
    db.add_entry(DRUG_TEST, {"name": "Bob Wilson", "test_date": "2025-09-18", "test_type": "Urine",
                             "result": "Negative"}, "boss")
    db.create_upload("note.png", b"photo", "drug-test", "boss")
    db.close()

    archive = manage.backup(str(tmp_path / "backups"))
    with zipfile.ZipFile(archive) as z:
        names = z.namelist()
        assert "drugtest.db" in names and any(n.startswith("uploads/") for n in names)
        assert not any("key" in n for n in names)  # the key is never in a backup

    with pytest.raises(ValueError, match="--force"):
        manage.restore(archive)
    messages = []
    manage.restore(archive, force=True, out=messages.append)
    assert "Backed up the current data" in messages[0]

    # A new computer: restore needs the recovery key first
    key = config.load_key()
    monkeypatch.setenv("DRUGTEST_HOME", str(tmp_path / "new-pc"))
    with pytest.raises(ConfigError, match="set-key"):
        manage.restore(archive)
    config.save_key(generate_key())  # the wrong key
    with pytest.raises(ConfigError):
        manage.restore(archive)
    assert not os.path.exists(config.db_path())  # nothing replaced
    config.save_key(key)
    manage.restore(archive)
    db = config.open_database()
    assert db.entries("drug-test")[0]["values"]["name"] == "Bob Wilson"
    assert db.upload_image(db.pending_uploads()[0]["id"]) == b"photo"
    db.close()


def test_entry_point_dispatch(capsys):
    assert entry.main(["where"]) == 0
    out = capsys.readouterr().out
    assert "Database:" in out and "not created yet" in out and "not found" in out
