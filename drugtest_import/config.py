"""Where the app keeps its data and its encryption key, so nothing has to be set by hand.

Data lives in a per-user folder outside the program folder:
  Windows  %LOCALAPPDATA%\\FormImport
  macOS    ~/Library/Application Support/FormImport
  Linux    ~/.local/share/formimport
That keeps the live database out of OneDrive/Dropbox, which can corrupt an open SQLite
file and would copy sensitive records to the cloud.

The encryption key goes in the operating system's credential store (Windows Credential
Manager, macOS Keychain) when available, otherwise in a key file only this user can read.

Environment variables still override everything: DRUGTEST_HOME (data folder), DRUGTEST_DB,
DRUGTEST_UPLOADS and DRUGTEST_KEY.
"""
import os
import sys

from .crypto import KEY_ENV, Cipher, ConfigError

APP_NAME = "FormImport"
KEYRING_SERVICE = "FormImport"
KEY_FILE = "secret.key"
SETUP_HINT = "Run setup first:  python -m drugtest_import setup"


def data_dir() -> str:
    if os.environ.get("DRUGTEST_HOME"):
        return os.path.abspath(os.environ["DRUGTEST_HOME"])
    if sys.platform == "win32":
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser(r"~\AppData\Local")
        return os.path.join(base, APP_NAME)
    if sys.platform == "darwin":
        return os.path.expanduser(f"~/Library/Application Support/{APP_NAME}")
    base = os.environ.get("XDG_DATA_HOME") or os.path.expanduser("~/.local/share")
    return os.path.join(base, APP_NAME.lower())


def db_path() -> str:
    """DRUGTEST_DB, else a drugtest.db left in the current folder by earlier versions, else the data folder."""
    if os.environ.get("DRUGTEST_DB"):
        return os.path.abspath(os.environ["DRUGTEST_DB"])
    if os.path.exists("drugtest.db"):
        return os.path.abspath("drugtest.db")
    return os.path.join(data_dir(), "drugtest.db")


def uploads_dir() -> str | None:
    return os.environ.get("DRUGTEST_UPLOADS")  # None: an "uploads" folder next to the database


def _keyring():
    """The OS credential store, or None if there isn't a usable one (e.g. a Linux server)."""
    try:
        import keyring
        from keyring.backends import fail
    except ImportError:
        return None
    try:
        backend = keyring.get_keyring()
    except Exception:  # a broken backend configuration
        return None
    return None if isinstance(backend, fail.Keyring) else keyring


def _key_file(database: str) -> str:
    return os.path.join(os.path.dirname(database), KEY_FILE)


def load_key(database: str | None = None) -> str | None:
    """The key for this database: DRUGTEST_KEY, else the credential store, else the key file."""
    if os.environ.get(KEY_ENV):
        return os.environ[KEY_ENV].strip()
    database = database or db_path()
    store = _keyring()
    if store:
        try:
            key = store.get_password(KEYRING_SERVICE, database)
        except Exception:
            key = None
        if key:
            return key
    path = _key_file(database)
    if os.path.exists(path):
        with open(path, encoding="ascii") as f:
            return f.read().strip()
    return None


def save_key(key: str, database: str | None = None) -> str:
    """Store the key for this database and say where it went."""
    Cipher(key)  # refuse anything that isn't a valid key before storing it
    database = database or db_path()
    store = _keyring()
    if store:
        try:
            store.set_password(KEYRING_SERVICE, database, key)
            return "the system credential store (Windows Credential Manager / macOS Keychain)"
        except Exception:
            pass  # fall back to a file
    os.makedirs(os.path.dirname(database), exist_ok=True)
    path = _key_file(database)
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w", encoding="ascii") as f:
        f.write(key)
    return f"the key file {path} (readable only by you)"


def cipher(database: str | None = None) -> Cipher:
    key = load_key(database)
    if not key:
        raise ConfigError(f"No encryption key found for {database or db_path()}. {SETUP_HINT}")
    return Cipher(key)


def open_database(database: str | None = None):
    """Open the configured database with its key. Raises ConfigError with a next step if it isn't set up."""
    from .storage import Database
    database = database or db_path()
    if not os.path.exists(database):
        raise ConfigError(f"No database at {database}. {SETUP_HINT}")
    return Database(database, cipher(database), uploads_dir())
