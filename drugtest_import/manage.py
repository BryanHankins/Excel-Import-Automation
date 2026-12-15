"""Admin commands.

  python -m drugtest_import setup                 first-time setup: key, database, first admin, AI check
  python -m drugtest_import set-key               store an existing key (e.g. after moving to a new PC)
  python -m drugtest_import backup [--to FOLDER]  copy the database and pending photos to a zip
  python -m drugtest_import restore ZIP [--force] put a backup back
  python -m drugtest_import create-user NAME --role admin|reviewer|viewer
  python -m drugtest_import set-password NAME
  python -m drugtest_import import-csv PATH [--form FORM_KEY]
  python -m drugtest_import list-forms
  python -m drugtest_import check-ai
  python -m drugtest_import where                 show where data and the key are kept
  python -m drugtest_import gen-key               print a new key (advanced; setup does this for you)

(`python -m drugtest_import.manage ...` works the same.)
"""
import argparse
import getpass
import os
import shutil
import sqlite3
import sys
import tempfile
import zipfile
from datetime import datetime

from . import config
from .crypto import Cipher, ConfigError, generate_key
from .storage import ROLES, Database

ACTOR = f"cli:{getpass.getuser()}"


def ask_password() -> str:
    password = getpass.getpass("Password (12+ characters): ")
    if password != getpass.getpass("Repeat password: "):
        raise ValueError("Passwords don't match")
    return password


def check_ai() -> tuple[bool, str]:
    from . import extract
    if extract.ENGINE != "ollama":
        return True, f"Engine: {extract.ENGINE}, model {extract.MODEL}. Nothing to check locally."
    try:
        return True, extract.check_ollama()
    except extract.ExtractionError as e:
        return False, f"Not ready: {e}"


# --- setup and keys ---------------------------------------------------------------

def setup(ask=input, ask_secret=ask_password, out=print) -> int:
    database = config.db_path()
    out(f"Data folder: {os.path.dirname(database)}")
    key = config.load_key(database)
    if os.path.exists(database):
        if not key:
            raise ConfigError(f"A database already exists at {database} but its key isn't stored on this "
                              "computer. If you have the key, run:  python -m drugtest_import set-key")
        db = Database(database, Cipher(key), config.uploads_dir())  # also checks the key matches
        out("Already set up: the database and its key are in place.")
    else:
        key = generate_key()
        where = config.save_key(key, database)
        db = Database(database, Cipher(key), config.uploads_dir())
        db.log(ACTOR, "setup")
        out(f"\nCreated the database and stored its encryption key in {where}.")
        out("\n" + "=" * 70)
        out("RECOVERY KEY - write this down or save it in a password manager NOW:\n")
        out(f"    {key}\n")
        out("If this computer dies or is replaced, you need this key (and a backup)")
        out("to get your records back. Nobody, including the developer, can recover them without it.")
        out("=" * 70)
        ask("\nPress Enter once you've saved the recovery key... ")
    try:
        if db.user_count() == 0:
            out("\nCreate the first admin account (you'll sign in to the web app with it).")
            while True:
                username = ask("Admin username: ").strip()
                try:
                    db.create_user(username, ask_secret(), "admin", ACTOR)
                    out(f"Created admin {username}.")
                    break
                except ValueError as e:
                    out(f"  {e}. Try again.")
    finally:
        db.close()
    ready, message = check_ai()
    out(f"\nAI check: {message}")
    out("\nNext: double-click start-web.bat (or run:  python -m drugtest_import web)")
    if not ready:
        out("Reading photos needs Ollama first: install it from https://ollama.com, then run "
            "ollama pull qwen3-vl:8b")
    return 0


def set_key(ask_secret=getpass.getpass, out=print) -> int:
    database = config.db_path()
    key = ask_secret("Paste the recovery key (it won't be shown): ").strip()
    cipher = Cipher(key)  # validates the format
    if os.path.exists(database):
        Database(database, cipher, config.uploads_dir()).close()  # raises if it's the wrong key
    out(f"Key stored in {config.save_key(key, database)}.")
    return 0


# --- backup and restore -----------------------------------------------------------

def backup(destination: str | None = None) -> str:
    """Zip a consistent copy of the database plus photos waiting for review. The key is NOT included."""
    database = config.db_path()
    if not os.path.exists(database):
        raise ConfigError(f"No database at {database}. {config.SETUP_HINT}")
    destination = destination or os.path.join(os.path.dirname(database), "backups")
    os.makedirs(destination, exist_ok=True)
    path = os.path.join(destination, f"formimport-backup-{datetime.now():%Y%m%d-%H%M%S}.zip")
    uploads = config.uploads_dir() or os.path.join(os.path.dirname(database), "uploads")
    with tempfile.TemporaryDirectory() as tmp:
        snapshot = os.path.join(tmp, "drugtest.db")
        source, target = sqlite3.connect(database), sqlite3.connect(snapshot)
        try:
            source.backup(target)  # safe even while the app is running
        finally:
            source.close()
            target.close()
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.write(snapshot, "drugtest.db")
            if os.path.isdir(uploads):
                for name in sorted(os.listdir(uploads)):
                    if name.endswith(".bin"):
                        z.write(os.path.join(uploads, name), f"uploads/{name}")
    return path


def restore(archive: str, force: bool = False, out=print) -> str:
    database = config.db_path()
    uploads = config.uploads_dir() or os.path.join(os.path.dirname(database), "uploads")
    with zipfile.ZipFile(archive) as z:
        names = z.namelist()
        if "drugtest.db" not in names:
            raise ValueError(f"{archive} isn't a Form Import backup.")
        with tempfile.TemporaryDirectory() as tmp:
            z.extract("drugtest.db", tmp)
            restored = os.path.join(tmp, "drugtest.db")
            key = config.load_key(database)
            if not key:
                raise ConfigError("No key stored on this computer. Run set-key with the recovery key first.")
            Database(restored, Cipher(key), os.path.join(tmp, "uploads")).close()  # wrong key -> stop here
            if os.path.exists(database):
                if not force:
                    raise ValueError(f"A database already exists at {database}. Add --force to replace it "
                                     "(a backup of the current one is made first).")
                out(f"Backed up the current data to {backup()}")
            os.makedirs(os.path.dirname(database), exist_ok=True)
            try:
                shutil.copyfile(restored, database)
            except PermissionError as e:
                raise ValueError("Couldn't replace the database. Close the web and desktop apps, then try again.") from e
        os.makedirs(uploads, exist_ok=True)
        for name in names:
            if name.startswith("uploads/") and name.endswith(".bin"):
                with z.open(name) as src, open(os.path.join(uploads, os.path.basename(name)), "wb") as dst:
                    shutil.copyfileobj(src, dst)
    return database


# --- command line -----------------------------------------------------------------

def main(argv=None) -> int:
    parser = argparse.ArgumentParser(prog="python -m drugtest_import",
                                     description="Form Import admin commands.")
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("setup", help="first-time setup: key, database, first admin, AI check")
    commands.add_parser("set-key", help="store an existing recovery key on this computer")
    bk = commands.add_parser("backup", help="copy the database and pending photos to a zip file")
    bk.add_argument("--to", help="folder for the backup (default: a 'backups' folder next to the data)")
    rs = commands.add_parser("restore", help="put a backup zip back")
    rs.add_argument("archive")
    rs.add_argument("--force", action="store_true", help="replace existing data (it's backed up first)")
    commands.add_parser("where", help="show where the data and key are kept")
    commands.add_parser("gen-key", help="print a new encryption key (setup does this for you)")
    create = commands.add_parser("create-user", help="add a user")
    create.add_argument("username")
    create.add_argument("--role", choices=ROLES, required=True)
    reset = commands.add_parser("set-password", help="reset a user's password")
    reset.add_argument("username")
    imp = commands.add_parser("import-csv", help="import records from a CSV (headers = field labels or keys)")
    imp.add_argument("path")
    imp.add_argument("--form", default="drug-test", help="form type key (see list-forms)")
    commands.add_parser("list-forms", help="list form types and their keys")
    commands.add_parser("check-ai", help="check the AI engine is set up (Ollama running, model downloaded)")
    args = parser.parse_args(argv)

    try:
        if args.command == "gen-key":
            print(generate_key())
            print("Store this key somewhere safe (e.g. a password manager). Without it the data can't be read.",
                  file=sys.stderr)
            return 0
        if args.command == "check-ai":
            ready, message = check_ai()
            print(message, file=sys.stdout if ready else sys.stderr)
            return 0 if ready else 1
        if args.command == "setup":
            return setup()
        if args.command == "set-key":
            return set_key()
        if args.command == "where":
            database = config.db_path()
            print(f"Database: {database}{'' if os.path.exists(database) else '  (not created yet)'}")
            print(f"Key: {'found' if config.load_key(database) else 'not found - run setup or set-key'}")
            return 0
        if args.command == "backup":
            path = backup(args.to)
            print(f"Backup written to {path}\nIt does NOT contain the key - keep the recovery key separately.")
            return 0
        if args.command == "restore":
            print(f"Restored into {restore(args.archive, args.force)}")
            return 0
        db = config.open_database()
        try:
            if args.command == "create-user":
                db.create_user(args.username, ask_password(), args.role, ACTOR)
                print(f"Created {args.role} {args.username}")
            elif args.command == "set-password":
                user = db.get_user_by_name(args.username)
                if not user:
                    raise ValueError(f"No user {args.username!r}")
                db.update_user(user["id"], ACTOR, password=ask_password())
                print(f"Password updated for {args.username}")
            elif args.command == "import-csv":
                form = db.get_form(args.form)
                if not form:
                    raise ValueError(f"No form type {args.form!r}. See list-forms.")
                imported, skipped = db.import_csv(args.path, ACTOR, form)
                print(f"Imported {imported} {form.name} records, skipped {skipped} incomplete rows")
            elif args.command == "list-forms":
                for form in db.forms():
                    print(f"{form.key:24} {form.name} ({db.count(form.key)} records)")
        finally:
            db.close()
    except (ConfigError, ValueError, OSError, zipfile.BadZipFile) as e:
        print(f"Error: {e}", file=sys.stderr)
        return 1
    except (KeyboardInterrupt, EOFError):
        print("\nCancelled.", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
