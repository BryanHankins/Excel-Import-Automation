"""One entry point for everything:

  python -m drugtest_import setup        first-time setup
  python -m drugtest_import web          start the web app (add --open to open the browser)
  python -m drugtest_import desktop      start the desktop app
  python -m drugtest_import evaluate ... measure AI accuracy (see evaluate.py)
  python -m drugtest_import samples ...  make practice forms (see samples.py)
  python -m drugtest_import backup | restore | create-user | ... (see manage.py)
"""
import sys


def main(argv=None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    command = argv[0] if argv else ""
    if command == "web":
        from .web import main as web_main
        return web_main(argv[1:]) or 0
    if command == "desktop":
        from .app import main as desktop_main
        return desktop_main() or 0
    if command == "evaluate":
        from .evaluate import main as evaluate_main
        return evaluate_main(argv[1:])
    if command == "samples":
        from .samples import main as samples_main
        return samples_main(argv[1:])
    if command in ("", "-h", "--help", "help"):
        print(__doc__)
        from .manage import main as manage_main
        return manage_main(["--help"]) if command else 0
    from .manage import main as manage_main
    return manage_main(argv)


if __name__ == "__main__":
    sys.exit(main())
