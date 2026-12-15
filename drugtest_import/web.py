"""Web app: sign in, upload photos, review what the AI read, browse and export records.

Run with:  python -m drugtest_import.web   (or: uvicorn --factory drugtest_import.web:create_app)
"""
import io
import logging
import os
import secrets
import tempfile
import time
import unicodedata
import urllib.parse
from collections import defaultdict
from contextlib import asynccontextmanager
from datetime import date

from fastapi import Depends, FastAPI, File, Form, Request, UploadFile
from fastapi.responses import HTMLResponse, PlainTextResponse, RedirectResponse, Response
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from PIL import Image, UnidentifiedImageError
from pydantic import ValidationError
from starlette.formparsers import MultiPartParser
from starlette.middleware.sessions import SessionMiddleware

from . import config
from .crypto import ConfigError, hash_password, verify_password
from . import extract
from .extract import ExtractionError, extract_fields
from .forms import FIELD_TYPES, FieldDef, FormTemplate, make_key, normalize, validate
from .storage import ROLES, Database, FormInUse
from .workers import DaemonPool

log = logging.getLogger(__name__)
HERE = os.path.dirname(__file__)

ROLE_RANK = {"viewer": 0, "reviewer": 1, "admin": 2}
SESSION_MAX_AGE = 8 * 3600
IDLE_TIMEOUT = 30 * 60
MAX_UPLOAD_BYTES = 15 * 1024 * 1024
MAX_FILES_PER_UPLOAD = 50
MAX_REQUEST_BYTES = 200 * 1024 * 1024  # whole upload request; also cap it at the reverse proxy
LOGIN_ATTEMPTS = 5  # wrong passwords for one account from one address before it's paused there
LOGIN_ATTEMPTS_PER_ADDRESS = 20  # wrong passwords from one address, any accounts
LOGIN_WINDOW = 15 * 60
REVIEW_CLAIM_SECONDS = 10 * 60  # how long an opened photo is held for the reviewer who opened it
# MPO is how many phones save JPEGs (a normal JPEG with extra preview images)
IMAGE_TYPES = {"JPEG": "image/jpeg", "MPO": "image/jpeg", "PNG": "image/png", "WEBP": "image/webp"}

# Keep uploaded photos in memory while parsing instead of spooling them to an unencrypted
# temp file (Starlette's default spills parts over 1 MB to disk).
MultiPartParser.spool_max_size = MAX_UPLOAD_BYTES + 1024 * 1024
# Compared against when a username doesn't exist, so response time doesn't reveal valid usernames
DUMMY_HASH = hash_password("timing-equaliser")

SECURITY_HEADERS = {
    "Content-Security-Policy": "default-src 'self'; img-src 'self'; style-src 'self'; script-src 'none'; "
                               "frame-ancestors 'none'; form-action 'self'; base-uri 'none'",
    "X-Content-Type-Options": "nosniff",
    "X-Frame-Options": "DENY",
    "Referrer-Policy": "no-referrer",
    "Cache-Control": "no-store",
}


class Redirect(Exception):
    def __init__(self, url: str):
        self.url = url


class Forbidden(Exception):
    pass


class BadRequest(Exception):
    pass


def create_app(db: Database | None = None, extractor=extract_fields, workers: int | None = None) -> FastAPI:
    if db is None:
        db = config.open_database()
    secure_cookies = os.environ.get("DRUGTEST_INSECURE_COOKIES") != "1"

    pool = DaemonPool(workers or extract.PARALLEL)

    @asynccontextmanager
    async def lifespan(app):
        yield
        pool.shutdown(cancel_futures=True)

    app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None, lifespan=lifespan)

    # Registered before SessionMiddleware so it runs inside it and can see the session. It rejects
    # anonymous or oversized uploads before the body is read, rather than after parsing it.
    @app.middleware("http")
    async def guard_uploads(request: Request, call_next):
        if request.method == "POST" and request.url.path == "/uploads":
            if not request.session.get("user_id"):
                return RedirectResponse("/login", status_code=303)
            length = request.headers.get("content-length", "")
            if not length.isdigit():
                return PlainTextResponse("Uploads must say how large they are.", status_code=411)
            if int(length) > MAX_REQUEST_BYTES:
                return PlainTextResponse(f"Upload too large: send at most {MAX_REQUEST_BYTES // (1024 * 1024)} MB "
                                         "at a time.", status_code=413)
        return await call_next(request)

    app.add_middleware(
        SessionMiddleware, secret_key=db.cipher.session_secret, session_cookie="drugtest_session",
        max_age=SESSION_MAX_AGE, same_site="strict", https_only=secure_cookies,
    )
    app.mount("/static", StaticFiles(directory=os.path.join(HERE, "static")), name="static")
    templates = Jinja2Templates(directory=os.path.join(HERE, "templates"))
    failed_logins: dict[tuple, list[float]] = defaultdict(list)  # (username, address) or (address,)
    lockouts_logged: dict[tuple, float] = {}
    opened_uploads: dict[str, tuple[str, float]] = {}  # upload id -> (username, when opened)
    app.state.db, app.state.pool = db, pool

    @app.middleware("http")
    async def security_headers(request: Request, call_next):
        response = await call_next(request)
        for name, value in SECURITY_HEADERS.items():
            response.headers.setdefault(name, value)
        return response

    @app.exception_handler(Redirect)
    async def on_redirect(request: Request, exc: Redirect):
        return RedirectResponse(exc.url, status_code=303)

    @app.exception_handler(Forbidden)
    async def on_forbidden(request: Request, exc: Forbidden):
        return render(request, "message.html", {"title": "Not allowed",
                      "message": "Your account doesn't have access to this page."}, status_code=403)

    @app.exception_handler(BadRequest)
    async def on_bad_request(request: Request, exc: BadRequest):
        return render(request, "message.html", {"title": "Request rejected", "message": str(exc)}, status_code=400)

    # --- helpers ----------------------------------------------------------

    def csrf_token(request: Request) -> str:
        if "csrf" not in request.session:
            request.session["csrf"] = secrets.token_urlsafe(32)
        return request.session["csrf"]

    async def check_csrf(request: Request) -> None:
        form = await request.form()
        expected = request.session.get("csrf")
        if not expected or not secrets.compare_digest(str(form.get("csrf", "")), expected):
            raise BadRequest("Your session expired or the form was stale. Go back, reload the page and try again.")

    def render(request: Request, template: str, context: dict | None = None, status_code: int = 200):
        context = dict(context or {})
        context.setdefault("user", getattr(request.state, "user", None))
        context["csrf"] = csrf_token(request)
        context["can"] = lambda role: bool(context["user"]) and ROLE_RANK[context["user"]["role"]] >= ROLE_RANK[role]
        return templates.TemplateResponse(request, template, context, status_code=status_code)

    def current_user(request: Request) -> dict:
        session = request.session
        user_id = session.get("user_id")
        user = db.get_user(user_id) if user_id else None
        now = time.time()
        if (not user or not user["active"]
                or session.get("sv") != user["session_version"]  # signed out, or password/role changed
                or now - session.get("last_seen", 0) > IDLE_TIMEOUT
                or now - session.get("login_at", 0) > SESSION_MAX_AGE):  # cookie refreshes don't extend this
            session.clear()
            raise Redirect("/login")
        request.session["last_seen"] = int(time.time())
        request.state.user = user
        return user

    def require(role: str):
        def dependency(user: dict = Depends(current_user)) -> dict:
            if ROLE_RANK[user["role"]] < ROLE_RANK[role]:
                raise Forbidden()
            return user
        return dependency

    viewer, reviewer, admin = require("viewer"), require("reviewer"), require("admin")

    def run_extraction(upload_id: str) -> None:
        try:
            upload = db.get_upload(upload_id)
            form = db.get_form(upload["form_key"]) if upload else None
            if not form:
                return  # skipped or form type deleted while queued
            image = db.upload_image(upload_id)
            values, uncertain = extractor(io.BytesIO(image), form)
            db.set_extraction(upload_id, {"values": values, "uncertain": uncertain})
        except (ExtractionError, OSError) as e:
            db.set_extraction(upload_id, None, str(e))
        except Exception:
            log.exception("Extraction failed for upload %s", upload_id)
            db.set_extraction(upload_id, None, "Unexpected error while reading the image.")

    # Re-queue anything that was still being read when the server last stopped
    for upload in db.pending_uploads():
        if upload["status"] == "reading":
            pool.submit(run_extraction, upload["id"])

    def get_form_or_400(key: str) -> FormTemplate:
        form = db.get_form(key)
        if not form:
            raise BadRequest("Unknown form type.")
        return form

    # --- sign in ----------------------------------------------------------

    @app.get("/login", response_class=HTMLResponse)
    def login_page(request: Request):
        return render(request, "login.html", {"no_users": db.user_count() == 0})

    def recent_failures(key: tuple) -> list[float]:
        cutoff = time.time() - LOGIN_WINDOW
        failed_logins[key] = [t for t in failed_logins[key] if t > cutoff]
        return failed_logins[key]

    def forget_old_failures() -> None:
        """Keep the in-memory counters from growing without limit when many usernames are tried."""
        if len(failed_logins) > 10_000:
            cutoff = time.time() - LOGIN_WINDOW
            for key in [k for k, times in failed_logins.items() if not times or times[-1] < cutoff]:
                del failed_logins[key]
            for key in [k for k, t in lockouts_logged.items() if t < cutoff]:
                del lockouts_logged[key]

    @app.post("/login")
    async def login(request: Request, username: str = Form(""), password: str = Form("")):
        await check_csrf(request)
        address = request.client.host if request.client else "-"
        account_key, address_key = (username.strip().lower(), address), (address,)
        # Pausing per account *and address* means a stranger guessing passwords can't lock the
        # real user out from their own computer; the per-address limit stops password spraying.
        if (len(recent_failures(account_key)) >= LOGIN_ATTEMPTS
                or len(recent_failures(address_key)) >= LOGIN_ATTEMPTS_PER_ADDRESS):
            lock_key = account_key if len(failed_logins[account_key]) >= LOGIN_ATTEMPTS else address_key
            if time.time() - lockouts_logged.get(lock_key, 0) > LOGIN_WINDOW:  # log once per window
                lockouts_logged[lock_key] = time.time()
                db.log(f"address {address}", "login.locked")
            return render(request, "login.html", {"error": "Too many failed attempts. Try again in 15 minutes."},
                          status_code=429)
        user = db.get_user_by_name(username) if username.strip() else None
        valid = verify_password(password, user["password_hash"] if user else DUMMY_HASH)
        if not (user and valid and user["active"]):
            forget_old_failures()
            failed_logins[account_key].append(time.time())
            failed_logins[address_key].append(time.time())
            # Don't store what was typed for unknown accounts: it's sometimes a password
            db.log(user["username"] if user else "(unknown user)", "login.failed", detail=f"from {address}")
            return render(request, "login.html", {"error": "Wrong username or password."}, status_code=401)
        failed_logins.pop(account_key, None)
        request.session.clear()  # new session id contents on login
        now = int(time.time())
        request.session.update({"user_id": user["id"], "sv": user["session_version"], "login_at": now,
                                "last_seen": now, "csrf": secrets.token_urlsafe(32)})
        db.record_login(user["id"])
        db.log(user["username"], "login")
        return RedirectResponse("/", status_code=303)

    @app.post("/logout")
    async def logout(request: Request, user: dict = Depends(current_user)):
        await check_csrf(request)
        db.log(user["username"], "logout")
        db.end_sessions(user["id"])  # the cookie can't be revoked on its own, so retire its version
        request.session.clear()
        return RedirectResponse("/login", status_code=303)

    @app.get("/")
    def home(user: dict = Depends(current_user)):
        return RedirectResponse("/review" if ROLE_RANK[user["role"]] >= ROLE_RANK["reviewer"] else "/records",
                                status_code=303)

    # --- upload and review -----------------------------------------------

    @app.get("/review", response_class=HTMLResponse)
    def review_index(request: Request, user: dict = Depends(reviewer)):
        uploads = db.pending_uploads()
        names = {f.key: f.name for f in db.forms()}
        return render(request, "review_index.html", {
            "uploads": uploads, "reading": any(u["status"] == "reading" for u in uploads),
            "forms": db.forms(), "form_names": names, "selected": request.session.get("last_form"),
            "max_files": MAX_FILES_PER_UPLOAD, "max_mb": MAX_UPLOAD_BYTES // (1024 * 1024),
        })

    @app.post("/uploads")
    async def upload(request: Request, files: list[UploadFile] = File(...), form_key: str = Form(""),
                     user: dict = Depends(reviewer)):
        await check_csrf(request)
        form = get_form_or_400(form_key)
        files = [f for f in files if f.filename]
        if not files:
            raise BadRequest("Choose at least one photo.")
        if len(files) > MAX_FILES_PER_UPLOAD:
            raise BadRequest(f"Upload at most {MAX_FILES_PER_UPLOAD} photos at a time.")
        request.session["last_form"] = form.key
        accepted, rejected = [], []
        for f in files:
            data = await f.read(MAX_UPLOAD_BYTES + 1)
            if len(data) > MAX_UPLOAD_BYTES or not image_format(data):
                rejected.append(f.filename)
                continue
            accepted.append(db.create_upload(f.filename, data, form.key, user["username"]))
        for upload_id in accepted:
            pool.submit(run_extraction, upload_id)
        if rejected:
            return render(request, "message.html", {
                "title": "Some files were skipped",
                "message": f"{len(accepted)} photo(s) uploaded. These weren't JPEG/PNG/WebP images under "
                           f"{MAX_UPLOAD_BYTES // (1024 * 1024)} MB: {', '.join(rejected)}",
                "link": "/review/next", "link_text": "Start reviewing",
            }, status_code=400 if not accepted else 200)
        return RedirectResponse("/review/next", status_code=303)

    def opened_by_other(upload_id: str, username: str) -> str | None:
        """Who else has this photo open right now, if anyone."""
        holder = opened_uploads.get(upload_id)
        if holder and holder[0] != username and time.time() - holder[1] < REVIEW_CLAIM_SECONDS:
            return holder[0]
        return None

    @app.get("/review/next")
    def review_next(user: dict = Depends(reviewer)):
        uploads = db.pending_uploads()
        free = [u for u in uploads if not opened_by_other(u["id"], user["username"])]
        if not free:
            return RedirectResponse("/review" + ("?busy=1" if uploads else ""), status_code=303)
        return RedirectResponse(f"/review/{free[0]['id']}", status_code=303)

    def get_upload_or_404(upload_id: str) -> dict:
        try:
            upload = db.get_upload(upload_id)
        except ValueError:
            upload = None
        if not upload:
            raise Redirect("/review/next")
        return upload

    def review_context(upload: dict, form: FormTemplate, values: dict | None = None, **extra) -> dict:
        extraction = upload["extraction"] or {}
        if values is None:
            values = normalize(form, extraction.get("values", {}))
        uploads = db.pending_uploads()
        position = next((i for i, u in enumerate(uploads) if u["id"] == upload["id"]), 0)
        return {"upload": upload, "form": form, "values": values, "uncertain": set(extraction.get("uncertain", [])),
                "position": position + 1, "total": len(uploads), "problems": {}, **extra}

    @app.get("/review/{upload_id}", response_class=HTMLResponse)
    def review(request: Request, upload_id: str, user: dict = Depends(reviewer)):
        upload = get_upload_or_404(upload_id)
        other = opened_by_other(upload_id, user["username"])
        if not other:
            already_open = opened_uploads.get(upload_id, ("",))[0] == user["username"]
            opened_uploads[upload_id] = (user["username"], time.time())
            if not already_open:  # the page refreshes itself while reading; log the first look only
                db.log(user["username"], "upload.view", upload_id)
        return render(request, "review.html", review_context(upload, get_form_or_400(upload["form_key"]),
                                                             also_open_by=other))

    @app.get("/uploads/{upload_id}/image")
    def upload_image(upload_id: str, user: dict = Depends(reviewer)):
        get_upload_or_404(upload_id)
        try:
            data = db.upload_image(upload_id)
        except FileNotFoundError:
            return Response(status_code=404)
        return Response(data, media_type=IMAGE_TYPES.get(image_format(data), "application/octet-stream"))

    @app.post("/review/{upload_id}")
    async def review_submit(request: Request, upload_id: str, user: dict = Depends(reviewer)):
        await check_csrf(request)
        submitted = await request.form()
        upload = get_upload_or_404(upload_id)
        if submitted.get("action") == "skip":
            db.delete_upload(upload_id)
            opened_uploads.pop(upload_id, None)
            db.log(user["username"], "upload.skip", upload_id)
            return RedirectResponse("/review/next", status_code=303)

        form = get_form_or_400(upload["form_key"])
        values = normalize(form, {key: submitted.get(f"field_{key}") for key in form.keys})
        context = review_context(upload, form, values=values)
        problems = validate(form, values)
        if problems:
            return render(request, "review.html", {**context, "problems": problems,
                          "error": "Fix the highlighted fields before saving."}, status_code=422)
        if context["uncertain"] and not submitted.get("confirm_uncertain"):
            return render(request, "review.html", {**context, "error":
                          "Tick the box to confirm you checked the hard-to-read fields against the photo."},
                          status_code=422)
        duplicate = db.find_duplicate(form, values)
        if duplicate and not submitted.get("confirm_duplicate"):
            return render(request, "review.html", {**context, "duplicate": duplicate}, status_code=409)
        opened_uploads.pop(upload_id, None)
        if db.save_upload_as_entry(upload_id, form, values, user["username"]) is None:
            return render(request, "message.html", {
                "title": "Already done", "link": "/review/next", "link_text": "Next photo",
                "message": "Another reviewer saved or skipped this photo while you had it open, so your copy "
                           "wasn't saved. Check the record on the Records page if you made corrections."},
                status_code=409)
        return RedirectResponse("/review/next", status_code=303)

    # --- records ----------------------------------------------------------

    def filtered_entries(form: FormTemplate, q: str, flag: str, start: str, end: str) -> list[dict]:
        entries = db.entries(form.key)
        q = q.strip().lower()
        if q:
            entries = [e for e in entries if any(q in str(v).lower() for v in e["values"].values() if v)]
        if flag and form.flag_field:
            if flag == "*flagged":
                entries = [e for e in entries if e["values"].get(form.flag_field) in form.flag_values]
            else:
                entries = [e for e in entries if e["values"].get(form.flag_field) == flag]
        if form.date_field:
            if start:
                entries = [e for e in entries if (e["values"].get(form.date_field) or "") >= start]
            if end:
                entries = [e for e in entries if (e["values"].get(form.date_field) or "9999") <= end]
        return entries

    def filter_summary(form, q, flag, start, end) -> str:
        """For the audit log. The search text is left out: it's usually a person's name, and the log isn't encrypted."""
        parts = (["search"] if q.strip() else []) + [f"{k}={v}" for k, v in
                                                     (("flag", flag), ("from", start), ("to", end)) if v]
        return "; ".join([form.key] + parts)

    def records_form(form_key: str) -> FormTemplate:
        forms = db.forms()
        if not form_key:
            return forms[0]
        return get_form_or_400(form_key)

    @app.get("/records", response_class=HTMLResponse)
    def records(request: Request, form: str = "", q: str = "", flag: str = "", start: str = "", end: str = "",
                user: dict = Depends(viewer)):
        selected = records_form(form)
        rows = filtered_entries(selected, q, flag, start, end)
        db.log(user["username"], "records.view", detail=filter_summary(selected, q, flag, start, end))
        return render(request, "records.html", {
            "form": selected, "forms": db.forms(), "entries": rows,
            "filters": {"form": selected.key, "q": q, "flag": flag, "start": start, "end": end},
        })

    @app.get("/records/export.xlsx")
    def export(form: str = "", q: str = "", flag: str = "", start: str = "", end: str = "",
               user: dict = Depends(reviewer)):
        selected = records_form(form)
        rows = filtered_entries(selected, q, flag, start, end)
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "export.xlsx")
            db.export_xlsx(path, selected, rows)
            with open(path, "rb") as f:
                data = f.read()
        db.log(user["username"], "records.export", detail=f"{len(rows)} rows; {filter_summary(selected, q, flag, start, end)}")
        return Response(data, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        headers={"Content-Disposition": attachment(f"{selected.name.replace(' ', '')}-{date.today()}.xlsx")})

    # --- a single record --------------------------------------------------------

    def get_entry_or_404(form_key: str, entry_id: int) -> tuple[FormTemplate, dict]:
        form = get_form_or_400(form_key)
        entry = db.get_entry(entry_id)
        if not entry or entry["form_key"] != form.key:
            raise Redirect(f"/records?form={form.key}")
        return form, entry

    def changes(form: FormTemplate, entry: dict) -> list[dict]:
        """Each edit as {"at", "by", "fields": [(label, before, after)]}, newest first."""
        versions = db.entry_history(entry["id"])
        states = [v["values"] for v in versions] + [entry["values"]]
        edits = []
        for version, before, after in zip(versions, states, states[1:]):
            fields = [(f.label, before.get(f.key), after.get(f.key)) for f in form.fields
                      if (before.get(f.key) or None) != (after.get(f.key) or None)]
            edits.append({"at": version["replaced_at"], "by": version["replaced_by"], "fields": fields})
        return edits[::-1]

    def entry_page(request, form, entry, values=None, status_code=200, **extra):
        return render(request, "entry.html", {
            "form": form, "entry": entry, "values": values or entry["values"], "problems": {},
            "history": changes(form, entry), **extra}, status_code=status_code)

    @app.get("/records/{form_key}/{entry_id}", response_class=HTMLResponse)
    def entry_detail(request: Request, form_key: str, entry_id: int, user: dict = Depends(viewer)):
        form, entry = get_entry_or_404(form_key, entry_id)
        db.log(user["username"], "entry.view", f"{form.key}/{entry_id}")
        return entry_page(request, form, entry, saved=request.query_params.get("saved"))

    @app.post("/records/{form_key}/{entry_id}")
    async def entry_update(request: Request, form_key: str, entry_id: int, user: dict = Depends(reviewer)):
        await check_csrf(request)
        submitted = await request.form()
        form, entry = get_entry_or_404(form_key, entry_id)
        values = normalize(form, {key: submitted.get(f"field_{key}") for key in form.keys})
        problems = validate(form, values)
        if problems:
            return entry_page(request, form, entry, values, 422, problems=problems,
                              error="Fix the highlighted fields before saving.")
        duplicate = db.find_duplicate(form, values, exclude_id=entry_id)
        if duplicate and not submitted.get("confirm_duplicate"):
            return entry_page(request, form, entry, values, 409, duplicate=duplicate)
        if not db.update_entry(form, entry_id, values, user["username"]):
            return entry_page(request, form, entry, values, error="Nothing changed.")
        return RedirectResponse(f"/records/{form.key}/{entry_id}?saved=1", status_code=303)

    @app.post("/records/{form_key}/{entry_id}/delete")
    async def entry_delete(request: Request, form_key: str, entry_id: int, user: dict = Depends(admin)):
        await check_csrf(request)
        submitted = await request.form()
        form, entry = get_entry_or_404(form_key, entry_id)
        reason = " ".join((submitted.get("reason") or "").split())[:200]
        if not submitted.get("confirm_delete") or not reason:
            return entry_page(request, form, entry, status_code=422,
                              error="To delete, give a reason and tick the confirmation box.")
        db.delete_entry(entry_id, user["username"], reason)
        return RedirectResponse(f"/records?form={form.key}&deleted=1", status_code=303)

    # --- admin ------------------------------------------------------------

    @app.get("/admin/users", response_class=HTMLResponse)
    def users_page(request: Request, user: dict = Depends(admin)):
        return render(request, "users.html", {"users": db.users(), "roles": ROLES})

    @app.post("/admin/users")
    async def create_user(request: Request, username: str = Form(""), password: str = Form(""),
                          role: str = Form("viewer"), user: dict = Depends(admin)):
        await check_csrf(request)
        try:
            db.create_user(username, password, role, user["username"])
        except ValueError as e:
            return render(request, "users.html", {"users": db.users(), "roles": ROLES, "error": str(e)},
                          status_code=422)
        return RedirectResponse("/admin/users", status_code=303)

    @app.post("/admin/users/{user_id}")
    async def update_user(request: Request, user_id: int, user: dict = Depends(admin)):
        await check_csrf(request)
        form = await request.form()
        target = db.get_user(user_id)
        if not target:
            raise BadRequest("No such user.")
        role = form.get("role") if form.get("role") != target["role"] else None
        active = {"enable": True, "disable": False}.get(form.get("action", ""))
        password = form.get("password") or None
        removes_admin = target["role"] == "admin" and target["active"] and (
            (role and role != "admin") or active is False)
        error = None
        if removes_admin and db.active_admin_count() <= 1:
            error = "There must always be at least one active admin."
        elif target["id"] == user["id"] and active is False:
            error = "You can't disable your own account."
        else:
            try:
                db.update_user(user_id, user["username"], role=role, active=active, password=password)
            except ValueError as e:
                error = str(e)
        if error:
            return render(request, "users.html", {"users": db.users(), "roles": ROLES, "error": error},
                          status_code=422)
        return RedirectResponse("/admin/users", status_code=303)

    # --- admin: form types --------------------------------------------------

    def forms_page(request: Request, error: str | None = None, status_code: int = 200):
        counts = {f.key: db.count(f.key) for f in db.forms()}
        return render(request, "forms.html", {"forms": db.forms(), "counts": counts, "error": error},
                      status_code=status_code)

    def form_editor(request: Request, form: FormTemplate, error: str | None = None, status_code: int = 200):
        return render(request, "form_edit.html", {
            "form": form, "types": FIELD_TYPES, "locked": set(form.keys) if db.count(form.key) else set(),
            "entry_count": db.count(form.key), "error": error,
        }, status_code=status_code)

    @app.get("/admin/forms", response_class=HTMLResponse)
    def list_forms(request: Request, user: dict = Depends(admin)):
        return forms_page(request)

    @app.post("/admin/forms")
    async def create_form(request: Request, name: str = Form(""), copy_from: str = Form(""),
                          user: dict = Depends(admin)):
        await check_csrf(request)
        name = name.strip()
        if not name:
            return forms_page(request, "Give the form type a name.", 422)
        taken = {f.key for f in db.forms()}
        key = make_key(name, taken).replace("_", "-")
        source = db.get_form(copy_from) if copy_from else None
        try:
            form = FormTemplate(
                key=key, name=name, description=source.description if source else "",
                fields=source.fields if source else [FieldDef(key="name", label="Name", required=True)],
                date_field=source.date_field if source else None,
                flag_field=source.flag_field if source else None,
                flag_values=source.flag_values if source else [],
            )
        except ValidationError as e:
            return forms_page(request, friendly(e), 422)
        db.save_form(form, user["username"])
        return RedirectResponse(f"/admin/forms/{key}", status_code=303)

    @app.get("/admin/forms/{key}", response_class=HTMLResponse)
    def edit_form(request: Request, key: str, user: dict = Depends(admin)):
        return form_editor(request, get_form_or_400(key))

    @app.post("/admin/forms/{key}")
    async def save_form(request: Request, key: str, user: dict = Depends(admin)):
        await check_csrf(request)
        existing = get_form_or_400(key)
        submitted = await request.form()
        rows = []
        for i in range(int(submitted.get("field_count", 0)) + 1):  # +1: the blank "add field" row
            label = (submitted.get(f"f{i}_label") or "").strip()
            if not label or submitted.get(f"f{i}_remove"):
                continue
            rows.append((submitted.get(f"f{i}_order") or str(i + 1), i, {
                "key": submitted.get(f"f{i}_key") or None,
                "label": label,
                "type": submitted.get(f"f{i}_type") or "text",
                "required": bool(submitted.get(f"f{i}_required")),
                "duplicate_check": bool(submitted.get(f"f{i}_duplicate")),
                "choices": (submitted.get(f"f{i}_choices") or "").split(","),
                "hint": (submitted.get(f"f{i}_hint") or "").strip(),
            }))

        def order(row):
            try:
                return (float(row[0]), row[1])
            except ValueError:
                return (float(row[1] + 1), row[1])

        fields, taken = [], set()
        for _, _, field in sorted(rows, key=order):
            if field["key"] not in existing.keys:  # new field: derive a key from its label
                field["key"] = make_key(field["label"], taken | set(existing.keys))
            taken.add(field["key"])
            fields.append(field)
        try:
            form = FormTemplate(
                key=existing.key,
                name=(submitted.get("name") or "").strip(),
                description=(submitted.get("description") or "").strip(),
                fields=fields,
                date_field=submitted.get("date_field") or None,
                flag_field=submitted.get("flag_field") or None,
                flag_values=(submitted.get("flag_values") or "").split(","),
            )
            db.save_form(form, user["username"])
        except ValidationError as e:
            return form_editor(request, existing, friendly(e), 422)
        except FormInUse as e:
            return form_editor(request, existing, str(e), 422)
        return RedirectResponse(f"/admin/forms/{key}?saved=1", status_code=303)

    @app.post("/admin/forms/{key}/delete")
    async def delete_form(request: Request, key: str, user: dict = Depends(admin)):
        await check_csrf(request)
        get_form_or_400(key)
        try:
            db.delete_form(key, user["username"])
        except FormInUse as e:
            return forms_page(request, str(e), 422)
        return RedirectResponse("/admin/forms", status_code=303)

    @app.get("/admin/audit", response_class=HTMLResponse)
    def audit(request: Request, user: dict = Depends(admin)):
        return render(request, "audit.html", {"entries": db.audit_entries()})

    return app


def friendly(error: ValidationError) -> str:
    """Turn a pydantic error into a short message for the form editor."""
    messages = []
    for item in error.errors():
        message = item["msg"].removeprefix("Value error, ")
        if item["type"] == "string_pattern_mismatch":
            message = "Labels must contain at least one letter"
        elif item["type"] == "too_short" and item["loc"] and item["loc"][0] == "fields":
            message = "A form type needs at least one field"
        elif item["type"] == "string_too_short" and item["loc"] and item["loc"][0] == "name":
            message = "Give the form type a name"
        messages.append(message)
    return "; ".join(dict.fromkeys(messages))


def attachment(filename: str) -> str:
    """Content-Disposition for a download. Headers must be Latin-1, so non-ASCII names (an em dash,
    accented letters) go in the RFC 5987 filename* form with a plain ASCII fallback."""
    ascii_name = unicodedata.normalize("NFKD", filename).encode("ascii", "ignore").decode() or "export.xlsx"
    ascii_name = ascii_name.replace('"', "").replace("\\", "")
    return f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{urllib.parse.quote(filename)}"


def image_format(data: bytes) -> str | None:
    """Return the image format if `data` is an allowed, readable image of a sensible size."""
    try:
        with Image.open(io.BytesIO(data)) as img:
            if img.width * img.height > extract.MAX_IMAGE_PIXELS:
                return None  # a few KB can describe a huge image that takes gigabytes to decode
            img.verify()
            return img.format if img.format in IMAGE_TYPES else None
    except (UnidentifiedImageError, OSError, SyntaxError, ValueError, Image.DecompressionBombError):
        return None


def main(argv=None) -> int:
    import argparse
    import threading
    import webbrowser

    import uvicorn

    parser = argparse.ArgumentParser(prog="python -m drugtest_import web")
    parser.add_argument("--open", action="store_true", help="open the app in the browser once it's running")
    args = parser.parse_args(argv)
    host = os.environ.get("DRUGTEST_HOST", "127.0.0.1")
    port = int(os.environ.get("DRUGTEST_PORT", "8000"))
    try:
        app = create_app()
    except ConfigError as e:
        print(f"Can't start: {e}")
        return 1
    url = f"http://{'127.0.0.1' if host in ('0.0.0.0', '::') else host}:{port}"
    print(f"Form Import is running at {url}  (press Ctrl+C to stop)")
    if args.open:
        threading.Timer(1.5, webbrowser.open, [url]).start()
    uvicorn.run(app, host=host, port=port, proxy_headers=True, log_level="warning")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
