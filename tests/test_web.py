import io
import re
import time

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook
from PIL import Image

from drugtest_import import web
from drugtest_import.crypto import Cipher, generate_key
from drugtest_import.extract import ExtractionError
from drugtest_import.storage import Database

PASSWORD = "a-long-test-password"


def png(color="yellow") -> bytes:
    buffer = io.BytesIO()
    Image.new("RGB", (60, 40), color).save(buffer, format="PNG")
    return buffer.getvalue()


def fake_extractor(image, form):
    color = Image.open(image).getpixel((0, 0))
    if color == (255, 0, 0):
        raise ExtractionError("blurry")
    if form.key == "equipment-inspection":
        return {"equipment_id": "fl-3", "inspection_date": "3/1/2025", "inspector": "Ana", "status": "needs repair"}, []
    return {"employee_id": "emp005", "name": "Bob Wilson", "test_date": "9/18/2025", "test_type": "urine",
            "result": "Negative"}, ["result"]


@pytest.fixture
def db(tmp_path):
    db = Database(str(tmp_path / "web.db"), Cipher(generate_key()))
    for role in ("admin", "reviewer", "viewer"):
        db.create_user(role, PASSWORD, role, "setup")
    yield db
    db.close()


@pytest.fixture
def app(db, monkeypatch):
    monkeypatch.setenv("DRUGTEST_INSECURE_COOKIES", "1")
    return web.create_app(db, extractor=fake_extractor, workers=1)


def csrf(client, path):
    match = re.search(r'name="csrf" value="([^"]+)"', client.get(path).text)
    return match.group(1)


def login(app, username):
    client = TestClient(app)
    response = client.post("/login", data={"username": username, "password": PASSWORD,
                                           "csrf": csrf(client, "/login")}, follow_redirects=False)
    assert response.status_code == 303
    return client


def wait_until_read(db, timeout=5):
    deadline = time.time() + timeout
    while any(u["status"] == "reading" for u in db.pending_uploads()):
        assert time.time() < deadline, "extraction didn't finish"
        time.sleep(0.02)


def test_pages_require_login(app):
    client = TestClient(app)
    for path in ("/", "/review", "/records", "/admin/users", "/records/export.xlsx"):
        response = client.get(path, follow_redirects=False)
        assert response.status_code == 303 and response.headers["location"] == "/login"


def test_security_headers(app):
    response = TestClient(app).get("/login")
    assert "frame-ancestors 'none'" in response.headers["content-security-policy"]
    assert response.headers["cache-control"] == "no-store"


def test_wrong_password_then_lockout(app, db):
    client = TestClient(app)
    token = csrf(client, "/login")
    for _ in range(web.LOGIN_ATTEMPTS):
        response = client.post("/login", data={"username": "viewer", "password": "nope", "csrf": token})
        assert response.status_code == 401
    response = client.post("/login", data={"username": "viewer", "password": PASSWORD, "csrf": token})
    assert response.status_code == 429
    actions = [e["action"] for e in db.audit_entries()]
    assert actions.count("login.failed") == web.LOGIN_ATTEMPTS and "login.locked" in actions


def test_post_without_csrf_rejected(app):
    client = TestClient(app)
    client.get("/login")
    response = client.post("/login", data={"username": "admin", "password": PASSWORD})
    assert response.status_code == 400


def test_disabled_user_logged_out(app, db):
    client = login(app, "viewer")
    db.update_user(db.get_user_by_name("viewer")["id"], "test", active=False)
    assert client.get("/records", follow_redirects=False).headers["location"] == "/login"


def test_idle_session_expires(app, monkeypatch):
    client = login(app, "viewer")
    assert client.get("/records").status_code == 200
    real_time = time.time
    monkeypatch.setattr(web.time, "time", lambda: real_time() + web.IDLE_TIMEOUT + 1)
    assert client.get("/records", follow_redirects=False).headers["location"] == "/login"


def test_roles(app):
    viewer = login(app, "viewer")
    assert viewer.get("/records").status_code == 200
    assert viewer.get("/review").status_code == 403
    assert viewer.get("/records/export.xlsx").status_code == 403
    assert viewer.get("/admin/users").status_code == 403
    reviewer = login(app, "reviewer")
    assert reviewer.get("/review").status_code == 200
    assert reviewer.get("/admin/audit").status_code == 403


def test_upload_review_save_export(app, db):
    client = login(app, "reviewer")
    token = csrf(client, "/review")
    files = [("files", ("note1.png", png(), "image/png")), ("files", ("bad.png", png("red"), "image/png")),
             ("files", ("notes.txt", b"not an image", "text/plain"))]
    response = client.post("/uploads", data={"csrf": token, "form_key": "drug-test"}, files=files)
    assert response.status_code == 200 and "notes.txt" in response.text  # partial success page
    wait_until_read(db)
    first, second = db.pending_uploads()
    assert second["status"] == "failed" and second["error"] == "blurry"

    page = client.get(f"/review/{first['id']}").text
    assert 'value="2025-09-18"' in page and "Hard to read" in page
    image = client.get(f"/uploads/{first['id']}/image")
    assert image.headers["content-type"] == "image/png" and image.content == png()

    form = {"csrf": token, "action": "save", "field_employee_id": "EMP005", "field_name": "Bob Wilson",
            "field_test_date": "2025-09-18", "field_test_type": "Urine", "field_result": "Negative", "field_notes": ""}
    assert client.post(f"/review/{first['id']}", data={**form, "field_result": "Negatve"}).status_code == 422
    response = client.post(f"/review/{first['id']}", data=form)
    assert response.status_code == 422 and "Tick the box" in response.text
    response = client.post(f"/review/{first['id']}", data={**form, "confirm_uncertain": "1"}, follow_redirects=False)
    assert response.status_code == 303
    assert db.count() == 1 and db.get_upload(first["id"]) is None

    # The failed one: entered by hand, then caught as a duplicate
    response = client.post(f"/review/{second['id']}", data=form)
    assert response.status_code == 409 and "already recorded" in response.text
    client.post(f"/review/{second['id']}", data={**form, "action": "skip"})
    assert db.pending_uploads() == [] and db.count() == 1

    records = client.get("/records?form=drug-test&q=bob").text
    assert "Bob Wilson" in records and "reviewer" in records
    assert "Bob Wilson" not in client.get("/records?form=drug-test&flag=Positive").text
    assert "Bob Wilson" not in client.get("/records?form=drug-test&flag=*flagged").text
    assert "Bob Wilson" not in client.get("/records?form=drug-test&start=2025-09-19").text

    export = client.get("/records/export.xlsx?form=drug-test")
    ws = load_workbook(io.BytesIO(export.content)).active
    assert ws["B2"].value == "Bob Wilson" and ws["J2"].value == "reviewer"
    assert export.headers["content-disposition"].startswith('attachment; filename="Drugtest-')

    actions = [e["action"] for e in db.audit_entries()]
    for action in ("upload.create", "entry.create", "upload.skip", "records.view", "records.export"):
        assert action in actions


def test_admin_user_management(app, db):
    client = login(app, "admin")
    token = csrf(client, "/admin/users")
    response = client.post("/admin/users", data={"csrf": token, "username": "nurse", "password": "short", "role": "viewer"})
    assert response.status_code == 422
    client.post("/admin/users", data={"csrf": token, "username": "nurse", "password": PASSWORD, "role": "reviewer"})
    assert db.get_user_by_name("nurse")["role"] == "reviewer"

    admin_id = db.get_user_by_name("admin")["id"]
    response = client.post(f"/admin/users/{admin_id}", data={"csrf": token, "role": "viewer"})
    assert response.status_code == 422 and "at least one active admin" in response.text
    nurse_id = db.get_user_by_name("nurse")["id"]
    client.post(f"/admin/users/{nurse_id}", data={"csrf": token, "role": "reviewer", "action": "disable"})
    assert db.get_user(nurse_id)["active"] == 0
    assert "user.disable" in [e["action"] for e in db.audit_entries()]
    assert "user.disable" in client.get("/admin/audit").text


def test_other_form_type_end_to_end(app, db):
    client = login(app, "reviewer")
    token = csrf(client, "/review")
    assert "Equipment inspection" in client.get("/review").text
    client.post("/uploads", data={"csrf": token, "form_key": "equipment-inspection"},
                files=[("files", ("check.png", png(), "image/png"))])
    wait_until_read(db)
    [upload] = db.pending_uploads()
    page = client.get(f"/review/{upload['id']}").text
    assert 'name="field_equipment_id" value="FL-3"' in page and "Needs repair" in page
    form = {"csrf": token, "action": "save", "field_equipment_id": "FL-3", "field_inspection_date": "2025-03-01",
            "field_inspector": "Ana", "field_status": "Needs repair"}
    assert client.post(f"/review/{upload['id']}", data=form, follow_redirects=False).status_code == 303
    page = client.get("/records?form=equipment-inspection&flag=*flagged").text
    assert "FL-3" in page and 'class="flagged"' in page
    assert db.count("drug-test") == 0


def test_upload_rejects_unknown_form(app):
    client = login(app, "reviewer")
    token = csrf(client, "/review")
    response = client.post("/uploads", data={"csrf": token, "form_key": "nope"},
                           files=[("files", ("a.png", png(), "image/png"))])
    assert response.status_code == 400


def test_admin_form_editor(app, db):
    client = login(app, "admin")
    token = csrf(client, "/admin/forms")
    assert login(app, "reviewer").get("/admin/forms").status_code == 403

    response = client.post("/admin/forms", data={"csrf": token, "name": "Vehicle check", "copy_from": ""},
                           follow_redirects=False)
    assert response.headers["location"] == "/admin/forms/vehicle-check"
    assert db.get_form("vehicle-check").keys == ["name"]

    edit = {"csrf": token, "name": "Vehicle check", "description": "Daily pre-use check", "field_count": "1",
            "f0_key": "name", "f0_label": "Driver", "f0_type": "text", "f0_order": "2", "f0_required": "1",
            "f1_label": "Check date", "f1_type": "date", "f1_order": "1", "f1_duplicate": "1",
            "date_field": "", "flag_field": "", "flag_values": ""}
    assert client.post("/admin/forms/vehicle-check", data=edit, follow_redirects=False).status_code == 303
    form = db.get_form("vehicle-check")
    assert [(f.key, f.label) for f in form.fields] == [("check_date", "Check date"), ("name", "Driver")]
    assert form.duplicate_keys == ["check_date"] and form.description == "Daily pre-use check"

    edit.update({"field_count": "2", "f0_key": "check_date", "f0_label": "Check date", "f0_type": "date",
                 "f1_key": "name", "f1_label": "Driver", "f1_type": "text",
                 "f2_label": "Result", "f2_type": "choice", "f2_choices": "OK, Fault",
                 "date_field": "check_date", "flag_field": "result", "flag_values": "fault"})
    client.post("/admin/forms/vehicle-check", data=edit)
    form = db.get_form("vehicle-check")
    assert form.field("result").choices == ["OK", "Fault"] and form.flag_values == ["Fault"]

    bad = {**edit, "f3_label": "Broken", "f3_type": "choice", "f3_choices": ""}
    edit["field_count"] = "3"
    response = client.post("/admin/forms/vehicle-check", data={**bad, "field_count": "3"})
    assert response.status_code == 422 and "needs at least one choice" in response.text

    db.add_entry(form, {"check_date": "2025-01-01", "name": "Al", "result": "OK"}, "test")
    response = client.post("/admin/forms/vehicle-check", data={**edit, "f2_remove": "1"})
    assert response.status_code == 422 and "can't be removed" in response.text
    response = client.post("/admin/forms/vehicle-check/delete", data={"csrf": token})
    assert response.status_code == 422 and db.get_form("vehicle-check")

    client.post("/admin/forms/training-signoff/delete", data={"csrf": token})
    assert db.get_form("training-signoff") is None
    actions = [e["action"] for e in db.audit_entries()]
    assert {"form.create", "form.update", "form.delete"} <= set(actions)


def test_view_edit_and_delete_record(app, db):
    from drugtest_import.forms import DRUG_TEST
    values = {"employee_id": "EMP005", "name": "Bob Wilson", "department": None, "test_date": "2025-09-18",
              "test_type": "Urine", "result": "Negative", "notes": None}
    entry_id = db.add_entry(DRUG_TEST, values, "reviewer")
    other_id = db.add_entry(DRUG_TEST, {**values, "name": "Ann Lee"}, "reviewer")
    url = f"/records/drug-test/{entry_id}"

    viewer = login(app, "viewer")
    page = viewer.get(url).text
    assert "Bob Wilson" in page and "Save changes" not in page and "Delete record" not in page
    assert f'href="{url}"' in viewer.get("/records?form=drug-test").text
    assert viewer.post(url, data={"csrf": csrf(viewer, url)}).status_code == 403
    assert viewer.get(f"/records/safety-incident/{entry_id}", follow_redirects=False).status_code == 303

    reviewer = login(app, "reviewer")
    token = csrf(reviewer, url)
    form = {"csrf": token, **{f"field_{k}": v or "" for k, v in values.items()}}
    assert "Nothing changed" in reviewer.post(url, data=form).text
    assert reviewer.post(url, data={**form, "field_result": "Maybe"}).status_code == 422
    response = reviewer.post(url, data={**form, "field_name": "Ann Lee"})
    assert response.status_code == 409 and f"/records/drug-test/{other_id}" in response.text
    response = reviewer.post(url, data={**form, "field_result": "positive"}, follow_redirects=False)
    assert response.headers["location"] == f"{url}?saved=1"
    page = reviewer.get(f"{url}?saved=1").text
    assert "Saved." in page and "Negative → Positive" in page
    assert db.get_entry(entry_id)["values"]["result"] == "Positive"
    assert reviewer.post(f"{url}/delete", data={"csrf": token, "reason": "x", "confirm_delete": "1"}).status_code == 403

    admin = login(app, "admin")
    token = csrf(admin, url)
    assert admin.post(f"{url}/delete", data={"csrf": token, "reason": "dup"}).status_code == 422
    assert admin.post(f"{url}/delete", data={"csrf": token, "reason": " ", "confirm_delete": "1"}).status_code == 422
    response = admin.post(f"{url}/delete", data={"csrf": token, "reason": "Entered twice", "confirm_delete": "1"},
                          follow_redirects=False)
    assert response.headers["location"] == "/records?form=drug-test&deleted=1"
    assert db.get_entry(entry_id) is None
    actions = [(e["action"], e["detail"]) for e in db.audit_entries()]
    assert ("entry.delete", "reason: Entered twice") in actions and ("entry.update", "changed: Result") in actions
    assert any(a == "entry.view" for a, _ in actions)


def mpo() -> bytes:
    buffer = io.BytesIO()
    Image.new("RGB", (60, 40), "yellow").save(buffer, format="MPO", save_all=True,
                                              append_images=[Image.new("RGB", (30, 20))])
    return buffer.getvalue()


def test_phone_mpo_photos_accepted_and_huge_images_refused(app, db):
    client = login(app, "reviewer")
    token = csrf(client, "/review")
    big = io.BytesIO()
    Image.new("1", (15000, 15000)).save(big, format="PNG")  # 225 MP: used to crash with a 500
    response = client.post("/uploads", data={"csrf": token, "form_key": "drug-test"},
                           files=[("files", ("phone.jpg", mpo(), "image/jpeg")),
                                  ("files", ("bomb.png", big.getvalue(), "image/png"))])
    assert response.status_code == 200 and "bomb.png" in response.text and "phone.jpg" not in response.text
    wait_until_read(db)
    [upload] = db.pending_uploads()
    assert client.get(f"/uploads/{upload['id']}/image").headers["content-type"] == "image/jpeg"


def test_export_with_non_latin_form_name(app, db):
    from drugtest_import.forms import DRUG_TEST
    db.save_form(DRUG_TEST.model_copy(update={"name": "Prüfung – Тест"}), "admin")
    response = login(app, "reviewer").get("/records/export.xlsx?form=drug-test")
    assert response.status_code == 200
    disposition = response.headers["content-disposition"]
    assert 'filename="Prufung' in disposition and "filename*=UTF-8''Pr%C3%BCfung" in disposition


def test_logout_and_password_reset_end_old_sessions(app, db):
    client = login(app, "viewer")
    stolen = dict(client.cookies)
    client.post("/logout", data={"csrf": csrf(client, "/records")})
    thief = TestClient(app, cookies=stolen)
    assert thief.get("/records", follow_redirects=False).headers["location"] == "/login"

    client = login(app, "viewer")
    stolen = dict(client.cookies)
    db.update_user(db.get_user_by_name("viewer")["id"], "admin", password="a-brand-new-password")
    assert TestClient(app, cookies=stolen).get("/records", follow_redirects=False).status_code == 303


def test_sessions_have_an_absolute_limit(app, monkeypatch):
    """Each visit refreshes the cookie, so an active user must still be signed out after 8 hours."""
    client = login(app, "viewer")
    real_time, offset = time.time, [0]
    monkeypatch.setattr(web.time, "time", lambda: real_time() + offset[0])
    visits = [m * 60 for m in range(20, 8 * 60, 20)] + [web.SESSION_MAX_AGE - 120]
    for seconds in visits:  # busy all day: a visit at least every 20 minutes, never idle
        offset[0] = seconds
        assert client.get("/records", follow_redirects=False).status_code == 200, seconds
    offset[0] = web.SESSION_MAX_AGE + 60  # 3 minutes after the last visit
    assert client.get("/records", follow_redirects=False).headers["location"] == "/login"


def failed_login(app, username, address, password="nope"):
    client = TestClient(app, client=(address, 50000))
    return client.post("/login", data={"username": username, "password": password,
                                       "csrf": csrf(client, "/login")}, follow_redirects=False)


def test_strangers_cannot_lock_the_real_user_out(app, db):
    for _ in range(web.LOGIN_ATTEMPTS):
        assert failed_login(app, "admin", "6.6.6.6").status_code == 401
    assert failed_login(app, "admin", "6.6.6.6", PASSWORD).status_code == 429  # attacker is paused
    assert failed_login(app, "admin", "10.0.0.5", PASSWORD).status_code == 303  # real user still gets in
    locked = [e for e in db.audit_entries() if e["action"] == "login.locked"]
    assert len(locked) == 1  # logged once, not on every attempt


def test_password_spraying_is_limited_per_address(app, db):
    for i in range(web.LOGIN_ATTEMPTS_PER_ADDRESS):
        failed_login(app, f"user{i}", "7.7.7.7")
    assert failed_login(app, "viewer", "7.7.7.7", PASSWORD).status_code == 429
    failed = [e for e in db.audit_entries() if e["action"] == "login.failed"]
    assert {e["actor"] for e in failed} == {"(unknown user)"}  # typed usernames aren't stored


def test_audit_log_does_not_store_search_text(app, db):
    login(app, "viewer").get("/records?form=drug-test&q=Bob%20Wilson&flag=Positive")
    view = next(e for e in db.audit_entries() if e["action"] == "records.view")
    assert view["detail"] == "drug-test; search; flag=Positive"


def test_uploads_are_checked_before_the_body_is_read(app, monkeypatch):
    anonymous = TestClient(app)
    response = anonymous.post("/uploads", files=[("files", ("a.png", png(), "image/png"))], follow_redirects=False)
    assert response.status_code == 303 and response.headers["location"] == "/login"
    client = login(app, "reviewer")
    monkeypatch.setattr(web, "MAX_REQUEST_BYTES", 100)
    response = client.post("/uploads", data={"csrf": csrf(client, "/review"), "form_key": "drug-test"},
                           files=[("files", ("a.png", png(), "image/png"))])
    assert response.status_code == 413


def test_two_reviewers_get_different_photos_and_cannot_double_save(app, db):
    amy, ben = login(app, "reviewer"), login(app, "admin")
    token = csrf(amy, "/review")
    amy.post("/uploads", data={"csrf": token, "form_key": "drug-test"},
             files=[("files", ("1.png", png(), "image/png")), ("files", ("2.png", png("blue"), "image/png"))])
    wait_until_read(db)
    first, second = db.pending_uploads()
    assert amy.get("/review/next", follow_redirects=False).headers["location"] == f"/review/{first['id']}"
    amy.get(f"/review/{first['id']}")
    assert ben.get("/review/next", follow_redirects=False).headers["location"] == f"/review/{second['id']}"
    assert "opened this photo" in ben.get(f"/review/{first['id']}").text  # warned if they open it anyway
    amy.get(f"/review/{first['id']}")  # refreshes don't flood the audit log
    assert sum(e["action"] == "upload.view" and e["actor"] == "reviewer" for e in db.audit_entries()) == 1

    form = {"action": "save", "confirm_uncertain": "1", "field_name": "Bob Wilson", "field_test_date": "2025-09-18",
            "field_test_type": "Urine", "field_result": "Negative"}
    assert amy.post(f"/review/{first['id']}", data={**form, "csrf": token}, follow_redirects=False).status_code == 303
    ben.post(f"/review/{first['id']}", data={**form, "csrf": csrf(ben, "/review")})  # photo already gone
    assert db.count() == 1


def test_save_lost_race_explains_instead_of_duplicating(app, db, monkeypatch):
    client = login(app, "reviewer")
    token = csrf(client, "/review")
    client.post("/uploads", data={"csrf": token, "form_key": "drug-test"}, files=[("files", ("1.png", png(), "image/png"))])
    wait_until_read(db)
    [upload] = db.pending_uploads()
    monkeypatch.setattr(db, "save_upload_as_entry", lambda *a, **k: None)  # someone else saved it a moment ago
    response = client.post(f"/review/{upload['id']}", data={
        "csrf": token, "action": "save", "confirm_uncertain": "1", "field_name": "Bob Wilson",
        "field_test_date": "2025-09-18", "field_test_type": "Urine", "field_result": "Negative"})
    assert response.status_code == 409 and "Another reviewer saved or skipped this photo" in response.text
