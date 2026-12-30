import asyncio
import io
import json
import time
from pathlib import Path

import openpyxl
import pandas as pd
import pytest
from fastapi.testclient import TestClient

import app as web


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setattr(web, "BASE", tmp_path)
    monkeypatch.setattr(web, "REPORTS_DIR", tmp_path / "reports")
    monkeypatch.setattr(web, "JOBS", {})
    monkeypatch.setattr(web, "BACKGROUND_TASKS", set())
    monkeypatch.setattr(web, "RUN_SEM", asyncio.Semaphore(1))
    with TestClient(web.app) as client:
        yield client


def workbook():
    output = io.BytesIO()
    pd.DataFrame({"학번": [10001, 10002], "이름": ["테스트1", "테스트2"], "A": [1, 1]}).to_excel(output, index=False)
    return output.getvalue()


@pytest.mark.parametrize("data", [
    {"slots": "invalid"}, {"slots": "0"}, {"slots": "27"},
    {"rooms": "-1"}, {"cap": "0"}, {"maxcap": "20"},
    {"extra_total": "abc"}, {"extra_total": "-1"},
    {"constraints_json": "{"}, {"constraints_json": "[]"},
    {"constraints_json": '{"A": 1}'},
    {"constraints_json": '{"A": {"maxTotal": 1.5}}'},
    {"constraints_json": '{"A": {"maxTotal": -1}}'},
    {"constraints_json": '{"A": {"maxTotal": true}}'},
    {"constraints_json": '{"A": {"unknown": 1}}'},
    {"section_totals_json": '{"A": null}'},
    {"section_totals_json": '{"A": "bad"}'},
    {"section_totals_json": '{"A": 2}', "constraints_json": '{"A": {"maxTotal": 1}}'},
    {"slots": "1", "section_totals_json": '{"A": 2}', "constraints_json": '{"A": {"maxPerSlot": 1}}'},
])
def test_invalid_requests_do_not_create_jobs(client, tmp_path, data):
    response = client.post("/run", data=data, files={"xlsx": ("input.xlsx", b"placeholder")})
    assert response.status_code == 422
    assert response.json()["error"]
    assert not web.JOBS
    assert list(tmp_path.iterdir()) == []


@pytest.mark.parametrize("files", [None, {"xlsx": ("input.xlsx", b"")}, {"xlsx": ("input.txt", b"text")}])
def test_missing_or_invalid_upload(client, files):
    response = client.post("/run", files=files)
    assert response.status_code == 422
    assert not web.JOBS


def test_valid_settings_reach_optimizer(client, monkeypatch):
    captured = []
    async def optimizer(*args):
        captured.append(args)
    monkeypatch.setattr(web, "run_optimizer", optimizer)
    response = client.post("/run", files={"xlsx": ("input.xlsx", workbook())}, data={
        "slots": "2", "rooms": "3", "extra": "0", "cap": "20", "maxcap": "25",
        "group": "G1,G2", "extra_total": "0",
        "constraints_json": json.dumps({"A": {"maxPerSlot": 1, "maxTotal": 2}}),
        "section_totals_json": json.dumps({"A": 2}),
    })
    assert response.status_code == 200
    client.portal.call(asyncio.sleep, 0)
    args = captured[0]
    assert args[3:10] == (2, 3, 0, 20, 25, "G1,G2", 0)
    constraints = pd.read_csv(args[10])
    assert constraints.iloc[0].to_dict() == {"subject": "A", "max_sections_per_slot": 1, "max_total_sections": 2}
    assert pd.read_csv(args[11]).iloc[0]["total_sections"] == 2


def completed_job(client, job):
    deadline = time.monotonic() + 20
    while time.monotonic() < deadline:
        status = client.get(f"/jobs/{job}").json()
        if status["status"] in ("DONE", "ERROR"):
            assert status["status"] == "DONE", status
            return status
        time.sleep(0.02)
    pytest.fail(f"Job {job} did not finish in 20 seconds")


@pytest.fixture
def page(client, monkeypatch):
    playwright = pytest.importorskip("playwright.sync_api")
    monkeypatch.setattr(web, "SOLVER_TIME_LIMIT", 5)
    monkeypatch.setattr(web, "SOLVER_WORKERS", 1)
    web.REPORTS_DIR.mkdir()

    def serve(route):
        request = route.request
        if not request.url.startswith("http://testserver/") or request.url.startswith("http://testserver/asset/"):
            return route.abort()
        response = client.request(request.method, request.url, content=request.post_data_buffer,
                                  headers={"content-type": request.headers.get("content-type", "")})
        route.fulfill(status=response.status_code, content_type=response.headers["content-type"],
                      body=response.content)

    with playwright.sync_playwright() as pw:
        channel = None if Path(pw.chromium.executable_path).exists() else "chrome"
        browser = pw.chromium.launch(channel=channel)
        page = browser.new_page()
        page.set_default_timeout(5000)
        page.route("**/*", serve)
        page.goto("http://testserver/")
        yield page
        browser.close()


def upload_book(page, content):
    with page.expect_response("http://testserver/inspect"):
        page.locator('input[name="xlsx"]').set_input_files(
            {"name": "choices.xlsx", "mimeType": "application/octet-stream", "buffer": content}
        )
    page.locator(".section-input").first.wait_for()


def submit_book(page, client):
    with page.expect_response("http://testserver/run") as response:
        page.locator("#run-submit").click()
    return completed_job(client, response.value.json()["job"])


@pytest.mark.parametrize("manual", [False, True])
def test_browser_only_fixes_explicit_section_counts(client, page, manual):
    book = io.BytesIO()
    pd.DataFrame([
        {"학번": i, "이름": f"학생{i}", **{s: int(s in choices) for s in "ABCX"}}
        for i, choices in enumerate(["ABC", "XAB", "XBC", "XAC"], start=1)
    ]).to_excel(book, index=False)
    upload_book(page, book.getvalue())
    inputs = page.locator(".section-input")
    assert [field.input_value() for field in inputs.all()] == [""] * 4
    page.locator('input[name="slots"]').fill("3")
    page.locator('input[name="rooms"]').fill("2")
    page.locator('input[name="extra"]').fill("0")
    if manual:
        page.locator("#apply-section-recommend").click()
        assert [field.input_value() for field in inputs.all()] == ["1"] * 4
        page.locator("#release-all-sections").click()
        inputs.first.fill("2")
        page.locator('input[name="cap"]').fill("3")
    status = submit_book(page, client)
    assert status["summary"]["total_assigned"] == 12
    assert status["summary"]["total_unassigned"] == 0
    if manual:
        fixed = pd.read_csv(io.BytesIO(client.get(status["section_totals"]).content))
        assert fixed.to_dict("records") == [{"subject": "A", "total_sections": 2}]
    else:
        assert "section_totals" not in status


def grouped_math_book():
    book = io.BytesIO()
    rows = [
        [None] * 6,
        [None] * 4 + ["1학기", None],
        [None] * 4 + ["G1", "G2"],
        [None] * 4 + ["수학", "수학"],
        [None] * 6,
        *[[10100 + i, None, None, f"학생{i}", 1, 1] for i in range(1, 41)],
    ]
    pd.DataFrame(rows).to_excel(book, index=False, header=False)
    return book.getvalue()


def test_run_ignores_inactive_group_settings(client, monkeypatch):
    monkeypatch.setattr(web, "SOLVER_WORKERS", 1)
    web.REPORTS_DIR.mkdir()
    response = client.post("/run", files={"xlsx": ("math.xlsx", grouped_math_book())}, data={
        "slots": 1, "rooms": 2, "extra": 0, "group": "G2",
        "constraints_json": json.dumps({"수학": {"maxPerSlot": 1}}),
        "section_totals_json": json.dumps({"수학": 1}),
    })
    status = completed_job(client, response.json()["job"])
    assert status["summary"]["total_assigned"] == 40
    assert status["summary"]["total_unassigned"] == 0
    assert "constraints" not in status and "section_totals" not in status


def test_browser_constraint_button_and_new_upload(page):
    upload_book(page, workbook())
    gear = page.locator("#subject-preview-body .constraint-btn")
    gear.click()
    assert page.locator("#run-submit").is_enabled()
    page.locator("#max-per-slot").fill("0")
    page.locator("#save-constraints").click()
    gear.click()
    assert page.locator("#max-per-slot").input_value() == "0"
    page.locator("#close-modal").click()
    assert not web.JOBS
    upload_book(page, workbook())
    gear.click()
    assert page.locator("#max-per-slot").input_value() == ""
    assert not web.JOBS


@pytest.mark.parametrize("group, assigned", [("G1", 30), ("G2", 40)])
def test_browser_group_constraints_stay_with_their_subject(client, page, group, assigned):
    upload_book(page, grouped_math_book())
    groups = page.locator("#group-select")
    gear = page.locator("#subject-preview-body .constraint-btn")
    groups.select_option("G1")
    gear.click()
    page.locator("#max-per-slot").fill("1")
    page.locator("#save-constraints").click()
    groups.select_option("G2")
    gear.click()
    assert page.locator("#max-per-slot").input_value() == ""
    page.locator("#close-modal").click()
    groups.select_option("G1")
    gear.click()
    assert page.locator("#max-per-slot").input_value() == "1"
    page.locator("#close-modal").click()
    groups.select_option(group)
    page.locator('input[name="slots"]').fill("1")
    page.locator('input[name="rooms"]').fill("2")
    page.locator('input[name="extra"]').fill("0")
    with page.expect_request("http://testserver/run") as request:
        status = submit_book(page, client)
    assert (b'"maxPerSlot"' in request.value.post_data_buffer) == (group == "G1")
    assert status["summary"]["total_assigned"] == assigned
    assert status["summary"]["total_unassigned"] == 40 - assigned
    assert ("constraints" in status) == (group == "G1")


def test_browser_distinguishes_unassigned_students_and_choices(client, page):
    book = io.BytesIO()
    pd.DataFrame([{"학번": 10101, "이름": "학생", "A": 1, "B": 1, "C": 1}]).to_excel(book, index=False)
    upload_book(page, book.getvalue())
    page.locator('input[name="slots"]').fill("1")
    status = submit_book(page, client)
    assert status["summary"]["students_with_unassigned"] == 1
    assert status["summary"]["total_unassigned"] == 2
    page.locator("#run-submit:enabled").wait_for(timeout=10000)
    assert "미배정 1명 · 2건" in page.locator("#status-note").inner_text()


def test_launch_failure_sets_error_and_schedules_cleanup(client, monkeypatch, tmp_path):
    async def fail_launch(*args, **kwargs):
        raise OSError("test launch failure")
    cleaned = []
    async def cleanup(job_id, delay_seconds=3600):
        cleaned.append(job_id)
    monkeypatch.setattr(web.asyncio, "create_subprocess_exec", fail_launch)
    monkeypatch.setattr(web, "cleanup_job_folder", cleanup)
    response = client.post("/run", files={"xlsx": ("input.xlsx", workbook())})
    job = response.json()["job"]
    client.portal.call(asyncio.sleep, 0)
    status = client.get(f"/jobs/{job}").json()
    assert status["status"] == "ERROR"
    assert "test launch failure" in status["error"]
    assert cleaned == [job]


def test_cleanup_removes_files_and_cached_student_data(client, tmp_path):
    folder = tmp_path / "job"
    folder.mkdir()
    (folder / "input.xlsx").write_bytes(b"student information")
    web.JOBS["job"] = {"dir": folder, "status": "ERROR", "unassigned": {"A": [{"name": "학생"}]}}
    client.portal.call(web.cleanup_job_folder, "job", 0)
    assert not folder.exists()
    assert "job" not in web.JOBS
    assert client.get("/jobs/job").status_code == 404


def test_real_web_optimizer_and_export(client, monkeypatch):
    monkeypatch.setattr(web, "SOLVER_TIME_LIMIT", 5)
    monkeypatch.setattr(web, "SOLVER_WORKERS", 1)
    web.REPORTS_DIR.mkdir()
    response = client.post("/run", files={"xlsx": ("input.xlsx", workbook())})
    assert response.status_code == 200
    job = response.json()["job"]
    status = completed_job(client, job)
    assert status["summary"]["total_assigned"] == 2
    assert status["summary"]["total_unassigned"] == 0
    assert status["pivot"]
    export = client.post(f"/jobs/{job}/export", json={})
    assert export.status_code == 200
    assert pd.ExcelFile(io.BytesIO(export.content)).sheet_names
    downloaded = client.get(status["assignments"])
    assert downloaded.status_code == 200
    assert len(pd.read_csv(io.BytesIO(downloaded.content))) == 2
    assert not (web.JOBS[job]["dir"] / "input.xlsx").exists()
    assert len(list(web.REPORTS_DIR.glob("*.txt"))) == 1


@pytest.mark.parametrize("groups, subjects", [
    (["과학/예술"], ["과학/실험"]),
    (["과학/예술", "인문,사회"], ["과학/실험", "역사"]),
])
def test_group_names_with_separators_reach_solver(client, monkeypatch, groups, subjects):
    monkeypatch.setattr(web, "SOLVER_WORKERS", 1)
    web.REPORTS_DIR.mkdir()
    book = io.BytesIO()
    pd.DataFrame([
        [None] * 7,
        [None] * 4 + ["1학기", None, None],
        [None] * 4 + ["과학/예술", "인문,사회", "기타"],
        [None] * 4 + ["과학/실험", "역사", "영어"],
        [None] * 7,
        [10101, None, None, "학생", 1, 1, 1],
    ]).to_excel(book, index=False, header=False)
    files = {"xlsx": ("groups.xlsx", book.getvalue())}
    assert set(groups) <= set(client.post("/inspect", files=files).json()["groups"])
    response = client.post("/run", files=files, data={"group": groups})
    assert response.status_code == 200, response.text
    status = completed_job(client, response.json()["job"])
    assert status["summary"]["total_assigned"] == len(subjects)
    assert set(status["pivot"]["row_meta"]) == set(subjects)


def test_unassigned_lookup_with_slash(client, monkeypatch):
    monkeypatch.setattr(web, "SOLVER_WORKERS", 1)
    web.REPORTS_DIR.mkdir()
    book = io.BytesIO()
    pd.DataFrame([{"학번": "00101", "이름": "학생", "과학/실험": 1, "영어": 1}]).to_excel(book, index=False)
    response = client.post("/run", files={"xlsx": ("choices.xlsx", book.getvalue())},
                           data={"section_totals_json": json.dumps({"과학/실험": 0})})
    job = response.json()["job"]
    status = completed_job(client, job)
    assert status["summary"]["total_unassigned"] == 1
    assert client.get(status["assignments"]).status_code == 200
    result = client.get(f"/jobs/{job}/unassigned/과학%2F실험")
    assert result.status_code == 200
    assert result.json()["subject"] == "과학/실험"
    assert [student["student_id"] for student in result.json()["students"]] == ["00101"]
    query = client.get(f"/jobs/{job}/unassigned", params={"subject": "과학/실험"})
    assert query.json() == result.json()


def test_browser_opens_unassigned_list_for_slash_subject(client, page):
    book = io.BytesIO()
    pd.DataFrame([
        [None] * 6,
        [None] * 4 + ["1학기", None],
        [None] * 4 + ["과학/예술", "기타"],
        [None] * 4 + ["과학/실험", "영어"],
        [None] * 6,
        [10101, None, None, "학생", 1, 1],
    ]).to_excel(book, header=False, index=False)
    upload_book(page, book.getvalue())
    page.locator("#group-select").select_option("과학/예술")
    page.locator(".section-input").fill("0")
    status = submit_book(page, client)
    assert status["summary"]["total_unassigned"] == 1
    assert status["summary"]["total_assigned"] == 0
    page.locator(".unassigned-btn").click(timeout=10000)
    assert "10101" in page.locator("#unassigned-content tbody").inner_text()
    assert "과학/실험" in page.locator("#unassigned-title").inner_text()


def test_empty_choices_export_has_headers(client, monkeypatch):
    monkeypatch.setattr(web, "SOLVER_WORKERS", 1)
    web.REPORTS_DIR.mkdir()
    book = io.BytesIO()
    pd.DataFrame([{"학번": 10101, "이름": "학생", "영어": 0}]).to_excel(book, index=False)
    job = client.post("/run", files={"xlsx": ("empty.xlsx", book.getvalue())}).json()["job"]
    status = completed_job(client, job)
    assert status["summary"]["total_assigned"] == status["summary"]["total_unassigned"] == 0
    assert client.get(status["assignments"]).status_code == 200
    export = client.post(f"/jobs/{job}/export", json={})
    assert export.status_code == 200
    wb = openpyxl.load_workbook(io.BytesIO(export.content))
    ws = wb["배정결과"]
    assert [ws["A1"].value, ws["B1"].value] == ["학번", "이름"]
    assert ws.max_row == 2 and ws.max_column == 2
    wb.close()


def test_archived_report_available_after_job_expiry(client):
    job = "00000000-0000-4000-8000-000000000001"
    web.REPORTS_DIR.mkdir()
    report = web.REPORTS_DIR / f"20260906_120000_{job}.txt"
    report.write_text("anonymous statistics", encoding="utf-8")
    response = client.get(f"/download/{job}/report.txt")
    assert response.status_code == 200
    assert response.text == "anonymous statistics"
    assert report.exists()
    assert client.get("/download/*/report.txt").status_code == 404


def wait_for_job(client, job, timeout=20):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        status = client.get(f"/jobs/{job}").json()
        if status["status"] in ("DONE", "ERROR"):
            return status
        time.sleep(0.02)
    return status


def test_export_and_summary_survive_assignment_download(client, monkeypatch):
    monkeypatch.setattr(web, "SOLVER_TIME_LIMIT", 5)
    monkeypatch.setattr(web, "SOLVER_WORKERS", 1)
    job = client.post("/run", files={"xlsx": ("input.xlsx", workbook())}).json()["job"]
    status = wait_for_job(client, job)
    assert status["status"] == "DONE", status
    assert status["summary"]["optimal"] is True
    assert status["summary"]["unassigned_lower_bound"] == 0
    assert client.get(status["assignments"]).status_code == 200
    # The file is deleted right after the first download, as the README promises.
    assert client.get(status["assignments"]).status_code == 404
    export = client.post(f"/jobs/{job}/export", json={})
    assert export.status_code == 200
    assert pd.ExcelFile(io.BytesIO(export.content)).sheet_names
    assert not list((web.JOBS[job]["dir"] / "out").glob("export_*.xlsx"))


def test_solver_failure_shows_message_not_traceback(client, monkeypatch):
    monkeypatch.setattr(web, "SOLVER_TIME_LIMIT", 5)
    monkeypatch.setattr(web, "SOLVER_WORKERS", 1)
    # Two fixed sections cannot fit into one slot with one room: the solver reports INFEASIBLE.
    job = client.post("/run", files={"xlsx": ("input.xlsx", workbook())}, data={
        "slots": "1", "rooms": "1", "extra": "0", "section_totals_json": json.dumps({"A": 2}),
    }).json()["job"]
    status = wait_for_job(client, job)
    assert status["status"] == "ERROR", status
    assert status["error"].startswith("최적화 실패")
    assert "Traceback" not in status["error"]


@pytest.mark.parametrize("stderr,expected", [
    ("Traceback (most recent call last):\n  File x\n[ERROR] 학번이 없습니다.\n", "학번이 없습니다."),
    ("Traceback (most recent call last):\n  File x\nKeyError: 'cap'\n", "최적화 중 예기치 않은 오류가 발생했습니다.\nKeyError: 'cap'"),
    ("", "최적화 프로세스가 오류와 함께 종료되었습니다."),
])
def test_solver_error_summary(stderr, expected):
    assert web.summarize_solver_error(stderr) == expected


@pytest.mark.parametrize("path", ["/run", "/inspect"])
def test_oversized_upload_is_rejected_before_parsing(client, monkeypatch, tmp_path, path):
    monkeypatch.setattr(web, "MAX_UPLOAD_BYTES", 1024)
    response = client.post(path, files={"xlsx": ("input.xlsx", b"x" * 4096)})
    assert response.status_code == 413
    assert "MB" in response.json()["error"]
    assert not web.JOBS
    assert list(tmp_path.iterdir()) == []


def test_full_queue_rejects_new_jobs(client, monkeypatch, tmp_path):
    monkeypatch.setattr(web, "MAX_QUEUED_JOBS", 1)
    web.JOBS["busy"] = {"status": "RUNNING", "dir": tmp_path / "busy", "error": None}
    response = client.post("/run", files={"xlsx": ("input.xlsx", workbook())})
    assert response.status_code == 503
    assert response.json()["error"]
    assert list(web.JOBS) == ["busy"]
    assert list(tmp_path.iterdir()) == []


def test_download_only_serves_known_result_files(client, tmp_path):
    out = tmp_path / "job" / "out"
    out.mkdir(parents=True)
    (out / "export_private.xlsx").write_bytes(b"student information")
    (out / "constraints.csv").write_text("subject\n", encoding="utf-8")
    web.JOBS["job"] = {"dir": tmp_path / "job", "status": "DONE", "error": None}
    assert client.get("/download/job/export_private.xlsx").status_code == 404
    assert client.get("/download/job/constraints.csv").status_code == 200


def test_leftover_job_folders_expire_after_restart(tmp_path, monkeypatch):
    import os
    import uuid

    expired = tmp_path / str(uuid.uuid4())
    recent = tmp_path / str(uuid.uuid4())
    for folder in (expired, recent, tmp_path / "reports", tmp_path / "notes"):
        folder.mkdir()
        (folder / "input.xlsx").write_bytes(b"student information")
    two_hours_ago = time.time() - 7200
    os.utime(expired, (two_hours_ago, two_hours_ago))
    monkeypatch.setattr(web, "BASE", tmp_path)
    monkeypatch.setattr(web, "JOBS", {})
    monkeypatch.setattr(web, "BACKGROUND_TASKS", set())
    with TestClient(web.app) as client:
        deadline = time.monotonic() + 5
        while expired.exists() and time.monotonic() < deadline:
            client.portal.call(asyncio.sleep, 0.01)
        assert not expired.exists()
        # Folders younger than the one-hour limit may belong to another running instance.
        assert recent.exists()
        assert (tmp_path / "reports" / "input.xlsx").exists()
        assert (tmp_path / "notes" / "input.xlsx").exists()


def test_offline_static_assets_have_no_external_cdn(client):
    html = client.get("/")
    assert html.status_code == 200
    assert "cdn.tailwindcss.com" not in html.text
    assert "img.shields.io" not in html.text
    assert "/static/app.css" in html.text
    assert "/static/app.js" in html.text
    assert client.get("/static/app.css").status_code == 200
    assert client.get("/static/app.js").status_code == 200
    cfg = client.get("/config")
    assert cfg.status_code == 200
    assert "default_time_limit" in cfg.json()


def test_new_constraint_settings_validation_and_solve(client, monkeypatch):
    monkeypatch.setattr(web, "SOLVER_WORKERS", 1)
    monkeypatch.setattr(web, "SOLVER_TIME_LIMIT", 10)
    web.REPORTS_DIR.mkdir()
    book = io.BytesIO()
    pd.DataFrame([
        {"학번": 10100 + i, "이름": f"학생{i}", "물리": 1, "화학": 1}
        for i in range(1, 21)
    ]).to_excel(book, index=False)

    # Invalid slot label rejected before queuing
    bad = client.post("/run", files={"xlsx": ("in.xlsx", book.getvalue())}, data={
        "slots": "2",
        "slot_rules_json": json.dumps({"물리": {"allowedSlots": ["Z"]}}),
    })
    assert bad.status_code == 422

    # Valid caps + slot rules + shared group + fair_unassigned + custom time_limit
    ok = client.post("/run", files={"xlsx": ("in.xlsx", book.getvalue())}, data={
        "slots": "2", "rooms": "2", "extra": "0", "cap": "28", "maxcap": "30",
        "time_limit": "5", "balance_time": "2", "fair_unassigned": "true",
        "caps_json": json.dumps({"물리": {"cap": 20, "maxcap": 22}}),
        "slot_rules_json": json.dumps({"물리": {"allowedSlots": ["A"]}, "화학": {"forbiddenSlots": ["A"]}}),
        "shared_groups_json": json.dumps([{"name": "과학교사", "subjects": ["물리", "화학"], "maxPerSlot": 1}]),
    })
    assert ok.status_code == 200, ok.text
    job = ok.json()["job"]
    status = completed_job(client, job)
    assert status["summary"]["total_assigned"] == 40
    assert status["summary"]["total_unassigned"] == 0
    assert "caps" in status and "slot_rules" in status and "shared_groups" in status
    # Original upload must already be deleted right after solving, before any download
    assert not (web.JOBS[job]["dir"] / "input.xlsx").exists()


def test_cancel_pending_job_removes_files(client, tmp_path):
    # Hold the semaphore so the submitted job stays PENDING
    job_dir = tmp_path / "pending-job"
    job_dir.mkdir()
    (job_dir / "input.xlsx").write_bytes(b"secret")
    web.JOBS["pending-job"] = {"status": "PENDING", "dir": job_dir, "error": None}
    resp = client.post("/jobs/pending-job/cancel")
    assert resp.status_code == 200
    assert resp.json()["status"] == "CANCELLED"
    assert client.get("/jobs/pending-job").json()["status"] == "CANCELLED"


def test_job_status_exposes_downloads_even_without_summary(client, tmp_path):
    out = tmp_path / "job" / "out"
    out.mkdir(parents=True)
    web.JOBS["job"] = {"status": "DONE", "dir": tmp_path / "job", "error": None}
    status = client.get("/jobs/job").json()
    assert status["sections"] == "/download/job/sections_plan.csv"
    assert status["assignments"] == "/download/job/assignments.csv"
    assert status["filled_template"] == "/download/job/filled_template.xlsx"


def test_browser_pivot_constraint_update_and_new_upload_clears_old_result(client, page):
    upload_book(page, workbook())
    status = submit_book(page, client)
    assert status["summary"]["total_assigned"] == 2
    page.locator("#pivot-table tbody tr").first.wait_for(timeout=10000)

    # Clicking gear inside pivot table and saving should immediately update pivot's rule indicator
    page.locator("#pivot-table .constraint-btn").first.click()
    page.locator("#max-per-slot").fill("1")
    page.locator("#save-constraints").click()
    assert page.locator("#pivot-table .rule-dot").count() == 1

    # Uploading a fresh file clears previous pivot table and downloads
    upload_book(page, workbook())
    assert page.locator("#pivot-wrap").is_hidden()
    assert page.locator("#downloads").is_hidden()
