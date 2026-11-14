import asyncio
import io
import json
import time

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
    deadline = time.monotonic() + 20
    while time.monotonic() < deadline:
        status = client.get(f"/jobs/{job}").json()
        if status["status"] in ("DONE", "ERROR"):
            break
        time.sleep(0.02)
    assert status["status"] == "DONE", status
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
