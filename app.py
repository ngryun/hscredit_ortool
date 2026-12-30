# app.py (Cloud Run 및 로컬 설치형 겸용 FastAPI 서버)
import asyncio
import csv
import io
import json
import os
import shutil
import sys
import time
import uuid
import warnings
from contextlib import asynccontextmanager
from datetime import datetime
from pathlib import Path

import pandas as pd
from fastapi import BackgroundTasks, Body, FastAPI, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from starlette.datastructures import UploadFile as FormUploadFile

from solver_config import (
    SLOT_LABELS,
    integer_setting,
    parse_slot_indices,
    validate_balance_time,
    validate_solver_settings,
    validate_time_limit,
)
from student_workbook import normalize_student_id, read_assignments_csv, read_student_workbook

# Silence harmless openpyxl default style warning for some workbooks
warnings.filterwarnings(
    "ignore",
    category=UserWarning,
    module=r"openpyxl\.styles\.stylesheet",
)


class UploadTooLargeError(ValueError):
    """Raised when a streamed upload exceeds MAX_UPLOAD_BYTES."""


@asynccontextmanager
async def lifespan(_app):
    # 이전 실행이 남긴 작업 폴더(학생 파일)를 원래 만료 시각에 맞춰 삭제한다.
    schedule_orphan_cleanup()
    try:
        yield
    finally:
        # 서버 종료 시 실행 중인 솔버 프로세스와 백그라운드 태스크를 깔끔하게 정리한다.
        for info in list(JOBS.values()):
            proc = info.get("_proc")
            if proc is not None and proc.returncode is None:
                try:
                    proc.kill()
                except ProcessLookupError:
                    pass
        tasks = list(BACKGROUND_TASKS)
        for task in tasks:
            task.cancel()
        if tasks:
            await asyncio.gather(*tasks, return_exceptions=True)


class UploadSizeLimit:
    """Content-Length가 한도를 넘는 POST를 본문을 읽기 전에 거절한다."""

    def __init__(self, inner):
        self.inner = inner

    async def __call__(self, scope, receive, send):
        if scope["type"] == "http" and scope["method"] == "POST":
            raw = dict(scope["headers"]).get(b"content-length", b"0")
            try:
                length = int(raw)
            except ValueError:
                length = 0
            if length > MAX_UPLOAD_BYTES:
                response = JSONResponse(status_code=413, content={"error": upload_too_large_message()})
                await response(scope, receive, send)
                return
        await self.inner(scope, receive, send)


app = FastAPI(lifespan=lifespan)
app.add_middleware(UploadSizeLimit)

# Path anchoring: PyInstaller 실행(frozen)이면 exe 옆에 데이터 저장, 번들 리소스는 _MEIPASS에서 읽음.
# 일반 실행이면 파일 위치 기준 (CWD가 달라도 동작).
if getattr(sys, "frozen", False):
    APP_DIR = Path(sys.executable).resolve().parent
    RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", APP_DIR))
else:
    APP_DIR = RESOURCE_DIR = Path(__file__).resolve().parent

BASE = APP_DIR / "data"
BASE.mkdir(exist_ok=True, parents=True)
REPORTS_DIR = BASE / "reports"
REPORTS_DIR.mkdir(exist_ok=True, parents=True)
STATIC_DIR = RESOURCE_DIR / "static"

# Serve static media (mascot video) and offline web UI assets
app.mount("/asset", StaticFiles(directory=str(RESOURCE_DIR / "asset")), name="asset")
if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


def build_unassigned_lookup(df_asg: pd.DataFrame):
    """Return mapping: subject -> list of {student_id, name, choices} for unassigned students."""
    try:
        if df_asg is None or df_asg.empty:
            return {}
        df = df_asg.copy()
        df["student_id_norm"] = df.get("student_id", "").apply(normalize_student_id)
        choices_map = {}
        for sid, grp in df.groupby("student_id_norm"):
            choices = []
            for _, row in grp.iterrows():
                subj = str(row.get("subject", "")).strip()
                status = str(row.get("status", "")).strip()
                slot_val = row.get("slot", "")
                slot_s = "" if pd.isna(slot_val) else str(slot_val).strip()
                choices.append({"subject": subj, "status": status, "slot": slot_s})
            choices_map[sid] = choices
        ua_map = {}
        df_ua = df[df.get("status") == "unassigned"]
        for subj, grp in df_ua.groupby("subject"):
            students = []
            for _, row in grp.iterrows():
                sid = row.get("student_id_norm", "")
                name_val = row.get("name", "")
                name = "" if pd.isna(name_val) else str(name_val).strip()
                students.append({
                    "student_id": sid,
                    "name": name,
                    "choices": choices_map.get(sid, []),
                })
            ua_map[str(subj)] = students
        return ua_map
    except Exception:
        return {}


def build_pivot(assignments_csv: Path, subject_caps: dict | None = None):
    try:
        if not assignments_csv.exists():
            return None
        df_all = read_assignments_csv(assignments_csv)
        if df_all.empty:
            return None
        if "slot" in df_all.columns:
            df_all["slot"] = (
                df_all["slot"]
                .fillna("")
                .astype(str)
                .map(lambda s: s.strip().upper())
            )
        subjects = df_all["subject"].astype(str).unique().tolist()
        df_asg = df_all[df_all.get("status") == "assigned"].copy()
        if not df_asg.empty:
            parts = df_asg["section_label"].astype(str).str.rsplit("_", n=2, expand=True)
            secnum = pd.to_numeric(parts[2], errors="coerce").fillna(0).astype(int)
            df_asg["slot_section"] = df_asg["slot"].astype(str) + "-" + secnum.astype(str)
            ct_sec = pd.crosstab(df_asg["subject"], df_asg["slot_section"]).astype(int)
            sec_cols = ct_sec.columns.tolist()
        else:
            ct_sec = pd.DataFrame()
            sec_cols = []

        def sort_key(col: str):
            try:
                slot, num = col.split("-", 1)
                slot_norm = str(slot).strip().upper()
                si = SLOT_LABELS.index(slot_norm) if slot_norm in SLOT_LABELS else 999
                ni = int(num)
                return (si, ni)
            except Exception:
                return (999, 999)

        sec_cols_sorted = sorted(sec_cols, key=sort_key)
        demand = df_all.groupby("subject").size()
        unassigned = df_all[df_all.get("status") == "unassigned"].groupby("subject").size()
        table = pd.DataFrame(index=subjects)
        for c in sec_cols_sorted:
            table[c] = ct_sec.get(c, pd.Series(0, index=ct_sec.index)).reindex(subjects, fill_value=0)
        table["Total"] = demand.reindex(subjects, fill_value=0)
        ordered = ["Total"] + sec_cols_sorted
        columns = ["Subject"] + ordered
        rows = []
        row_meta = {}
        caps_lookup = subject_caps if isinstance(subject_caps, dict) else {}
        for subj in table.index.tolist():
            vals = [int(table.at[subj, c]) for c in ordered]
            rows.append([subj] + vals)
            ua = int(unassigned.get(subj, 0))
            assigned = int(vals[0] - ua) if vals else 0
            meta = {"unassigned": max(ua, 0), "assigned": max(assigned, 0)}
            cap_entry = caps_lookup.get(str(subj))
            if isinstance(cap_entry, dict):
                if cap_entry.get("cap") is not None:
                    meta["cap"] = int(cap_entry["cap"])
                if cap_entry.get("maxcap") is not None:
                    meta["maxcap"] = int(cap_entry["maxcap"])
            row_meta[str(subj)] = meta

        groups = []
        last_slot = None
        secs: list[int] = []
        for col in sec_cols_sorted:
            try:
                slot, num = col.split("-", 1)
                n = int(num)
            except Exception:
                slot, n = col, 0
            if last_slot is None or slot != last_slot:
                if last_slot is not None:
                    groups.append({"slot": last_slot, "sections": secs})
                last_slot = slot
                secs = [n]
            else:
                secs.append(n)
        if last_slot is not None:
            groups.append({"slot": last_slot, "sections": secs})

        slot_meta = {}
        try:
            sp_path = assignments_csv.parent / "sections_plan.csv"
            if sp_path.exists():
                sp_df = pd.read_csv(sp_path)
                if "slot" in sp_df.columns:
                    sp_df["slot"] = (
                        sp_df["slot"]
                        .fillna("")
                        .astype(str)
                        .map(lambda s: s.strip().upper())
                    )
                agg = sp_df.groupby("slot")["num_sections"].sum().to_dict()
                for sl, cnt in agg.items():
                    slot_meta[str(sl)] = {"sections_open": int(cnt)}
            else:
                seen = {}
                for col in sec_cols_sorted:
                    try:
                        slot, num = col.split("-", 1)
                        seen.setdefault(slot, set()).add(int(num))
                    except Exception:
                        continue
                for sl, nums in seen.items():
                    slot_meta[str(sl)] = {"sections_open": int(len(nums))}
        except Exception:
            pass
        return {
            "columns": columns,
            "rows": rows,
            "groups": groups,
            "row_meta": row_meta,
            "slot_meta": slot_meta,
        }
    except Exception:
        return None


def build_export_xlsx(
    assignments_csv: Path | pd.DataFrame,
    output_xlsx: Path,
    subject_order: list[str] | None = None,
) -> None:
    """assignments_csv: assignments.csv 경로, 또는 이미 읽어 둔 같은 내용의 DataFrame."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    if isinstance(assignments_csv, pd.DataFrame):
        df = assignments_csv.copy()
    else:
        if not assignments_csv.exists():
            raise FileNotFoundError(str(assignments_csv))
        df = read_assignments_csv(assignments_csv)

    df["student_id_norm"] = df.get("student_id", "").apply(normalize_student_id)
    df["name_norm"] = df.get("name", "").fillna("").astype(str).map(lambda s: s.strip())
    df["subject_norm"] = df.get("subject", "").fillna("").astype(str).map(lambda s: s.strip())
    df["status_norm"] = df.get("status", "").fillna("").astype(str).map(lambda s: s.strip())
    df["slot_norm"] = df.get("slot", "").fillna("").astype(str).map(lambda s: s.strip().upper())
    df["section_label_norm"] = df.get("section_label", "").fillna("").astype(str).map(lambda s: s.strip())

    roster: dict[str, str] = {}
    for _, row in df.iterrows():
        sid = row["student_id_norm"]
        if not sid:
            continue
        name = row["name_norm"]
        if sid not in roster:
            roster[sid] = name
        elif not roster[sid] and name:
            roster[sid] = name

    subjects_in_data = df["subject_norm"].tolist()
    seen = set()
    subjects_first = []
    for s in subjects_in_data:
        if not s or s in seen:
            continue
        seen.add(s)
        subjects_first.append(s)

    ordered: list[str] = []
    if subject_order:
        subjects_set = set(subjects_first)
        for s in subject_order:
            ss = str(s).strip()
            if ss and ss in subjects_set and ss not in ordered:
                ordered.append(ss)
    for s in subjects_first:
        if s not in ordered:
            ordered.append(s)

    asg_map: dict[tuple[str, str], tuple[str, int | None] | None] = {}

    def _parse_division(label: str) -> int | None:
        if not label:
            return None
        try:
            tail = label.rsplit("_", 1)[-1]
            return int(tail)
        except Exception:
            return None

    for _, row in df.iterrows():
        sid = row["student_id_norm"]
        subj = row["subject_norm"]
        if not sid or not subj:
            continue
        status = row["status_norm"]
        if status != "assigned":
            asg_map.setdefault((sid, subj), None)
            continue
        slot = row["slot_norm"]
        div = _parse_division(row["section_label_norm"])
        if slot:
            asg_map[(sid, subj)] = (slot, div)
        else:
            asg_map[(sid, subj)] = None

    def sid_sort_key(sid: str):
        try:
            return (0, int(sid))
        except Exception:
            return (1, sid)

    student_ids = sorted(roster.keys(), key=sid_sort_key)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "배정결과"

    header_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    unassigned_fill = PatternFill("solid", fgColor="FFFEE2E2")

    ws.cell(row=1, column=1, value="학번").font = header_font
    ws.cell(row=1, column=2, value="이름").font = header_font
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)
    ws.merge_cells(start_row=1, start_column=2, end_row=2, end_column=2)
    ws.cell(row=1, column=1).alignment = center
    ws.cell(row=1, column=2).alignment = center

    col = 3
    for subj in ordered:
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + 1)
        c = ws.cell(row=1, column=col, value=subj)
        c.font = header_font
        c.alignment = center
        c1 = ws.cell(row=2, column=col, value="섹션")
        c2 = ws.cell(row=2, column=col + 1, value="분반")
        c1.font = header_font
        c2.font = header_font
        c1.alignment = center
        c2.alignment = center
        col += 2

    ws.freeze_panes = "C3"

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 12
    for i in range(3, 3 + 2 * len(ordered)):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 10

    r = 3
    for sid in student_ids:
        ws.cell(row=r, column=1, value=sid)
        ws.cell(row=r, column=2, value=roster.get(sid, ""))
        for index, subj in enumerate(ordered):
            c = 3 + 2 * index
            key = (sid, subj)
            if key not in asg_map:
                continue
            val = asg_map[key]
            if val is None:
                cell = ws.cell(row=r, column=c, value="미배정")
                cell.alignment = center
                cell.fill = unassigned_fill
                ws.cell(row=r, column=c + 1).fill = unassigned_fill
                continue
            slot, div = val
            ws.cell(row=r, column=c, value=slot if slot else "")
            ws.cell(row=r, column=c + 1, value=div if div and div > 0 else "")
        r += 1

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            if cell.alignment is None or cell.alignment.horizontal is None:
                cell.alignment = Alignment(vertical="center")

    wb.save(output_xlsx)


@app.get("/", response_class=HTMLResponse)
def index():
    index_file = STATIC_DIR / "index.html"
    return HTMLResponse(index_file.read_text(encoding="utf-8"))


@app.get("/config")
def runtime_config():
    return {
        "default_time_limit": SOLVER_TIME_LIMIT,
        "max_time_limit": SOLVER_TIME_LIMIT,
        "default_balance_time": SOLVER_BALANCE_TIME,
        "max_balance_time": max(SOLVER_BALANCE_TIME, 60.0) if SOLVER_BALANCE_TIME > 0 else 0.0,
        "max_upload_mb": max(1, MAX_UPLOAD_BYTES // (1024 * 1024)),
    }


# 아주 간단한 인메모리 상태 저장소 (서버 재시작 시 초기화되는 점만 유의)
JOBS = {}  # job_id -> {"status": "PENDING|RUNNING|DONE|ERROR|CANCELLED", "dir": Path, "error": str|None}
BACKGROUND_TASKS = set()


def start_background_task(coroutine):
    task = asyncio.create_task(coroutine)
    BACKGROUND_TASKS.add(task)
    task.add_done_callback(BACKGROUND_TASKS.discard)
    return task


def _default_workers() -> int:
    """솔버 워커 수: SOLVER_WORKERS 환경변수 > 실제 할당된 CPU 수."""
    env = os.environ.get("SOLVER_WORKERS")
    if env:
        try:
            return max(1, int(env))
        except ValueError:
            pass
    try:
        return max(1, len(os.sched_getaffinity(0)))  # Linux/Cloud Run: cgroup 제한 반영
    except AttributeError:
        return max(1, os.cpu_count() or 1)  # macOS/Windows


SOLVER_WORKERS = _default_workers()
SOLVER_TIME_LIMIT = int(float(os.environ.get("SOLVER_TIME_LIMIT", "240")))
# 본 풀이 뒤에 분반 인원을 고르게 맞추는 데 쓰는 추가 시간(초). 개선이 멈추면 일찍 끝난다. 0이면 생략.
SOLVER_BALANCE_TIME = float(os.environ.get("SOLVER_BALANCE_TIME", "30"))
# 동시 실행 1건: CP-SAT 하나가 코어를 전부 쓰는 게 품질에 유리. 초과분은 PENDING으로 대기.
MAX_CONCURRENT_JOBS = int(os.environ.get("MAX_CONCURRENT_JOBS", "1"))
RUN_SEM = asyncio.Semaphore(MAX_CONCURRENT_JOBS)
# 공개 서비스 보호: 업로드 크기와 대기열 길이 상한 (Cloud Run은 디스크도 메모리를 쓴다)
MAX_UPLOAD_BYTES = int(float(os.environ.get("MAX_UPLOAD_MB", "20")) * 1024 * 1024)
MAX_QUEUED_JOBS = int(os.environ.get("MAX_QUEUED_JOBS", "20"))
JOB_TTL_SECONDS = 3600
DOWNLOADABLE = {
    "sections_plan.csv",
    "assignments.csv",
    "report.txt",
    "filled_template.xlsx",
    "constraints.csv",
    "fixed_sections.csv",
    "caps.csv",
    "slot_rules.csv",
    "shared_groups.csv",
}


def upload_too_large_message() -> str:
    return f"파일이 너무 큽니다. {MAX_UPLOAD_BYTES // (1024 * 1024)}MB 이하의 엑셀 파일을 올려 주세요."


async def read_upload_limited(upload: UploadFile | FormUploadFile, max_bytes: int) -> bytes:
    """Read uploaded bytes in chunks so chunked requests without Content-Length cannot OOM RAM."""
    chunks = []
    total = 0
    chunk_size = 65536
    while True:
        chunk = await upload.read(chunk_size)
        if not chunk:
            break
        total += len(chunk)
        if total > max_bytes:
            raise UploadTooLargeError(upload_too_large_message())
        chunks.append(chunk)
    return b"".join(chunks)


def summarize_solver_error(stderr_text: str) -> str:
    """솔버 stderr에서 사용자에게 보여줄 한 줄을 고른다 (traceback 전체는 서버 로그에만 남긴다)."""
    lines = [line.strip() for line in stderr_text.splitlines() if line.strip()]
    for line in reversed(lines):
        if line.startswith("[ERROR]"):
            return line[len("[ERROR]"):].strip()
    if lines:
        return f"최적화 중 예기치 않은 오류가 발생했습니다.\n{lines[-1]}"
    return "최적화 프로세스가 오류와 함께 종료되었습니다."


async def _delete_orphan_later(job_dir: Path, delay_seconds: float):
    await asyncio.sleep(delay_seconds)
    if job_dir.name not in JOBS:
        await asyncio.to_thread(delete_job_directory, job_dir)


def schedule_orphan_cleanup():
    """서버가 만료 전에 종료되어 남은 작업 폴더를, 생성 1시간 후 시점에 맞춰 삭제한다.

    즉시 지우지 않는 이유: 같은 data 폴더를 쓰는 다른 실행 인스턴스가 아직 사용 중일 수 있다.
    """
    if not BASE.exists():
        return
    now = time.time()
    for path in BASE.iterdir():
        if not path.is_dir() or path.name in JOBS:
            continue
        try:
            uuid.UUID(path.name)
        except ValueError:
            continue  # reports/ 등 작업 폴더가 아닌 것은 건드리지 않는다
        remaining = max(0.0, path.stat().st_mtime + JOB_TTL_SECONDS - now)
        start_background_task(_delete_orphan_later(path, remaining))


def delete_file_safe(file_path: Path):
    """파일 안전 삭제"""
    try:
        if file_path.exists():
            file_path.unlink()
            print(f"[DELETE] Removed file: {file_path}")
    except Exception as e:
        print(f"[DELETE] Error removing file {file_path}: {e}")


def delete_job_directory(job_dir: Path):
    """작업 디렉토리 전체 삭제 (개인정보 보호)"""
    try:
        if job_dir.exists():
            shutil.rmtree(job_dir)
            print(f"[DELETE] Removed job directory: {job_dir}")
    except Exception as e:
        print(f"[DELETE] Error removing directory {job_dir}: {e}")


async def cleanup_job_folder(job_id: str, delay_seconds: int = 3600):
    """일정 시간 후 작업 폴더 자동 삭제"""
    await asyncio.sleep(delay_seconds)
    try:
        info = JOBS.get(job_id)
        if info and info.get("dir"):
            job_dir = info["dir"]
            if job_dir.exists():
                shutil.rmtree(job_dir)
                print(f"[AUTO-CLEANUP] Deleted job directory after {delay_seconds}s: {job_dir}")
    except Exception as e:
        print(f"[AUTO-CLEANUP] Error deleting job {job_id}: {e}")
    finally:
        # Student names and choices are also cached in memory.
        JOBS.pop(job_id, None)


async def run_optimizer(job_id: str, *args, **kwargs):
    """동시 실행을 MAX_CONCURRENT_JOBS로 제한. 대기 중인 작업은 PENDING 상태로 남는다."""
    cancelled_cleanup = False
    try:
        if JOBS.get(job_id, {}).get("cancelled"):
            JOBS[job_id].update(status="CANCELLED", error="사용자가 작업을 중단했습니다.")
            cancelled_cleanup = True
            return
        async with RUN_SEM:
            if JOBS.get(job_id, {}).get("cancelled"):
                JOBS[job_id].update(status="CANCELLED", error="사용자가 작업을 중단했습니다.")
                cancelled_cleanup = True
                return
            await _run_optimizer_impl(job_id, *args, **kwargs)
    except asyncio.CancelledError:
        if job_id in JOBS:
            if JOBS[job_id].get("cancelled"):
                JOBS[job_id].update(status="CANCELLED", error="사용자가 작업을 중단했습니다.")
                cancelled_cleanup = True
                return
            JOBS[job_id].update(status="ERROR", error="작업이 취소되었습니다.")
        raise
    except Exception as exc:
        if job_id in JOBS:
            if JOBS[job_id].get("cancelled"):
                JOBS[job_id].update(status="CANCELLED", error="사용자가 작업을 중단했습니다.")
                cancelled_cleanup = True
            else:
                JOBS[job_id].update(status="ERROR", error=f"최적화 실행 실패: {exc}")
    finally:
        if job_id in JOBS:
            JOBS[job_id].pop("_stderr", None)
            JOBS[job_id].pop("_proc", None)
            JOBS[job_id].pop("_task", None)
            if cancelled_cleanup or JOBS[job_id].get("status") == "CANCELLED":
                # Delete student files right away; keep status entry briefly so UI poll receives CANCELLED.
                delete_job_directory(JOBS[job_id]["dir"])
                start_background_task(cleanup_job_folder(job_id, delay_seconds=60))
            else:
                start_background_task(cleanup_job_folder(job_id))


def _solver_command() -> list[str]:
    """솔버 실행 명령 앞부분. frozen(PyInstaller)이면 자기 자신을 --solver 모드로 재실행."""
    if getattr(sys, "frozen", False):
        return [sys.executable, "--solver"]
    return [sys.executable, str(RESOURCE_DIR / "optimize_student_sections.py")]


async def _run_optimizer_impl(
    job_id: str,
    xlsx_path: Path,
    out_dir: Path,
    slots: int,
    rooms: int,
    extra: int,
    cap: int,
    maxcap: int,
    group: str | list[str] | None = None,
    extra_total: int | None = None,
    constraints_csv_path: Path | None = None,
    fixed_sections_csv_path: Path | None = None,
    caps_csv_path: Path | None = None,
    slot_rules_csv_path: Path | None = None,
    shared_groups_csv_path: Path | None = None,
    time_limit: float | None = None,
    balance_time: float | None = None,
    fair_unassigned: bool = False,
):
    JOBS[job_id]["status"] = "RUNNING"
    effective_time_limit = SOLVER_TIME_LIMIT if time_limit is None else time_limit
    effective_balance_time = SOLVER_BALANCE_TIME if balance_time is None else balance_time
    cmd = _solver_command() + [
        "--input", str(xlsx_path),
        "--output-dir", str(out_dir),
        "--slots", str(slots),
        "--rooms-per-slot", str(rooms),
        "--extra-rooms-per-slot", str(extra),
        "--cap", str(cap),
        "--maxcap", str(maxcap),
        "--time-limit", str(effective_time_limit),
        "--balance-time", str(effective_balance_time),
        "--workers", str(SOLVER_WORKERS),
    ]
    if group:
        groups = [group] if isinstance(group, str) else group
        cmd.extend(f"--group={name}" for name in groups)
    if extra_total is not None:
        cmd += ["--extra-total", str(extra_total)]
    if constraints_csv_path and constraints_csv_path.exists():
        cmd += ["--constraints-csv", str(constraints_csv_path)]
    if fixed_sections_csv_path and fixed_sections_csv_path.exists():
        cmd += ["--fixed-sections-csv", str(fixed_sections_csv_path)]
    if caps_csv_path and caps_csv_path.exists():
        cmd += ["--caps-csv", str(caps_csv_path)]
    if slot_rules_csv_path and slot_rules_csv_path.exists():
        cmd += ["--slot-rules-csv", str(slot_rules_csv_path)]
    if shared_groups_csv_path and shared_groups_csv_path.exists():
        cmd += ["--shared-groups-csv", str(shared_groups_csv_path)]
    if fair_unassigned:
        cmd.append("--fair-unassigned")

    try:
        print("[DEBUG] Launching optimizer:", " ".join(cmd))
    except Exception:
        pass

    # 비동기 실행 (PYTHONUTF8: Windows cp949 환경에서 한글 출력 깨짐 방지)
    proc = await asyncio.create_subprocess_exec(
        *cmd,
        stdout=asyncio.subprocess.PIPE,
        stderr=asyncio.subprocess.PIPE,
        env={**os.environ, "PYTHONUTF8": "1"},
    )
    JOBS[job_id]["_proc"] = proc

    async def read_stdout():
        try:
            while True:
                line = await proc.stdout.readline()
                if not line:
                    break
                txt = line.decode(errors="ignore").strip()
                for tag, key in (("[PROGRESS]", "progress"), ("[SUMMARY]", "solver_summary")):
                    if txt.startswith(tag):
                        try:
                            JOBS[job_id][key] = json.loads(txt[len(tag):].strip())
                        except Exception:
                            pass
        except Exception:
            pass

    async def read_stderr():
        try:
            JOBS[job_id]["_stderr"] = b""
            while True:
                line = await proc.stderr.readline()
                if not line:
                    break
                JOBS[job_id]["_stderr"] = (JOBS[job_id]["_stderr"] + line)[-65536:]
        except Exception:
            pass

    try:
        await asyncio.gather(read_stdout(), read_stderr())
        await proc.wait()
    finally:
        if proc.returncode is None:
            try:
                proc.kill()
            except ProcessLookupError:
                pass
            await proc.wait()
        # 개인정보 노출 시간 최소화: 솔버 실행이 끝나면 원본 업로드 파일(input.xlsx)은 즉시 삭제한다.
        delete_file_safe(xlsx_path)

    if JOBS.get(job_id, {}).get("cancelled"):
        JOBS[job_id]["status"] = "CANCELLED"
        JOBS[job_id]["error"] = "사용자가 작업을 중단했습니다."
        return

    if proc.returncode == 0:
        JOBS[job_id]["status"] = "DONE"
        assignments_csv = out_dir / "assignments.csv"
        solver_summary = JOBS[job_id].pop("solver_summary", None)
        subject_caps = solver_summary.get("subject_caps") if isinstance(solver_summary, dict) else None
        JOBS[job_id]["pivot"] = build_pivot(assignments_csv, subject_caps=subject_caps)
        try:
            if assignments_csv.exists():
                df_asg = read_assignments_csv(assignments_csv)
                total_unassigned = int((df_asg.get("status") == "unassigned").sum())
                students_with_unassigned = int(df_asg[df_asg.get("status") == "unassigned"]["student_id"].nunique())
                total_assigned = int((df_asg.get("status") == "assigned").sum())
                summary = {
                    "total_unassigned": total_unassigned,
                    "students_with_unassigned": students_with_unassigned,
                    "total_assigned": total_assigned,
                }
                if isinstance(solver_summary, dict):
                    summary["optimal"] = solver_summary.get("status") == "OPTIMAL"
                    summary["unassigned_lower_bound"] = solver_summary.get("unassigned_lower_bound")
                    for key in (
                        "class_size_spread",
                        "total_sections_opened",
                        "total_overflow",
                        "total_extra_rooms",
                        "profile_count",
                        "room_bound_unassigned",
                        "lower_bound_reason",
                        "slot_usage",
                    ):
                        if key in solver_summary:
                            summary[key] = solver_summary[key]
                JOBS[job_id]["summary"] = summary
                # assignments.csv는 내려받는 즉시 삭제되므로, 그 뒤에도 '배정결과.xlsx' 내보내기가
                # 되도록 내용을 메모리에 둔다 (작업 만료 시 JOBS와 함께 삭제됨).
                JOBS[job_id]["assignments"] = df_asg
                try:
                    ua_map = build_unassigned_lookup(df_asg)
                    if ua_map:
                        JOBS[job_id]["unassigned"] = ua_map
                except Exception:
                    pass
        except Exception:
            pass

        # 개인정보 보호: report.txt를 별도 보관 + 1시간 후 작업 폴더 자동 삭제
        try:
            report_src = out_dir / "report.txt"
            if report_src.exists():
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                report_dest = REPORTS_DIR / f"{timestamp}_{job_id}.txt"
                shutil.copy2(report_src, report_dest)
                print(f"[BACKUP] Report saved to: {report_dest}")
        except Exception as e:
            print(f"[BACKUP] Error backing up report: {e}")
    else:
        JOBS[job_id]["status"] = "ERROR"
        err = (JOBS[job_id].get("_stderr", b"") or b"").decode(errors="ignore")
        if err.strip():
            print(f"[SOLVER-STDERR] job={job_id}\n{err[-4000:]}")
        JOBS[job_id]["error"] = summarize_solver_error(err)


def parse_subject_settings(raw, label, *, fixed=False):
    """Reject invalid settings before creating files or queuing an optimizer."""
    if raw is None or raw == "":
        return {}
    try:
        data = json.loads(raw)
    except (ValueError, TypeError):
        raise ValueError(f"{label}: 올바른 JSON 형식이 아닙니다.") from None
    if not isinstance(data, dict):
        raise ValueError(f"{label}: 과목별 객체 형식이어야 합니다.")
    result = {}
    for subject, value in data.items():
        if not subject.strip():
            raise ValueError(f"{label}: 과목명이 비어 있습니다.")
        if fixed:
            result[subject] = integer_setting(value, f"{subject} 지정 반 수")
        else:
            if not isinstance(value, dict):
                raise ValueError(f"{subject}: 제약조건은 객체 형식이어야 합니다.")
            if set(value) - {"maxPerSlot", "maxTotal"}:
                raise ValueError(f"{subject}: 알 수 없는 제약조건 항목입니다.")
            result[subject] = {
                key: None if value.get(key) is None or value.get(key) == ""
                else integer_setting(value[key], f"{subject} {label}")
                for key in ("maxPerSlot", "maxTotal")
            }
    return result


def parse_caps_settings(raw, default_cap: int, default_maxcap: int):
    """Validate optional per-subject cap/maxcap overrides from JSON."""
    if raw is None or raw == "":
        return {}
    try:
        data = json.loads(raw)
    except (ValueError, TypeError):
        raise ValueError("과목별 정원: 올바른 JSON 형식이 아닙니다.") from None
    if not isinstance(data, dict):
        raise ValueError("과목별 정원: 과목별 객체 형식이어야 합니다.")
    result = {}
    for subject, value in data.items():
        if not str(subject).strip():
            raise ValueError("과목별 정원: 과목명이 비어 있습니다.")
        if not isinstance(value, dict):
            raise ValueError(f"{subject}: 과목별 정원은 객체 형식이어야 합니다.")
        if set(value) - {"cap", "maxcap"}:
            raise ValueError(f"{subject}: 알 수 없는 정원 설정 항목입니다.")
        raw_cap = value.get("cap")
        raw_maxcap = value.get("maxcap")
        has_cap = raw_cap is not None and str(raw_cap).strip() != ""
        has_maxcap = raw_maxcap is not None and str(raw_maxcap).strip() != ""
        if not has_cap and not has_maxcap:
            continue
        cap_val = integer_setting(raw_cap, f"{subject} 정원", 1) if has_cap else default_cap
        maxcap_val = (
            integer_setting(raw_maxcap, f"{subject} 최대 정원", 1)
            if has_maxcap
            else max(default_maxcap, cap_val)
        )
        if maxcap_val < cap_val:
            raise ValueError(f"{subject}: 최대 정원은 정원 이상이어야 합니다.")
        result[subject] = {"cap": cap_val, "maxcap": maxcap_val}
    return result


def parse_slot_rules_settings(raw, slots: int):
    """Validate optional per-subject allowed/forbidden slot lists from JSON."""
    if raw is None or raw == "":
        return {}
    try:
        data = json.loads(raw)
    except (ValueError, TypeError):
        raise ValueError("과목별 시간대 제한: 올바른 JSON 형식이 아닙니다.") from None
    if not isinstance(data, dict):
        raise ValueError("과목별 시간대 제한: 과목별 객체 형식이어야 합니다.")
    result = {}
    for subject, value in data.items():
        if not str(subject).strip():
            raise ValueError("과목별 시간대 제한: 과목명이 비어 있습니다.")
        if not isinstance(value, dict):
            raise ValueError(f"{subject}: 시간대 제한은 객체 형식이어야 합니다.")
        if set(value) - {"allowedSlots", "forbiddenSlots"}:
            raise ValueError(f"{subject}: 알 수 없는 시간대 제한 항목입니다.")
        allowed_raw = value.get("allowedSlots")
        forbidden_raw = value.get("forbiddenSlots")
        allowed_idx = parse_slot_indices(allowed_raw, slots, f"{subject} 허용 시간대") if allowed_raw else []
        forbidden_idx = parse_slot_indices(forbidden_raw, slots, f"{subject} 금지 시간대") if forbidden_raw else []
        if not allowed_idx and not forbidden_idx:
            continue
        result[subject] = {
            "allowedSlots": [SLOT_LABELS[i] for i in allowed_idx],
            "forbiddenSlots": [SLOT_LABELS[i] for i in forbidden_idx],
        }
    return result


def parse_shared_groups_settings(raw):
    """Validate optional shared teacher/special-room group caps from JSON."""
    if raw is None or raw == "":
        return []
    try:
        data = json.loads(raw)
    except (ValueError, TypeError):
        raise ValueError("공유 제약 그룹: 올바른 JSON 형식이 아닙니다.") from None
    if not isinstance(data, list):
        raise ValueError("공유 제약 그룹: 목록 형식이어야 합니다.")
    result = []
    for idx, item in enumerate(data):
        if not isinstance(item, dict):
            raise ValueError(f"공유 제약 그룹 #{idx + 1}: 객체 형식이어야 합니다.")
        if set(item) - {"name", "subjects", "maxPerSlot", "maxTotal"}:
            raise ValueError(f"공유 제약 그룹 #{idx + 1}: 알 수 없는 항목이 포함되어 있습니다.")
        name = str(item.get("name") or f"공유그룹 {idx + 1}").strip()
        raw_subjects = item.get("subjects")
        if not isinstance(raw_subjects, list):
            raise ValueError(f"{name}: 과목 목록이 필요합니다.")
        subjects = [str(s).strip() for s in raw_subjects if str(s).strip()]
        if not subjects:
            raise ValueError(f"{name}: 과목을 1개 이상 선택하세요.")
        raw_per_slot = item.get("maxPerSlot")
        raw_total = item.get("maxTotal")
        max_per_slot = (
            None
            if raw_per_slot is None or str(raw_per_slot).strip() == ""
            else integer_setting(raw_per_slot, f"{name} 시간대별 최대 반 수")
        )
        max_total = (
            None
            if raw_total is None or str(raw_total).strip() == ""
            else integer_setting(raw_total, f"{name} 최대 반 수")
        )
        if max_per_slot is None and max_total is None:
            raise ValueError(f"{name}: 시간대별 최대 반 수 또는 전체 최대 반 수를 입력하세요.")
        result.append({
            "name": name,
            "subjects": subjects,
            "maxPerSlot": max_per_slot,
            "maxTotal": max_total,
        })
    return result


def parse_optional_float_setting(raw, label: str, *, minimum: float, maximum: float | None):
    if raw is None or str(raw).strip() == "":
        return None
    try:
        val = float(str(raw).strip())
    except ValueError:
        raise ValueError(f"{label}: 숫자를 입력하세요.") from None
    if val < minimum:
        raise ValueError(f"{label}: {minimum:g} 이상의 숫자를 입력하세요.")
    if maximum is not None and maximum > 0 and val > maximum:
        raise ValueError(f"{label}: 서버 허용 상한({maximum:g}초) 이하로 입력하세요.")
    return val


@app.post("/run")
async def run(request: Request):
    async with request.form() as form_data:
        try:
            xlsx = form_data.get("xlsx")
            if not isinstance(xlsx, FormUploadFile) or not xlsx.filename:
                raise ValueError("엑셀 파일을 선택하세요.")
            if not xlsx.filename.lower().endswith(".xlsx"):
                raise ValueError(".xlsx 형식의 엑셀 파일을 선택하세요.")
            extra_total_raw = form_data.get("extra_total")
            extra_total_raw = None if extra_total_raw is None or not str(extra_total_raw).strip() else extra_total_raw
            slots, rooms, extra, cap, maxcap, extra_total = validate_solver_settings(
                form_data.get("slots", 4),
                form_data.get("rooms", 7),
                form_data.get("extra", 1),
                form_data.get("cap", 28),
                form_data.get("maxcap", 30),
                extra_total_raw,
            )
            constraints_data = parse_subject_settings(form_data.get("constraints_json"), "과목별 제한")
            section_data = parse_subject_settings(form_data.get("section_totals_json"), "지정 반 수", fixed=True)
            caps_data = parse_caps_settings(form_data.get("caps_json"), cap, maxcap)
            slot_rules_data = parse_slot_rules_settings(form_data.get("slot_rules_json"), slots)
            shared_groups_data = parse_shared_groups_settings(form_data.get("shared_groups_json"))

            req_time_limit = parse_optional_float_setting(
                form_data.get("time_limit"),
                "시간 제한",
                minimum=1.0,
                maximum=float(SOLVER_TIME_LIMIT) if SOLVER_TIME_LIMIT > 0 else None,
            )
            if req_time_limit is not None:
                validate_time_limit(req_time_limit)
            max_bal = max(SOLVER_BALANCE_TIME, 60.0) if SOLVER_BALANCE_TIME > 0 else 0.0
            req_balance_time = parse_optional_float_setting(
                form_data.get("balance_time"),
                "분반 균형 조정 시간",
                minimum=0.0,
                maximum=max_bal if max_bal > 0 else 0.0,
            )
            if req_balance_time is not None:
                validate_balance_time(req_balance_time)
            fair_raw = str(form_data.get("fair_unassigned") or "").strip().lower()
            fair_unassigned = fair_raw in {"1", "true", "on", "yes"}

            content = await read_upload_limited(xlsx, MAX_UPLOAD_BYTES)
            if not content:
                raise ValueError("업로드한 엑셀 파일이 비어 있습니다.")

            group_values = [str(g).strip() for g in form_data.getlist("group") if str(g).strip()]
            group = group_values[0] if len(group_values) == 1 else (group_values or None)
            # Validate the same workbook the child solver will read before queuing.
            workbook = await asyncio.to_thread(read_student_workbook, io.BytesIO(content), target_group=group)
            if group and any(column.group for column in workbook.columns):
                # Filter before the solver can match an excluded name to a different group's tagged subject.
                selected = set(workbook.subjects)
                constraints_data = {s: limits for s, limits in constraints_data.items() if s in selected}
                section_data = {s: total for s, total in section_data.items() if s in selected}
                caps_data = {s: c for s, c in caps_data.items() if s in selected}
                slot_rules_data = {s: r for s, r in slot_rules_data.items() if s in selected}
                filtered_groups = []
                for grp in shared_groups_data:
                    active_subjs = [s for s in grp["subjects"] if s in selected]
                    if active_subjs:
                        filtered_groups.append({**grp, "subjects": active_subjs})
                shared_groups_data = filtered_groups

            for subject, total in section_data.items():
                limits = constraints_data.get(subject, {})
                if limits.get("maxTotal") is not None and total > limits["maxTotal"]:
                    raise ValueError(f"{subject}: 지정 반 수가 최대 반 수를 초과합니다.")
                rule = slot_rules_data.get(subject, {})
                allowed_cnt = len(rule["allowedSlots"]) if rule.get("allowedSlots") else slots
                if rule.get("forbiddenSlots"):
                    if rule.get("allowedSlots"):
                        allowed_cnt = len(set(rule["allowedSlots"]) - set(rule["forbiddenSlots"]))
                    else:
                        allowed_cnt = max(0, slots - len(rule["forbiddenSlots"]))
                if limits.get("maxPerSlot") is not None and total > limits["maxPerSlot"] * allowed_cnt:
                    raise ValueError(f"{subject}: 지정 반 수가 시간대별 최대 반 수와 충돌합니다.")
                if total > 0 and allowed_cnt == 0:
                    raise ValueError(f"{subject}: 허용된 시간대가 없어 지정 반 수를 개설할 수 없습니다.")
        except UploadTooLargeError as exc:
            return JSONResponse(status_code=413, content={"error": str(exc)})
        except ValueError as exc:
            return JSONResponse(status_code=422, content={"error": str(exc)})

    waiting = sum(1 for job in JOBS.values() if job.get("status") in ("PENDING", "RUNNING"))
    if waiting >= MAX_QUEUED_JOBS:
        return JSONResponse(
            status_code=503,
            content={"error": "지금은 대기 중인 작업이 많습니다. 잠시 후 다시 실행해 주세요."},
        )

    job_id = str(uuid.uuid4())
    job_dir = BASE / job_id
    out_dir = job_dir / "out"
    xlsx_path = job_dir / "input.xlsx"
    constraints_csv_path = None
    fixed_sections_csv_path = None
    caps_csv_path = None
    slot_rules_csv_path = None
    shared_groups_csv_path = None
    try:
        out_dir.mkdir(parents=True)
        xlsx_path.write_bytes(content)
        if constraints_data:
            constraints_csv_path = out_dir / "constraints.csv"
            with constraints_csv_path.open("w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["subject", "max_sections_per_slot", "max_total_sections"])
                for subject, constraint in constraints_data.items():
                    writer.writerow([subject, constraint["maxPerSlot"], constraint["maxTotal"]])
        if section_data:
            fixed_sections_csv_path = out_dir / "fixed_sections.csv"
            with fixed_sections_csv_path.open("w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["subject", "total_sections"])
                writer.writerows(section_data.items())
        if caps_data:
            caps_csv_path = out_dir / "caps.csv"
            with caps_csv_path.open("w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["subject", "cap", "maxcap"])
                for subject, c in caps_data.items():
                    writer.writerow([subject, c["cap"], c["maxcap"]])
        if slot_rules_data:
            slot_rules_csv_path = out_dir / "slot_rules.csv"
            with slot_rules_csv_path.open("w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["subject", "allowed_slots", "forbidden_slots"])
                for subject, r in slot_rules_data.items():
                    writer.writerow([
                        subject,
                        ",".join(r.get("allowedSlots") or []),
                        ",".join(r.get("forbiddenSlots") or []),
                    ])
        if shared_groups_data:
            shared_groups_csv_path = out_dir / "shared_groups.csv"
            with shared_groups_csv_path.open("w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["group_name", "subjects", "max_sections_per_slot", "max_total_sections"])
                for grp in shared_groups_data:
                    writer.writerow([
                        grp["name"],
                        json.dumps(grp["subjects"], ensure_ascii=False),
                        "" if grp["maxPerSlot"] is None else grp["maxPerSlot"],
                        "" if grp["maxTotal"] is None else grp["maxTotal"],
                    ])
    except Exception:
        delete_job_directory(job_dir)
        return JSONResponse(
            status_code=500,
            content={"error": "작업 파일을 저장하지 못했습니다. 저장 공간과 폴더 권한을 확인하세요."},
        )

    effective_tl = SOLVER_TIME_LIMIT if req_time_limit is None else req_time_limit
    JOBS[job_id] = {
        "status": "PENDING",
        "dir": job_dir,
        "error": None,
        "time_limit": effective_tl,
    }
    task = start_background_task(
        run_optimizer(
            job_id,
            xlsx_path,
            out_dir,
            slots,
            rooms,
            extra,
            cap,
            maxcap,
            group,
            extra_total,
            constraints_csv_path,
            fixed_sections_csv_path,
            caps_csv_path,
            slot_rules_csv_path,
            shared_groups_csv_path,
            req_time_limit,
            req_balance_time,
            fair_unassigned,
        )
    )
    JOBS[job_id]["_task"] = task
    return {"job": job_id, "status_url": f"/jobs/{job_id}", "time_limit": effective_tl}


@app.post("/jobs/{job_id}/cancel")
def cancel_job(job_id: str):
    """Cancel a PENDING or RUNNING optimization job immediately."""
    info = JOBS.get(job_id)
    if not info:
        return JSONResponse(status_code=404, content={"error": "job not found"})
    if info["status"] in ("DONE", "ERROR", "CANCELLED"):
        return {"job": job_id, "status": info["status"]}
    info["cancelled"] = True
    info["status"] = "CANCELLED"
    info["error"] = "사용자가 작업을 중단했습니다."
    proc = info.get("_proc")
    if proc is not None and proc.returncode is None:
        try:
            proc.kill()
        except ProcessLookupError:
            pass
    task = info.get("_task")
    if task is not None and not task.done():
        task.cancel()
    return {"job": job_id, "status": "CANCELLED"}


@app.get("/jobs/{job_id}")
def job_status(job_id: str):
    info = JOBS.get(job_id)
    if not info:
        return JSONResponse(status_code=404, content={"error": "job not found"})
    resp = {"job": job_id, "status": info["status"]}
    if info.get("time_limit") is not None:
        resp["time_limit"] = info["time_limit"]
    if info.get("progress"):
        resp["progress"] = info["progress"]
    if info.get("summary"):
        resp["summary"] = info["summary"]
    if info["status"] == "DONE":
        resp.update({
            "sections": f"/download/{job_id}/sections_plan.csv",
            "assignments": f"/download/{job_id}/assignments.csv",
            "report": f"/download/{job_id}/report.txt",
            "filled_template": f"/download/{job_id}/filled_template.xlsx",
        })
        try:
            out_dir = info["dir"] / "out"
            optional_links = (
                ("constraints", "constraints.csv"),
                ("section_totals", "fixed_sections.csv"),
                ("caps", "caps.csv"),
                ("slot_rules", "slot_rules.csv"),
                ("shared_groups", "shared_groups.csv"),
            )
            for key, filename in optional_links:
                if (out_dir / filename).exists():
                    resp[key] = f"/download/{job_id}/{filename}"
        except Exception:
            pass
        if info.get("pivot"):
            resp["pivot"] = info["pivot"]
    if info["status"] in ("ERROR", "CANCELLED"):
        resp["error"] = info.get("error")
    return resp


@app.get("/jobs/{job_id}/unassigned")
@app.get("/jobs/{job_id}/unassigned/{subject:path}")
def job_unassigned(job_id: str, subject: str):
    """Return unassigned students (id + optional name) for a given subject in a finished job."""
    info = JOBS.get(job_id)
    if not info:
        return JSONResponse(status_code=404, content={"error": "job not found"})
    if info.get("status") != "DONE":
        return JSONResponse(status_code=400, content={"error": "job not completed"})

    ua_map = info.get("unassigned") or {}
    if ua_map:
        students = ua_map.get(subject, [])
        return {"subject": subject, "count": len(students), "students": students}

    try:
        job_dir = info.get("dir")
        if job_dir:
            assignments_path = Path(job_dir) / "out" / "assignments.csv"
            if assignments_path.exists():
                df = read_assignments_csv(assignments_path)
                ua_map = build_unassigned_lookup(df)
                students = ua_map.get(subject, [])
                return {"subject": subject, "count": len(students), "students": students}
    except Exception:
        pass

    return {"subject": subject, "count": 0, "students": []}


@app.post("/jobs/{job_id}/export")
def job_export(job_id: str, background_tasks: BackgroundTasks, payload: dict = Body(default_factory=dict)):
    """Create a fresh export xlsx (new file, not modifying the input template)."""
    info = JOBS.get(job_id)
    if not info:
        return JSONResponse(status_code=404, content={"error": "job not found"})
    if info.get("status") != "DONE":
        return JSONResponse(status_code=400, content={"error": "job not completed"})

    subject_order = None
    try:
        raw = payload.get("subject_order")
        if isinstance(raw, list):
            subject_order = [str(x) for x in raw if str(x).strip()]
    except Exception:
        subject_order = None

    out_dir = info["dir"] / "out"
    source = info.get("assignments")
    if source is None:
        source = out_dir / "assignments.csv"
        if not source.exists():
            return JSONResponse(status_code=404, content={"error": "배정 결과를 찾을 수 없습니다. 다시 실행해 주세요."})

    export_path = out_dir / f"export_{uuid.uuid4().hex}.xlsx"
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        build_export_xlsx(source, export_path, subject_order=subject_order)
    except Exception as e:
        return JSONResponse(status_code=500, content={"error": f"export build failed: {e}"})

    background_tasks.add_task(delete_file_safe, export_path)

    return FileResponse(
        export_path,
        filename="배정결과.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/download/{job_id}/{name}")
def download(job_id: str, name: str, background_tasks: BackgroundTasks):
    if name not in DOWNLOADABLE:
        return JSONResponse(status_code=404, content={"error": "file not found"})
    info = JOBS.get(job_id)
    if not info:
        # Anonymized reports remain available after personal data expires.
        if name == "report.txt":
            try:
                canonical_id = str(uuid.UUID(job_id))
                report = next(REPORTS_DIR.glob(f"*_{canonical_id}.txt"), None)
                if report is not None:
                    return FileResponse(report, filename="report.txt")
            except ValueError:
                pass
        return JSONResponse(status_code=404, content={"error": "job not found"})
    path = info["dir"] / "out" / name

    if name == "report.txt" and not path.exists():
        import glob
        pattern = str(REPORTS_DIR / f"*_{job_id}.txt")
        backup_files = glob.glob(pattern)
        if backup_files:
            path = Path(backup_files[0])
            print(f"[INFO] Serving report from backup: {path}")
        else:
            return JSONResponse(status_code=404, content={"error": "report file not found"})
    elif not path.exists():
        return JSONResponse(status_code=404, content={"error": "file not found"})

    # 개인정보 보호: 다운로드 후 해당 파일만 즉시 삭제 (전체 폴더는 1시간 후 자동 삭제)
    if name == "assignments.csv":
        background_tasks.add_task(delete_file_safe, path)
        background_tasks.add_task(delete_file_safe, info["dir"] / "input.xlsx")
    elif name in ("sections_plan.csv", "filled_template.xlsx"):
        background_tasks.add_task(delete_file_safe, path)
    elif name == "report.txt":
        if path.parent.name == "out":
            background_tasks.add_task(delete_file_safe, path)

    return FileResponse(path)


@app.post("/inspect")
async def inspect(xlsx: UploadFile):
    """Return the exact subject keys and counts that the optimizer will use."""
    try:
        content = await read_upload_limited(xlsx, MAX_UPLOAD_BYTES)
        parsed = await asyncio.to_thread(read_student_workbook, io.BytesIO(content))
        return parsed.preview()
    except UploadTooLargeError as exc:
        return JSONResponse(status_code=413, content={"error": str(exc)})
    except ValueError as exc:
        return JSONResponse(status_code=422, content={"error": str(exc)})
    finally:
        await xlsx.close()

# 실행: uvicorn app:app --host 0.0.0.0 --port 8000
