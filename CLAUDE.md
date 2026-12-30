# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

고교학점제 운영을 위한 이동반 편성 프로그램 - A student section assignment optimization tool for Korean high school credit system using Google OR-Tools CP-SAT solver. The system minimizes unassigned students while respecting classroom capacity and scheduling constraints.

**Purpose**: Automatically generate optimal class section assignments based on student course selections, classroom availability, and various constraints.

**Key Technologies**:
- Google OR-Tools CP-SAT solver for constraint programming optimization
- FastAPI web server with async processing
- Pandas/openpyxl for Excel data handling
- Python 3.12+

## Commands

### Environment Setup
```bash
# Create and activate virtual environment
python -m venv .venv
source .venv/bin/activate  # Windows: .venv\Scripts\activate

# Install dependencies
pip install -r requirements.txt
```

### Running the Optimizer (CLI)
```bash
# Basic usage
python optimize_student_sections.py \
  --input "2025입학생_수강생일괄등록양식(sample).xlsx" \
  --output-dir out \
  --slots 4 \
  --rooms-per-slot 7 \
  --cap 28 \
  --maxcap 30 \
  --time-limit 60 \
  --workers 8

# With per-subject capacity overrides
python optimize_student_sections.py \
  --input data.xlsx \
  --output-dir out \
  --slots 4 \
  --rooms-per-slot 7 \
  --cap 28 \
  --maxcap 30 \
  --caps-csv caps.csv

# With subject constraints (max sections per slot)
python optimize_student_sections.py \
  --input data.xlsx \
  --output-dir out \
  --slots 4 \
  --rooms-per-slot 7 \
  --constraints-csv constraints.csv

# With fixed total sections per subject
python optimize_student_sections.py \
  --input data.xlsx \
  --output-dir out \
  --fixed-sections-csv fixed_sections.csv
```

### Running the Web GUI
```bash
# Start the FastAPI server
uvicorn app:app --host 0.0.0.0 --port 8000

# Access at http://localhost:8000
```

### Running Tests
```bash
# Run all tests
pytest tests/

# Run specific test file
pytest tests/test_constraints.py

# Run with verbose output
pytest -v tests/
```

## Architecture

### Core Optimization Model (`optimize_student_sections.py`)

**Decision Variables** (aggregated by unique student choice profile `p` of count `c_p` to eliminate student symmetry):
- `n[t,s]` (integer): Number of sections for subject `t` in slot `s`
- `x[p,t,s]` (integer in `[0, c_p]`): Number of students in profile `p` assigned to subject `t` in slot `s`
- `pMiss[p,t]` (integer in `[0, c_p]`): Number of students in profile `p` unassigned for chosen subject `t`
- `over[t,s]` (integer): Excess enrollment beyond capacity for section (t,s), bounded by `(maxcap - cap) * n[t,s]`
- `extra[s]` (integer): Extra sections beyond `rooms_per_slot`, bounded by `extra_rooms_per_slot`
- `excess_miss[p]` (optional, when `--fair-unassigned`): Excess unassigned choices above `max(1, |C_p| - S)` per student in profile `p`

After solving, `decompose_profile_assignments()` recovers individual student schedules with zero loss of optimality via König's bipartite edge-coloring and de Werra equitization (unassigned count differs by at most 1 among identical-profile students). Slots with identical per-subject upper-bound signatures also receive symmetry breaking (`extra[s1] >= extra[s2]` and `Σ_t n[t,s1] >= Σ_t n[t,s2]`).

**Additional Constraints Supported**:
- Per-subject capacity overrides (`--caps-csv` / `caps_json`)
- Per-subject section limits (`--constraints-csv` / `constraints_json`: `max_sections_per_slot`, `max_total_sections`)
- Fixed total sections (`--fixed-sections-csv` / `section_totals_json`)
- Per-subject allowed/forbidden slots (`--slot-rules-csv` / `slot_rules_json`)
- Shared teacher / special-room group caps (`--shared-groups-csv` / `shared_groups_json`)

**Objective Function**:
```
Minimize: W1 * Σ(uMiss) + W2 * Σ(over) + W3 * Σ(extra)
```
Where W1 >> W2 >= W3 to prioritize minimizing unassigned students, then overflow, then extra rooms.

**Class-size balancing (second solve, unified mode only)**: the objective above cannot tell 28/28/1 from 19/19/19, so after the main solve the model is re-solved with the main result locked in (`Σ uMiss <= found`, `W2*Σover + W3*Σextra <= found`, per-subject total sections `== found`) and the objective replaced by `Σ_t (largest class − smallest class)`. Class sizes are modelled per `(t,s)` with one boolean per possible value `k` of `n[t,s]`: when `n[t,s] == k`, `enrolled <= k*largest_t` and `enrolled >= k*smallest_t`. It gets `balance_time_s` extra seconds (CLI `--balance-time`, default 30, 0 disables), stops after 6 seconds without improvement, and falls back to the main solution if it finds nothing better.

**Room-count lower bound**: before solving, `max_students_seatable()` computes how many student-subject pairs can be seated at all given the room slots (`S*rooms + extras`), per-subject section limits and `maxcap` (greedy over the diminishing gain of each extra section; conflicts ignored). `total_choices − that` is added as `Σ uMiss >= bound`. CP-SAT's LP relaxation cannot see this (it opens fractional sections), so without it the reported lower bound stays at 0 on room-starved instances. The report explains the bound in Korean so the user knows more solver time cannot help.

**Hard Constraints**:
- Each student can take at most one subject per time slot
- For each chosen subject: `Σ_s a[u,t,s] + uMiss[u,t] = 1` (must be assigned or marked as unassigned)
- Enrollment limit: `Σ_u a[u,t,s] <= cap(t) * n[t,s] + over[t,s]`
- Room availability: `Σ_t n[t,s] <= rooms_per_slot + extra[s]`
- Overflow bound: `over[t,s] <= (maxcap(t) - cap(t)) * n[t,s]`
- Extra room bound: `0 <= extra[s] <= extra_rooms_per_slot`

**Key Functions**:
- `build_and_solve()`: Main solver entry point that constructs CP-SAT model and runs optimization
- `read_students_xlsx()`: Parses input Excel files (supports both simple and complex formats with grade/semester/group headers)
- `load_caps_override()`: Loads per-subject capacity overrides from CSV
- `load_subject_constraints_override()`: Loads per-subject constraints (max sections per slot, max total sections)

### Web Application (`app.py` + `static/`)

**Architecture Pattern**: FastAPI async web server with offline-ready static UI (`static/index.html`, `static/app.css`, `static/app.js`, zero external CDN dependencies), background task processing, job cancellation, and automatic file cleanup.

**Key Features**:
- Concurrent execution limiting via `asyncio.Semaphore` (default: 1 concurrent optimization; more wait as PENDING, and `/run` returns 503 once `MAX_QUEUED_JOBS` are queued)
- UUID-based work directories for isolation (`data/{uuid}/`)
- Automatic file cleanup: `input.xlsx` deleted immediately after solver exit, downloaded files deleted immediately, cancelled jobs deleted immediately, work directories deleted after 1 hour. Folders left behind by a server that exited early are deleted on the next startup once an hour old (`schedule_orphan_cleanup`); server shutdown terminates active solver subprocesses cleanly
- The assignments table is also cached in memory (`JOBS[job]["assignments"]`) so the `배정결과.xlsx` export still works after `assignments.csv` was downloaded and deleted
- Uploads over `MAX_UPLOAD_MB` are rejected with 413 both via `Content-Length` middleware and streaming chunk reads (`read_upload_limited`)
- Report archival: anonymized reports saved to `data/reports/` (not persistent on Cloud Run, where the filesystem is in-memory)

**Important Routes**:
- `GET /config`: Runtime solver defaults and limits
- `POST /inspect`: Upload Excel file and get preview of subjects/enrollments
- `POST /run`: Queue an optimization with provided configuration (including `caps_json`, `slot_rules_json`, `shared_groups_json`, `time_limit`, `balance_time`, `fair_unassigned`)
- `GET /jobs/{job_id}`: Poll optimization progress and retrieve results
- `POST /jobs/{job_id}/cancel`: Cancel a PENDING or RUNNING job immediately
- `GET /jobs/{job_id}/unassigned/{subject}`: Unassigned students for one subject
- `POST /jobs/{job_id}/export`: Build `배정결과.xlsx` in the row order shown in the UI
- `GET /download/{job_id}/{filename}`: Download result files (triggers immediate deletion; only names in `DOWNLOADABLE`)

**Solver ↔ server protocol**: the solver runs as a subprocess. The server reads `[PROGRESS] {json}` lines (one per improved solution) and one final `[SUMMARY] {json}` line (status, unassigned, proven lower bound on unassigned) from its stdout. On input/setting errors the solver prints `[ERROR] message` to stderr and exits with code 2; the server shows only that message to the user.

### Input Format

**Simple Excel Format** (detected if row 1 contains "학번" in column A):
- Column A: `학번` (student ID)
- Column B: `이름` (student name)
- Columns C+: Subject names, values = 1 (chosen) or 0 (not chosen)

**Complex Excel Format** (grade-split with semester/group headers):
- Row 2 (index 1): Semester labels (columns E+)
- Row 3 (index 2): Group labels (columns E+)
- Row 4 (index 3): Subject names (columns E+)
- Row 6+ (index 5+): Student data
  - Columns A-C: Student IDs by grade (1학년, 2학년, 3학년)
  - Column D: Student name
  - Columns E+: Course selections (1 = chosen)

**CSV Overrides**:

`caps.csv` - Per-subject capacity overrides:
```csv
subject,cap,maxcap
법과 사회,26,28
확률과 통계,32,34
```

`constraints.csv` - Per-subject section constraints:
```csv
subject,max_sections_per_slot,max_total_sections
수학,2,5
영어,3,
```

`fixed_sections.csv` - Fixed total number of sections per subject (across all slots):
```csv
subject,total_sections
물리학,2
화학,3
```

### Output Files

- `sections_plan.csv`: Section opening plan
  - Columns: `subject`, `slot` (a/b/c/...), `num_sections`, `total_enrolled`

- `assignments.csv`: Student assignment details
  - Columns: `student_id`, `name`, `subject`, `slot`, `section_label`, `status` (assigned/unassigned)

- `report.txt`: Summary statistics (total students, assignments, unassigned count, optimization status)

## Development Notes

### Privacy & Data Handling

The `data/` directory is gitignored and contains potentially sensitive student information. All work directories (`data/{uuid}/`) are automatically deleted 1 hour after creation in the web GUI. Only anonymized report files in `data/reports/` are kept permanently.

### Optimization Performance

- Default solver timeout: 240 seconds (configurable via `--time-limit` or `SOLVER_TIME_LIMIT`)
- Parallel workers: 8 CLI default / auto-detected CPU count in web (`--workers` / `SOLVER_WORKERS`)
- Student-profile aggregation + slot symmetry breaking sharply shrink the search tree while preserving exact optimality
- The default (unified) mode solves once with a weighted objective, followed by optional class-size balancing (`--balance-time`, default 30s)

### Testing

Test files use dynamic import of `optimize_student_sections.py` to avoid packaging complexity:
```python
def _load_solver():
    root = Path(__file__).resolve().parents[1]
    mod_path = root / "optimize_student_sections.py"
    spec = importlib.util.spec_from_file_location("optimize_student_sections", str(mod_path))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod
```

### Common Modifications

**Runtime configuration** (app.py, env vars):
- `MAX_CONCURRENT_JOBS` (default 1): concurrent optimizations; excess jobs stay PENDING
- `SOLVER_WORKERS` (default: auto-detected CPU count): CP-SAT worker threads
- `SOLVER_TIME_LIMIT` (default 240): solver time limit in seconds
- `SOLVER_BALANCE_TIME` (default 30): extra seconds for class-size balancing after the main solve (0 disables)
- `MAX_QUEUED_JOBS` (default 20): cap on running + pending jobs
- `MAX_UPLOAD_MB` (default 20): upload size limit

**Local installable version**: `python run_local.py` starts uvicorn on 127.0.0.1 and opens a browser. PyInstaller builds (`hscredit.spec`, GitHub Actions `build-windows.yml`) produce a Windows onedir exe; the frozen exe re-executes itself with `--solver` to run the optimizer subprocess.

**Adjusting objective weights** (optimize_student_sections.py):
Look for weight constants `W_UNASSIGNED`, `W_OVER`, `W_EXTRA` in `build_and_solve()` function.

**Adding new constraints**:
1. Add constraint parameters to `build_and_solve()` function signature
2. Create decision variables using `model.NewIntVar()` or `model.NewBoolVar()`
3. Add constraints using `model.Add()` or similar methods
4. Update CLI argument parser in `main()` if needed
