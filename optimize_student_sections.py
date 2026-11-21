#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Optimize student-to-section assignments for a single selection group using OR-Tools CP-SAT.

Input Excel format (per user's sheet):
- Column A: 학번 (student_id)
- Column B: 이름 (name)
- Columns C..: subject names, values are 1 (chosen) or 0 (not chosen)

We decide:
- n[t,s]: number of sections opened for subject t in slot s (s in 0..S-1)
- a[u,t,s]: 1 if student u takes subject t in slot s (chosen subjects only)
- uMiss[u,t]: 1 if student u's chosen subject t is unassigned
- over[t,s]: excess over capacity for (t,s), bounded by (maxCap - cap)*n[t,s]
- extra[s]: extra sections beyond rooms_per_slot (bounded by extra_rooms_per_slot)

Objective:
Minimize W1 * sum(uMiss) + W2 * sum(over) + W3 * sum(extra)

Hard constraints enforced:
- Each student can take at most one subject per slot
- For each chosen (u,t): sum_s a[u,t,s] + uMiss[u,t] = 1
- sum_u a[u,t,s] <= cap(t) * n[t,s] + over[t,s]
- sum_t n[t,s] <= rooms_per_slot + extra[s]
- over[t,s] <= (maxCap(t) - cap(t)) * n[t,s]
- 0 <= extra[s] <= extra_rooms_per_slot

Optional per-subject cap/maxCap via a CSV in config.

Outputs:
- sections_plan.csv: subject, slot(A|B|C|...), num_sections, total_enrolled
- assignments.csv: student_id, name, subject, slot, section_label, status (assigned/unassigned)
- report.txt: summary stats

Author: ChatGPT (OR-Tools CP-SAT model)
"""

import argparse
import math
from pathlib import Path
from collections import Counter, defaultdict
from dataclasses import dataclass
from typing import Dict, List, Tuple, Optional, Iterable, Union
import pandas as pd
import warnings
from solver_config import integer_setting, validate_solver_settings, validate_time_limit
from student_workbook import read_student_workbook, read_assignments_csv, normalize_student_id

# Silence harmless openpyxl default style warning for some workbooks
warnings.filterwarnings(
    "ignore",
    category=UserWarning,
    module=r"openpyxl\.styles\.stylesheet"
)

# OR-Tools
from ortools.sat.python import cp_model
import sys, json, time, threading

# Slot labels used in outputs (sections_plan.csv / assignments.csv).
# Keep uppercase as the default for readability; input parsing is case-insensitive.
SLOT_LABELS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"


@dataclass
class Caps:
    cap: int
    maxcap: int


@dataclass
class SubjectConstraints:
    max_sections_per_slot: Optional[int] = None
    max_total_sections: Optional[int] = None


def load_caps_override(path: Optional[str]) -> Dict[str, Caps]:
    if not path:
        return {}
    df = pd.read_csv(path)
    # expected columns: subject, cap, maxcap (case-insensitive ok)
    cols = {c.lower(): c for c in df.columns}
    subs = {}
    for _, r in df.iterrows():
        subj = str(r[cols.get("subject", "subject")]).strip()
        cap = integer_setting(r[cols.get("cap", "cap")], f"{subj} 정원", 1)
        maxcap = integer_setting(r[cols.get("maxcap", "maxcap")], f"{subj} 최대 정원", 1)
        if maxcap < cap:
            raise ValueError(f"{subj}: 최대 정원은 정원 이상이어야 합니다.")
        subs[subj] = Caps(cap=cap, maxcap=maxcap)
    return subs


def load_subject_constraints_override(path: Optional[str]) -> Dict[str, SubjectConstraints]:
    if not path:
        return {}
    df = pd.read_csv(path)
    # expected columns: subject, max_sections_per_slot, max_total_sections (case-insensitive ok)
    cols = {c.lower(): c for c in df.columns}
    subs = {}
    for _, r in df.iterrows():
        subj = str(r[cols.get("subject", "subject")]).strip()
        # Skip rows with invalid subject names
        if not subj or subj == "nan":
            continue

        max_per_slot = r.get(cols.get("max_sections_per_slot", "max_sections_per_slot"))
        max_total = r.get(cols.get("max_total_sections", "max_total_sections"))

        # Handle NaN/empty values
        max_per_slot = integer_setting(max_per_slot, f"{subj} 시간대별 최대 반 수") if pd.notna(max_per_slot) and str(max_per_slot).strip() != "" else None
        max_total = integer_setting(max_total, f"{subj} 최대 반 수") if pd.notna(max_total) and str(max_total).strip() != "" else None

        subs[subj] = SubjectConstraints(
            max_sections_per_slot=max_per_slot,
            max_total_sections=max_total
        )
    return subs


def load_fixed_sections_csv(path: Optional[str]) -> Dict[str, int]:
    if not path:
        return {}
    df = pd.read_csv(path)
    cols = {c.lower(): c for c in df.columns}
    subs = {}
    for _, r in df.iterrows():
        subj = str(r[cols.get("subject", "subject")]).strip()
        if not subj or subj.lower() == "nan":
            continue
        val_col = cols.get("total_sections") or cols.get("total") or cols.get("sections")
        if not val_col:
            continue
        val = r[val_col]
        if pd.isna(val) or str(val).strip() == "":
            continue
        subs[subj] = integer_setting(val, f"{subj} 지정 반 수")
    return subs


def max_students_seatable(demands: List[int], maxcaps: List[int], section_limits: List[int], room_slots: int) -> int:
    """교실(시간대×교실) room_slots개로 앉힐 수 있는 학생-과목 건수의 상한.

    과목 i는 반을 section_limits[i]개까지 열 수 있고 한 반에 maxcaps[i]명까지 들어간다.
    과목별로 k번째 반이 추가로 앉히는 인원은 min(maxcap, 남은 수요)로 점점 줄어들기 때문에,
    추가 인원이 큰 반부터 room_slots개를 고르면 최댓값이 된다. 시간표 충돌은 무시하므로
    실제로 배정 가능한 수는 이 값 이하이다.
    """
    gains = []
    for demand, maxcap, limit in zip(demands, maxcaps, section_limits):
        for k in range(max(0, limit)):
            gain = min(maxcap, demand - maxcap * k)
            if gain <= 0:
                break
            gains.append(gain)
    gains.sort(reverse=True)
    return sum(gains[:max(0, room_slots)])


def read_students_xlsx(xlsx_path: str, target_group: Optional[Union[str, Iterable[str]]] = None) -> Tuple[List[Dict], List[str]]:
    """Read either supported layout using the same rules as the web preview."""
    workbook = read_student_workbook(xlsx_path, target_group=target_group)
    return workbook.students, workbook.subjects


def build_and_solve(students: List[Dict],
                    subjects_all: List[str],
                    slots_g: int,
                    rooms_per_slot: int,
                    extra_rooms_per_slot: int,
                    default_cap: int,
                    default_maxcap: int,
                    caps_override_csv: Optional[str],
                    time_limit_s: float,
                    num_workers: int,
                    extra_total_limit: Optional[int] = None,
                    subject_constraints_csv: Optional[str] = None,
                    phase1_time_ratio: float = 0.9,
                    fixed_sections_csv: Optional[str] = None,
                    use_lexicographic: bool = False,
                    balance_time_s: float = 30.0) -> Tuple[pd.DataFrame, pd.DataFrame, str]:
    """
    Build and solve the student-section assignment optimization problem.
    
    Args:
        use_lexicographic: If True, use two-phase lexicographic optimization (legacy).
                          If False (default), use unified weighted objective (recommended).
        balance_time_s: Extra seconds (on top of time_limit_s) the unified mode may spend
                        evening out class sizes without changing the main result. 0 disables it.
    """
    slots_g, rooms_per_slot, extra_rooms_per_slot, default_cap, default_maxcap, extra_total_limit = validate_solver_settings(
        slots_g, rooms_per_slot, extra_rooms_per_slot, default_cap, default_maxcap, extra_total_limit
    )
    validate_time_limit(time_limit_s)
    num_workers = integer_setting(num_workers, "솔버 워커 수")
    if balance_time_s is None or not math.isfinite(balance_time_s) or balance_time_s < 0:
        raise ValueError("분반 균형 조정 시간은 0 이상의 유한한 숫자여야 합니다. (0: 사용 안 함)")
    if len(set(subjects_all)) != len(subjects_all):
        raise ValueError("과목명이 중복되었습니다. 과목명을 구분해 주세요.")
    subject_set = set(subjects_all)
    for student in students:
        choices = student["choices"]
        if len(set(choices)) != len(choices) or not set(choices).issubset(subject_set):
            raise ValueError("학생 선택 과목에 중복되거나 과목 목록에 없는 항목이 있습니다.")

    # Preserve original Excel column order from subjects_all
    demand = Counter()
    for s in students:
        for t in s["choices"]:
            demand[t] += 1
    # Use subjects_all order directly (preserves Excel column order)
    subjects_sorted = list(subjects_all)

    # Per-subject caps
    subs_caps = load_caps_override(caps_override_csv)
    def cap_of(t: str) -> int:
        return subs_caps.get(t, Caps(default_cap, default_maxcap)).cap
    def maxcap_of(t: str) -> int:
        return subs_caps.get(t, Caps(default_cap, default_maxcap)).maxcap

    # Per-subject constraints (robust subject-name matching)
    subs_constraints_raw = load_subject_constraints_override(subject_constraints_csv)
    _raw_constraints_count = len(subs_constraints_raw)
    print(f"[DEBUG] Loaded {_raw_constraints_count} subject constraints from {subject_constraints_csv}")
    fixed_sections_raw = load_fixed_sections_csv(fixed_sections_csv)
    print(f"[DEBUG] Loaded {len(fixed_sections_raw)} fixed-section entries from {fixed_sections_csv}")

    # Build a robust mapping from CSV subject keys -> actual subject names used by the model.
    # This tolerates whitespace differences and optional disambiguation tags like " [..]" or " (2)".
    import re

    def _norm(s: str) -> str:
        return " ".join(str(s).split()).strip().lower()

    def _strip_tags(s: str) -> str:
        # Remove trailing " [tag]" or " (k)" suffixes that may be added to disambiguate
        x = re.sub(r"\s*\[[^\]]*\]\s*$", "", s)  # strip bracket tag at end
        x = re.sub(r"\s*\(\d+\)\s*$", "", x)     # strip trailing (k)
        return x

    # Precompute lookup tables for actual subjects
    actual_subjects = list(subjects_sorted)
    norm_full_to_actual = {_norm(s): s for s in actual_subjects}
    # For base-name mapping, there can be collisions; track all
    base_to_actual: Dict[str, List[str]] = {}
    for s in actual_subjects:
        base = _norm(_strip_tags(s))
        base_to_actual.setdefault(base, []).append(s)

    subs_constraints: Dict[str, SubjectConstraints] = {}
    unmatched_subject_keys: List[str] = []
    mapped_pairs: List[Tuple[str, str]] = []
    mapped_multi: List[Tuple[str, List[str]]] = []
    fixed_sections_resolved: Dict[str, int] = {}
    unmatched_fixed_keys: List[str] = []

    # First pass: exact (normalized) matches take priority
    for key, cons in subs_constraints_raw.items():
        k_full = _norm(key)
        if k_full in norm_full_to_actual:
            actual = norm_full_to_actual[k_full]
            subs_constraints[actual] = cons
            mapped_pairs.append((key, actual))

    # Second pass: base-name matches (may match multiple variants)
    for key, cons in subs_constraints_raw.items():
        k_full = _norm(key)
        if k_full in norm_full_to_actual:
            continue  # already handled by exact match
        k_base = _norm(_strip_tags(key))
        cand = base_to_actual.get(k_base, [])
        if not cand:
            unmatched_subject_keys.append(key)
            continue
        # Apply to all candidates that are not already constrained by an exact key
        applied = []
        for dst in cand:
            if dst in subs_constraints:
                continue
            subs_constraints[dst] = cons
            applied.append(dst)
        if applied:
            mapped_multi.append((key, applied))

    # Logging
    for src, dst in mapped_pairs:
        c = subs_constraints.get(dst)
        print(f"[DEBUG] Mapped constraint: '{src}' -> '{dst}' | per_slot={c.max_sections_per_slot} total={c.max_total_sections}")
    for src, dsts in mapped_multi:
        if dsts:
            c = subs_constraints.get(dsts[0])
            print(f"[DEBUG] Mapped base constraint: '{src}' -> {dsts} | per_slot={c.max_sections_per_slot} total={c.max_total_sections}")
    if unmatched_subject_keys:
        print(f"[WARN] {len(unmatched_subject_keys)} constraint subject(s) did not match any model subject:")
        for k in unmatched_subject_keys:
            print(f"[WARN]   - '{k}' (no match)")

    # Map fixed section totals to actual subjects
    for key, val in fixed_sections_raw.items():
        try:
            ival = int(val)
        except Exception:
            continue
        k_full = _norm(key)
        if k_full in norm_full_to_actual:
            fixed_sections_resolved[norm_full_to_actual[k_full]] = ival
            continue
        k_base = _norm(_strip_tags(key))
        cand = base_to_actual.get(k_base, [])
        if not cand:
            unmatched_fixed_keys.append(key)
            continue
        for dst in cand:
            fixed_sections_resolved[dst] = ival

    # Pre-compute subject index mapping (needed for base_group_constraints)
    subj_index = {t: i for i, t in enumerate(subjects_sorted)}

    # Build base-group aggregated constraints for multi-mapped subjects
    base_group_constraints: List[Tuple[str, SubjectConstraints, List[int]]] = []
    for src, dsts in mapped_multi:
        cons = subs_constraints_raw.get(src)
        if not cons:
            continue
        # Map actual subject names to indices; drop those not present (defensive)
        idxs = [subj_index[d] for d in dsts if d in subj_index]
        if not idxs:
            continue
        base_group_constraints.append((src, cons, idxs))

    def max_sections_per_slot_of(t: str) -> Optional[int]:
        return subs_constraints.get(t, SubjectConstraints()).max_sections_per_slot
    def max_total_sections_of(t: str) -> Optional[int]:
        return subs_constraints.get(t, SubjectConstraints()).max_total_sections

    # Indices
    U = len(students)
    T = len(subjects_sorted)
    S = slots_g
    U_idx = range(U)
    T_idx = range(T)
    S_idx = range(S)

    # Model
    model = cp_model.CpModel()

    # Decision variables
    a = {}       # a[u,t,s] in {0,1} if (u,t) chosen
    uMiss = {}   # uMiss[u,t] in {0,1}
    n = {}       # n[t,s] >= 0
    over = {}    # over[t,s] >= 0
    extra = {}   # extra[s] in [0, extra_rooms_per_slot]

    # Build chosen map for speed
    # chosen_map[u][t] tells whether student u chose subject t
    chosen_map = [[False]*T for _ in range(U)]
    # Note: subj_index already defined above for base_group_constraints
    for u, stu in enumerate(students):
        for tname in stu["choices"]:
            t = subj_index[tname]
            chosen_map[u][t] = True

    # Variables
    section_upper_bounds = {}
    slot_upper_bounds = {}  # (t,s) -> upper bound of n[t,s]
    for u in U_idx:
        for t in T_idx:
            if chosen_map[u][t]:
                for s in S_idx:
                    a[(u,t,s)] = model.NewBoolVar(f"a_u{u}_t{t}_s{s}")
                uMiss[(u,t)] = model.NewBoolVar(f"uMiss_u{u}_t{t}")

    for t in T_idx:
        tname = subjects_sorted[t]
        demand_t = demand.get(tname, 0)
        cap_t = cap_of(tname)
        maxcap_t = maxcap_of(tname)
        fixed_total = fixed_sections_resolved.get(tname)
        if demand_t > 0:
            preferred_sections = math.ceil(demand_t / max(1, cap_t))
            min_sections_cap = math.ceil(demand_t / max(1, maxcap_t))
            buffer = 1 if preferred_sections <= 2 else 2
            total_upper_candidate = preferred_sections + buffer
        else:
            preferred_sections = 0
            min_sections_cap = 0
            total_upper_candidate = 0
        if fixed_total is not None:
            total_lower = max(0, int(fixed_total))
            total_upper = total_lower
        else:
            total_lower = min_sections_cap
            total_upper = max(total_lower, total_upper_candidate)
        mps = max_sections_per_slot_of(tname)
        if mps is not None and mps >= 0:
            total_upper = min(total_upper, int(mps) * S)
        max_total_limit = max_total_sections_of(tname)
        if max_total_limit is not None and max_total_limit >= 0:
            total_upper = min(total_upper, int(max_total_limit))
        if demand_t == 0 and fixed_total is None:
            total_upper = 0
        total_upper = max(total_upper, total_lower)
        section_upper_bounds[t] = total_upper

        for s in S_idx:
            slot_upper = total_upper
            if demand_t > 0 and fixed_total is None:
                per_slot_load = math.ceil(demand_t / max(1, S))
                slot_upper = min(slot_upper, per_slot_load + 1)
                # Absolute maximum: if all students for this subject go to one slot
                absolute_max = math.ceil(demand_t / max(1, cap_t))
                slot_upper = min(slot_upper, absolute_max)
            if mps is not None and mps >= 0:
                slot_upper = min(slot_upper, int(mps))
            slot_upper = min(slot_upper, rooms_per_slot + extra_rooms_per_slot)
            slot_upper = max(0, slot_upper)
            slot_upper_bounds[(t,s)] = slot_upper
            n[(t,s)] = model.NewIntVar(0, slot_upper, f"n_t{t}_s{s}")
            # Tighter over bound: cannot exceed total demand for this subject
            max_over = min((maxcap_t-cap_t)*slot_upper, demand_t)
            over[(t,s)] = model.NewIntVar(0, max_over, f"over_t{t}_s{s}")
        # Always add total sections constraint to reduce search space
        if total_upper > 0:
            model.Add(sum(n[(t,s)] for s in S_idx) <= total_upper)
    for s in S_idx:
        extra[s] = model.NewIntVar(0, extra_rooms_per_slot, f"extra_s{s}")
    for s in range(S - 1):
        model.Add(extra[s] >= extra[s + 1])

    # Constraints
    # Student per slot: <=1
    for u in U_idx:
        for s in S_idx:
            vars_in = [a[(u,t,s)] for t in T_idx if chosen_map[u][t]]
            if vars_in:
                model.Add(sum(vars_in) <= 1)

    # Each chosen (u,t) must be assigned to one slot or marked unassigned
    for u in U_idx:
        for t in T_idx:
            if chosen_map[u][t]:
                model.Add(sum(a[(u,t,s)] for s in S_idx) + uMiss[(u,t)] == 1)

    # Implied constraint: if student chooses more subjects than available slots,
    # at least (num_choices - S) subjects must be unassigned
    for u in U_idx:
        num_choices = sum(1 for t in T_idx if chosen_map[u][t])
        if num_choices > S:
            min_unassigned = num_choices - S
            uMiss_vars = [uMiss[(u,t)] for t in T_idx if chosen_map[u][t]]
            model.Add(sum(uMiss_vars) >= min_unassigned)

    # Capacity linkage
    for t in T_idx:
        tname = subjects_sorted[t]
        cap_t = cap_of(tname)
        maxcap_t = maxcap_of(tname)
        demand_t = demand.get(tname, 0)
        for s in S_idx:
            sum_assign = sum(a[(u,t,s)] for u in U_idx if chosen_map[u][t])
            model.Add(sum_assign <= cap_t * n[(t,s)] + over[(t,s)])
            model.Add(over[(t,s)] <= (maxcap_t - cap_t) * n[(t,s)])
            # Empty section prevention: if a section is opened, at least 1 student must be assigned
            if demand_t > 0:
                model.Add(sum_assign >= n[(t,s)])

    # Rooms per slot
    for s in S_idx:
        model.Add(sum(n[(t,s)] for t in T_idx) <= rooms_per_slot + extra[s])
    # Optional global cap on total extras across all slots
    if extra_total_limit is not None and int(extra_total_limit) >= 0:
        model.Add(sum(extra[s] for s in S_idx) <= int(extra_total_limit))

    # Per-subject constraints
    for t in T_idx:
        tname = subjects_sorted[t]

        # Max sections per slot constraint
        max_per_slot = max_sections_per_slot_of(tname)
        if max_per_slot is not None and max_per_slot >= 0:
            print(f"[DEBUG] Adding max_per_slot constraint for {tname}: {max_per_slot}")
            for s in S_idx:
                model.Add(n[(t,s)] <= max_per_slot)

        # Max total sections constraint
        max_total = max_total_sections_of(tname)
        if max_total is not None and max_total >= 0:
            print(f"[DEBUG] Adding max_total constraint for {tname}: {max_total}")
            model.Add(sum(n[(t,s)] for s in S_idx) <= max_total)

    # Aggregated base-name constraints (applied when one base maps to multiple actual subjects)
    for src, cons, idxs in base_group_constraints:
        if cons.max_sections_per_slot is not None and int(cons.max_sections_per_slot) >= 0:
            val = int(cons.max_sections_per_slot)
            print(f"[DEBUG] Adding AGG max_per_slot for base '{src}' over subjects {idxs}: {val}")
            for s in S_idx:
                model.Add(sum(n[(t,s)] for t in idxs) <= val)
        if cons.max_total_sections is not None and int(cons.max_total_sections) >= 0:
            val = int(cons.max_total_sections)
            print(f"[DEBUG] Adding AGG max_total for base '{src}' over subjects {idxs}: {val}")
            model.Add(sum(n[(t,s)] for t in idxs for s in S_idx) <= val)

    # Fixed total sections (from UI/CSV)
    for t in T_idx:
        tname = subjects_sorted[t]
        if tname in fixed_sections_resolved:
            val = int(fixed_sections_resolved[tname])
            print(f"[DEBUG] Fixing total sections for {tname} to {val}")
            model.Add(sum(n[(t,s)] for s in S_idx) == val)

    # ==========================================================================
    # OPTIMIZATION STRATEGY (Improved v2)
    # ==========================================================================
    # Two modes available:
    # 1. Unified objective (default): Single solve with weighted objectives
    #    - More efficient, no wasted time between phases
    #    - Guarantees unassigned minimization via very high weight
    # 2. Lexicographic (legacy): Two-phase solve
    #    - Phase1: minimize unassigned only
    #    - Phase2: fix unassigned, minimize overflow/extra
    # ==========================================================================
    
    sum_unassigned_expr = sum(uMiss[(u,t)] for (u,t) in uMiss.keys()) if uMiss else None
    best_unassigned = None
    phase1_status = None
    phase1_status_name = "SKIPPED"
    phase1_time_used = 0.0
    unassigned_lower_bound = None  # 증명된 미배정 하한 (구조적 하한 + unified 모드의 솔버 하한)
    balance_info = None            # 분반 균형 조정 결과 (unified 모드에서만 수행)

    # Weights for objectives
    W_UNASSIGNED = 10**9  # Unassigned has absolute priority
    W_OVER = 10**3        # Overflow penalty
    W_EXTRA = 10**2       # Extra room penalty
    
    # Compute theoretical bounds for validation
    total_choices = len(uMiss) if uMiss else 0
    min_theoretical_unassigned = 0
    for u in U_idx:
        num_choices = sum(1 for t in T_idx if chosen_map[u][t])
        if num_choices > S:
            min_theoretical_unassigned += (num_choices - S)
    
    # 교실 수 기준 하한: 솔버의 LP 완화는 반을 소수 개로 쪼갤 수 있어 이 한계를 스스로 찾지 못한다
    # (어려운 사례에서 솔버 하한 0, 이 계산은 20). 미리 계산해 제약으로 넣으면 솔버가 그만큼의
    # 하한을 바로 알고, 그 값에 닿으면 더 찾지 않고 끝낼 수 있다.
    extra_room_slots = S * extra_rooms_per_slot
    if extra_total_limit is not None:
        extra_room_slots = min(extra_room_slots, int(extra_total_limit))
    room_slots_available = S * rooms_per_slot + extra_room_slots
    subject_demands = [demand.get(t, 0) for t in subjects_sorted]
    subject_maxcaps = [maxcap_of(t) for t in subjects_sorted]
    sections_needed = sum(math.ceil(d / mc) for d, mc in zip(subject_demands, subject_maxcaps))
    room_bound_unassigned = total_choices - max_students_seatable(
        subject_demands,
        subject_maxcaps,
        [min(section_upper_bounds[t], sum(slot_upper_bounds[(t, s)] for s in S_idx)) for t in T_idx],
        room_slots_available,
    )
    structural_lower_bound = max(min_theoretical_unassigned, room_bound_unassigned)
    if uMiss and structural_lower_bound > 0:
        model.Add(sum(uMiss.values()) >= structural_lower_bound)
    unassigned_lower_bound = structural_lower_bound

    print(f"[INFO] Total student-subject pairs: {total_choices}")
    print(f"[INFO] Theoretical minimum unassigned (due to slot limits): {min_theoretical_unassigned}")
    print(f"[INFO] Minimum unassigned from room/section limits: {room_bound_unassigned}")
    print(f"[INFO] Optimization mode: {'LEXICOGRAPHIC (legacy)' if use_lexicographic else 'UNIFIED (recommended)'}")
    
    if use_lexicographic:
        # ======================================================================
        # LEXICOGRAPHIC MODE (Legacy, improved)
        # ======================================================================
        if sum_unassigned_expr is not None:
            # Phase 1: Minimize unassigned only
            model.Minimize(sum_unassigned_expr)
            
            solver_phase1 = cp_model.CpSolver()
            time_budget_phase1 = float("inf")
            if time_limit_s and time_limit_s > 0:
                ratio = phase1_time_ratio if phase1_time_ratio is not None else 0.6
                ratio = max(0.05, min(0.95, float(ratio)))
                min_block = 5.0
                time_budget_phase1 = min(float(time_limit_s), max(min_block, float(time_limit_s) * ratio))
                solver_phase1.parameters.max_time_in_seconds = time_budget_phase1
            if num_workers and num_workers > 0:
                solver_phase1.parameters.num_search_workers = int(num_workers)
            
            try:
                solver_phase1.parameters.linearization_level = 2
            except AttributeError:
                pass
            try:
                solver_phase1.parameters.cp_model_presolve = True
            except AttributeError:
                pass
            
            class Phase1Progress(cp_model.CpSolverSolutionCallback):
                def __init__(self, uMiss_vars: Dict[tuple, cp_model.IntVar]):
                    super().__init__()
                    self._solutions = 0
                    self._uMiss_vars = list(uMiss_vars.values())
                    self.best = None
                def OnSolutionCallback(self):
                    self._solutions += 1
                    try:
                        unassigned = sum(int(self.Value(v)) for v in self._uMiss_vars)
                        if self.best is None or unassigned < self.best:
                            self.best = unassigned
                        payload = {
                            "stage": "phase1",
                            "solutions": self._solutions,
                            "wall_time": round(self.WallTime(), 2),
                            "objective": float(self.ObjectiveValue()),
                            "unassigned": int(unassigned),
                        }
                        print("[PROGRESS] " + json.dumps(payload, ensure_ascii=False), flush=True)
                    except Exception:
                        pass
            
            phase1_cb = Phase1Progress(uMiss)
            solver_phase1.parameters.log_to_stdout = False
            solver_phase1.parameters.log_search_progress = False
            
            print(f"[INFO] Phase1 starting (time_budget={time_budget_phase1:.1f}s)")
            phase1_status = solver_phase1.Solve(model, phase1_cb)
            phase1_status_name = "LEXICOGRAPHIC_P1_" + solver_phase1.StatusName(phase1_status)
            phase1_time_used = solver_phase1.WallTime()
            
            if phase1_status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                raise RuntimeError(f"Phase1 solve failed: {solver_phase1.StatusName(phase1_status)}")
            
            best_unassigned = int(round(solver_phase1.ObjectiveValue()))
            print(f"[INFO] Phase1 completed: unassigned={best_unassigned}, time={phase1_time_used:.2f}s, status={solver_phase1.StatusName(phase1_status)}")
            
            # FIX: Always use == to preserve lexicographic property
            # Even if FEASIBLE, we lock in the best found value to prevent Phase2 from degrading it
            model.Add(sum_unassigned_expr == best_unassigned)
            model.ClearObjective()
            for variable in [*a.values(), *uMiss.values(), *n.values(), *over.values(), *extra.values()]:
                model.AddHint(variable, solver_phase1.Value(variable))
        
        # Phase 2: Minimize overflow and extra rooms
        obj_terms = []
        obj_terms += [W_OVER * over[(t,s)] for t in T_idx for s in S_idx]
        obj_terms += [W_EXTRA * extra[s] for s in S_idx]
        model.Minimize(sum(obj_terms))
        
        solver = cp_model.CpSolver()
        remaining = float("inf")
        if time_limit_s and time_limit_s > 0:
            remaining = max(1.0, float(time_limit_s) - phase1_time_used)
            solver.parameters.max_time_in_seconds = remaining
        if num_workers and num_workers > 0:
            solver.parameters.num_search_workers = int(num_workers)
        
        try:
            solver.parameters.linearization_level = 2
        except AttributeError:
            pass
        try:
            solver.parameters.cp_model_presolve = True
        except AttributeError:
            pass
        
        class Phase2Progress(cp_model.CpSolverSolutionCallback):
            def __init__(self, uMiss_vars, over_vars, extra_vars):
                super().__init__()
                self._solutions = 0
                self._uMiss_vars = list(uMiss_vars.values()) if uMiss_vars else []
                self._over_vars = list(over_vars.values()) if over_vars else []
                self._extra_vars = list(extra_vars.values()) if extra_vars else []
            def OnSolutionCallback(self):
                self._solutions += 1
                try:
                    unassigned = sum(int(self.Value(v)) for v in self._uMiss_vars)
                    total_over = sum(int(self.Value(v)) for v in self._over_vars)
                    total_extra = sum(int(self.Value(v)) for v in self._extra_vars)
                    payload = {
                        "stage": "phase2",
                        "solutions": self._solutions,
                        "wall_time": round(self.WallTime(), 2),
                        "objective": float(self.ObjectiveValue()),
                        "unassigned": unassigned,
                        "overflow": total_over,
                        "extra_rooms": total_extra,
                    }
                    print("[PROGRESS] " + json.dumps(payload, ensure_ascii=False), flush=True)
                except Exception:
                    pass
        
        callback = Phase2Progress(uMiss, over, extra)
        solver.parameters.log_to_stdout = False
        solver.parameters.log_search_progress = False
        
        print(f"[INFO] Phase2 starting (time_remaining={remaining:.1f}s)")
        status = solver.Solve(model, callback)
        phase1_status_name = "LEXICOGRAPHIC_" + solver.StatusName(status)
        if phase1_status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            if status == cp_model.UNKNOWN:
                # Phase 1 already found a valid assignment; retain it on timeout.
                solver = solver_phase1
                status = cp_model.FEASIBLE
                phase1_status_name = "LEXICOGRAPHIC_PHASE1_FALLBACK"
            elif status == cp_model.OPTIMAL and phase1_status != cp_model.OPTIMAL:
                # Phase 2 proves only the secondary objective at the locked count.
                status = cp_model.FEASIBLE
                phase1_status_name = "LEXICOGRAPHIC_FEASIBLE"
        
    else:
        # ======================================================================
        # UNIFIED MODE (Recommended)
        # ======================================================================
        # Build unified objective with priority weights
        obj_terms = []
        if sum_unassigned_expr is not None:
            obj_terms.append(W_UNASSIGNED * sum_unassigned_expr)
        obj_terms += [W_OVER * over[(t,s)] for t in T_idx for s in S_idx]
        obj_terms += [W_EXTRA * extra[s] for s in S_idx]
        
        model.Minimize(sum(obj_terms))
        
        # Configure solver
        solver = cp_model.CpSolver()
        if time_limit_s and time_limit_s > 0:
            solver.parameters.max_time_in_seconds = float(time_limit_s)
        if num_workers and num_workers > 0:
            solver.parameters.num_search_workers = int(num_workers)
        
        # Solver tuning
        try:
            solver.parameters.linearization_level = 2
        except AttributeError:
            pass
        try:
            solver.parameters.cp_model_presolve = True
        except AttributeError:
            pass
        
        # Progress callback with detailed tracking
        class UnifiedProgressCallback(cp_model.CpSolverSolutionCallback):
            def __init__(self, uMiss_vars: Dict[tuple, cp_model.IntVar],
                         over_vars: Dict[tuple, cp_model.IntVar],
                         extra_vars: Dict[int, cp_model.IntVar]):
                super().__init__()
                self._solutions = 0
                self._uMiss_vars = list(uMiss_vars.values()) if uMiss_vars else []
                self._over_vars = list(over_vars.values()) if over_vars else []
                self._extra_vars = list(extra_vars.values()) if extra_vars else []
                self.best_unassigned = None
                self.best_over = None
                self.best_extra = None
                
            def OnSolutionCallback(self):
                self._solutions += 1
                try:
                    unassigned = sum(int(self.Value(v)) for v in self._uMiss_vars)
                    total_over = sum(int(self.Value(v)) for v in self._over_vars)
                    total_extra = sum(int(self.Value(v)) for v in self._extra_vars)
                    
                    # Track improvements
                    improved = []
                    if self.best_unassigned is None or unassigned < self.best_unassigned:
                        improved.append("unassigned")
                        self.best_unassigned = unassigned
                    if self.best_over is None or total_over < self.best_over:
                        if "unassigned" not in improved:
                            improved.append("overflow")
                        self.best_over = total_over
                    if self.best_extra is None or total_extra < self.best_extra:
                        if not improved:
                            improved.append("extra")
                        self.best_extra = total_extra
                    
                    payload = {
                        "stage": "unified",
                        "solutions": self._solutions,
                        "wall_time": round(self.WallTime(), 2),
                        "objective": float(self.ObjectiveValue()),
                        "unassigned": unassigned,
                        "overflow": total_over,
                        "extra_rooms": total_extra,
                        "improved": improved if improved else None,
                    }
                    print("[PROGRESS] " + json.dumps(payload, ensure_ascii=False), flush=True)
                except Exception as e:
                    print(f"[WARN] Callback error: {e}", flush=True)
        
        callback = UnifiedProgressCallback(uMiss, over, extra)
        solver.parameters.log_to_stdout = False
        solver.parameters.log_search_progress = False
        
        print(f"[INFO] Starting unified optimization (time_limit={time_limit_s}s, workers={num_workers})")
        status = solver.Solve(model, callback)
        
        # Extract best_unassigned from solution
        if status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            best_unassigned = sum(int(solver.Value(v)) for v in uMiss.values()) if uMiss else 0
            # 목적함수 하한에서 "미배정이 이 값 밑으로는 내려갈 수 없다"는 증명된 하한을 뽑는다.
            # 목적함수 = W_UNASSIGNED*미배정 + (초과·추가교실 항), 뒤 항의 최댓값이 W_UNASSIGNED보다
            # 작을 때만 floor(하한 / W_UNASSIGNED)가 미배정의 유효한 하한이 된다.
            max_secondary = (W_OVER * sum(maxcap_of(t) * section_upper_bounds[i] for i, t in enumerate(subjects_sorted))
                             + W_EXTRA * S * extra_rooms_per_slot)
            if max_secondary < W_UNASSIGNED:
                bound = math.floor(solver.BestObjectiveBound() + 1e-6)
                unassigned_lower_bound = max(structural_lower_bound, bound // W_UNASSIGNED)
                unassigned_lower_bound = min(unassigned_lower_bound, best_unassigned)
            phase1_status_name = "UNIFIED_" + solver.StatusName(status)
            print(f"[INFO] Optimization completed: status={solver.StatusName(status)}, "
                  f"unassigned={best_unassigned}, time={solver.WallTime():.2f}s")

            # ------------------------------------------------------------------
            # 분반 인원 균형 조정 (2단계)
            # ------------------------------------------------------------------
            # 위 풀이는 미배정·정원 초과·추가 교실만 보므로, 같은 과목의 반이 28/28/1명이든
            # 19/19/19명이든 동점이다. 여기서는 위 결과(미배정 수, 초과·추가교실 비용, 과목별
            # 반 수)를 그대로 고정한 채, 과목마다 (가장 큰 반 − 가장 작은 반)의 합만 줄인다.
            # 따라서 1단계 결과가 나빠지는 일은 없고, 실패하면 1단계 해를 그대로 쓴다.
            def class_size_range(t, n_of, enrolled_of):
                """과목 t의 (가장 큰 반 인원, 가장 작은 반 인원). 한 시간대 안에서는 균등 분배된다."""
                sizes = [(enrolled_of[(t, s)], n_of[(t, s)]) for s in S_idx if n_of[(t, s)] > 0]
                if not sizes:
                    return 0, 0
                return max(-(-e // k) for e, k in sizes), min(e // k for e, k in sizes)

            n_val = {key: int(solver.Value(var)) for key, var in n.items()}
            enrolled_val = {
                (t, s): sum(int(solver.Value(a[(u, t, s)])) for u in U_idx if chosen_map[u][t])
                for t in T_idx for s in S_idx
            }
            total_sections_val = {t: sum(n_val[(t, s)] for s in S_idx) for t in T_idx}
            balance_subjects = [t for t in T_idx if total_sections_val[t] >= 2]
            spread_before = sum(
                hi - lo for hi, lo in (class_size_range(t, n_val, enrolled_val) for t in balance_subjects)
            )
            if balance_time_s > 0 and spread_before > 0:
                secondary_val = (W_OVER * sum(int(solver.Value(v)) for v in over.values())
                                 + W_EXTRA * sum(int(solver.Value(v)) for v in extra.values()))
                hints = [(var, int(solver.Value(var)))
                         for var in [*a.values(), *uMiss.values(), *n.values(), *over.values(), *extra.values()]]
                if uMiss:
                    model.Add(sum(uMiss.values()) <= best_unassigned)
                model.Add(sum(W_OVER * v for v in over.values())
                          + sum(W_EXTRA * v for v in extra.values()) <= secondary_val)
                for t in T_idx:
                    # 반 수는 1단계 결과 그대로: 균형을 맞추려고 반을 더 열거나 닫지 않는다.
                    model.Add(sum(n[(t, s)] for s in S_idx) == total_sections_val[t])
                spread_terms = []
                for t in balance_subjects:
                    maxcap_t = maxcap_of(subjects_sorted[t])
                    largest = model.NewIntVar(0, maxcap_t, f"largest_t{t}")
                    smallest = model.NewIntVar(0, maxcap_t, f"smallest_t{t}")
                    model.Add(largest >= smallest)
                    for s in S_idx:
                        enrolled = sum(a[(u, t, s)] for u in U_idx if chosen_map[u][t])
                        for k in range(1, slot_upper_bounds[(t, s)] + 1):
                            is_k = model.NewBoolVar(f"n_t{t}_s{s}_is{k}")
                            model.Add(n[(t, s)] == k).OnlyEnforceIf(is_k)
                            model.Add(n[(t, s)] != k).OnlyEnforceIf(is_k.Not())
                            # n[t,s] == k 이면: ceil(enrolled/k) <= largest, floor(enrolled/k) >= smallest
                            model.Add(enrolled <= k * largest).OnlyEnforceIf(is_k)
                            model.Add(enrolled >= k * smallest).OnlyEnforceIf(is_k)
                            hints.append((is_k, int(n_val[(t, s)] == k)))
                    hi, lo = class_size_range(t, n_val, enrolled_val)
                    hints += [(largest, hi), (smallest, lo)]
                    spread_terms.append(largest - smallest)
                model.ClearObjective()
                model.Minimize(sum(spread_terms))
                for var, value in hints:
                    model.AddHint(var, value)

                balance_solver = cp_model.CpSolver()
                balance_solver.parameters.max_time_in_seconds = float(balance_time_s)
                if num_workers and num_workers > 0:
                    balance_solver.parameters.num_search_workers = int(num_workers)
                balance_solver.parameters.log_to_stdout = False
                balance_solver.parameters.log_search_progress = False

                class BalanceProgress(cp_model.CpSolverSolutionCallback):
                    """진행 상황을 알리고, 일정 시간 개선이 없으면 탐색을 끝낸다."""
                    def __init__(self, solutions_so_far: int, stall_s: float):
                        super().__init__()
                        self._solutions = solutions_so_far
                        self._stall_s = stall_s
                        self._timer = None
                    def arm(self):
                        self.cancel()
                        self._timer = threading.Timer(self._stall_s, self.StopSearch)
                        self._timer.daemon = True
                        self._timer.start()
                    def cancel(self):
                        if self._timer is not None:
                            self._timer.cancel()
                    def OnSolutionCallback(self):
                        self._solutions += 1
                        self.arm()
                        try:
                            payload = {
                                "stage": "balance",
                                "solutions": self._solutions,
                                "wall_time": round(self.WallTime(), 2),
                                "unassigned": best_unassigned,
                                "spread": int(round(self.ObjectiveValue())),
                            }
                            print("[PROGRESS] " + json.dumps(payload, ensure_ascii=False), flush=True)
                        except Exception as e:
                            print(f"[WARN] Callback error: {e}", flush=True)

                balance_cb = BalanceProgress(callback._solutions, stall_s=min(6.0, float(balance_time_s)))
                print(f"[INFO] Balancing class sizes (spread={spread_before}, time_budget={balance_time_s}s)")
                balance_started = time.time()
                balance_cb.arm()
                try:
                    balance_status = balance_solver.Solve(model, balance_cb)
                finally:
                    balance_cb.cancel()
                spread_after = spread_before
                if balance_status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                    found = int(round(balance_solver.ObjectiveValue()))
                    if found < spread_before:
                        spread_after = found
                        solver = balance_solver  # 이후 결과 추출은 균형 조정된 해에서
                print(f"[INFO] Balancing finished: spread {spread_before} -> {spread_after}, "
                      f"status={balance_solver.StatusName(balance_status)}, time={time.time() - balance_started:.2f}s")
                balance_info = {"before": spread_before, "after": spread_after}
            else:
                balance_info = {"before": spread_before, "after": spread_before}
    
    # Common: extract status string
    status_str = solver.StatusName(status)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        explanations = {
            cp_model.INFEASIBLE: "지정 반 수, 과목별 제한, 교실 수가 서로 충돌하는지 확인하세요.",
            cp_model.UNKNOWN: "시간 내에 배정안을 찾지 못했습니다. 시간 제한을 늘리거나 제약조건을 조정하세요.",
            cp_model.MODEL_INVALID: "최적화 모델의 입력값 또는 제약조건이 올바르지 않습니다.",
        }
        raise RuntimeError(f"최적화 실패 ({status_str}): {explanations.get(status, '배정안을 생성하지 못했습니다.')}")

    # Extract
    if S <= 0:
        raise ValueError("slots must be >= 1")
    if S > len(SLOT_LABELS):
        raise ValueError(f"slots ({S}) exceed supported labels ({len(SLOT_LABELS)})")
    slot_labels = [SLOT_LABELS[i] for i in range(S)]
    # Sections plan
    sp_rows = []
    slot_section_count = {s: 0 for s in S_idx}
    assigned_counts = defaultdict(int)  # (t,s) -> assigned
    for t in T_idx:
        for s in S_idx:
            nn = int(solver.Value(n[(t,s)]))
            if nn > 0:
                total_enrolled = 0
                for u in U_idx:
                    if chosen_map[u][t]:
                        if int(solver.Value(a[(u,t,s)])) == 1:
                            total_enrolled += 1
                sp_rows.append({
                    "subject": subjects_sorted[t],
                    "slot": slot_labels[s],
                    "num_sections": nn,
                    "total_enrolled": total_enrolled
                })
                slot_section_count[s] += nn
                assigned_counts[(t,s)] = total_enrolled
    # Create sections plan DataFrame, sort by slot only (preserve subject order)
    sections_plan_df = pd.DataFrame(sp_rows, columns=["subject", "slot", "num_sections", "total_enrolled"])
    if not sections_plan_df.empty:
        sections_plan_df = sections_plan_df.sort_values(["slot"]).reset_index(drop=True)

    # Assignments (student-level), and post-assign section labels (balanced)
    assign_rows = []
    for u in U_idx:
        for t in T_idx:
            if not chosen_map[u][t]:
                continue
            placed = False
            for s in S_idx:
                if int(solver.Value(a[(u,t,s)])) == 1:
                    assign_rows.append({
                        "student_id": students[u]["student_id"],
                        "name": students[u]["name"],
                        "subject": subjects_sorted[t],
                        "slot": slot_labels[s],
                        "section_label": None,  # fill later
                        "status": "assigned"
                    })
                    placed = True
                    break
            if not placed:
                assign_rows.append({
                    "student_id": students[u]["student_id"],
                    "name": students[u]["name"],
                    "subject": subjects_sorted[t],
                    "slot": None,
                    "section_label": None,
                    "status": "unassigned"
                })
    assignments_df = pd.DataFrame(assign_rows, columns=["student_id", "name", "subject", "slot", "section_label", "status"])

    # Post-assign students into concrete sections (1..n) for each (t,s)
    # Fill up to cap, then allow up to maxcap if solver used "over".
    def post_label():
        # quick lookup by (subj, slot)
        by_key = defaultdict(list)
        for idx, r in assignments_df[assignments_df["status"]=="assigned"].iterrows():
            by_key[(r["subject"], r["slot"])].append(idx)

        # Build labels
        for (subj, slot), idx_list in by_key.items():
            t = subj_index[subj]
            s = slot_labels.index(slot)
            nn = int(solver.Value(n[(t,s)]))
            if nn <= 0:
                continue
            cap_t = cap_of(subj)
            maxcap_t = maxcap_of(subj)
            # target capacities per section (balanced)
            enrolled = len(idx_list)
            # Distribute as evenly as possible with cap_t (soft), but not exceeding maxcap_t
            # We'll do round-robin up to cap_t, then additional up to maxcap_t.
            # Initialize counters
            per_sec = [0]*nn
            labels = [f"{subj}_{slot}_{i+1}" for i in range(nn)]
            ptr = 0
            # Primary fill up to cap_t
            for idx in idx_list:
                # move ptr to a section that still has room (<cap or (<maxcap if all reached cap))
                tries = 0
                placed = False
                while tries < nn and per_sec[ptr] >= cap_t:
                    ptr = (ptr + 1) % nn
                    tries += 1
                if per_sec[ptr] < cap_t:
                    assignments_df.at[idx, "section_label"] = labels[ptr]
                    per_sec[ptr] += 1
                    ptr = (ptr + 1) % nn
                    placed = True
                    continue
                # if all at least cap, allow up to maxcap
                tries = 0
                while tries < nn and per_sec[ptr] >= maxcap_t:
                    ptr = (ptr + 1) % nn
                    tries += 1
                if per_sec[ptr] < maxcap_t:
                    assignments_df.at[idx, "section_label"] = labels[ptr]
                    per_sec[ptr] += 1
                    ptr = (ptr + 1) % nn
                    placed = True
                if not placed:
                    # shouldn't happen if capacity constraints held
                    assignments_df.at[idx, "section_label"] = labels[ptr]
                    per_sec[ptr] += 1
                    ptr = (ptr + 1) % nn

    post_label()

    # Report
    total_unassigned = int((assignments_df["status"]=="unassigned").sum())
    students_with_unassigned = assignments_df[assignments_df["status"]=="unassigned"]["student_id"].nunique()
    rep_lines = []
    rep_lines.append("=== Optimization Report (OR-Tools CP-SAT) ===")
    rep_lines.append("")

    # Optimality status with clear messaging
    if status == cp_model.OPTIMAL:
        rep_lines.append("✓ OPTIMAL SOLUTION (최적해 보장)")
        rep_lines.append("  → 현재 설정(교실 수·정원·반 수 범위) 안에서 더 나은 해는 존재하지 않습니다.")
    elif status == cp_model.FEASIBLE:
        rep_lines.append("⚠ FEASIBLE SOLUTION (시간 내 최선해)")
        rep_lines.append("  → 시간 제한으로 인해 최적성이 보장되지 않습니다.")
        rep_lines.append("  → 더 나은 해가 존재할 수 있습니다.")
    else:
        rep_lines.append(f"Solver status: {status_str}")

    rep_lines.append("")
    rep_lines.append(f"Students: {len(students)} | Subjects: {len(subjects_all)}")
    rep_lines.append(f"Slots: {S} | Rooms/slot: {rooms_per_slot} | Extra allowed/slot: {extra_rooms_per_slot}")
    rep_lines.append("")
    rep_lines.append(f"Total assignments: {len(assignments_df)-total_unassigned}")
    rep_lines.append(f"Total unassigned (student-subject pairs): {total_unassigned}")
    rep_lines.append(f"Students with at least one unassigned: {students_with_unassigned}")
    if sum_unassigned_expr is not None:
        rep_lines.append(f"Optimization method: {phase1_status_name} | min_unassigned={best_unassigned if best_unassigned is not None else 'NA'}")
        rep_lines.append(f"Theoretical minimum unassigned (slot limits): {min_theoretical_unassigned}")
        if unassigned_lower_bound is not None:
            rep_lines.append(f"Proven lower bound on unassigned: {unassigned_lower_bound}")
            if room_bound_unassigned > 0:
                if sections_needed > room_slots_available:
                    reason = f"최대 정원으로 채워도 필요한 반 {sections_needed}개, 열 수 있는 교실 {room_slots_available}개"
                else:
                    reason = "지정한 반 수·과목별 제한으로는 모든 신청을 수용할 수 없음"
                rep_lines.append(
                    f"  → 교실·반 수 한도 때문에 최소 {room_bound_unassigned}건은 배정할 수 없습니다 ({reason}). "
                    "더 줄이려면 교실 수·최대 정원·개설 반 수를 늘려야 합니다."
                )
            if status == cp_model.FEASIBLE:
                if total_unassigned <= unassigned_lower_bound:
                    rep_lines.append("  → 미배정 수는 더 줄일 수 없습니다. (남은 개선 여지는 정원 초과·추가 교실뿐입니다.)")
                else:
                    rep_lines.append(f"  → 시간을 늘리면 미배정이 최대 {total_unassigned - unassigned_lower_bound}건 더 줄어들 수 있습니다.")
        if balance_info is not None:
            rep_lines.append(
                f"Class size balance (sum over subjects of largest - smallest class): {balance_info['after']}"
                f" (before balancing: {balance_info['before']})"
            )
    rep_lines.append("")
    # Slot usage
    rep_lines.append("Slot usage:")
    for s in S_idx:
        rep_lines.append(f"  - slot {slot_labels[s]}: sections_open={slot_section_count.get(s,0)} (limit={rooms_per_slot})")

    if fixed_sections_resolved:
        rep_lines.append("")
        rep_lines.append("Fixed total sections (사용자 지정):")
        for subj, val in fixed_sections_resolved.items():
            rep_lines.append(f"  - {subj}: total_sections={val}")
    if unmatched_fixed_keys:
        rep_lines.append("")
        rep_lines.append("Fixed-section subjects without match:")
        for key in unmatched_fixed_keys:
            rep_lines.append(f"  - {key}")

    # Applied per-subject constraints summary (only constrained subjects)
    try:
        # Summarize constraints input and mapping (always show to aid debugging)
        provided = _raw_constraints_count if '_raw_constraints_count' in locals() else 0
        mapped_cnt = len(subs_constraints) if 'subs_constraints' in locals() else 0
        rep_lines.append("")
        rep_lines.append(f"Constraints input summary: provided_keys={provided} mapped_subjects={mapped_cnt}")
        if 'unmatched_subject_keys' in locals():
            if unmatched_subject_keys:
                rep_lines.append("Unmatched constraint keys:")
                for k in unmatched_subject_keys:
                    rep_lines.append(f"  - {k}")
            else:
                rep_lines.append("Unmatched constraint keys: (none)")

        if subs_constraints:
            rep_lines.append("")
            rep_lines.append("Per-subject constraints (applied) and opened sections:")
            for t in T_idx:
                tname = subjects_sorted[t]
                c = subs_constraints.get(tname)
                if not c:
                    continue
                nvals = [int(solver.Value(n[(t,s)])) for s in S_idx]
                total_n = sum(nvals)
                rep_lines.append(
                    f"  - {tname}: per_slot<={c.max_sections_per_slot if c.max_sections_per_slot is not None else 'NA'} "
                    f"total<={c.max_total_sections if c.max_total_sections is not None else 'NA'} | "
                    f"opened_by_slot={nvals} total={total_n}"
                )
        # Aggregated base-name constraints summary
        if 'base_group_constraints' in locals() and base_group_constraints:
            rep_lines.append("")
            rep_lines.append("Base-group constraints (aggregated across variants):")
            for src, cons, idxs in base_group_constraints:
                # Build pretty subject names for indices
                names = [subjects_sorted[t] for t in idxs]
                # Gather opened counts
                nvals = [sum(int(solver.Value(n[(t,s)])) for t in idxs) for s in S_idx]
                total_n = sum(nvals)
                rep_lines.append(
                    f"  - {src}: per_slot<={cons.max_sections_per_slot if cons.max_sections_per_slot is not None else 'NA'} "
                    f"total<={cons.max_total_sections if cons.max_total_sections is not None else 'NA'} | "
                    f"subjects={names} | opened_by_slot={nvals} total={total_n}"
                )
    except Exception:
        pass
    report_text = "\n".join(rep_lines)

    # 호출부(CLI → 웹 서버)가 결과 요약을 쓸 수 있도록 반환 형태를 바꾸지 않고 attrs에 싣는다.
    assignments_df.attrs["solve_info"] = {
        "status": "OPTIMAL" if status == cp_model.OPTIMAL else "FEASIBLE",
        "unassigned": total_unassigned,
        "unassigned_lower_bound": unassigned_lower_bound,
        "class_size_spread": balance_info["after"] if balance_info else None,
    }

    return sections_plan_df, assignments_df, report_text


def generate_filled_template(input_xlsx: str, assignments_csv: str, output_xlsx: str):
    """Fill only optimized selections, preserving other groups and workbook styles."""
    import openpyxl

    parsed = read_student_workbook(input_xlsx)
    assignments = read_assignments_csv(assignments_csv)
    assignment_map = {}
    for _, row in assignments.iterrows():
        key = (normalize_student_id(row["student_id"]), row["subject"])
        assignment_map[key] = row["slot"] if row["status"] == "assigned" and row["slot"] else "미배정"

    wb = openpyxl.load_workbook(input_xlsx)
    try:
        # The optimizer reads sheet 0, which may differ from the active sheet.
        ws = wb.worksheets[0]
        for student, row_index in zip(parsed.students, parsed.student_rows):
            chosen = set(student["choices"])
            for column in parsed.columns:
                key = (student["student_id"], column.name)
                if column.name in chosen and key in assignment_map:
                    ws.cell(row_index, column.column).value = assignment_map[key]
        wb.save(output_xlsx)
    finally:
        wb.close()


def main():
    """CLI 진입점. 입력·설정 문제는 traceback 대신 `[ERROR] 메시지` 한 줄로 알린다."""
    try:
        _run_cli()
    except (ValueError, RuntimeError) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr, flush=True)
        sys.exit(2)


def _run_cli():
    ap = argparse.ArgumentParser(description="Student sectioning optimizer (CP-SAT).")
    ap.add_argument("--input", required=True, help="Input Excel (.xlsx): A=학번, B=이름, C..=subjects (1/0)")
    ap.add_argument("--output-dir", required=True, help="Output directory for CSVs/reports")
    ap.add_argument("--slots", type=int, default=4, help="Number of slots (default: 4)")
    ap.add_argument("--rooms-per-slot", type=int, default=7, help="Classrooms per slot (default: 7)")
    ap.add_argument("--extra-rooms-per-slot", type=int, default=1, help="Extra sections allowed per slot beyond the rooms limit (default: 1)")
    ap.add_argument("--cap", type=int, default=28, help="Default capacity per section (default: 28)")
    ap.add_argument("--maxcap", type=int, default=30, help="Default max capacity per section (default: 30)")
    ap.add_argument("--caps-csv", default=None, help="Optional CSV with per-subject cap/maxcap overrides (columns: subject,cap,maxcap)")
    ap.add_argument("--constraints-csv", default=None, help="Optional CSV with per-subject section constraints (columns: subject,max_sections_per_slot,max_total_sections)")
    ap.add_argument("--group", default=None, help="Optional selection group filter(s) for new Excel format (e.g., 'a' or 'a,b').")
    ap.add_argument("--time-limit", type=float, default=240.0, help="Solver time limit in seconds (default: 240)")
    ap.add_argument("--workers", type=int, default=8, help="Number of solver workers (default: 8)")
    ap.add_argument("--phase1-ratio", type=float, default=0.9,
                    help="[DEPRECATED] No longer used in unified optimization mode. Kept for backward compatibility.")
    ap.add_argument("--extra-total", type=int, default=None,
                    help="Optional global limit on total extra rooms across all slots (e.g., with extra-per-slot=1 and extra-total=2, at most two slots get +1)")
    ap.add_argument("--fixed-sections-csv", default=None,
                    help="Optional CSV mapping subjects to fixed total sections (columns: subject,total_sections)")
    ap.add_argument("--balance-time", type=float, default=30.0,
                    help="Extra seconds (after the main solve) for evening out class sizes without changing "
                         "unassigned/overflow/extra-room results; stops early when nothing improves. 0 disables (default: 30)")
    ap.add_argument("--use-lexicographic", action="store_true",
                    help="Use legacy two-phase lexicographic optimization instead of unified objective (default: unified)")
    args = ap.parse_args()

    students, subjects = read_students_xlsx(args.input, target_group=args.group)
    sections_df, assignments_df, report_text = build_and_solve(
        students=students,
        subjects_all=subjects,
        slots_g=args.slots,
        rooms_per_slot=args.rooms_per_slot,
        extra_rooms_per_slot=args.extra_rooms_per_slot,
        default_cap=args.cap,
        default_maxcap=args.maxcap,
        caps_override_csv=args.caps_csv,
        time_limit_s=args.time_limit,
        num_workers=args.workers,
        extra_total_limit=args.extra_total,
        subject_constraints_csv=args.constraints_csv,
        phase1_time_ratio=args.phase1_ratio,
        fixed_sections_csv=args.fixed_sections_csv,
        use_lexicographic=args.use_lexicographic,
        balance_time_s=args.balance_time,
    )

    out = Path(args.output_dir)
    out.mkdir(parents=True, exist_ok=True)
    sections_path = out / "sections_plan.csv"
    assignments_path = out / "assignments.csv"
    report_path = out / "report.txt"
    sections_df.to_csv(sections_path, index=False)
    assignments_df.to_csv(assignments_path, index=False)
    with open(report_path, "w", encoding="utf-8") as f:
        f.write(report_text)

    print("[SUMMARY] " + json.dumps(assignments_df.attrs.get("solve_info", {}), ensure_ascii=False), flush=True)
    print("Wrote:")
    print(" -", sections_path)
    print(" -", assignments_path)
    print(" -", report_path)

    # 원본 양식에 배정 결과를 채운 엑셀 파일 생성
    filled_path = out / "filled_template.xlsx"
    generate_filled_template(args.input, assignments_path, filled_path)
    print(" -", filled_path)


if __name__ == "__main__":
    main()
