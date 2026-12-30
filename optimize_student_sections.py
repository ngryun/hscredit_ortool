#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Optimize student-to-section assignments for a single selection group using OR-Tools CP-SAT.

Input Excel format (per user's sheet):
- Column A: 학번 (student_id)
- Column B: 이름 (name)
- Columns C..: subject names, values are 1 (chosen) or 0 (not chosen)

We aggregate students with identical course-choice profiles to eliminate student symmetry:
- n[t,s]: number of sections opened for subject t in slot s (s in 0..S-1)
- x[p,t,s]: number of students in choice profile p assigned to subject t in slot s
- pMiss[p,t]: number of students in profile p unassigned for chosen subject t
- over[t,s]: excess over capacity for (t,s), bounded by (maxCap - cap)*n[t,s]
- extra[s]: extra sections beyond rooms_per_slot (bounded by extra_rooms_per_slot)

After solving, profile-level counts x[p,t,s] are decomposed back to individual students
with zero loss of optimality via König + de Werra equitable bipartite edge-coloring.

Objective, in priority order:
Minimize unassigned choices, (optionally) excess unassigned choices beyond 1 per student,
then 10 * sum(over) + sum(extra), then sum(n).

Optional per-subject overrides and scheduling rules:
- caps_csv: per-subject cap / maxcap
- constraints_csv: per-subject max_sections_per_slot / max_total_sections
- fixed_sections_csv: per-subject fixed total sections
- slot_rules_csv: per-subject allowed_slots / forbidden_slots
- shared_groups_csv: shared teacher / special-room group section limits

Outputs:
- sections_plan.csv: subject, slot(A|B|C|...), num_sections, total_enrolled
- assignments.csv: student_id, name, subject, slot, section_label, status (assigned/unassigned)
- report.txt: summary stats
- filled_template.xlsx: original workbook filled with slot assignments
"""

import argparse
import json
import math
import re
import sys
import threading
import time
import warnings
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple, Union

import pandas as pd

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

# OR-Tools
from ortools.sat.python import cp_model


@dataclass
class Caps:
    cap: int
    maxcap: int


@dataclass
class SubjectConstraints:
    max_sections_per_slot: Optional[int] = None
    max_total_sections: Optional[int] = None


@dataclass
class SlotRule:
    allowed_slots: Optional[List[int]] = None
    forbidden_slots: List[int] = field(default_factory=list)


@dataclass
class SharedGroupConstraint:
    name: str
    subjects: List[str]
    max_sections_per_slot: Optional[int] = None
    max_total_sections: Optional[int] = None


def _read_subject_settings(path: str) -> pd.DataFrame:
    # Subject identifiers such as "001" and "NA" must survive CSV round trips.
    return pd.read_csv(path, dtype=str, keep_default_na=False)


def load_caps_override(path: Optional[str]) -> Dict[str, Caps]:
    if not path:
        return {}
    df = _read_subject_settings(path)
    # expected columns: subject, cap, maxcap (case-insensitive ok)
    cols = {c.lower(): c for c in df.columns}
    subs = {}
    for _, r in df.iterrows():
        subj = str(r[cols.get("subject", "subject")]).strip()
        if not subj:
            continue
        cap = integer_setting(r[cols.get("cap", "cap")], f"{subj} 정원", 1)
        maxcap = integer_setting(r[cols.get("maxcap", "maxcap")], f"{subj} 최대 정원", 1)
        if maxcap < cap:
            raise ValueError(f"{subj}: 최대 정원은 정원 이상이어야 합니다.")
        subs[subj] = Caps(cap=cap, maxcap=maxcap)
    return subs


def load_subject_constraints_override(path: Optional[str]) -> Dict[str, SubjectConstraints]:
    if not path:
        return {}
    df = _read_subject_settings(path)
    # expected columns: subject, max_sections_per_slot, max_total_sections (case-insensitive ok)
    cols = {c.lower(): c for c in df.columns}
    subs = {}
    for _, r in df.iterrows():
        subj = str(r[cols.get("subject", "subject")]).strip()
        if not subj:
            continue

        max_per_slot = r.get(cols.get("max_sections_per_slot", "max_sections_per_slot"))
        max_total = r.get(cols.get("max_total_sections", "max_total_sections"))

        max_per_slot = (
            integer_setting(max_per_slot, f"{subj} 시간대별 최대 반 수")
            if pd.notna(max_per_slot) and str(max_per_slot).strip() != ""
            else None
        )
        max_total = (
            integer_setting(max_total, f"{subj} 최대 반 수")
            if pd.notna(max_total) and str(max_total).strip() != ""
            else None
        )

        subs[subj] = SubjectConstraints(
            max_sections_per_slot=max_per_slot,
            max_total_sections=max_total,
        )
    return subs


def load_fixed_sections_csv(path: Optional[str]) -> Dict[str, int]:
    if not path:
        return {}
    df = _read_subject_settings(path)
    cols = {c.lower(): c for c in df.columns}
    subs = {}
    for _, r in df.iterrows():
        subj = str(r[cols.get("subject", "subject")]).strip()
        if not subj:
            continue
        val_col = cols.get("total_sections") or cols.get("total") or cols.get("sections")
        if not val_col:
            continue
        val = r[val_col]
        if pd.isna(val) or str(val).strip() == "":
            continue
        subs[subj] = integer_setting(val, f"{subj} 지정 반 수")
    return subs


def load_slot_rules_csv(path: Optional[str], slots_g: int) -> Dict[str, SlotRule]:
    if not path:
        return {}
    df = _read_subject_settings(path)
    cols = {c.lower(): c for c in df.columns}
    rules: Dict[str, SlotRule] = {}
    for _, r in df.iterrows():
        subj = str(r[cols.get("subject", "subject")]).strip()
        if not subj:
            continue
        allowed_raw = r.get(cols.get("allowed_slots", "allowed_slots"), "")
        forbidden_raw = r.get(cols.get("forbidden_slots", "forbidden_slots"), "")
        allowed = (
            parse_slot_indices(str(allowed_raw), slots_g, f"{subj} 허용 시간대")
            if pd.notna(allowed_raw) and str(allowed_raw).strip() != ""
            else None
        )
        forbidden = (
            parse_slot_indices(str(forbidden_raw), slots_g, f"{subj} 금지 시간대")
            if pd.notna(forbidden_raw) and str(forbidden_raw).strip() != ""
            else []
        )
        if allowed is not None or forbidden:
            rules[subj] = SlotRule(allowed_slots=allowed, forbidden_slots=forbidden)
    return rules


def _parse_subject_list_cell(raw_value: str) -> List[str]:
    text = str(raw_value).strip()
    if not text:
        return []
    if text.startswith("["):
        try:
            parsed = json.loads(text)
            if isinstance(parsed, list):
                return [str(item).strip() for item in parsed if str(item).strip()]
        except ValueError:
            pass
    sep = "|" if "|" in text else (";" if ";" in text else ",")
    return [part.strip() for part in text.split(sep) if part.strip()]


def load_shared_groups_csv(path: Optional[str]) -> List[SharedGroupConstraint]:
    if not path:
        return []
    df = _read_subject_settings(path)
    cols = {c.lower(): c for c in df.columns}
    groups: List[SharedGroupConstraint] = []
    for idx, r in df.iterrows():
        name_col = cols.get("group_name") or cols.get("name")
        subj_col = cols.get("subjects")
        if not subj_col:
            continue
        subjects = _parse_subject_list_cell(r[subj_col])
        if not subjects:
            continue
        name = str(r[name_col]).strip() if name_col and str(r[name_col]).strip() else f"공유그룹 {idx + 1}"
        max_per_slot_raw = r.get(cols.get("max_sections_per_slot", "max_sections_per_slot"), "")
        max_total_raw = r.get(cols.get("max_total_sections", "max_total_sections"), "")
        max_per_slot = (
            integer_setting(max_per_slot_raw, f"{name} 시간대별 최대 반 수")
            if pd.notna(max_per_slot_raw) and str(max_per_slot_raw).strip() != ""
            else None
        )
        max_total = (
            integer_setting(max_total_raw, f"{name} 최대 반 수")
            if pd.notna(max_total_raw) and str(max_total_raw).strip() != ""
            else None
        )
        if max_per_slot is None and max_total is None:
            continue
        groups.append(
            SharedGroupConstraint(
                name=name,
                subjects=subjects,
                max_sections_per_slot=max_per_slot,
                max_total_sections=max_total,
            )
        )
    return groups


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


def decompose_profile_assignments(
    num_students: int,
    subjects: Tuple[int, ...],
    slots_count: int,
    counts_by_ts: Dict[Tuple[int, int], int],
) -> List[Dict[int, int]]:
    """Aggregate profile counts x[t,s]를 개별 학생 배정으로 정확히 복원한다.

    모든 과목 t에 대해 sum_s x[t,s] <= num_students이고, 모든 시간대 s에 대해
    sum_t x[t,s] <= num_students이면, 이분 다중그래프의 최대 차수가 num_students 이하이므로
    König 정리에 따라 num_students색 변 색칠(=학생별 무충돌 시간표)이 항상 존재한다.
    이어서 de Werra 균등 색칠 교환으로 같은 프로필 학생 간 미배정 편차를 최대 1건으로 맞춘다.
    """
    if num_students <= 0:
        return []
    if not subjects or not counts_by_ts:
        return [{} for _ in range(num_students)]

    subj_match: Dict[int, List[Optional[int]]] = {t: [None] * num_students for t in subjects}
    slot_match: List[List[Optional[int]]] = [[None] * num_students for _ in range(slots_count)]

    # 1. König's bipartite multigraph edge-coloring via Kempe-chain swaps
    for t in subjects:
        for s in range(slots_count):
            multiplicity = int(counts_by_ts.get((t, s), 0))
            for _ in range(multiplicity):
                c1 = None
                t_colors = subj_match[t]
                for c in range(num_students):
                    if t_colors[c] is None:
                        c1 = c
                        break
                if c1 is None:
                    raise RuntimeError("Profile decomposition violated subject degree bound")

                if slot_match[s][c1] is None:
                    subj_match[t][c1] = s
                    slot_match[s][c1] = t
                    continue

                c2 = None
                s_colors = slot_match[s]
                for c in range(num_students):
                    if s_colors[c] is None:
                        c2 = c
                        break
                if c2 is None:
                    raise RuntimeError("Profile decomposition violated slot degree bound")

                # Alternating (c1, c2) path starting at slot s with c1 cannot reach subject t
                # because c1 is free at t (and every step into a subject uses c1).
                path_edges: List[Tuple[int, int, int]] = []
                cur_slot = s
                while True:
                    next_subj = slot_match[cur_slot][c1]
                    if next_subj is None:
                        break
                    path_edges.append((next_subj, cur_slot, c1))
                    next_slot = subj_match[next_subj][c2]
                    if next_slot is None:
                        break
                    path_edges.append((next_subj, next_slot, c2))
                    cur_slot = next_slot

                for e_t, e_s, old_c in path_edges:
                    subj_match[e_t][old_c] = None
                    slot_match[e_s][old_c] = None
                for e_t, e_s, old_c in path_edges:
                    new_c = c2 if old_c == c1 else c1
                    subj_match[e_t][new_c] = e_s
                    slot_match[e_s][new_c] = e_t

                subj_match[t][c1] = s
                slot_match[s][c1] = t

    # 2. de Werra equitization: ensure assigned count per student differs by at most 1
    if num_students > 1:
        color_counts = [
            sum(1 for t in subjects if subj_match[t][c] is not None)
            for c in range(num_students)
        ]
        while True:
            c_max = max(range(num_students), key=color_counts.__getitem__)
            c_min = min(range(num_students), key=color_counts.__getitem__)
            if color_counts[c_max] - color_counts[c_min] <= 1:
                break
            swapped = False
            for start_t in subjects:
                if subj_match[start_t][c_max] is None or subj_match[start_t][c_min] is not None:
                    continue
                path_edges = []
                cur_t = start_t
                while True:
                    next_s = subj_match[cur_t][c_max]
                    if next_s is None:
                        break
                    path_edges.append((cur_t, next_s, c_max))
                    next_t = slot_match[next_s][c_min]
                    if next_t is None:
                        break
                    path_edges.append((next_t, next_s, c_min))
                    cur_t = next_t
                if len(path_edges) % 2 == 1:
                    for e_t, e_s, old_c in path_edges:
                        subj_match[e_t][old_c] = None
                        slot_match[e_s][old_c] = None
                    for e_t, e_s, old_c in path_edges:
                        new_c = c_min if old_c == c_max else c_max
                        subj_match[e_t][new_c] = e_s
                        slot_match[e_s][new_c] = e_t
                    color_counts[c_max] -= 1
                    color_counts[c_min] += 1
                    swapped = True
                    break
            if not swapped:
                break

    return [
        {t: subj_match[t][c] for t in subjects if subj_match[t][c] is not None}
        for c in range(num_students)
    ]


def read_students_xlsx(xlsx_path: str, target_group: Optional[Union[str, Iterable[str]]] = None) -> Tuple[List[Dict], List[str]]:
    """Read either supported layout using the same rules as the web preview."""
    workbook = read_student_workbook(xlsx_path, target_group=target_group)
    return workbook.students, workbook.subjects


def _norm_subject_key(s: str) -> str:
    return " ".join(str(s).split()).strip().lower()


def _strip_subject_tags(s: str) -> str:
    x = re.sub(r"\s*\[[^\]]*\]\s*$", "", s)
    x = re.sub(r"\s*\(\d+\)\s*$", "", x)
    return x


def _resolve_subject_map(
    raw_map: Dict[str, object],
    norm_full_to_actual: Dict[str, str],
    base_to_actual: Dict[str, List[str]],
) -> Tuple[Dict[str, object], List[Tuple[str, str]], List[Tuple[str, List[str]]], List[str]]:
    """Match CSV subject keys to model subject names (exact normalized first, then base tag)."""
    resolved: Dict[str, object] = {}
    mapped_pairs: List[Tuple[str, str]] = []
    mapped_multi: List[Tuple[str, List[str]]] = []
    unmatched: List[str] = []

    for key, val in raw_map.items():
        k_full = _norm_subject_key(key)
        if k_full in norm_full_to_actual:
            actual = norm_full_to_actual[k_full]
            resolved[actual] = val
            mapped_pairs.append((key, actual))

    for key, val in raw_map.items():
        k_full = _norm_subject_key(key)
        if k_full in norm_full_to_actual:
            continue
        k_base = _norm_subject_key(_strip_subject_tags(key))
        cand = base_to_actual.get(k_base, [])
        if not cand:
            unmatched.append(key)
            continue
        applied = []
        for dst in cand:
            if dst in resolved:
                continue
            resolved[dst] = val
            applied.append(dst)
        if applied:
            mapped_multi.append((key, applied))

    return resolved, mapped_pairs, mapped_multi, unmatched


def _configure_solver(solver: cp_model.CpSolver, time_limit_s: Optional[float], num_workers: int) -> None:
    if time_limit_s is not None and math.isfinite(time_limit_s) and time_limit_s > 0:
        solver.parameters.max_time_in_seconds = float(time_limit_s)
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
    solver.parameters.log_to_stdout = False
    solver.parameters.log_search_progress = False


def build_and_solve(
    students: List[Dict],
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
    balance_time_s: float = 30.0,
    slot_rules_csv: Optional[str] = None,
    shared_groups_csv: Optional[str] = None,
    fair_unassigned: bool = False,
) -> Tuple[pd.DataFrame, pd.DataFrame, str]:
    """
    Build and solve the student-section assignment optimization problem.

    Args:
        use_lexicographic: If True, use two-phase lexicographic optimization (legacy).
                          If False (default), use unified weighted objective (recommended).
        balance_time_s: Extra seconds (on top of time_limit_s) spent evening out class sizes
                        without worsening the main objective. 0 disables it.
        slot_rules_csv: Optional CSV with per-subject allowed/forbidden slots.
        shared_groups_csv: Optional CSV with shared teacher/room group section caps.
        fair_unassigned: If True, minimize excess unassigned choices (>1 per student) after
                         minimizing total unassigned choices.
    """
    slots_g, rooms_per_slot, extra_rooms_per_slot, default_cap, default_maxcap, extra_total_limit = (
        validate_solver_settings(
            slots_g, rooms_per_slot, extra_rooms_per_slot, default_cap, default_maxcap, extra_total_limit
        )
    )
    validate_time_limit(time_limit_s)
    num_workers = integer_setting(num_workers, "솔버 워커 수")
    validate_balance_time(balance_time_s)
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
    subjects_sorted = list(subjects_all)
    subj_index = {t: i for i, t in enumerate(subjects_sorted)}

    # Precompute normalized lookup tables for robust CSV key matching
    norm_full_to_actual = {_norm_subject_key(s): s for s in subjects_sorted}
    base_to_actual: Dict[str, List[str]] = {}
    for s in subjects_sorted:
        base_to_actual.setdefault(_norm_subject_key(_strip_subject_tags(s)), []).append(s)

    # Per-subject caps (robust matching + unmatched reporting)
    subs_caps_raw = load_caps_override(caps_override_csv)
    subs_caps_resolved, _, _, unmatched_cap_keys = _resolve_subject_map(
        subs_caps_raw, norm_full_to_actual, base_to_actual
    )
    subs_caps: Dict[str, Caps] = {k: v for k, v in subs_caps_resolved.items()}  # type: ignore[misc]

    def cap_of(t: str) -> int:
        return subs_caps.get(t, Caps(default_cap, default_maxcap)).cap

    def maxcap_of(t: str) -> int:
        return subs_caps.get(t, Caps(default_cap, default_maxcap)).maxcap

    # Per-subject constraints
    subs_constraints_raw = load_subject_constraints_override(subject_constraints_csv)
    _raw_constraints_count = len(subs_constraints_raw)
    print(f"[DEBUG] Loaded {_raw_constraints_count} subject constraints from {subject_constraints_csv}")

    subs_constraints_any, mapped_pairs, mapped_multi, unmatched_subject_keys = _resolve_subject_map(
        subs_constraints_raw, norm_full_to_actual, base_to_actual
    )
    subs_constraints: Dict[str, SubjectConstraints] = {
        k: v for k, v in subs_constraints_any.items()
    }  # type: ignore[misc]

    for src, dst in mapped_pairs:
        c = subs_constraints.get(dst)
        print(
            f"[DEBUG] Mapped constraint: '{src}' -> '{dst}' | "
            f"per_slot={c.max_sections_per_slot} total={c.max_total_sections}"
        )
    for src, dsts in mapped_multi:
        if dsts:
            c = subs_constraints.get(dsts[0])
            print(
                f"[DEBUG] Mapped base constraint: '{src}' -> {dsts} | "
                f"per_slot={c.max_sections_per_slot} total={c.max_total_sections}"
            )
    if unmatched_subject_keys:
        print(f"[WARN] {len(unmatched_subject_keys)} constraint subject(s) did not match any model subject:")
        for k in unmatched_subject_keys:
            print(f"[WARN]   - '{k}' (no match)")

    # Fixed total sections
    fixed_sections_raw = load_fixed_sections_csv(fixed_sections_csv)
    print(f"[DEBUG] Loaded {len(fixed_sections_raw)} fixed-section entries from {fixed_sections_csv}")
    fixed_any, _, _, unmatched_fixed_keys = _resolve_subject_map(
        fixed_sections_raw, norm_full_to_actual, base_to_actual
    )
    fixed_sections_resolved: Dict[str, int] = {k: int(v) for k, v in fixed_any.items()}  # type: ignore[arg-type]

    # Per-subject slot rules (allowed / forbidden slots)
    slot_rules_raw = load_slot_rules_csv(slot_rules_csv, slots_g)
    slot_rules_any, _, _, unmatched_slot_rule_keys = _resolve_subject_map(
        slot_rules_raw, norm_full_to_actual, base_to_actual
    )
    slot_rules_resolved: Dict[str, SlotRule] = {
        k: v for k, v in slot_rules_any.items()
    }  # type: ignore[misc]

    # Shared teacher / special-room group constraints
    shared_groups_raw = load_shared_groups_csv(shared_groups_csv)
    shared_groups_resolved: List[Tuple[SharedGroupConstraint, List[int]]] = []
    unmatched_shared_subjects: List[Tuple[str, str]] = []
    for grp in shared_groups_raw:
        idxs: List[int] = []
        seen_idx = set()
        for raw_subj in grp.subjects:
            k_full = _norm_subject_key(raw_subj)
            matched_names: List[str] = []
            if k_full in norm_full_to_actual:
                matched_names = [norm_full_to_actual[k_full]]
            else:
                k_base = _norm_subject_key(_strip_subject_tags(raw_subj))
                matched_names = list(base_to_actual.get(k_base, []))
            if not matched_names:
                unmatched_shared_subjects.append((grp.name, raw_subj))
                continue
            for actual_name in matched_names:
                ti = subj_index[actual_name]
                if ti not in seen_idx:
                    seen_idx.add(ti)
                    idxs.append(ti)
        if idxs:
            shared_groups_resolved.append((grp, idxs))

    # Build base-group aggregated constraints for multi-mapped subjects
    base_group_constraints: List[Tuple[str, SubjectConstraints, List[int]]] = []
    for src, dsts in mapped_multi:
        cons = subs_constraints_raw.get(src)
        if not cons:
            continue
        idxs = [subj_index[d] for d in dsts if d in subj_index]
        if idxs:
            base_group_constraints.append((src, cons, idxs))

    def max_sections_per_slot_of(t: str) -> Optional[int]:
        return subs_constraints.get(t, SubjectConstraints()).max_sections_per_slot

    def max_total_sections_of(t: str) -> Optional[int]:
        return subs_constraints.get(t, SubjectConstraints()).max_total_sections

    # Aggregate students into identical choice profiles (eliminates student symmetry)
    profile_students: Dict[Tuple[int, ...], List[int]] = {}
    for u, stu in enumerate(students):
        key = tuple(sorted(subj_index[tname] for tname in stu["choices"]))
        if not key:
            continue
        profile_students.setdefault(key, []).append(u)
    profiles: List[Tuple[Tuple[int, ...], List[int]]] = list(profile_students.items())
    P = len(profiles)

    T = len(subjects_sorted)
    S = slots_g
    T_idx = range(T)
    S_idx = range(S)
    P_idx = range(P)

    profiles_for_subject: List[List[int]] = [[] for _ in range(T)]
    for p, (p_subjects, _) in enumerate(profiles):
        for t in p_subjects:
            profiles_for_subject[t].append(p)

    # Model
    model = cp_model.CpModel()

    # Section & room decision variables and bounds
    n = {}       # n[t,s] >= 0
    over = {}    # over[t,s] >= 0
    extra = {}   # extra[s] in [0, extra_rooms_per_slot]
    section_upper_bounds: Dict[int, int] = {}
    slot_upper_bounds: Dict[Tuple[int, int], int] = {}

    for t in T_idx:
        tname = subjects_sorted[t]
        demand_t = demand.get(tname, 0)
        cap_t = cap_of(tname)
        maxcap_t = maxcap_of(tname)
        fixed_total = fixed_sections_resolved.get(tname)
        base_slot_upper = rooms_per_slot + extra_rooms_per_slot
        if fixed_total is None:
            # Even if every applicant needs the same slot, this many sections seats them at cap.
            base_slot_upper = min(base_slot_upper, (demand_t + cap_t - 1) // cap_t)
        mps = max_sections_per_slot_of(tname)
        if mps is not None:
            base_slot_upper = min(base_slot_upper, mps)

        slot_rule = slot_rules_resolved.get(tname)
        per_slot_ubs = []
        for s in S_idx:
            s_ub = base_slot_upper
            if slot_rule is not None:
                if slot_rule.allowed_slots is not None and s not in slot_rule.allowed_slots:
                    s_ub = 0
                if s in slot_rule.forbidden_slots:
                    s_ub = 0
            per_slot_ubs.append(s_ub)

        # Conflicting timetables can require a separate section for each applicant.
        total_upper = min(sum(per_slot_ubs), demand_t if fixed_total is None else fixed_total)
        max_total_limit = max_total_sections_of(tname)
        if max_total_limit is not None:
            total_upper = min(total_upper, max_total_limit)
        section_upper_bounds[t] = total_upper

        for s in S_idx:
            s_ub = min(per_slot_ubs[s], total_upper)
            slot_upper_bounds[(t, s)] = s_ub
            n[(t, s)] = model.NewIntVar(0, s_ub, f"n_t{t}_s{s}")
            max_over = min((maxcap_t - cap_t) * s_ub, demand_t)
            over[(t, s)] = model.NewIntVar(0, max_over, f"over_t{t}_s{s}")
        if total_upper > 0:
            model.Add(sum(n[(t, s)] for s in S_idx) <= total_upper)

    for s in S_idx:
        extra[s] = model.NewIntVar(0, extra_rooms_per_slot, f"extra_s{s}")

    # Slot symmetry breaking: only among slots with identical per-subject slot upper-bound signatures
    slot_sig_groups: Dict[Tuple[int, ...], List[int]] = defaultdict(list)
    for s in S_idx:
        sig = tuple(slot_upper_bounds[(t, s)] for t in T_idx)
        slot_sig_groups[sig].append(s)
    for sym_slots in slot_sig_groups.values():
        if len(sym_slots) < 2:
            continue
        for i in range(len(sym_slots) - 1):
            s1, s2 = sym_slots[i], sym_slots[i + 1]
            model.Add(extra[s1] >= extra[s2])
            if T > 0:
                model.Add(sum(n[(t, s1)] for t in T_idx) >= sum(n[(t, s2)] for t in T_idx))

    # Aggregated student-profile assignment variables
    x = {}       # x[p,t,s] in [0, count_p]
    pMiss = {}   # pMiss[p,t] in [0, count_p]
    excess_miss = {}

    for p in P_idx:
        p_subjects, stu_list = profiles[p]
        c_p = len(stu_list)
        for t in p_subjects:
            for s in S_idx:
                ub = 0 if slot_upper_bounds[(t, s)] == 0 else c_p
                if ub == 1:
                    x[(p, t, s)] = model.NewBoolVar(f"x_p{p}_t{t}_s{s}")
                else:
                    x[(p, t, s)] = model.NewIntVar(0, ub, f"x_p{p}_t{t}_s{s}")
            if c_p == 1:
                pMiss[(p, t)] = model.NewBoolVar(f"pMiss_p{p}_t{t}")
            else:
                pMiss[(p, t)] = model.NewIntVar(0, c_p, f"pMiss_p{p}_t{t}")

    # Profile constraints:
    # 1) At most c_p students of profile p in any single slot
    # 2) Every student in profile p is either assigned to one slot or marked unassigned for each chosen subject
    for p in P_idx:
        p_subjects, stu_list = profiles[p]
        c_p = len(stu_list)
        for s in S_idx:
            model.Add(sum(x[(p, t, s)] for t in p_subjects) <= c_p)
        for t in p_subjects:
            model.Add(sum(x[(p, t, s)] for s in S_idx) + pMiss[(p, t)] == c_p)
        if len(p_subjects) > S:
            min_unassigned_p = c_p * (len(p_subjects) - S)
            model.Add(sum(pMiss[(p, t)] for t in p_subjects) >= min_unassigned_p)
        if fair_unassigned and len(p_subjects) >= 2:
            min_miss_per_stu = max(1, len(p_subjects) - S)
            max_excess_p = (len(p_subjects) - min_miss_per_stu) * c_p
            if max_excess_p > 0:
                em = model.NewIntVar(0, max_excess_p, f"excess_miss_p{p}")
                model.Add(em >= sum(pMiss[(p, t)] for t in p_subjects) - c_p * min_miss_per_stu)
                excess_miss[p] = em

    # Capacity linkage + Mixed-Integer Rounding (MIR) cuts for tighter LP lower bounds
    for t in T_idx:
        tname = subjects_sorted[t]
        cap_t = cap_of(tname)
        maxcap_t = maxcap_of(tname)
        demand_t = demand.get(tname, 0)
        p_list = profiles_for_subject[t]
        for s in S_idx:
            sum_assign = sum(x[(p, t, s)] for p in p_list) if p_list else 0
            model.Add(sum_assign <= cap_t * n[(t, s)] + over[(t, s)])
            model.Add(over[(t, s)] <= (maxcap_t - cap_t) * n[(t, s)])
            if demand_t > 0:
                model.Add(sum_assign >= n[(t, s)])
        if demand_t > 0 and p_list:
            total_n_t = sum(n[(t, s)] for s in S_idx)
            total_over_t = sum(over[(t, s)] for s in S_idx)
            total_miss_t = sum(pMiss[(p, t)] for p in p_list)
            # Exact MIR cut on cap_t * total_n_t + total_over_t + total_miss_t >= demand_t
            q_cap, r_cap = divmod(demand_t, cap_t)
            if r_cap > 0:
                model.Add(r_cap * total_n_t + total_over_t + total_miss_t >= r_cap * (q_cap + 1))
            # Exact MIR cut on maxcap_t * total_n_t + total_miss_t >= demand_t
            q_max, r_max = divmod(demand_t, maxcap_t)
            if r_max > 0:
                model.Add(r_max * total_n_t + total_miss_t >= r_max * (q_max + 1))

    # Rooms per slot
    for s in S_idx:
        if T > 0:
            model.Add(sum(n[(t, s)] for t in T_idx) <= rooms_per_slot + extra[s])
    if extra_total_limit is not None and int(extra_total_limit) >= 0:
        model.Add(sum(extra[s] for s in S_idx) <= int(extra_total_limit))

    # Per-subject constraints (also already reflected in variable bounds, kept explicit for clarity)
    for t in T_idx:
        tname = subjects_sorted[t]
        max_per_slot = max_sections_per_slot_of(tname)
        if max_per_slot is not None and max_per_slot >= 0:
            print(f"[DEBUG] Adding max_per_slot constraint for {tname}: {max_per_slot}")
            for s in S_idx:
                model.Add(n[(t, s)] <= max_per_slot)
        max_total = max_total_sections_of(tname)
        if max_total is not None and max_total >= 0:
            print(f"[DEBUG] Adding max_total constraint for {tname}: {max_total}")
            model.Add(sum(n[(t, s)] for s in S_idx) <= max_total)

    # Aggregated base-name constraints (applied when one base maps to multiple actual subjects)
    for src, cons, idxs in base_group_constraints:
        if cons.max_sections_per_slot is not None and int(cons.max_sections_per_slot) >= 0:
            val = int(cons.max_sections_per_slot)
            print(f"[DEBUG] Adding AGG max_per_slot for base '{src}' over subjects {idxs}: {val}")
            for s in S_idx:
                model.Add(sum(n[(t, s)] for t in idxs) <= val)
        if cons.max_total_sections is not None and int(cons.max_total_sections) >= 0:
            val = int(cons.max_total_sections)
            print(f"[DEBUG] Adding AGG max_total for base '{src}' over subjects {idxs}: {val}")
            model.Add(sum(n[(t, s)] for t in idxs for s in S_idx) <= val)

    # Shared teacher / special-room group constraints
    for grp, idxs in shared_groups_resolved:
        if grp.max_sections_per_slot is not None:
            print(f"[DEBUG] Adding shared group '{grp.name}' max_per_slot={grp.max_sections_per_slot} over {idxs}")
            for s in S_idx:
                model.Add(sum(n[(t, s)] for t in idxs) <= grp.max_sections_per_slot)
        if grp.max_total_sections is not None:
            print(f"[DEBUG] Adding shared group '{grp.name}' max_total={grp.max_total_sections} over {idxs}")
            model.Add(sum(n[(t, s)] for t in idxs for s in S_idx) <= grp.max_total_sections)

    # Fixed total sections (from UI/CSV)
    for t in T_idx:
        tname = subjects_sorted[t]
        if tname in fixed_sections_resolved:
            val = int(fixed_sections_resolved[tname])
            print(f"[DEBUG] Fixing total sections for {tname} to {val}")
            model.Add(sum(n[(t, s)] for s in S_idx) == val)

    # ==========================================================================
    # OPTIMIZATION STRATEGY
    # ==========================================================================
    sum_unassigned_expr = sum(pMiss.values()) if pMiss else 0
    sum_excess_miss_expr = sum(excess_miss.values()) if excess_miss else 0
    best_unassigned = None
    phase1_status = None
    phase1_status_name = "SKIPPED"
    phase1_time_used = 0.0
    unassigned_lower_bound = None
    balance_info = None

    total_choices = sum(len(stu_list) * len(p_subjects) for p_subjects, stu_list in profiles)
    min_theoretical_unassigned = sum(
        len(stu_list) * max(0, len(p_subjects) - S) for p_subjects, stu_list in profiles
    )

    extra_room_slots = S * extra_rooms_per_slot
    if extra_total_limit is not None:
        extra_room_slots = min(extra_room_slots, int(extra_total_limit))
    room_slots_available = S * rooms_per_slot + extra_room_slots

    # Tighter bound on total_overflow shrinks objective weights and improves LP conditioning.
    per_subject_overflow_ub = sum(
        min(
            demand.get(subjects_sorted[t], 0),
            (maxcap_of(subjects_sorted[t]) - cap_of(subjects_sorted[t])) * section_upper_bounds[t],
        )
        for t in T_idx
    )
    max_single_gap = max((maxcap_of(t) - cap_of(t) for t in subjects_sorted), default=0)
    max_overflow = min(total_choices, per_subject_overflow_ub, room_slots_available * max_single_gap)
    total_overflow = sum(over.values()) if over else 0
    if over:
        model.Add(total_overflow <= max_overflow)

    overflow_cost = 10
    room_cost = overflow_cost * total_overflow + sum(extra.values())
    max_sections = min(room_slots_available, sum(section_upper_bounds.values()))
    cost_weight = max_sections + 1
    section_objective = cost_weight * room_cost + (sum(n.values()) if n else 0)
    room_section_ub = (overflow_cost * max_overflow + extra_room_slots + 1) * cost_weight

    if fair_unassigned and excess_miss:
        max_excess_miss = sum(
            (len(p_subjects) - max(1, len(p_subjects) - S)) * len(stu_list)
            for p_subjects, stu_list in profiles
            if len(p_subjects) >= 2
        )
        fair_weight = room_section_ub
        secondary_objective = fair_weight * sum_excess_miss_expr + section_objective
        unassigned_weight = (max_excess_miss + 1) * fair_weight
    else:
        secondary_objective = section_objective
        unassigned_weight = room_section_ub

    subject_demands = [demand.get(t, 0) for t in subjects_sorted]
    subject_maxcaps = [maxcap_of(t) for t in subjects_sorted]
    sections_needed = sum(math.ceil(d / mc) for d, mc in zip(subject_demands, subject_maxcaps))
    room_bound_unassigned = total_choices - max_students_seatable(
        subject_demands,
        subject_maxcaps,
        [section_upper_bounds[t] for t in T_idx],
        room_slots_available,
    )
    structural_lower_bound = max(min_theoretical_unassigned, room_bound_unassigned)
    if pMiss and structural_lower_bound > 0:
        model.Add(sum_unassigned_expr >= structural_lower_bound)
    unassigned_lower_bound = structural_lower_bound

    lower_bound_reason = ""
    if room_bound_unassigned > 0:
        if sections_needed > room_slots_available:
            lower_bound_reason = (
                f"최대 정원으로 채워도 필요한 반 {sections_needed}개, 열 수 있는 교실 {room_slots_available}개"
            )
        else:
            lower_bound_reason = "지정한 반 수·과목별 제한으로는 모든 신청을 수용할 수 없음"

    print(f"[INFO] Students: {len(students)}, Choice profiles: {P}, Total student-subject pairs: {total_choices}")
    print(f"[INFO] Theoretical minimum unassigned (due to slot limits): {min_theoretical_unassigned}")
    print(f"[INFO] Minimum unassigned from room/section limits: {room_bound_unassigned}")
    print(f"[INFO] Optimization mode: {'LEXICOGRAPHIC (legacy)' if use_lexicographic else 'UNIFIED (recommended)'}")

    def run_class_size_balancing(
        base_solver: cp_model.CpSolver,
        base_unassigned: int,
        solutions_so_far: int,
    ) -> Tuple[cp_model.CpSolver, Dict[str, int]]:
        """2단계 분반 인원 균형 조정. 1단계 주 결과를 고정한 채 과목별 최대-최소 반 인원 차이를 줄인다."""
        def class_size_range(t_i: int, n_of: Dict[Tuple[int, int], int], enrolled_of: Dict[Tuple[int, int], int]) -> Tuple[int, int]:
            sizes = [(enrolled_of[(t_i, s_i)], n_of[(t_i, s_i)]) for s_i in S_idx if n_of[(t_i, s_i)] > 0]
            if not sizes:
                return 0, 0
            return max(-(-e // k) for e, k in sizes), min(e // k for e, k in sizes)

        n_val = {key: int(base_solver.Value(var)) for key, var in n.items()}
        enrolled_val = {
            (t_i, s_i): sum(int(base_solver.Value(x[(p_i, t_i, s_i)])) for p_i in profiles_for_subject[t_i])
            for t_i in T_idx
            for s_i in S_idx
        }
        total_sections_val = {t_i: sum(n_val[(t_i, s_i)] for s_i in S_idx) for t_i in T_idx}
        balance_subjects = [t_i for t_i in T_idx if total_sections_val[t_i] >= 2]
        spread_before = sum(
            hi - lo for hi, lo in (class_size_range(t_i, n_val, enrolled_val) for t_i in balance_subjects)
        )
        if balance_time_s <= 0 or spread_before <= 0:
            return base_solver, {"before": spread_before, "after": spread_before}

        hints: List[Tuple[cp_model.IntVar, int]] = [
            (var, int(base_solver.Value(var)))
            for var in [
                *x.values(),
                *pMiss.values(),
                *n.values(),
                *over.values(),
                *extra.values(),
                *excess_miss.values(),
            ]
        ]
        if pMiss:
            model.Add(sum_unassigned_expr <= base_unassigned)
        if fair_unassigned and excess_miss:
            model.Add(sum_excess_miss_expr <= int(base_solver.Value(sum_excess_miss_expr)))
        model.Add(room_cost <= int(base_solver.Value(room_cost)))
        for t_i in T_idx:
            # 반 수는 1단계 결과 그대로: 균형을 맞추려고 반을 더 열거나 닫지 않는다.
            model.Add(sum(n[(t_i, s_i)] for s_i in S_idx) == total_sections_val[t_i])

        spread_terms = []
        for t_i in balance_subjects:
            maxcap_t = maxcap_of(subjects_sorted[t_i])
            largest = model.NewIntVar(0, maxcap_t, f"largest_t{t_i}")
            smallest = model.NewIntVar(0, maxcap_t, f"smallest_t{t_i}")
            model.Add(largest >= smallest)
            p_list = profiles_for_subject[t_i]
            for s_i in S_idx:
                k_max = min(slot_upper_bounds[(t_i, s_i)], total_sections_val[t_i])
                if k_max <= 0:
                    continue
                enrolled = sum(x[(p_i, t_i, s_i)] for p_i in p_list) if p_list else 0
                is_k_vars = []
                for k in range(1, k_max + 1):
                    is_k = model.NewBoolVar(f"n_t{t_i}_s{s_i}_is{k}")
                    is_k_vars.append(is_k)
                    model.Add(n[(t_i, s_i)] == k).OnlyEnforceIf(is_k)
                    model.Add(n[(t_i, s_i)] != k).OnlyEnforceIf(is_k.Not())
                    # n[t,s] == k 이면: ceil(enrolled/k) <= largest, floor(enrolled/k) >= smallest
                    model.Add(enrolled <= k * largest).OnlyEnforceIf(is_k)
                    model.Add(enrolled >= k * smallest).OnlyEnforceIf(is_k)
                    hints.append((is_k, int(n_val[(t_i, s_i)] == k)))
                if len(is_k_vars) > 1:
                    model.Add(sum(is_k_vars) <= 1)
            hi, lo = class_size_range(t_i, n_val, enrolled_val)
            hints += [(largest, hi), (smallest, lo)]
            spread_terms.append(largest - smallest)

        model.ClearObjective()
        model.Minimize(sum(spread_terms))
        for var, value in hints:
            model.AddHint(var, value)

        balance_solver = cp_model.CpSolver()
        _configure_solver(balance_solver, float(balance_time_s), num_workers)

        class BalanceProgress(cp_model.CpSolverSolutionCallback):
            """진행 상황을 알리고, 첫 해 이후 일정 시간 개선이 없으면 탐색을 끝낸다."""
            def __init__(self, initial_solutions: int, stall_s: float):
                super().__init__()
                self._solutions = initial_solutions
                self._stall_s = stall_s
                self._timer: Optional[threading.Timer] = None

            def arm(self):
                self.cancel()
                self._timer = threading.Timer(self._stall_s, self.StopSearch)
                self._timer.daemon = True
                self._timer.start()

            def cancel(self):
                if self._timer is not None:
                    self._timer.cancel()
                    self._timer = None

            def OnSolutionCallback(self):
                self._solutions += 1
                self.arm()
                try:
                    payload = {
                        "stage": "balance",
                        "solutions": self._solutions,
                        "wall_time": round(self.WallTime(), 2),
                        "unassigned": base_unassigned,
                        "spread": int(round(self.ObjectiveValue())),
                    }
                    print("[PROGRESS] " + json.dumps(payload, ensure_ascii=False), flush=True)
                except Exception as e:
                    print(f"[WARN] Callback error: {e}", flush=True)

        balance_cb = BalanceProgress(solutions_so_far, stall_s=min(6.0, float(balance_time_s)))
        print(f"[INFO] Balancing class sizes (spread={spread_before}, time_budget={balance_time_s}s)")
        balance_started = time.time()
        try:
            balance_status = balance_solver.Solve(model, balance_cb)
        finally:
            balance_cb.cancel()

        spread_after = spread_before
        chosen_solver = base_solver
        if balance_status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            found = int(round(balance_solver.ObjectiveValue()))
            if found < spread_before:
                spread_after = found
                chosen_solver = balance_solver
        print(
            f"[INFO] Balancing finished: spread {spread_before} -> {spread_after}, "
            f"status={balance_solver.StatusName(balance_status)}, time={time.time() - balance_started:.2f}s"
        )
        return chosen_solver, {"before": spread_before, "after": spread_after}

    if use_lexicographic:
        # ======================================================================
        # LEXICOGRAPHIC MODE (Legacy, improved)
        # ======================================================================
        solutions_count = 0
        if pMiss:
            model.Minimize(sum_unassigned_expr)

            solver_phase1 = cp_model.CpSolver()
            time_budget_phase1 = float("inf")
            if time_limit_s and time_limit_s > 0:
                ratio = phase1_time_ratio if phase1_time_ratio is not None else 0.6
                ratio = max(0.05, min(0.95, float(ratio)))
                min_block = 5.0
                time_budget_phase1 = min(float(time_limit_s), max(min_block, float(time_limit_s) * ratio))
            _configure_solver(solver_phase1, time_budget_phase1 if math.isfinite(time_budget_phase1) else None, num_workers)

            class Phase1Progress(cp_model.CpSolverSolutionCallback):
                def __init__(self, miss_vars):
                    super().__init__()
                    self._solutions = 0
                    self._miss_vars = list(miss_vars.values())
                    self.best = None

                def OnSolutionCallback(self):
                    self._solutions += 1
                    try:
                        unassigned = sum(int(self.Value(v)) for v in self._miss_vars)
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

            phase1_cb = Phase1Progress(pMiss)
            print(f"[INFO] Phase1 starting (time_budget={time_budget_phase1:.1f}s)")
            phase1_status = solver_phase1.Solve(model, phase1_cb)
            solutions_count += phase1_cb._solutions
            phase1_status_name = "LEXICOGRAPHIC_P1_" + solver_phase1.StatusName(phase1_status)
            phase1_time_used = solver_phase1.WallTime()

            if phase1_status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                raise RuntimeError(f"Phase1 solve failed: {solver_phase1.StatusName(phase1_status)}")

            best_unassigned = int(round(solver_phase1.ObjectiveValue()))
            p1_bound = math.floor(solver_phase1.BestObjectiveBound() + 1e-6)
            unassigned_lower_bound = min(best_unassigned, max(structural_lower_bound, p1_bound))
            print(
                f"[INFO] Phase1 completed: unassigned={best_unassigned}, "
                f"time={phase1_time_used:.2f}s, status={solver_phase1.StatusName(phase1_status)}"
            )

            model.Add(sum_unassigned_expr == best_unassigned)
            model.ClearObjective()
            for variable in [
                *x.values(),
                *pMiss.values(),
                *n.values(),
                *over.values(),
                *extra.values(),
                *excess_miss.values(),
            ]:
                model.AddHint(variable, solver_phase1.Value(variable))

        model.Minimize(secondary_objective)

        solver = cp_model.CpSolver()
        remaining = float("inf")
        if time_limit_s and time_limit_s > 0:
            remaining = max(1.0, float(time_limit_s) - phase1_time_used)
        _configure_solver(solver, remaining if math.isfinite(remaining) else None, num_workers)

        class Phase2Progress(cp_model.CpSolverSolutionCallback):
            def __init__(self, miss_vars, over_vars, extra_vars):
                super().__init__()
                self._solutions = 0
                self._miss_vars = list(miss_vars.values()) if miss_vars else []
                self._over_vars = list(over_vars.values()) if over_vars else []
                self._extra_vars = list(extra_vars.values()) if extra_vars else []

            def OnSolutionCallback(self):
                self._solutions += 1
                try:
                    unassigned = sum(int(self.Value(v)) for v in self._miss_vars)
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

        callback = Phase2Progress(pMiss, over, extra)
        print(f"[INFO] Phase2 starting (time_remaining={remaining:.1f}s)")
        status = solver.Solve(model, callback)
        solutions_count += callback._solutions
        phase1_status_name = "LEXICOGRAPHIC_" + solver.StatusName(status)
        fallback_used = False
        if phase1_status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            if status == cp_model.UNKNOWN:
                solver = solver_phase1
                status = cp_model.FEASIBLE
                phase1_status_name = "LEXICOGRAPHIC_PHASE1_FALLBACK"
                fallback_used = True
            elif status == cp_model.OPTIMAL and phase1_status != cp_model.OPTIMAL:
                status = cp_model.FEASIBLE
                phase1_status_name = "LEXICOGRAPHIC_FEASIBLE"
        if status in (cp_model.OPTIMAL, cp_model.FEASIBLE) and not fallback_used:
            if best_unassigned is None:
                best_unassigned = sum(int(solver.Value(v)) for v in pMiss.values()) if pMiss else 0
            solver, balance_info = run_class_size_balancing(solver, best_unassigned, solutions_count)

    else:
        # ======================================================================
        # UNIFIED MODE (Recommended)
        # ======================================================================
        model.Minimize(unassigned_weight * sum_unassigned_expr + secondary_objective)

        solver = cp_model.CpSolver()
        _configure_solver(solver, float(time_limit_s) if (time_limit_s and time_limit_s > 0) else None, num_workers)

        class UnifiedProgressCallback(cp_model.CpSolverSolutionCallback):
            def __init__(self, miss_vars, over_vars, extra_vars):
                super().__init__()
                self._solutions = 0
                self._miss_vars = list(miss_vars.values()) if miss_vars else []
                self._over_vars = list(over_vars.values()) if over_vars else []
                self._extra_vars = list(extra_vars.values()) if extra_vars else []
                self.best_unassigned = None
                self.best_over = None
                self.best_extra = None

            def OnSolutionCallback(self):
                self._solutions += 1
                try:
                    unassigned = sum(int(self.Value(v)) for v in self._miss_vars)
                    total_over = sum(int(self.Value(v)) for v in self._over_vars)
                    total_extra = sum(int(self.Value(v)) for v in self._extra_vars)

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

        callback = UnifiedProgressCallback(pMiss, over, extra)
        print(f"[INFO] Starting unified optimization (time_limit={time_limit_s}s, workers={num_workers})")
        status = solver.Solve(model, callback)

        if status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            best_unassigned = sum(int(solver.Value(v)) for v in pMiss.values()) if pMiss else 0
            bound = math.floor(solver.BestObjectiveBound() + 1e-6)
            unassigned_lower_bound = max(structural_lower_bound, bound // unassigned_weight)
            unassigned_lower_bound = min(unassigned_lower_bound, best_unassigned)
            phase1_status_name = "UNIFIED_" + solver.StatusName(status)
            print(
                f"[INFO] Optimization completed: status={solver.StatusName(status)}, "
                f"unassigned={best_unassigned}, time={solver.WallTime():.2f}s"
            )
            solver, balance_info = run_class_size_balancing(solver, best_unassigned, callback._solutions)

    # Common: extract status string
    status_str = solver.StatusName(status)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        explanations = {
            cp_model.INFEASIBLE: "지정 반 수, 과목별 제한, 시간대 제한, 교실 수가 서로 충돌하는지 확인하세요.",
            cp_model.UNKNOWN: "시간 내에 배정안을 찾지 못했습니다. 시간 제한을 늘리거나 제약조건을 조정하세요.",
            cp_model.MODEL_INVALID: "최적화 모델의 입력값 또는 제약조건이 올바르지 않습니다.",
        }
        raise RuntimeError(f"최적화 실패 ({status_str}): {explanations.get(status, '배정안을 생성하지 못했습니다.')}")

    if S <= 0:
        raise ValueError("slots must be >= 1")
    if S > len(SLOT_LABELS):
        raise ValueError(f"slots ({S}) exceed supported labels ({len(SLOT_LABELS)})")
    slot_labels = [SLOT_LABELS[i] for i in range(S)]

    # Sections plan
    sp_rows = []
    slot_section_count = {s: 0 for s in S_idx}
    assigned_counts = defaultdict(int)
    for t in T_idx:
        p_list = profiles_for_subject[t]
        for s in S_idx:
            nn = int(solver.Value(n[(t, s)]))
            if nn > 0:
                total_enrolled = sum(int(solver.Value(x[(p, t, s)])) for p in p_list)
                sp_rows.append({
                    "subject": subjects_sorted[t],
                    "slot": slot_labels[s],
                    "num_sections": nn,
                    "total_enrolled": total_enrolled,
                })
                slot_section_count[s] += nn
                assigned_counts[(t, s)] = total_enrolled
    sections_plan_df = pd.DataFrame(sp_rows, columns=["subject", "slot", "num_sections", "total_enrolled"])
    if not sections_plan_df.empty:
        sections_plan_df = sections_plan_df.sort_values(["slot"]).reset_index(drop=True)

    # Reconstruct individual student assignments via exact equitable bipartite edge-coloring
    student_slot_map: Dict[int, Dict[int, int]] = {}
    for p, (p_subjects, stu_list) in enumerate(profiles):
        counts_by_ts = {
            (t, s): int(solver.Value(x[(p, t, s)]))
            for t in p_subjects
            for s in S_idx
            if int(solver.Value(x[(p, t, s)])) > 0
        }
        decomposed = decompose_profile_assignments(len(stu_list), p_subjects, S, counts_by_ts)
        for u_idx, mapping in zip(stu_list, decomposed):
            student_slot_map[u_idx] = mapping

    assign_rows = []
    for u, stu in enumerate(students):
        chosen_indices = sorted(subj_index[tname] for tname in stu["choices"])
        mapping = student_slot_map.get(u, {})
        for t in chosen_indices:
            if t in mapping:
                assign_rows.append({
                    "student_id": stu["student_id"],
                    "name": stu["name"],
                    "subject": subjects_sorted[t],
                    "slot": slot_labels[mapping[t]],
                    "section_label": None,
                    "status": "assigned",
                })
            else:
                assign_rows.append({
                    "student_id": stu["student_id"],
                    "name": stu["name"],
                    "subject": subjects_sorted[t],
                    "slot": None,
                    "section_label": None,
                    "status": "unassigned",
                })
    assignments_df = pd.DataFrame(
        assign_rows, columns=["student_id", "name", "subject", "slot", "section_label", "status"]
    )

    # Post-assign students into concrete sections (1..n) for each (t,s)
    def post_label():
        by_key = defaultdict(list)
        for idx, r in assignments_df[assignments_df["status"] == "assigned"].iterrows():
            by_key[(r["subject"], r["slot"])].append(idx)

        for (subj, slot), idx_list in by_key.items():
            t = subj_index[subj]
            s = slot_labels.index(slot)
            nn = int(solver.Value(n[(t, s)]))
            if nn <= 0:
                continue
            cap_t = cap_of(subj)
            maxcap_t = maxcap_of(subj)
            per_sec = [0] * nn
            labels = [f"{subj}_{slot}_{i + 1}" for i in range(nn)]
            ptr = 0
            for idx in idx_list:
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
                    assignments_df.at[idx, "section_label"] = labels[ptr]
                    per_sec[ptr] += 1
                    ptr = (ptr + 1) % nn

    post_label()

    # Summary statistics & report
    total_unassigned = int((assignments_df["status"] == "unassigned").sum())
    students_with_unassigned = int(assignments_df[assignments_df["status"] == "unassigned"]["student_id"].nunique())
    total_overflow_val = sum(int(solver.Value(v)) for v in over.values()) if over else 0
    total_extra_val = sum(int(solver.Value(v)) for v in extra.values()) if extra else 0
    total_sections_opened = sum(int(solver.Value(v)) for v in n.values()) if n else 0

    rep_lines = []
    rep_lines.append("=== Optimization Report (OR-Tools CP-SAT) ===")
    rep_lines.append("")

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
    rep_lines.append(f"Students: {len(students)} (unique choice profiles: {P}) | Subjects: {len(subjects_all)}")
    rep_lines.append(f"Slots: {S} | Rooms/slot: {rooms_per_slot} | Extra allowed/slot: {extra_rooms_per_slot}")
    rep_lines.append("")
    rep_lines.append(f"Total assignments: {len(assignments_df) - total_unassigned}")
    rep_lines.append(f"Total unassigned (student-subject pairs): {total_unassigned}")
    rep_lines.append(f"Students with at least one unassigned: {students_with_unassigned}")
    rep_lines.append(
        f"Opened sections: {total_sections_opened} | Overflow seats: {total_overflow_val} | Extra rooms used: {total_extra_val}"
    )
    if pMiss:
        rep_lines.append(
            f"Optimization method: {phase1_status_name} | min_unassigned={best_unassigned if best_unassigned is not None else 'NA'}"
            + (" | fair_unassigned=ON" if fair_unassigned else "")
        )
        rep_lines.append(f"Theoretical minimum unassigned (slot limits): {min_theoretical_unassigned}")
        if unassigned_lower_bound is not None:
            rep_lines.append(f"Proven lower bound on unassigned: {unassigned_lower_bound}")
            if room_bound_unassigned > 0:
                rep_lines.append(
                    f"  → 교실·반 수 한도 때문에 최소 {room_bound_unassigned}건은 배정할 수 없습니다 ({lower_bound_reason}). "
                    "더 줄이려면 교실 수·최대 정원·개설 반 수를 늘려야 합니다."
                )
            if status == cp_model.FEASIBLE:
                if total_unassigned <= unassigned_lower_bound:
                    rep_lines.append("  → 미배정 수는 더 줄일 수 없습니다. (남은 개선 여지는 정원 초과·추가 교실뿐입니다.)")
                else:
                    rep_lines.append(
                        f"  → 시간을 늘리면 미배정이 최대 {total_unassigned - unassigned_lower_bound}건 더 줄어들 수 있습니다."
                    )
        if balance_info is not None:
            rep_lines.append(
                f"Class size balance (sum over subjects of largest - smallest class): {balance_info['after']}"
                f" (before balancing: {balance_info['before']})"
            )

    rep_lines.append("")
    rep_lines.append("Slot usage:")
    for s in S_idx:
        rep_lines.append(f"  - slot {slot_labels[s]}: sections_open={slot_section_count.get(s, 0)} (limit={rooms_per_slot})")

    if subs_caps:
        rep_lines.append("")
        rep_lines.append("Per-subject capacity overrides:")
        for tname in subjects_sorted:
            if tname in subs_caps:
                c = subs_caps[tname]
                rep_lines.append(f"  - {tname}: cap={c.cap}, maxcap={c.maxcap}")
    if unmatched_cap_keys:
        rep_lines.append("")
        rep_lines.append("Cap-override subjects without match:")
        for key in unmatched_cap_keys:
            rep_lines.append(f"  - {key}")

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

    if slot_rules_resolved:
        rep_lines.append("")
        rep_lines.append("Per-subject slot rules:")
        for tname in subjects_sorted:
            rule = slot_rules_resolved.get(tname)
            if not rule:
                continue
            allowed_txt = ",".join(slot_labels[i] for i in rule.allowed_slots) if rule.allowed_slots is not None else "ALL"
            forbidden_txt = ",".join(slot_labels[i] for i in rule.forbidden_slots) if rule.forbidden_slots else "NONE"
            rep_lines.append(f"  - {tname}: allowed={allowed_txt}, forbidden={forbidden_txt}")
    if unmatched_slot_rule_keys:
        rep_lines.append("")
        rep_lines.append("Slot-rule subjects without match:")
        for key in unmatched_slot_rule_keys:
            rep_lines.append(f"  - {key}")

    if shared_groups_resolved:
        rep_lines.append("")
        rep_lines.append("Shared teacher / room group constraints:")
        for grp, idxs in shared_groups_resolved:
            names = [subjects_sorted[t] for t in idxs]
            nvals = [sum(int(solver.Value(n[(t, s)])) for t in idxs) for s in S_idx]
            rep_lines.append(
                f"  - {grp.name}: per_slot<={grp.max_sections_per_slot if grp.max_sections_per_slot is not None else 'NA'} "
                f"total<={grp.max_total_sections if grp.max_total_sections is not None else 'NA'} | "
                f"subjects={names} | opened_by_slot={nvals} total={sum(nvals)}"
            )
    if unmatched_shared_subjects:
        rep_lines.append("")
        rep_lines.append("Shared-group subjects without match:")
        for gname, key in unmatched_shared_subjects:
            rep_lines.append(f"  - [{gname}] {key}")

    try:
        provided = _raw_constraints_count
        mapped_cnt = len(subs_constraints)
        rep_lines.append("")
        rep_lines.append(f"Constraints input summary: provided_keys={provided} mapped_subjects={mapped_cnt}")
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
                nvals = [int(solver.Value(n[(t, s)])) for s in S_idx]
                total_n = sum(nvals)
                rep_lines.append(
                    f"  - {tname}: per_slot<={c.max_sections_per_slot if c.max_sections_per_slot is not None else 'NA'} "
                    f"total<={c.max_total_sections if c.max_total_sections is not None else 'NA'} | "
                    f"opened_by_slot={nvals} total={total_n}"
                )
        if base_group_constraints:
            rep_lines.append("")
            rep_lines.append("Base-group constraints (aggregated across variants):")
            for src, cons, idxs in base_group_constraints:
                names = [subjects_sorted[t] for t in idxs]
                nvals = [sum(int(solver.Value(n[(t, s)])) for t in idxs) for s in S_idx]
                total_n = sum(nvals)
                rep_lines.append(
                    f"  - {src}: per_slot<={cons.max_sections_per_slot if cons.max_sections_per_slot is not None else 'NA'} "
                    f"total<={cons.max_total_sections if cons.max_total_sections is not None else 'NA'} | "
                    f"subjects={names} | opened_by_slot={nvals} total={total_n}"
                )
    except Exception:
        pass

    report_text = "\n".join(rep_lines)

    # 기존 호출부와 테스트 호환을 위해 solve_info는 고정 스키마를 유지한다.
    assignments_df.attrs["solve_info"] = {
        "status": "OPTIMAL" if status == cp_model.OPTIMAL else "FEASIBLE",
        "unassigned": total_unassigned,
        "unassigned_lower_bound": unassigned_lower_bound,
        "class_size_spread": balance_info["after"] if balance_info else None,
    }
    assignments_df.attrs["extra_info"] = {
        "total_sections_opened": total_sections_opened,
        "total_overflow": total_overflow_val,
        "total_extra_rooms": total_extra_val,
        "profile_count": P,
        "room_bound_unassigned": room_bound_unassigned,
        "lower_bound_reason": lower_bound_reason,
        "subject_caps": {
            tname: {"cap": cap_of(tname), "maxcap": maxcap_of(tname)}
            for tname in subjects_sorted
        },
        "slot_usage": [
            {
                "slot": slot_labels[s],
                "sections_open": slot_section_count.get(s, 0),
                "limit": rooms_per_slot,
                "extra": max(0, slot_section_count.get(s, 0) - rooms_per_slot),
            }
            for s in S_idx
        ],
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
    ap.add_argument("--slot-rules-csv", default=None, help="Optional CSV with per-subject allowed/forbidden slots (columns: subject,allowed_slots,forbidden_slots)")
    ap.add_argument("--shared-groups-csv", default=None, help="Optional CSV with shared teacher/room group caps (columns: group_name,subjects,max_sections_per_slot,max_total_sections)")
    ap.add_argument("--group", action="append", help="Select a group by name. Repeat for multiple groups or use 'a,b'.")
    ap.add_argument("--time-limit", type=float, default=240.0, help="Solver time limit in seconds (default: 240)")
    ap.add_argument("--workers", type=int, default=8, help="Number of solver workers (default: 8)")
    ap.add_argument(
        "--phase1-ratio",
        type=float,
        default=0.9,
        help="[DEPRECATED] No longer used in unified optimization mode. Kept for backward compatibility.",
    )
    ap.add_argument(
        "--extra-total",
        type=int,
        default=None,
        help="Optional global limit on total extra rooms across all slots (e.g., with extra-per-slot=1 and extra-total=2, at most two slots get +1)",
    )
    ap.add_argument(
        "--fixed-sections-csv",
        default=None,
        help="Optional CSV mapping subjects to fixed total sections (columns: subject,total_sections)",
    )
    ap.add_argument(
        "--balance-time",
        type=float,
        default=30.0,
        help="Extra seconds (after the main solve) for evening out class sizes without changing "
             "unassigned/overflow/extra-room results; stops early when nothing improves. 0 disables (default: 30)",
    )
    ap.add_argument(
        "--fair-unassigned",
        action="store_true",
        help="After minimizing total unassigned choices, avoid concentrating multiple unassigned subjects on one student",
    )
    ap.add_argument(
        "--use-lexicographic",
        action="store_true",
        help="Use legacy two-phase lexicographic optimization instead of unified objective (default: unified)",
    )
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
        slot_rules_csv=args.slot_rules_csv,
        shared_groups_csv=args.shared_groups_csv,
        fair_unassigned=args.fair_unassigned,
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

    summary_payload = {
        **assignments_df.attrs.get("solve_info", {}),
        **assignments_df.attrs.get("extra_info", {}),
    }
    print("[SUMMARY] " + json.dumps(summary_payload, ensure_ascii=False), flush=True)
    print("Wrote:")
    print(" -", sections_path)
    print(" -", assignments_path)
    print(" -", report_path)

    filled_path = out / "filled_template.xlsx"
    generate_filled_template(args.input, assignments_path, filled_path)
    print(" -", filled_path)


if __name__ == "__main__":
    main()
