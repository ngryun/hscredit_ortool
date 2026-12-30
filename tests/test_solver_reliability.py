import pandas as pd
import pytest

import optimize_student_sections as solver


def solve(**overrides):
    settings = dict(
        students=[{"student_id": "10001", "name": "테스트", "choices": ["A"]}],
        subjects_all=["A"], slots_g=1, rooms_per_slot=2,
        extra_rooms_per_slot=0, default_cap=28, default_maxcap=30,
        caps_override_csv=None, time_limit_s=5, num_workers=1,
    )
    settings.update(overrides)
    return solver.build_and_solve(**settings)


@pytest.mark.parametrize("settings", [
    {"slots_g": 0}, {"slots_g": 27}, {"slots_g": 1.5},
    {"rooms_per_slot": -1}, {"extra_rooms_per_slot": -1},
    {"default_cap": 0}, {"default_maxcap": 27},
    {"extra_total_limit": -1}, {"num_workers": -1},
    {"time_limit_s": float("nan")}, {"time_limit_s": -1},
    {"balance_time_s": float("nan")}, {"balance_time_s": -1}, {"balance_time_s": None},
    {"subjects_all": ["A", "A"]}, {"subjects_all": ["B"]},
])
def test_invalid_settings_fail_before_solving(settings, monkeypatch):
    def unexpected_solve(*args, **kwargs):
        pytest.fail("Invalid settings reached the solver")
    monkeypatch.setattr(solver.cp_model.CpSolver, "Solve", unexpected_solve)
    with pytest.raises(ValueError):
        solve(**settings)


@pytest.mark.parametrize("status", [solver.cp_model.UNKNOWN, solver.cp_model.MODEL_INVALID])
def test_no_solution_never_reads_variable_values(monkeypatch, status):
    monkeypatch.setattr(solver.cp_model.CpSolver, "Solve", lambda *args: status)
    def unexpected_value(*args):
        pytest.fail("Read variables without a solution")
    monkeypatch.setattr(solver.cp_model.CpSolver, "Value", unexpected_value)
    with pytest.raises(RuntimeError, match="최적화 실패"):
        solve()


def test_conflicting_fixed_sections_report_infeasible(tmp_path):
    fixed = tmp_path / "fixed.csv"
    pd.DataFrame([{"subject": "A", "total_sections": 2}]).to_csv(fixed, index=False)
    with pytest.raises(RuntimeError, match="INFEASIBLE"):
        solve(rooms_per_slot=1, fixed_sections_csv=str(fixed))


def test_fixed_sections_allow_small_classes_in_one_slot(tmp_path):
    fixed = tmp_path / "fixed.csv"
    pd.DataFrame([{"subject": "A", "total_sections": 2}]).to_csv(fixed, index=False)
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["A"]) for i in range(2)]
    sections, assignments, _ = solve(students=students, fixed_sections_csv=str(fixed))
    assert sections.num_sections.sum() == 2
    assert assignments.status.tolist() == ["assigned", "assigned"]
    assert assignments.section_label.nunique() == 2


@pytest.mark.parametrize("fix_abc", [False, True])
def test_auto_sections_cover_three_different_free_slots(tmp_path, fix_abc):
    # With ABC fixed, the other three students each have a different slot free for X.
    fixed = tmp_path / "fixed.csv"
    fixed.write_text("subject,total_sections\nA,1\nB,1\nC,1\n", encoding="utf-8")
    students = [
        dict(student_id=str(i), name=f"학생{i}", choices=list(choices))
        for i, choices in enumerate(["ABC", "XAB", "XBC", "XAC"])
    ]
    sections, assignments, _ = solve(
        students=students, subjects_all=list("ABCX"), slots_g=3, rooms_per_slot=2,
        fixed_sections_csv=str(fixed) if fix_abc else None,
    )
    assert (assignments.status == "assigned").sum() == 12
    assert not assignments.duplicated(["student_id", "slot"]).any()
    if fix_abc:
        x_sections = sections[sections.subject == "X"]
        assert x_sections.slot.nunique() == 3
        assert x_sections.num_sections.sum() == 3


@pytest.mark.parametrize("use_lexicographic", [False, True])
def test_auto_sections_minimize_classes_after_assigning_all_choices(use_lexicographic):
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["A", "B"]) for i in range(20)]
    sections, assignments, _ = solve(
        students=students, subjects_all=["A", "B"], slots_g=4, rooms_per_slot=2,
        use_lexicographic=use_lexicographic,
    )
    assert (assignments.status == "assigned").sum() == 40
    assert sections.groupby("subject").num_sections.sum().to_dict() == {"A": 1, "B": 1}


@pytest.mark.parametrize("extra_rooms, expected_sections", [(0, 1), (1, 2)])
def test_auto_sections_prioritize_assignments_then_overflow_cost(extra_rooms, expected_sections):
    # A second room costs less than one overflow seat. Without it all 29 still fit.
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["A"]) for i in range(29)]
    sections, assignments, _ = solve(
        students=students, rooms_per_slot=1, extra_rooms_per_slot=extra_rooms,
    )
    assert (assignments.status == "assigned").sum() == 29
    assert sections.num_sections.sum() == expected_sections


def test_auto_sections_can_concentrate_demand_in_one_slot(tmp_path):
    # All four students have the same slot free for X, with one seat per X section.
    fixed = tmp_path / "fixed.csv"
    fixed.write_text("subject,total_sections\nA,1\nB,1\nC,1\n", encoding="utf-8")
    caps = tmp_path / "caps.csv"
    caps.write_text("subject,cap,maxcap\nX,1,1\n", encoding="utf-8")
    students = [dict(student_id=str(i), name=f"학생{i}", choices=list("ABCX")) for i in range(4)]
    sections, assignments, _ = solve(
        students=students, subjects_all=list("ABCX"), slots_g=4, rooms_per_slot=4,
        fixed_sections_csv=str(fixed), caps_override_csv=str(caps),
    )
    assert (assignments.status == "assigned").sum() == 16
    assert sections.loc[sections.subject == "X", "num_sections"].tolist() == [4]


@pytest.mark.parametrize("students", [[], [dict(student_id="1", name="학생", choices=[])]])
def test_empty_choices_keep_output_schema(students):
    sections, assignments, report = solve(students=students)
    assert sections.empty and assignments.empty
    assert list(sections) == ["subject", "slot", "num_sections", "total_enrolled"]
    assert list(assignments) == ["student_id", "name", "subject", "slot", "section_label", "status"]
    assert "Total unassigned (student-subject pairs): 0" in report


def test_all_unassigned_is_valid_when_no_rooms():
    sections, assignments, _ = solve(rooms_per_slot=0)
    assert sections.empty
    assert assignments.status.tolist() == ["unassigned"]


def test_lexicographic_without_time_limit():
    _, assignments, report = solve(use_lexicographic=True, time_limit_s=0)
    assert assignments.status.tolist() == ["assigned"]
    assert "OPTIMAL SOLUTION" in report


def test_lexicographic_retains_phase_one_solution_on_timeout(monkeypatch):
    original_solve = solver.cp_model.CpSolver.Solve
    calls = 0
    def controlled_solve(self, *args):
        nonlocal calls
        calls += 1
        return original_solve(self, *args) if calls == 1 else solver.cp_model.UNKNOWN
    monkeypatch.setattr(solver.cp_model.CpSolver, "Solve", controlled_solve)
    _, assignments, report = solve(use_lexicographic=True)
    assert calls == 2
    assert assignments.status.tolist() == ["assigned"]
    assert "PHASE1_FALLBACK" in report
    assert "OPTIMAL SOLUTION" not in report


def test_lexicographic_does_not_overstate_optimality(monkeypatch):
    original_solve = solver.cp_model.CpSolver.Solve
    calls = 0
    def controlled_solve(self, *args):
        nonlocal calls
        calls += 1
        status = original_solve(self, *args)
        return solver.cp_model.FEASIBLE if calls == 1 else status
    monkeypatch.setattr(solver.cp_model.CpSolver, "Solve", controlled_solve)
    _, assignments, report = solve(use_lexicographic=True)
    assert assignments.status.tolist() == ["assigned"]
    assert "FEASIBLE SOLUTION" in report
    assert "OPTIMAL SOLUTION" not in report


@pytest.mark.parametrize("loader,row", [
    (solver.load_caps_override, {"subject": "A", "cap": 30, "maxcap": 28}),
    (solver.load_caps_override, {"subject": "A", "cap": 0, "maxcap": 28}),
    (solver.load_subject_constraints_override, {"subject": "A", "max_sections_per_slot": 1.5}),
    (solver.load_subject_constraints_override, {"subject": "A", "max_total_sections": -1}),
    (solver.load_fixed_sections_csv, {"subject": "A", "total_sections": 2.5}),
])
def test_invalid_csv_values_are_not_truncated_or_ignored(tmp_path, loader, row):
    path = tmp_path / "settings.csv"
    pd.DataFrame([row]).to_csv(path, index=False)
    with pytest.raises(ValueError):
        loader(str(path))


@pytest.mark.parametrize("subject", ["수학", "001", "NA"])
def test_teacher_limit_preserves_literal_subject_names(tmp_path, subject):
    limits = tmp_path / "constraints.csv"
    limits.write_text(f"subject,max_sections_per_slot,max_total_sections\n{subject},1,\n", encoding="utf-8")
    students = [dict(student_id=str(i), name=f"학생{i}", choices=[subject]) for i in range(40)]
    sections, assignments, _ = solve(
        students=students, subjects_all=[subject], subject_constraints_csv=str(limits),
    )
    assert sections.subject.tolist() == [subject]
    assert sections.num_sections.tolist() == [1]
    assert assignments.status.value_counts().to_dict() == {"assigned": 30, "unassigned": 10}


@pytest.mark.parametrize("subject", ["001", "NA", "nan"])
def test_caps_and_fixed_sections_preserve_literal_subject_names(tmp_path, subject):
    path = tmp_path / "settings.csv"
    path.write_text(f"subject,cap,maxcap,total_sections\n{subject},22,24,2\n", encoding="utf-8")
    assert solver.load_caps_override(str(path)) == {subject: solver.Caps(22, 24)}
    assert solver.load_fixed_sections_csv(str(path)) == {subject: 2}


def test_report_states_proven_unassigned_lower_bound():
    _, assignments, report = solve(rooms_per_slot=0)
    assert "Proven lower bound on unassigned: 1" in report
    assert assignments.attrs["solve_info"] == {
        "status": "OPTIMAL", "unassigned": 1, "unassigned_lower_bound": 1, "class_size_spread": 0,
    }


def test_lower_bound_never_exceeds_found_solution():
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["A", "B"]) for i in range(40)]
    _, assignments, report = solve(students=students, subjects_all=["A", "B"], slots_g=2, rooms_per_slot=1)
    info = assignments.attrs["solve_info"]
    assert 0 <= info["unassigned_lower_bound"] <= info["unassigned"]
    assert info["unassigned"] == (assignments.status == "unassigned").sum()


def test_cli_reports_input_errors_without_traceback(tmp_path):
    import subprocess
    import sys
    from pathlib import Path

    book = tmp_path / "input.xlsx"
    pd.DataFrame({"학번": [10001, 10001], "이름": ["가", "나"], "A": [1, 1]}).to_excel(book, index=False)
    process = subprocess.run([
        sys.executable, str(Path(__file__).resolve().parents[1] / "optimize_student_sections.py"),
        "--input", str(book), "--output-dir", str(tmp_path / "out"), "--time-limit", "5", "--workers", "1",
    ], capture_output=True, text=True, timeout=20, env={**__import__("os").environ, "PYTHONUTF8": "1"})
    assert process.returncode == 2
    assert process.stderr.strip().startswith("[ERROR]")
    assert "중복" in process.stderr
    assert "Traceback" not in process.stderr
    assert not (tmp_path / "out").exists()


def class_sizes(assignments):
    assigned = assignments[assignments.status == "assigned"]
    return assigned.groupby(["subject", "section_label"]).size()


def two_subject_setup(tmp_path, count=40):
    fixed = tmp_path / "fixed.csv"
    pd.DataFrame([{"subject": s, "total_sections": 2} for s in "AB"]).to_csv(fixed, index=False)
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["A", "B"]) for i in range(count)]
    return dict(students=students, subjects_all=["A", "B"], slots_g=2, rooms_per_slot=2,
                fixed_sections_csv=str(fixed))


def test_balancing_evens_class_sizes_without_changing_main_result(tmp_path):
    setup = two_subject_setup(tmp_path)
    sections, assignments, report = solve(**setup)
    sizes = class_sizes(assignments)
    # 40 students in two classes per subject: only 20/20 is balanced (28/12 is equally "optimal" before).
    assert sizes.tolist() == [20, 20, 20, 20]
    assert set(assignments.status) == {"assigned"}
    assert sections.num_sections.sum() == 4
    assert "Class size balance (sum over subjects of largest - smallest class): 0" in report
    assert assignments.attrs["solve_info"]["class_size_spread"] == 0


def test_balancing_can_be_disabled(tmp_path, monkeypatch):
    original_solve = solver.cp_model.CpSolver.Solve
    calls = 0
    def counting_solve(self, *args):
        nonlocal calls
        calls += 1
        return original_solve(self, *args)
    monkeypatch.setattr(solver.cp_model.CpSolver, "Solve", counting_solve)
    _, assignments, _ = solve(**two_subject_setup(tmp_path, count=3), balance_time_s=0)
    assert calls == 1
    assert set(assignments.status) == {"assigned"}


def test_failed_balancing_keeps_main_solution(tmp_path, monkeypatch):
    original_solve = solver.cp_model.CpSolver.Solve
    calls = 0
    def controlled_solve(self, *args):
        nonlocal calls
        calls += 1
        return original_solve(self, *args) if calls == 1 else solver.cp_model.UNKNOWN
    monkeypatch.setattr(solver.cp_model.CpSolver, "Solve", controlled_solve)
    # Three students in two classes can never be perfectly even, so balancing always runs.
    sections, assignments, report = solve(**two_subject_setup(tmp_path, count=3))
    assert calls == 2
    assert set(assignments.status) == {"assigned"}
    assert sections.num_sections.sum() == 4
    assert "OPTIMAL SOLUTION" in report
    spread = assignments.attrs["solve_info"]["class_size_spread"]
    assert f"largest - smallest class): {spread} (before balancing: {spread})" in report


def test_balancing_never_trades_away_assignments(tmp_path):
    # One room per slot: only two of the four fixed classes can open, so some choices stay unassigned.
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["A", "B"]) for i in range(50)]
    base = dict(students=students, subjects_all=["A", "B"], slots_g=2, rooms_per_slot=2, default_cap=10, default_maxcap=12)
    _, plain, _ = solve(**base, balance_time_s=0)
    _, balanced, _ = solve(**base)
    assert (balanced.status == "unassigned").sum() == (plain.status == "unassigned").sum()
    assert class_sizes(balanced).max() <= 12
    sizes = class_sizes(balanced)
    for subject in "AB":
        if subject in sizes.index.get_level_values(0):
            assert sizes[subject].max() - sizes[subject].min() <= 1


def test_seatable_bound_matches_exhaustive_search():
    import itertools
    import random

    rng = random.Random(1)
    for _ in range(200):
        count = rng.randint(1, 4)
        demands = [rng.randint(0, 12) for _ in range(count)]
        maxcaps = [rng.randint(1, 5) for _ in range(count)]
        limits = [rng.randint(0, 3) for _ in range(count)]
        rooms = rng.randint(0, 6)
        best = max(
            sum(min(demands[i], maxcaps[i] * plan[i]) for i in range(count))
            for plan in itertools.product(*[range(limit + 1) for limit in limits]) if sum(plan) <= rooms
        )
        assert solver.max_students_seatable(demands, maxcaps, limits, rooms) == best


def test_room_shortage_is_reported_as_a_proven_lower_bound():
    # 70 students, one room in one slot, at most 30 per class: 40 can never be placed.
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["A"]) for i in range(70)]
    _, assignments, report = solve(students=students, rooms_per_slot=1)
    assert (assignments.status == "unassigned").sum() == 40
    assert "Proven lower bound on unassigned: 40" in report
    assert "최소 40건은 배정할 수 없습니다 (최대 정원으로 채워도 필요한 반 3개, 열 수 있는 교실 1개)" in report
    assert "OPTIMAL SOLUTION" in report
    assert assignments.attrs["solve_info"]["unassigned_lower_bound"] == 40


def test_section_limits_count_toward_the_lower_bound(tmp_path):
    fixed = tmp_path / "fixed.csv"
    pd.DataFrame([{"subject": "A", "total_sections": 1}]).to_csv(fixed, index=False)
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["A"]) for i in range(50)]
    _, assignments, report = solve(students=students, rooms_per_slot=5, fixed_sections_csv=str(fixed))
    assert (assignments.status == "unassigned").sum() == 20
    assert "Proven lower bound on unassigned: 20" in report
    assert "지정한 반 수·과목별 제한으로는 모든 신청을 수용할 수 없음" in report


def test_lower_bound_is_reported_in_legacy_mode_too():
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["A"]) for i in range(70)]
    _, assignments, report = solve(students=students, rooms_per_slot=1, use_lexicographic=True)
    assert (assignments.status == "unassigned").sum() == 40
    assert "Proven lower bound on unassigned: 40" in report


def test_decompose_profile_assignments_random_multigraphs():
    import random

    rng = random.Random(42)
    for _ in range(400):
        num_students = rng.randint(1, 12)
        num_subjects = rng.randint(1, 6)
        slots_count = rng.randint(1, 6)
        subjects = tuple(range(num_subjects))
        # Generate a valid aggregate matrix by summing num_students random partial matchings
        counts = {}
        for _stu in range(num_students):
            free_slots = list(range(slots_count))
            rng.shuffle(free_slots)
            chosen_subs = list(subjects)
            rng.shuffle(chosen_subs)
            k = rng.randint(0, min(num_subjects, slots_count))
            for t, s in zip(chosen_subs[:k], free_slots[:k]):
                counts[(t, s)] = counts.get((t, s), 0) + 1

        decomposed = solver.decompose_profile_assignments(num_students, subjects, slots_count, counts)
        assert len(decomposed) == num_students
        reconstructed = {}
        sizes = []
        for mapping in decomposed:
            # Each student has at most one subject per slot
            assert len(set(mapping.values())) == len(mapping)
            sizes.append(len(mapping))
            for t, s in mapping.items():
                assert t in subjects
                assert 0 <= s < slots_count
                reconstructed[(t, s)] = reconstructed.get((t, s), 0) + 1
        assert reconstructed == counts
        # Equitable coloring (de Werra): assigned counts differ by at most 1
        assert max(sizes) - min(sizes) <= 1


def test_slot_rules_allowed_and_forbidden_enforced(tmp_path):
    rules = tmp_path / "slot_rules.csv"
    rules.write_text(
        "subject,allowed_slots,forbidden_slots\n"
        "물리,A,\n"
        "화학,,A\n",
        encoding="utf-8",
    )
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["물리", "화학"]) for i in range(25)]
    sections, assignments, report = solve(
        students=students, subjects_all=["물리", "화학"], slots_g=3, rooms_per_slot=2,
        slot_rules_csv=str(rules),
    )
    assert set(assignments.status) == {"assigned"}
    assert set(sections.loc[sections.subject == "물리", "slot"]) == {"A"}
    assert "A" not in set(sections.loc[sections.subject == "화학", "slot"])
    assert "Per-subject slot rules:" in report


def test_slot_rules_reject_invalid_slot_label(tmp_path):
    rules = tmp_path / "slot_rules.csv"
    rules.write_text("subject,allowed_slots,forbidden_slots\nA,Z,\n", encoding="utf-8")
    with pytest.raises(ValueError, match="유효한 시간대"):
        solve(slots_g=3, slot_rules_csv=str(rules))


def test_slot_rules_tighten_lower_bound(tmp_path):
    rules = tmp_path / "slot_rules.csv"
    rules.write_text("subject,allowed_slots,forbidden_slots\nA,A,\n", encoding="utf-8")
    limits = tmp_path / "constraints.csv"
    limits.write_text("subject,max_sections_per_slot,max_total_sections\nA,1,\n", encoding="utf-8")
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["A"]) for i in range(50)]
    _, assignments, report = solve(
        students=students, subjects_all=["A"], slots_g=3, rooms_per_slot=5,
        slot_rules_csv=str(rules), subject_constraints_csv=str(limits),
    )
    assert (assignments.status == "unassigned").sum() == 20
    assert "Proven lower bound on unassigned: 20" in report


def test_shared_groups_limit_combined_sections(tmp_path):
    import json

    shared = tmp_path / "shared_groups.csv"
    shared.write_text(
        "group_name,subjects,max_sections_per_slot,max_total_sections\n"
        f'물리 교사 1명,"{json.dumps(["물리Ⅰ", "물리Ⅱ"], ensure_ascii=False).replace(chr(34), chr(34) * 2)}",1,\n',
        encoding="utf-8",
    )
    students = (
        [dict(student_id=f"10{i:03d}", name=f"학생A{i}", choices=["물리Ⅰ"]) for i in range(25)]
        + [dict(student_id=f"20{i:03d}", name=f"학생B{i}", choices=["물리Ⅱ"]) for i in range(25)]
    )
    sections, assignments, report = solve(
        students=students, subjects_all=["물리Ⅰ", "물리Ⅱ"], slots_g=2, rooms_per_slot=3,
        shared_groups_csv=str(shared),
    )
    assert set(assignments.status) == {"assigned"}
    for _, grp in sections.groupby("slot"):
        assert int(grp["num_sections"].sum()) <= 1
    assert "Shared teacher / room group constraints:" in report


def test_caps_override_normalization_and_blank_rows(tmp_path):
    caps = tmp_path / "caps.csv"
    caps.write_text(
        "subject,cap,maxcap\n"
        ",10,12\n"
        "  물리  학  ,10,12\n"
        "없는과목,10,12\n",
        encoding="utf-8",
    )
    students = [dict(student_id=str(i), name=f"학생{i}", choices=["물리 학"]) for i in range(24)]
    sections, assignments, report = solve(
        students=students, subjects_all=["물리 학"], slots_g=2, rooms_per_slot=3,
        caps_override_csv=str(caps),
    )
    assert set(assignments.status) == {"assigned"}
    assert sections["num_sections"].sum() >= 2
    assert "Cap-override subjects without match:" in report
    assert "없는과목" in report


def test_fair_unassigned_spreads_misses_across_students():
    # Two profiles of 1 student each: u0 wants {A, B, C}, u1 wants {A, B, D}.
    # Only 2 slots with 2 rooms each, cap=1, maxcap=1 -> total 6 choices, 4 seats max (2 unassigned).
    # Without fairness, one student can lose 2 subjects; with fairness, each loses exactly 1.
    students = [
        {"student_id": "1", "name": "학생1", "choices": ["A", "B", "C"]},
        {"student_id": "2", "name": "학생2", "choices": ["A", "B", "D"]},
    ]
    _, assignments, report = solve(
        students=students, subjects_all=["A", "B", "C", "D"],
        slots_g=2, rooms_per_slot=2, default_cap=1, default_maxcap=1,
        fair_unassigned=True,
    )
    assert (assignments.status == "unassigned").sum() == 2
    misses_per_student = assignments[assignments.status == "unassigned"].groupby("student_id").size()
    assert misses_per_student.max() == 1
    assert "fair_unassigned=ON" in report


def test_lexicographic_mode_balances_class_sizes(tmp_path):
    setup = two_subject_setup(tmp_path)
    _, assignments, _ = solve(**setup, use_lexicographic=True)
    assert class_sizes(assignments).tolist() == [20, 20, 20, 20]


def test_large_school_profile_aggregation_solves_cleanly():
    import random

    rng = random.Random(7)
    subjects = [f"과목{i:02d}" for i in range(1, 17)]
    # Realistic clustered Korean high school choice tracks
    tracks = [
        ["과목01", "과목02", "과목03", "과목04"],
        ["과목01", "과목02", "과목05", "과목06"],
        ["과목03", "과목04", "과목07", "과목08"],
        ["과목05", "과목06", "과목09", "과목10"],
        ["과목07", "과목08", "과목11", "과목12"],
        ["과목09", "과목10", "과목13", "과목14"],
        ["과목11", "과목12", "과목15", "과목16"],
        ["과목01", "과목05", "과목09", "과목13"],
        ["과목02", "과목06", "과목10", "과목14"],
        ["과목03", "과목07", "과목11", "과목15"],
    ]
    students = []
    for i in range(300):
        base = list(tracks[i % len(tracks)])
        if i % 5 == 0:
            base[3] = rng.choice([s for s in subjects if s not in base[:3]])
        students.append({"student_id": f"2{(i // 30) + 1:02d}{(i % 30) + 1:02d}", "name": f"학생{i}", "choices": base})

    sections, assignments, report = solve(
        students=students, subjects_all=subjects,
        slots_g=4, rooms_per_slot=14, extra_rooms_per_slot=1,
        default_cap=28, default_maxcap=30, time_limit_s=5, balance_time_s=2, num_workers=2,
    )
    assert (assignments.status == "unassigned").sum() == 0
    assigned = assignments[assignments.status == "assigned"]
    assert not assigned.duplicated(["student_id", "slot"]).any()
    assert not assigned.duplicated(["student_id", "subject"]).any()
    assert "unique choice profiles:" in report
