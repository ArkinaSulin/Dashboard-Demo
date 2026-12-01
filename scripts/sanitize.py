#!/usr/bin/env python3
"""
Build the public demo workbook from the private source workbook.

Usage:
    python scripts/sanitize.py
    python scripts/sanitize.py --source path/to/real.xlsx --out demo/data.xlsx

The demo keeps the solution names, dates and timeline shape, but replaces
EPIC/milestone names, teams, task notes, OEM refs and IDs with generic values.
Only the two sheets the dashboard reads are written, so people/contract data
from the other tabs never reaches the public site.

Obvious date typos (a target before its start, or a year before 2024) are
corrected in the demo so the public showcase looks clean. The real workbook
is left untouched and still surfaces those warnings when opened locally.
"""
from __future__ import annotations

import argparse
import datetime as dt
import re
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent

EPIC_PHASES = [
    "Architecture and baseline",
    "Integration and configuration",
    "Verification and transition",
    "Planning and definition",
    "Build and test",
    "Deployment and enablement",
    "Interoperability",
    "Provisioning",
    "Validation",
    "Capability delivery",
]

MILESTONE_EVENTS = [
    "Design review",
    "Baseline approval",
    "Build start",
    "Hardware delivery",
    "Testing complete",
    "Recommendation ready",
    "Evaluation criteria",
    "Deployment complete",
    "Readiness review",
]

SOLUTION_DESCRIPTIONS = [
    "Capability integration and delivery",
    "Interoperable network and services",
    "Tactical network modernisation",
    "Initialisation and provisioning",
]

HEADER_FILL = PatternFill("solid", fgColor="E8E5F5")
HEADER_FONT = Font(bold=True)


def clean(value) -> str:
    """Normalise the zero-width spaces, NBSPs and odd whitespace in the sheet."""
    if value is None:
        return ""
    return re.sub(r"[\u200b\u00a0\s]+", " ", str(value)).strip()


def fix_target(start, target):
    """Correct obvious date typos in the demo copy."""
    if not isinstance(target, dt.datetime):
        return target, False
    original = target
    if target.year < 2024:
        target = target.replace(year=2026)
    if isinstance(start, dt.datetime) and target < start:
        years = start.year - target.year
        if years <= 0:
            years = 1
        while True:
            try:
                target = original.replace(year=target.year + years)
                break
            except ValueError:
                years += 1
        while target < start:
            try:
                target = target.replace(year=target.year + 1)
            except ValueError:
                target = target.replace(month=2, day=28, year=target.year + 1)
    return target, target != original


def write_header(ws, headers, widths):
    ws.append(headers)
    for cell in ws[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(vertical="center")
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"


def format_dates(ws, min_col, max_col):
    for row in ws.iter_rows(min_row=2, min_col=min_col, max_col=max_col):
        for cell in row:
            if isinstance(cell.value, dt.datetime):
                cell.number_format = "yyyy-mm-dd"


def build(source: Path, out: Path) -> None:
    if not source.exists():
        raise SystemExit(f"Source workbook not found: {source}")

    src = openpyxl.load_workbook(source, data_only=True)
    for required in ("Solutions", "EPIC n Milestone"):
        if required not in src.sheetnames:
            raise SystemExit(f"Missing sheet '{required}' in {source}")

    sol_rows = list(src["Solutions"].iter_rows(min_row=2, values_only=True))
    epic_rows = list(src["EPIC n Milestone"].iter_rows(min_row=2, values_only=True))

    # ---------- team anonymisation ----------
    existing_teams: list[str] = []
    for row in epic_rows:
        team = clean(row[4])
        if team and team not in existing_teams:
            existing_teams.append(team)
    team_map = {team: f"Team {chr(ord('A') + i)}" for i, team in enumerate(existing_teams)}
    blank_teams: dict[str, str] = {}
    fixes: list[str] = []

    def team_for(solution: str, team: str) -> str:
        if team:
            return team_map[team]
        if solution not in blank_teams:
            blank_teams[solution] = f"Team {chr(ord('A') + len(existing_teams) + len(blank_teams))}"
        return blank_teams[solution]

    dst = openpyxl.Workbook()
    dst.remove(dst.active)

    # ---------- Solutions ----------
    sol_ws = dst.create_sheet("Solutions")
    write_header(
        sol_ws,
        ["Solution names", "ID", "Description", "Start", "Target", "Forecast / Completion"],
        [26, 10, 42, 12, 12, 20],
    )
    for i, row in enumerate(sol_rows, start=1):
        name = clean(row[0])
        if not name:
            continue
        start, target = row[3], row[4]
        target, fixed = fix_target(start, target)
        if fixed:
            fixes.append(f"solution {name}: target {row[4]} -> {target}")
        sol_ws.append(
            [
                name,
                1000 + i,
                SOLUTION_DESCRIPTIONS[(i - 1) % len(SOLUTION_DESCRIPTIONS)],
                start,
                target,
                row[5],
            ]
        )
    format_dates(sol_ws, 4, 6)

    # ---------- EPIC n Milestone ----------
    epic_ws = dst.create_sheet("EPIC n Milestone")
    write_header(
        epic_ws,
        ["Name", "OEM ref", "Entry type", "Solution", "Team", "Start", "Target", "Forecast / Completion", "Task note"],
        [56, 12, 16, 18, 22, 12, 12, 20, 44],
    )

    epic_n = 0
    ms_n = 0
    for i, row in enumerate(epic_rows, start=1):
        name = clean(row[0])
        if not name:
            continue
        entry_type = clean(row[2])
        solution = clean(row[3])
        team = clean(row[4])
        start, target = row[5], row[6]
        target, fixed = fix_target(start, target)
        if fixed:
            fixes.append(f"{entry_type} {name}: target {row[6]} -> {target}")

        if "milestone" in entry_type.lower():
            ms_n += 1
            new_name = f"Milestone {ms_n:02d} - {MILESTONE_EVENTS[(ms_n - 1) % len(MILESTONE_EVENTS)]}"
        else:
            epic_n += 1
            new_name = f"EPIC {epic_n:02d} - {EPIC_PHASES[(epic_n - 1) % len(EPIC_PHASES)]}"

        epic_ws.append(
            [
                new_name,
                900000 + i,
                entry_type,
                solution,
                team_for(solution, team),
                start,
                target,
                row[7],
                "",
            ]
        )
    format_dates(epic_ws, 6, 8)

    out.parent.mkdir(parents=True, exist_ok=True)
    dst.save(out)

    print(f"Source : {source}")
    print(f"Output : {out}")
    print(f"Solutions: {sol_ws.max_row - 1}, EPIC/milestone rows: {epic_ws.max_row - 1}")
    print(f"Teams anonymised: {len(team_map)} ({', '.join(team_map.values()) or 'none'})")
    if fixes:
        print("Date typos corrected in demo:")
        for fix in fixes:
            print("  -", fix)
    else:
        print("Date typos corrected in demo: none")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, default=ROOT / "data.xlsx")
    parser.add_argument("--out", type=Path, default=ROOT / "demo" / "data.xlsx")
    args = parser.parse_args()
    build(args.source, args.out)


if __name__ == "__main__":
    main()
