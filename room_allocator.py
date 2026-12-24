#!/usr/bin/env python3
"""
Allocate hotel rooms from Excel using the hotel room allocation rules.

Default input:  input_data.xlsx
Default output: output_allocation.xlsx
"""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


CATEGORIES = ("Out", "Stay", "Eco")


def read_input(path: Path) -> tuple[list[dict], list[dict]]:
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")

    wb = load_workbook(path, data_only=True)
    required = {"Floors", "Staff"}
    missing = required.difference(wb.sheetnames)
    if missing:
        raise ValueError(f"Missing worksheet(s): {', '.join(sorted(missing))}")

    floor_ws = wb["Floors"]
    floor_headers = {str(c.value).strip().lower(): c.column for c in floor_ws[1] if c.value}
    floors: list[dict] = []
    for row in range(2, floor_ws.max_row + 1):
        name = floor_ws.cell(row, floor_headers.get("floor", 1)).value
        if name is None:
            continue
        name = str(name).strip()
        if not name:
            continue
        floors.append({
            "name": name,
            "Out": _int(floor_ws.cell(row, floor_headers.get("out", 2)).value),
            "Stay": _int(floor_ws.cell(row, floor_headers.get("stay", 3)).value),
            "Eco": _int(floor_ws.cell(row, floor_headers.get("eco", 4)).value),
        })

    staff_ws = wb["Staff"]
    staff_headers = {str(c.value).strip().lower(): c.column for c in staff_ws[1] if c.value}
    staff: list[dict] = []
    for row in range(2, staff_ws.max_row + 1):
        name = staff_ws.cell(row, staff_headers.get("name", 1)).value
        if name is None:
            continue
        name = str(name).strip()
        if not name:
            continue
        floor = staff_ws.cell(row, staff_headers.get("floor", 2)).value
        floor = str(floor).strip() if floor is not None else ""
        active_col = staff_headers.get("active")
        active = True
        if active_col:
            value = staff_ws.cell(row, active_col).value
            active = _is_active(value)
        if active:
            staff.append({"name": name, "floor": floor})

    if not floors:
        raise ValueError("Floors sheet has no floor rows.")
    if not staff:
        raise ValueError("Staff sheet has no active staff.")

    floor_names = {floor["name"].lower(): floor["name"] for floor in floors}
    for person in staff:
        if person["floor"] and person["floor"].lower() in floor_names:
            person["floor"] = floor_names[person["floor"].lower()]
        elif person["floor"]:
            raise ValueError(
                f"Staff '{person['name']}' has unknown floor '{person['floor']}'."
            )

    return floors, staff


def _int(value) -> int:
    if value is None:
        return 0
    try:
        return max(0, int(value))
    except (TypeError, ValueError):
        return 0


def _is_active(value) -> bool:
    if value is None:
        return True
    if isinstance(value, bool):
        return value
    text = str(value).strip().lower()
    return text not in {"0", "no", "n", "off", "false", "inactive"}


def calculate_targets(total: int, staff_count: int) -> list[int]:
    base, remainder = divmod(total, staff_count)
    return [base + (1 if i < remainder else 0) for i in range(staff_count)]


def allocate(floors: list[dict], staff: list[dict]) -> list[dict]:
    n = len(staff)
    allocation = [{
        "name": person["name"],
        "floor": person["floor"],
        "Out": 0,
        "Stay": 0,
        "Eco": 0,
        "details": {floor["name"]: {"Out": 0, "Stay": 0, "Eco": 0}
                    for floor in floors},
    } for person in staff]

    floor_index = {floor["name"].lower(): i for i, floor in enumerate(floors)}

    for category in CATEGORIES:
        remaining_by_floor = [int(floor[category]) for floor in floors]
        target = calculate_targets(sum(remaining_by_floor), n)

        # Rotate which staff gets the extra room(s) so repeated runs are stable.
        target_by_staff = dict(enumerate(target))

        # Rule 2: assigned-floor staff receive rooms from their own floor first.
        for i, person in enumerate(staff):
            if not person["floor"]:
                continue
            fi = floor_index.get(person["floor"].lower())
            if fi is None:
                continue
            amount = min(target_by_staff[i], remaining_by_floor[fi])
            if amount:
                allocation[i][category] += amount
                allocation[i]["details"][floors[fi]["name"]][category] += amount
                target_by_staff[i] -= amount
                remaining_by_floor[fi] -= amount

        # Fill remaining category quotas while minimizing newly visited floors.
        while any(target_by_staff.values()):
            candidates = [
                i for i, remaining in target_by_staff.items() if remaining > 0
            ]
            candidates.sort(key=lambda i: (
                len([f for f in floors
                     if allocation[i]["details"][f["name"]][category] > 0]),
                -target_by_staff[i],
                i,
            ))
            i = candidates[0]
            chosen_floor = choose_floor(
                i,
                allocation[i],
                floors,
                remaining_by_floor,
                category,
                floor_index,
            )
            if chosen_floor is None:
                break
            fi, amount = chosen_floor
            amount = min(amount, target_by_staff[i])
            allocation[i][category] += amount
            allocation[i]["details"][floors[fi]["name"]][category] += amount
            target_by_staff[i] -= amount
            remaining_by_floor[fi] -= amount

    return allocation


def choose_floor(
    staff_index: int,
    person: dict,
    floors: list[dict],
    remaining: list[int],
    category: str,
    floor_index: dict[str, int],
) -> tuple[int, int] | None:
    available = [(fi, amount) for fi, amount in enumerate(remaining) if amount > 0]
    if not available:
        return None

    visited = sum(
        1 for floor in floors
        if person["details"][floor["name"]][category] > 0
    )
    assigned_index = floor_index.get(person["floor"].lower()) if person["floor"] else None

    def cost(item: tuple[int, int]) -> tuple:
        fi, amount = item
        already_visited = person["details"][floors[fi]["name"]][category] > 0
        return (
            0 if fi == assigned_index else 1,
            0 if already_visited else 1,
            fi,
            -amount,
        )

    fi, amount = min(available, key=cost)
    return fi, amount


def write_output(path: Path, floors: list[dict], staff: list[dict],
                 allocation: list[dict]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Allocation"
    headers = ["Staff", "Assigned Floor", "Out", "Stay", "Eco",
               "Total", "Floors Visited"]
    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="0040DD")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    for person in allocation:
        visited = []
        for floor in floors:
            counts = person["details"][floor["name"]]
            parts = [f"{category}:{counts[category]}"
                     for category in CATEGORIES if counts[category] > 0]
            if parts:
                visited.append(f"{floor['name']} ({', '.join(parts)})")
        total = sum(person[c] for c in CATEGORIES)
        ws.append([
            person["name"],
            person["floor"] or "Floating",
            person["Out"],
            person["Stay"],
            person["Eco"],
            total,
            ", ".join(visited) if visited else "-",
        ])

    summary = wb.create_sheet("Summary")
    summary.append(["Category", "Total Rooms", "Staff Share", "Unallocated"])
    for category in CATEGORIES:
        total = sum(floor[category] for floor in floors)
        assigned = sum(person[category] for person in allocation)
        summary.append([category, total, assigned, total - assigned])

    detail = wb.create_sheet("Room Details")
    detail_headers = ["Staff", "Floor", "Out", "Stay", "Eco", "Total"]
    detail.append(detail_headers)
    for person in allocation:
        for floor in floors:
            counts = person["details"][floor["name"]]
            if sum(counts.values()) > 0:
                detail.append([
                    person["name"],
                    floor["name"],
                    counts["Out"],
                    counts["Stay"],
                    counts["Eco"],
                    sum(counts.values()),
                ])

    for sheet in wb.worksheets:
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")
        for column in range(1, sheet.max_column + 1):
            values = [len(str(sheet.cell(row, column).value or ""))
                      for row in range(1, sheet.max_row + 1)]
            sheet.column_dimensions[get_column_letter(column)].width = min(
                60, max(12, max(values) + 2)
            )
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

    wb.save(path)


def create_template(path: Path) -> None:
    wb = Workbook()
    floors = wb.active
    floors.title = "Floors"
    floors.append(["Floor", "Out", "Stay", "Eco"])
    floors.append(["Floor 1", 10, 8, 4])
    floors.append(["Floor 2", 12, 6, 3])
    staff = wb.create_sheet("Staff")
    staff.append(["Name", "Floor", "Active"])
    staff.append(["Staff 1", "Floor 1", "Yes"])
    staff.append(["Staff 2", "Floor 2", "Yes"])
    staff.append(["Staff 3", "", "Yes"])
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="0040DD")
        for column in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(column)].width = 18
        ws.freeze_panes = "A2"
    wb.save(path)


def main() -> int:
    parser = argparse.ArgumentParser(description="Hotel room allocation system")
    parser.add_argument("--input", default="input_data.xlsx",
                        help="Input Excel workbook")
    parser.add_argument("--output", default="output_allocation.xlsx",
                        help="Output Excel workbook")
    parser.add_argument("--create-template", action="store_true",
                        help="Create a sample input_data.xlsx workbook")
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output)

    if args.create_template:
        create_template(input_path)
        print(f"Created template: {input_path}")
        return 0

    try:
        floors, staff = read_input(input_path)
        allocation = allocate(floors, staff)
        write_output(output_path, floors, staff, allocation)
    except (FileNotFoundError, ValueError) as exc:
        print(f"Error: {exc}")
        return 1

    print(
        f"Allocated {sum(f[category] for f in floors for category in CATEGORIES)} "
        f"rooms across {len(staff)} staff."
    )
    print(f"Created: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
