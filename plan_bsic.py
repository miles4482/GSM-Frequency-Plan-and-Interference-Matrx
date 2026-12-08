#!/usr/bin/env python3
"""Assign a collision-free BSIC (NCC + BCC) for the GSM cells in the plan workbook.

Inputs
  GCell_BSIC Plan_Mau_Bar_Pat-8 dec.xlsx   cells to plan (current NCC/BCC kept as reference)
  Gcell to Gcell_Relation_NCCD.xlsb        neighbor relations (source -> neighbor)

Rules (BSIC is free, 64 values, NCC 0-7 and BCC 0-7)
  1. The two ends of a neighbor relation must not share a BSIC.
  2. Two neighbors of the same serving cell must not share a BSIC.
     This is the AFP check that fails when two neighbors of one cell
     reuse the same BSIC.
  3. Cells on the same BTS must not share a BSIC.

Only cells listed in the plan workbook are reassigned. A relation that
touches a cell outside that workbook is reported and left unchanged,
because the current BSIC of those external cells is not in the input.
"""

from __future__ import annotations

from collections import defaultdict
from pathlib import Path

import pyxlsb
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
PLAN_PATH = ROOT / "GCell_BSIC Plan_Mau_Bar_Pat-8 dec.xlsx"
REL_PATH = ROOT / "Gcell to Gcell_Relation_NCCD.xlsb"

N_COLORS = 64


def bsic_code(ncc: int, bcc: int) -> int:
    return ncc * 8 + bcc


def split_bsic(code: int) -> tuple[int, int]:
    return code // 8, code % 8


def load_plan(path: Path) -> tuple[list[dict], dict[str, dict]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    next(rows)  # title
    next(rows)  # technical header
    next(rows)  # friendly header
    cells = []
    by_name = {}
    for row in rows:
        name = row[0]
        if name is None or str(name).strip() == "":
            continue
        name = str(name).strip()
        rec = {
            "name": name,
            "bsc": row[1],
            "bts": str(row[2]).strip() if row[2] is not None else "",
            "cellid": row[4],
            "band": row[5],
            "lac": row[8],
            "ci": row[9],
            "ncc": int(row[10]),
            "bcc": int(row[11]),
        }
        rec["bsic"] = bsic_code(rec["ncc"], rec["bcc"])
        cells.append(rec)
        by_name[name] = rec
    wb.close()
    return cells, by_name


def load_relations(path: Path) -> dict[str, set[str]]:
    src_nbrs: dict[str, set[str]] = defaultdict(set)
    with pyxlsb.open_workbook(str(path)) as wb:
        with wb.get_sheet("G2GNCELL") as sheet:
            rows = sheet.rows()
            next(rows)
            next(rows)
            for row in rows:
                vals = [c.v for c in row]
                if len(vals) < 3 or vals[1] is None or vals[2] is None:
                    continue
                src = str(vals[1]).strip()
                nbr = str(vals[2]).strip()
                if src and nbr and src != nbr:
                    src_nbrs[src].add(nbr)
    return src_nbrs


def build_conflicts(
    plan_names: set[str],
    cells: list[dict],
    src_nbrs: dict[str, set[str]],
) -> dict[str, set[str]]:
    conflicts: dict[str, set[str]] = {name: set() for name in plan_names}

    def link(a: str, b: str) -> None:
        if a != b and a in conflicts and b in conflicts:
            conflicts[a].add(b)
            conflicts[b].add(a)

    for src, nbrs in src_nbrs.items():
        plan_nbrs = [n for n in nbrs if n in plan_names]
        # Direct relation: serving cell and each neighbor.
        if src in plan_names:
            for nbr in plan_nbrs:
                link(src, nbr)
        # AFP rule: neighbors of one serving cell must differ from each other.
        for i, left in enumerate(plan_nbrs):
            left_set = conflicts[left]
            for right in plan_nbrs[i + 1 :]:
                if right not in left_set:
                    left_set.add(right)
                    conflicts[right].add(left)

    by_bts: dict[str, list[str]] = defaultdict(list)
    for rec in cells:
        if rec["bts"]:
            by_bts[rec["bts"]].append(rec["name"])
    for names in by_bts.values():
        for i, left in enumerate(names):
            for right in names[i + 1 :]:
                link(left, right)
    return conflicts


def count_direct_collisions(color: dict[str, int], src_nbrs: dict[str, set[str]]) -> int:
    bad = 0
    seen = set()
    for src, nbrs in src_nbrs.items():
        if src not in color:
            continue
        for nbr in nbrs:
            if nbr not in color:
                continue
            key = (src, nbr) if src < nbr else (nbr, src)
            if key in seen:
                continue
            seen.add(key)
            if color[src] == color[nbr]:
                bad += 1
    return bad


def count_coneighbor_collisions(color: dict[str, int], src_nbrs: dict[str, set[str]]) -> int:
    groups = 0
    for nbrs in src_nbrs.values():
        buckets: dict[int, int] = defaultdict(int)
        for nbr in nbrs:
            if nbr in color:
                buckets[color[nbr]] += 1
        groups += sum(1 for count in buckets.values() if count > 1)
    return groups


def color_graph(cells: list[dict], conflicts: dict[str, set[str]]) -> dict[str, int]:
    """DSATUR with 64 colors. The current BSIC is kept whenever it is still free."""
    names = [rec["name"] for rec in cells]
    original = {rec["name"]: rec["bsic"] for rec in cells}
    degree = {name: len(conflicts[name]) for name in names}
    sat: dict[str, set[int]] = {name: set() for name in names}
    color: dict[str, int] = {}
    uncolored = set(names)

    while uncolored:
        chosen = max(uncolored, key=lambda name: (len(sat[name]), degree[name], name))
        used = sat[chosen]
        assigned = None
        # Keep the live BSIC when this cell's already-colored conflicts allow it.
        if original[chosen] not in used:
            assigned = original[chosen]
        else:
            for candidate in range(N_COLORS):
                if candidate not in used:
                    assigned = candidate
                    break
        if assigned is None:
            # More than 64 forbidden colors. Pick the color shared by the fewest neighbors.
            pressure = [0] * N_COLORS
            for other in conflicts[chosen]:
                if other in color:
                    pressure[color[other]] += 1
            assigned = min(range(N_COLORS), key=lambda c: (pressure[c], c))
        color[chosen] = assigned
        uncolored.remove(chosen)
        for other in conflicts[chosen]:
            if other in uncolored:
                sat[other].add(assigned)

    # Put back the live BSIC when the neighbor constraints still allow it.
    changed = True
    while changed:
        changed = False
        for name in sorted(names, key=lambda n: (-degree[n], n)):
            keep = original[name]
            if color[name] == keep:
                continue
            if all(color[other] != keep for other in conflicts[name]):
                color[name] = keep
                changed = True
    return color


def external_relations(
    plan_names: set[str], src_nbrs: dict[str, set[str]]
) -> list[tuple[str, str]]:
    rows = []
    seen = set()
    for src, nbrs in src_nbrs.items():
        for nbr in nbrs:
            src_in = src in plan_names
            nbr_in = nbr in plan_names
            if src_in == nbr_in:
                continue
            key = (src, nbr)
            if key in seen:
                continue
            seen.add(key)
            rows.append(key)
    rows.sort()
    return rows


def write_plan(
    path: Path,
    color: dict[str, int],
    cells: list[dict],
    conflicts: dict[str, set[str]],
    src_nbrs: dict[str, set[str]],
    before_direct: int,
    before_co: int,
    after_direct: int,
    after_co: int,
    external: list[tuple[str, str]],
) -> None:
    wb = load_workbook(path)
    ws = wb.active
    name_to_row = {}
    for row_idx in range(4, ws.max_row + 1):
        value = ws.cell(row_idx, 1).value
        if value is None:
            continue
        name_to_row[str(value).strip()] = row_idx

    for name, code in color.items():
        ncc, bcc = split_bsic(code)
        row_idx = name_to_row[name]
        ws.cell(row_idx, 13).value = ncc
        ws.cell(row_idx, 14).value = bcc

    if "BSIC_Summary" in wb.sheetnames:
        del wb["BSIC_Summary"]
    summary = wb.create_sheet("BSIC_Summary", 1)
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    changed = sum(1 for rec in cells if color[rec["name"]] != rec["bsic"])
    kept = len(cells) - changed
    max_conflict = max(len(v) for v in conflicts.values())
    lines = [
        ("Item", "Value"),
        ("Cells planned", len(cells)),
        ("BSIC pool", "64 (NCC 0-7, BCC 0-7). BCCH is not changed."),
        ("Rule 1", "Two cells in a neighbor relation must use a different BSIC."),
        ("Rule 2", "Two neighbors of the same serving cell must use a different BSIC (AFP check)."),
        ("Rule 3", "Cells on the same BTS must use a different BSIC."),
        ("Largest conflict degree", max_conflict),
        ("Direct relations with the same BSIC before", before_direct),
        ("Direct relations with the same BSIC after", after_direct),
        ("Neighbor groups sharing one BSIC before", before_co),
        ("Neighbor groups sharing one BSIC after", after_co),
        ("Cells whose BSIC changed", changed),
        ("Cells whose current BSIC was kept", kept),
        ("Relations with one cell outside this plan", len(external)),
        (
            "Outside-plan note",
            "Those relations cannot be checked: the other cell's current BSIC is not in the plan file. "
            "Re-run after adding those cells if the AFP error names a cell outside Mau/Bar/Pat.",
        ),
    ]
    for r, (item, value) in enumerate(lines, start=1):
        summary.cell(r, 1).value = item
        summary.cell(r, 2).value = value
        if r == 1:
            summary.cell(r, 1).fill = header_fill
            summary.cell(r, 2).fill = header_fill
            summary.cell(r, 1).font = header_font
            summary.cell(r, 2).font = header_font
    summary.column_dimensions["A"].width = 62
    summary.column_dimensions["B"].width = 110

    if "BSIC_Changes" in wb.sheetnames:
        del wb["BSIC_Changes"]
    changes = wb.create_sheet("BSIC_Changes", 2)
    change_header = [
        "Cell Name",
        "BSC",
        "BTS",
        "Old NCC",
        "Old BCC",
        "New NCC",
        "New BCC",
        "Changed",
        "Conflict degree",
    ]
    for col, text in enumerate(change_header, start=1):
        cell = changes.cell(1, col, text)
        cell.fill = header_fill
        cell.font = header_font
    for r, rec in enumerate(sorted(cells, key=lambda item: item["name"]), start=2):
        new_ncc, new_bcc = split_bsic(color[rec["name"]])
        changed_flag = "YES" if (new_ncc, new_bcc) != (rec["ncc"], rec["bcc"]) else "NO"
        values = [
            rec["name"],
            rec["bsc"],
            rec["bts"],
            rec["ncc"],
            rec["bcc"],
            new_ncc,
            new_bcc,
            changed_flag,
            len(conflicts[rec["name"]]),
        ]
        for col, value in enumerate(values, start=1):
            changes.cell(r, col).value = value
    changes.auto_filter.ref = f"A1:I{len(cells) + 1}"
    changes.freeze_panes = "A2"
    for col in range(1, 10):
        changes.column_dimensions[get_column_letter(col)].width = 16
    changes.column_dimensions["A"].width = 18

    if "External_Relations" in wb.sheetnames:
        del wb["External_Relations"]
    external_ws = wb.create_sheet("External_Relations", 3)
    for col, text in enumerate(("Source Cell", "Neighbor Cell", "In plan"), start=1):
        cell = external_ws.cell(1, col, text)
        cell.fill = header_fill
        cell.font = header_font
    plan_names = set(color)
    for r, (src, nbr) in enumerate(external, start=2):
        side = "source" if src in plan_names else "neighbor"
        external_ws.cell(r, 1).value = src
        external_ws.cell(r, 2).value = nbr
        external_ws.cell(r, 3).value = side
    if external:
        external_ws.auto_filter.ref = f"A1:C{len(external) + 1}"
    external_ws.freeze_panes = "A2"
    external_ws.column_dimensions["A"].width = 18
    external_ws.column_dimensions["B"].width = 18
    external_ws.column_dimensions["C"].width = 14

    wb.save(path)


def main() -> None:
    cells, by_name = load_plan(PLAN_PATH)
    plan_names = set(by_name)
    print(f"plan cells: {len(cells)}")
    src_nbrs = load_relations(REL_PATH)
    print(f"relation sources: {len(src_nbrs)}")
    original = {rec["name"]: rec["bsic"] for rec in cells}
    before_direct = count_direct_collisions(original, src_nbrs)
    before_co = count_coneighbor_collisions(original, src_nbrs)
    print(f"before direct same-BSIC undirected pairs: {before_direct}")
    print(f"before serving cells whose neighbors share a BSIC: {before_co}")

    conflicts = build_conflicts(plan_names, cells, src_nbrs)
    degrees = [len(v) for v in conflicts.values()]
    print(
        f"conflict degree min/median/max: {min(degrees)} / "
        f"{sorted(degrees)[len(degrees)//2]} / {max(degrees)}"
    )
    over = sum(1 for d in degrees if d >= N_COLORS)
    print(f"cells with 64 or more conflicts: {over}")

    color = color_graph(cells, conflicts)
    after_direct = count_direct_collisions(color, src_nbrs)
    after_co = count_coneighbor_collisions(color, src_nbrs)
    changed = sum(1 for rec in cells if color[rec["name"]] != rec["bsic"])
    print(f"after direct same-BSIC undirected pairs: {after_direct}")
    print(f"after serving cells whose neighbors share a BSIC: {after_co}")
    print(f"BSIC changed on {changed} / {len(cells)} cells")

    # Hard stop if a planned cell still collides with another planned cell.
    if after_direct or after_co:
        raise SystemExit("BSIC plan still has collisions inside the planned cell set")

    external = external_relations(plan_names, src_nbrs)
    print(f"relations with one end outside the plan: {len(external)}")
    write_plan(
        PLAN_PATH,
        color,
        cells,
        conflicts,
        src_nbrs,
        before_direct,
        before_co,
        after_direct,
        after_co,
        external,
    )
    print(f"wrote {PLAN_PATH.name}")


if __name__ == "__main__":
    main()
