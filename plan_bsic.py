#!/usr/bin/env python3
"""Plan BSIC so a Huawei neighbor check cannot reject the cells.

The check that failed
  Neighboring cell NKBRH25B and neighboring cell NKATP11A of cell NKATP06A
  must use different BCCH, NCC, and BCC.

Why the previous relation file said OK
  Same BSIC compared only the two ends of one relation.
  NKATP06A is NCC 1 BCC 7. Each neighbor is NCC 0 BCC 2.
  Those differ, so the file printed NO and Result OK.
  It never compared the two neighbors with each other.
  Both neighbors use BCCH 55 and BSIC 0/2, which is the rejection.

Rules (BCCH is not changed; only NCC and BCC move)
  1. The two ends of a neighbor relation must not share a BSIC.
  2. Two neighbors of one serving cell that use the same BCCH must not
     share a BSIC. That is the check above. Same BSIC on a different
     BCCH is allowed, because the phone still separates them by BCCH.
  3. Cells on the same BTS must not share a BSIC.

Only cells in the plan workbook are recolored. A neighbor whose BCCH
and BSIC are not in that workbook cannot be checked.
"""

from __future__ import annotations

from collections import defaultdict
from pathlib import Path
import shutil

import pyxlsb
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
PLAN_IN = ROOT / "GCell_BSIC Plan_Netrokona-8 dec.xlsx"
REL_PATH = ROOT / "Gcell to Gcell_Relation_NCCD-9Dec.xlsb"
PLAN_OUT = ROOT / "GCell_BSIC_Plan__Netrokona_V1.4.xlsx"
CHECK_OUT = ROOT / "GCell_Relation_Check__Netrokona_V1.4.xlsx"

N_COLORS = 64

NAVY = PatternFill("solid", fgColor="1F4E79")
WHITE = Font(color="FFFFFF", bold=True)
YELLOW = PatternFill("solid", fgColor="FFF2CC")
ORANGE = PatternFill("solid", fgColor="F8CBAD")
RED = PatternFill("solid", fgColor="F4CCCC")
GREEN = PatternFill("solid", fgColor="C6EFCE")
THIN = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def bsic_code(ncc: int, bcc: int) -> int:
    return ncc * 8 + bcc


def split_bsic(code: int) -> tuple[int, int]:
    return code // 8, code % 8


def load_plan(path: Path) -> tuple[list[dict], dict[str, dict]]:
    """Read the Netrokona workbook. Name is column E, BCCH is column A."""
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    cells = []
    by_name = {}
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i < 3 or not row or row[4] is None or str(row[4]).strip() == "":
            continue
        name = str(row[4]).strip()
        bcch = int(row[0]) if isinstance(row[0], (int, float)) else None
        rec = {
            "name": name,
            "bcch": bcch,
            "bsc": row[2],
            "bts": str(row[3]).strip() if row[3] is not None else "",
            "cellid": row[5],
            "band": row[6],
            "lac": row[9],
            "ci": row[10],
            "ncc": int(row[11]),
            "bcc": int(row[12]),
        }
        rec["bsic"] = bsic_code(rec["ncc"], rec["bcc"])
        cells.append(rec)
        by_name[name] = rec
    wb.close()
    return cells, by_name


def load_relations(path: Path) -> dict[str, set[str]]:
    """9 Dec relation file: Sheet1, one header, source then neighbor."""
    src_nbrs: dict[str, set[str]] = defaultdict(set)
    with pyxlsb.open_workbook(str(path)) as wb:
        with wb.get_sheet("Sheet1") as sheet:
            rows = sheet.rows()
            next(rows)
            for row in rows:
                vals = [c.v for c in row]
                if len(vals) < 2 or vals[0] is None or vals[1] is None:
                    continue
                src = str(vals[0]).strip()
                nbr = str(vals[1]).strip()
                if src and nbr and src != nbr:
                    src_nbrs[src].add(nbr)
    return src_nbrs


def build_conflicts(
    plan_names: set[str],
    cells: list[dict],
    src_nbrs: dict[str, set[str]],
) -> dict[str, set[str]]:
    conflicts: dict[str, set[str]] = {name: set() for name in plan_names}
    bcch = {rec["name"]: rec["bcch"] for rec in cells}

    def link(a: str, b: str) -> None:
        if a != b and a in conflicts and b in conflicts:
            conflicts[a].add(b)
            conflicts[b].add(a)

    def clique(names: list[str]) -> None:
        for i, left in enumerate(names):
            for right in names[i + 1 :]:
                link(left, right)

    for src, nbrs in src_nbrs.items():
        plan_nbrs = [n for n in nbrs if n in plan_names]
        if src in plan_names:
            for nbr in plan_nbrs:
                link(src, nbr)
        # Huawei: same BCCH among the neighbors of this serving cell.
        # The serving cell itself may sit outside the plan.
        by_bcch: dict[int, list[str]] = defaultdict(list)
        for nbr in plan_nbrs:
            freq = bcch.get(nbr)
            if freq is not None:
                by_bcch[freq].append(nbr)
        for group in by_bcch.values():
            if len(group) > 1:
                clique(group)

    by_bts: dict[str, list[str]] = defaultdict(list)
    for rec in cells:
        if rec["bts"]:
            by_bts[rec["bts"]].append(rec["name"])
    for names in by_bts.values():
        clique(names)
    return conflicts


def count_direct(color: dict[str, int], src_nbrs: dict[str, set[str]]) -> int:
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


def count_bcch_clashes(
    color: dict[str, int],
    bcch: dict[str, int | None],
    src_nbrs: dict[str, set[str]],
) -> int:
    groups = 0
    for nbrs in src_nbrs.values():
        buckets: dict[tuple[int, int], int] = defaultdict(int)
        for nbr in nbrs:
            freq = bcch.get(nbr)
            if nbr in color and freq is not None:
                buckets[(freq, color[nbr])] += 1
        groups += sum(1 for count in buckets.values() if count > 1)
    return groups


def clash_partners(
    color: dict[str, int],
    bcch: dict[str, int | None],
    src_nbrs: dict[str, set[str]],
) -> dict[str, dict[str, list[str]]]:
    """For each serving cell, neighbor -> other neighbors with the same BCCH+BSIC."""
    found: dict[str, dict[str, list[str]]] = {}
    for src, nbrs in src_nbrs.items():
        buckets: dict[tuple[int, int], list[str]] = defaultdict(list)
        for nbr in nbrs:
            freq = bcch.get(nbr)
            if nbr in color and freq is not None:
                buckets[(freq, color[nbr])].append(nbr)
        bad: dict[str, list[str]] = {}
        for group in buckets.values():
            if len(group) < 2:
                continue
            ordered = sorted(group)
            for nbr in ordered:
                bad[nbr] = [other for other in ordered if other != nbr]
        if bad:
            found[src] = bad
    return found


def color_graph(cells: list[dict], conflicts: dict[str, set[str]]) -> dict[str, int]:
    """DSATUR with 64 colors. The live BSIC is kept whenever it is still free."""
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
        if original[chosen] not in used:
            assigned = original[chosen]
        else:
            for candidate in range(N_COLORS):
                if candidate not in used:
                    assigned = candidate
                    break
        if assigned is None:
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


def write_plan(
    src: Path,
    dest: Path,
    color: dict[str, int],
    cells: list[dict],
    conflicts: dict[str, set[str]],
    before_direct: int,
    after_direct: int,
    before_co: int,
    after_co: int,
) -> None:
    shutil.copy(src, dest)
    wb = load_workbook(dest)
    ws = wb.active
    for row_idx in range(4, ws.max_row + 1):
        value = ws.cell(row_idx, 5).value
        if value is None:
            continue
        name = str(value).strip()
        if name not in color:
            continue
        ncc, bcc = split_bsic(color[name])
        ws.cell(row_idx, 14).value = ncc
        ws.cell(row_idx, 15).value = bcc

    if "BSIC_Summary" in wb.sheetnames:
        del wb["BSIC_Summary"]
    summary = wb.create_sheet("BSIC_Summary", 0)
    changed = sum(1 for rec in cells if color[rec["name"]] != rec["bsic"])
    lines = [
        ("Item", "Value"),
        ("Version", "V1.4"),
        ("Cells planned", len(cells)),
        ("BCCH", "Not changed."),
        (
            "Rule 1",
            "The two ends of a neighbor relation must use a different BSIC.",
        ),
        (
            "Rule 2",
            "Two neighbors of one cell that use the same BCCH must use a different NCC and a different combination of NCC and BCC. "
            "This is the Huawei check: neighboring cells must not share BCCH, NCC, and BCC.",
        ),
        ("Rule 3", "Cells on the same BTS must use a different BSIC."),
        ("Same BSIC on a relation, before", before_direct),
        ("Same BSIC on a relation, after", after_direct),
        ("Neighbor groups with the same BCCH and BSIC, before", before_co),
        ("Neighbor groups with the same BCCH and BSIC, after", after_co),
        ("Cells whose BSIC changed", changed),
        ("Cells whose current BSIC was kept", len(cells) - changed),
        (
            "Example that failed",
            "NKATP06A neighbors NKBRH25B and NKATP11A. Both were BCCH 55, NCC 0, BCC 2. "
            "The new NCC and BCC for those two cells are different, so the check passes.",
        ),
    ]
    for r, (item, value) in enumerate(lines, start=1):
        summary.cell(r, 1).value = item
        summary.cell(r, 2).value = value
        if r == 1:
            summary.cell(r, 1).fill = NAVY
            summary.cell(r, 2).fill = NAVY
            summary.cell(r, 1).font = WHITE
            summary.cell(r, 2).font = WHITE
    summary.column_dimensions["A"].width = 62
    summary.column_dimensions["B"].width = 120

    if "BSIC_Changes" in wb.sheetnames:
        del wb["BSIC_Changes"]
    changes = wb.create_sheet("BSIC_Changes", 1)
    header = [
        "Cell Name", "BCCH", "BSC", "BTS",
        "Old NCC", "Old BCC", "New NCC", "New BCC", "Changed",
    ]
    for col, text in enumerate(header, start=1):
        cell = changes.cell(1, col, text)
        cell.fill = NAVY
        cell.font = WHITE
    for r, rec in enumerate(sorted(cells, key=lambda item: item["name"]), start=2):
        new_ncc, new_bcc = split_bsic(color[rec["name"]])
        changed_flag = "YES" if (new_ncc, new_bcc) != (rec["ncc"], rec["bcc"]) else "NO"
        values = [
            rec["name"], rec["bcch"], rec["bsc"], rec["bts"],
            rec["ncc"], rec["bcc"], new_ncc, new_bcc, changed_flag,
        ]
        for col, value in enumerate(values, start=1):
            changes.cell(r, col).value = value
        if rec["name"] in {"NKATP06A", "NKBRH25B", "NKATP11A"}:
            for col in range(1, 10):
                changes.cell(r, col).fill = YELLOW
    changes.auto_filter.ref = f"A1:I{len(cells) + 1}"
    changes.freeze_panes = "A2"
    for col in range(1, 10):
        changes.column_dimensions[get_column_letter(col)].width = 16
    changes.column_dimensions["A"].width = 18
    wb.save(dest)


def _paint(cell, fill) -> None:
    cell.fill = fill
    cell.border = THIN
    cell.alignment = Alignment(horizontal="center", vertical="center")


def write_relation_check(
    path: Path,
    cells: list[dict],
    color: dict[str, int],
    src_nbrs: dict[str, set[str]],
    before_co: int,
    after_co: int,
    before_direct: int,
    after_direct: int,
) -> None:
    by_name = {rec["name"]: rec for rec in cells}
    bcch = {rec["name"]: rec["bcch"] for rec in cells}
    old_color = {rec["name"]: rec["bsic"] for rec in cells}
    old_clash = clash_partners(old_color, bcch, src_nbrs)
    new_clash = clash_partners(color, bcch, src_nbrs)

    wb = Workbook()
    result = wb.active
    result.title = "Result"

    focus = []
    for src, partners in sorted(old_clash.items()):
        for nbr, others in sorted(partners.items()):
            if src == "NKATP06A" and {nbr, *others} >= {"NKBRH25B", "NKATP11A"}:
                focus.append((src, nbr, others))

    n_old_rows = sum(len(v) for v in old_clash.values())
    n_new_rows = sum(len(v) for v in new_clash.values())
    changed = sum(1 for rec in cells if color[rec["name"]] != rec["bsic"])
    story = [
        ("Item", "Value"),
        ("Version", "V1.4"),
        ("Use together with", PLAN_OUT.name),
        ("Relation file", REL_PATH.name),
        ("Cell file", PLAN_IN.name),
        (
            "Why the system rejected NKATP06A",
            "NKBRH25B and NKATP11A are both neighbors of NKATP06A. "
            "Both use BCCH 55, NCC 0, BCC 2. "
            "The phone names a neighbor by BCCH plus BSIC. "
            "The same three values on two neighbors of one cell are rejected.",
        ),
        (
            "Why the previous file said OK",
            "Same BSIC compared NKATP06A (NCC 1, BCC 7) with one neighbor (NCC 0, BCC 2). "
            "Those are different, so the column said NO. "
            "The two neighbors were never compared with each other.",
        ),
        (
            "What changed",
            "BCCH stays. The two neighbors receive different NCC and BCC, "
            "and each one also stays different from every other neighbor of the same cell on that BCCH, "
            "and different from the cell it has a relation with.",
        ),
        ("Neighbor rows that shared BCCH+BSIC before", n_old_rows),
        ("Neighbor rows that share BCCH+BSIC after", n_new_rows),
        ("Serving-cell groups with that clash before", before_co),
        ("Serving-cell groups with that clash after", after_co),
        ("Relations whose two ends share a BSIC before", before_direct),
        ("Relations whose two ends share a BSIC after", after_direct),
        ("Cells whose BSIC changed", changed),
        ("Cells in the plan", len(cells)),
    ]
    for r, (item, value) in enumerate(story, start=1):
        result.cell(r, 1).value = item
        result.cell(r, 2).value = value
        result.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="center")
        if r == 1:
            result.cell(r, 1).fill = NAVY
            result.cell(r, 2).fill = NAVY
            result.cell(r, 1).font = WHITE
            result.cell(r, 2).font = WHITE
        result.row_dimensions[r].height = 32 if r > 1 else 18
    result.column_dimensions["A"].width = 58
    result.column_dimensions["B"].width = 120

    fix = wb.create_sheet("This_Error", 1)
    fix_header = [
        "S_Cell", "N_Cell", "Other neighbor",
        "BCCH", "Old NCC", "Old BCC", "New NCC", "New BCC",
        "Old clash", "New clash",
    ]
    for col, text in enumerate(fix_header, start=1):
        cell = fix.cell(1, col, text)
        cell.fill = NAVY
        cell.font = WHITE
    # One row per neighbor of NKATP06A that was in the colliding pair, plus the pair itself.
    written = 0
    seen_pair = set()
    for src, partners in old_clash.items():
        for nbr, others in partners.items():
            pair = tuple(sorted([nbr, *others]))
            key = (src, pair)
            if key in seen_pair:
                continue
            if "NKBRH25B" not in pair or "NKATP11A" not in pair or src != "NKATP06A":
                continue
            seen_pair.add(key)
            for nbr_name in pair:
                rec = by_name[nbr_name]
                new_ncc, new_bcc = split_bsic(color[nbr_name])
                others_now = new_clash.get(src, {}).get(nbr_name, [])
                written += 1
                values = [
                    src,
                    nbr_name,
                    ", ".join(n for n in pair if n != nbr_name),
                    rec["bcch"],
                    rec["ncc"],
                    rec["bcc"],
                    new_ncc,
                    new_bcc,
                    "YES",
                    "YES" if others_now else "NO",
                ]
                for col, value in enumerate(values, start=1):
                    cell = fix.cell(written + 1, col, value)
                    cell.border = THIN
                    cell.alignment = Alignment(horizontal="center")
                fix.cell(written + 1, 9).fill = RED
                fix.cell(written + 1, 10).fill = GREEN if not others_now else RED
    fix.column_dimensions["A"].width = 16
    fix.column_dimensions["B"].width = 16
    fix.column_dimensions["C"].width = 18
    for col in range(4, 11):
        fix.column_dimensions[get_column_letter(col)].width = 14
    fix.freeze_panes = "A2"
    fix.auto_filter.ref = f"A1:J{max(written + 1, 2)}"

    clashes = wb.create_sheet("Neighbor_Clash", 2)
    clash_header = [
        "S_Cell", "BCCH", "Neighbor", "Old NCC", "Old BCC",
        "Clashes with", "New NCC", "New BCC", "Still clashes",
    ]
    for col, text in enumerate(clash_header, start=1):
        cell = clashes.cell(1, col, text)
        cell.fill = NAVY
        cell.font = WHITE
    clash_row = 2
    for src, partners in sorted(old_clash.items()):
        reported = set()
        for nbr, others in sorted(partners.items()):
            key = tuple(sorted([nbr, *others]))
            if key in reported:
                continue
            reported.add(key)
            rec = by_name.get(nbr)
            new_ncc, new_bcc = split_bsic(color[nbr]) if nbr in color else ("", "")
            still = new_clash.get(src, {}).get(nbr, [])
            values = [
                src,
                rec["bcch"] if rec else None,
                ", ".join(key),
                rec["ncc"] if rec else None,
                rec["bcc"] if rec else None,
                "same BCCH and same BSIC",
                new_ncc,
                new_bcc,
                "YES" if still else "NO",
            ]
            for col, value in enumerate(values, start=1):
                cell = clashes.cell(clash_row, col, value)
                cell.border = THIN
            clashes.cell(clash_row, 9).fill = RED if still else GREEN
            if src == "NKATP06A":
                for col in range(1, 7):
                    clashes.cell(clash_row, col).fill = YELLOW
            clash_row += 1
    clashes.freeze_panes = "A2"
    clashes.auto_filter.ref = f"A1:I{max(clash_row - 1, 2)}"
    clashes.column_dimensions["A"].width = 16
    clashes.column_dimensions["B"].width = 12
    clashes.column_dimensions["C"].width = 36
    for col in range(4, 10):
        clashes.column_dimensions[get_column_letter(col)].width = 16

    rel = wb.create_sheet("Relation_Check", 3)
    group = [
        (1, 4, "Relation", NAVY),
        (5, 10, "Pre conditions (live BSIC)", YELLOW),
        (11, 13, "Pre check", YELLOW),
        (14, 17, "Post conditions (new BSIC)", ORANGE),
        (18, 20, "Post check", ORANGE),
    ]
    headers = [
        "S_Cell", "N_Cell", "Direction", "Way",
        "S_Cell BCCH", "S_Cell NCC", "S_Cell BCC",
        "N_Cell BCCH", "N_Cell NCC", "N_Cell BCC",
        "Same BSIC", "Neighbor clash", "Clashes with",
        "S_Cell NCC", "S_Cell BCC", "N_Cell NCC", "N_Cell BCC",
        "Same BSIC", "Neighbor clash", "Result",
    ]
    for start, end, title, fill in group:
        rel.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
        header_fill = NAVY if fill == NAVY else fill
        header_font = WHITE if fill == NAVY else Font(bold=True, color="1F4E79")
        for col in range(start, end + 1):
            cell = rel.cell(1, col, title if col == start else None)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
    for col, text in enumerate(headers, start=1):
        cell = rel.cell(2, col, text)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = THIN
        if col <= 4:
            cell.fill = NAVY
            cell.font = WHITE
        elif col <= 13:
            cell.fill = YELLOW
        else:
            cell.fill = ORANGE
    rel.row_dimensions[2].height = 30
    rel.freeze_panes = "A3"
    rel.auto_filter.ref = "A2:T2"

    plan_names = set(by_name)
    row_idx = 3
    for src in sorted(src_nbrs):
        if src not in plan_names and not any(n in plan_names for n in src_nbrs[src]):
            continue
        for nbr in sorted(src_nbrs[src]):
            if src not in plan_names and nbr not in plan_names:
                continue
            two_way = src in src_nbrs.get(nbr, ())
            s_rec = by_name.get(src)
            n_rec = by_name.get(nbr)
            s_old = (s_rec["ncc"], s_rec["bcc"]) if s_rec else (None, None)
            n_old = (n_rec["ncc"], n_rec["bcc"]) if n_rec else (None, None)
            s_new = split_bsic(color[src]) if src in color else (None, None)
            n_new = split_bsic(color[nbr]) if nbr in color else (None, None)

            def same(a, b):
                if a[0] is None or b[0] is None:
                    return "Not in cell file"
                return "YES" if a == b else "NO"

            pre_same = same(s_old, n_old)
            post_same = same(s_new, n_new)
            pre_others = old_clash.get(src, {}).get(nbr, [])
            post_others = new_clash.get(src, {}).get(nbr, [])
            pre_clash = "YES" if pre_others else ("NO" if n_rec else "Not in cell file")
            post_clash = "YES" if post_others else ("NO" if nbr in color else "Not in cell file")
            if s_rec is None or n_rec is None:
                status = "NOT IN CELL FILE"
            elif post_same == "YES" or post_clash == "YES":
                status = "FAIL"
            elif pre_same == "YES" or pre_clash == "YES":
                status = "FIXED"
            else:
                status = "OK"

            values = [
                src, nbr,
                "Forward and Backward",
                "2 way" if two_way else "1 way",
                s_rec["bcch"] if s_rec else None, s_old[0], s_old[1],
                n_rec["bcch"] if n_rec else None, n_old[0], n_old[1],
                pre_same, pre_clash, ", ".join(pre_others),
                s_new[0], s_new[1], n_new[0], n_new[1],
                post_same, post_clash, status,
            ]
            for col, value in enumerate(values, start=1):
                cell = rel.cell(row_idx, col, value if value != "" else None)
                cell.border = THIN
                cell.alignment = Alignment(horizontal="center")
            if pre_same == "YES":
                rel.cell(row_idx, 11).fill = RED
            if pre_clash == "YES":
                rel.cell(row_idx, 12).fill = RED
                rel.cell(row_idx, 13).fill = RED
            if post_same == "YES":
                rel.cell(row_idx, 18).fill = RED
            if post_clash == "YES":
                rel.cell(row_idx, 19).fill = RED
            status_cell = rel.cell(row_idx, 20)
            if status == "FAIL":
                status_cell.fill = RED
            elif status == "FIXED":
                status_cell.fill = GREEN
            elif status == "OK":
                status_cell.fill = GREEN
            row_idx += 1

    rel.auto_filter.ref = f"A2:T{row_idx - 1}"
    widths = [
        16, 16, 24, 10,
        14, 12, 12, 14, 12, 12,
        18, 16, 22,
        12, 12, 12, 12,
        14, 16, 18,
    ]
    for col, width in enumerate(widths, start=1):
        rel.column_dimensions[get_column_letter(col)].width = width
    wb.save(path)


def main() -> None:
    cells, by_name = load_plan(PLAN_IN)
    plan_names = set(by_name)
    print(f"plan cells: {len(cells)}")
    src_nbrs = load_relations(REL_PATH)
    print(f"relation sources: {len(src_nbrs)}")
    bcch = {rec["name"]: rec["bcch"] for rec in cells}
    original = {rec["name"]: rec["bsic"] for rec in cells}
    before_direct = count_direct(original, src_nbrs)
    before_co = count_bcch_clashes(original, bcch, src_nbrs)
    print(f"before same-BSIC relation pairs: {before_direct}")
    print(f"before same BCCH+BSIC neighbor groups: {before_co}")

    conflicts = build_conflicts(plan_names, cells, src_nbrs)
    degrees = [len(v) for v in conflicts.values()]
    print(
        f"conflict degree min/median/max: {min(degrees)} / "
        f"{sorted(degrees)[len(degrees)//2]} / {max(degrees)}"
    )
    color = color_graph(cells, conflicts)
    after_direct = count_direct(color, src_nbrs)
    after_co = count_bcch_clashes(color, bcch, src_nbrs)
    changed = sum(1 for rec in cells if color[rec["name"]] != rec["bsic"])
    print(f"after same-BSIC relation pairs: {after_direct}")
    print(f"after same BCCH+BSIC neighbor groups: {after_co}")
    print(f"BSIC changed on {changed} / {len(cells)} cells")
    for name in ("NKATP06A", "NKBRH25B", "NKATP11A"):
        rec = by_name[name]
        new_ncc, new_bcc = split_bsic(color[name])
        print(
            f"{name} BCCH {rec['bcch']} old {rec['ncc']}/{rec['bcc']} "
            f"new {new_ncc}/{new_bcc}"
        )
    if after_direct or after_co:
        raise SystemExit("BSIC plan still has collisions inside the planned cell set")

    write_plan(
        PLAN_IN, PLAN_OUT, color, cells, conflicts,
        before_direct, after_direct, before_co, after_co,
    )
    print(f"wrote {PLAN_OUT.name}")
    write_relation_check(
        CHECK_OUT, cells, color, src_nbrs,
        before_co, after_co, before_direct, after_direct,
    )
    print(f"wrote {CHECK_OUT.name}")


if __name__ == "__main__":
    main()
