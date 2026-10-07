"""PDA (Proforma Disbursement Account) calculation + Excel/PDF generation engine.

No Windows / Excel / PowerShell dependency anywhere in this module -- Excel
output is built with openpyxl and PDF output is rendered with headless
LibreOffice (soffice), so this runs the same way on a Linux server as it
would on a laptop.
"""
import json
import math
import os
import subprocess
from copy import copy
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import range_boundaries, get_column_letter as col_letter
from openpyxl.styles import Border, Side

APP_DIR = Path(__file__).resolve().parent
DEFAULT_TARIFF_PATH = APP_DIR / "pda_tariff.json"
DEFAULT_TEMPLATE_PATH = APP_DIR / "PDA_TEMPLATE.xlsx"
STATIC_PAGE2_PATH = APP_DIR / "PDA_PAGE2_STATIC.pdf"
HEADER_IMAGE_PATH = APP_DIR / "letterhead_header.png"
FOOTER_IMAGE_PATH = APP_DIR / "letterhead_footer.png"


def run_soffice(args, **kwargs):
    """Run headless LibreOffice. Each call gets its own throwaway user
    profile so concurrent requests on the server never trip over each
    other's lock files."""
    import tempfile
    with tempfile.TemporaryDirectory(prefix="lo_profile_") as profile_dir:
        full_args = ["soffice", f"-env:UserInstallation=file://{profile_dir}"] + list(args)
        env = os.environ.copy()
        env["SAL_USE_VCLPLUGIN"] = "svp"
        return subprocess.run(full_args, env=env, **kwargs)


def money(value):
    return Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def fmt_money(value):
    return f"{money(value):,.2f}"


def fmt_num(value):
    return f"{int(value):,}"


@dataclass
class PdaInput:
    option_key: str
    to_company: str
    attention: str
    vessel: str
    pda_date: str
    grt: int
    nrt: int
    eur_usd: Decimal
    usd_try: Decimal
    tanker: bool
    overtime: bool
    attendance_fee_eur_override: Decimal | None = None
    # Exact line labels (e.g. "Northbound Dardanelles", "Tugboat Escort
    # Southbound Bosphorus", "Sanitary dues") to leave out of the
    # calculation entirely -- an opt-in override from the form's "Detaylar"
    # panel. Empty by default, which reproduces the original behaviour.
    excluded_items: list = field(default_factory=list)
    # Optional extra line items to ADD (opt-in, off by default) -- e.g.
    # "Tugboat Escort Northbound Dardanelles" for the Canakkale compulsory
    # towage/escort surcharge on vessels >250GT, which isn't part of the
    # standard PDA.
    additional_items: list = field(default_factory=list)
    # When True, the ATTENDANCE FEES line charges the full official agency
    # fee itself instead of the usual official_fee/1.4 (rounded to the
    # nearest 10 EUR) "yansitilan" amount.
    full_official_fee: bool = False


def load_tariff(path=DEFAULT_TARIFF_PATH):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def save_tariff(tariff, path=DEFAULT_TARIFF_PATH):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(tariff, f, ensure_ascii=False, indent=2)
        f.write("\n")


class PdaCalculator:
    def __init__(self, tariff):
        self.tariff = tariff
        self.rates = tariff["rates"]

    def option(self, key):
        return self.tariff["options"][key]

    def transit_agency_one_strait_fee_eur(self, nrt):
        brackets = self.tariff.get("transit_agency_fee_eur_by_nrt", [])
        for bracket in brackets:
            if bracket["min_nrt"] <= nrt <= bracket["max_nrt"]:
                return Decimal(str(bracket["one_strait_fee_eur"]))
        raise ValueError(f"NRT {nrt} icin transit acentelik ucret tarifesi bulunamadi.")

    def attendance_fees_eur(self, nrt, option, full_official_fee=False):
        # Official (government) agency fee = per-strait tariff x number of
        # PILOTAGE PASSAGES (each Northbound/Southbound crossing of a strait
        # is billed separately, EUR 640 per passage at this NRT bracket) --
        # confirmed 12.08.2026. This supersedes an earlier note that counted
        # DISTINCT straits instead (which undercharged full-transit-style
        # options that cross both straits in both directions): full transit
        # has 4 passages (ND, NB, SB, SD) -> 4x, not 2x.
        passage_count = max(1, len(option.get("passages", [])))
        one_strait = self.transit_agency_one_strait_fee_eur(nrt)
        official_fee = one_strait * Decimal(passage_count)

        if full_official_fee:
            # Charge the full official fee itself, not the usual
            # "yansitilan" (reflected) portion -- an opt-in override.
            charged_fee = official_fee
        else:
            charged_fee = official_fee / Decimal("1.4")
            round_to = self.rates.get("attendance_fee_round_to_nearest_eur")
            if round_to:
                # Round to the nearest step, but with the up/down split at
                # remainder 3 instead of the usual half-step midpoint: a
                # remainder of 0-2 stays at the lower step, 3-9 rounds up
                # to the next step (e.g. 453 -> 460, but 451/452 -> 450).
                step = Decimal(str(round_to))
                quotient, remainder = divmod(charged_fee, step)
                if remainder >= Decimal("3"):
                    quotient += 1
                charged_fee = quotient * step
        return money(official_fee), money(charged_fee)

    def pilotage_usd(self, grt, tanker, overtime):
        units = max(0, math.floor(grt / 1000))
        base = Decimal(units) * Decimal(str(self.rates["pilotage_per_1000_grt_usd"]))
        base += Decimal(str(self.rates["pilotage_base_usd"]))
        if tanker:
            base *= Decimal("1") + Decimal(str(self.rates["tanker_surcharge_pct"])) / Decimal("100")
        if overtime:
            base *= Decimal("1") + Decimal(str(self.rates["overtime_surcharge_pct"])) / Decimal("100")
        return money(base)

    def transit_light_dues_usd(self, nrt):
        life_saving = Decimal(nrt) * Decimal(str(self.rates["life_saving_transit_per_nrt_usd"]))
        light = Decimal(nrt + 800) * Decimal(str(self.rates["light_transit_per_nrt_plus_800_usd"]))
        return life_saving + light

    def port_light_dues_usd(self, nrt, passage):
        light = Decimal(nrt + 800) * Decimal(str(self.rates["light_port_call_per_nrt_plus_800_usd"]))
        if "Bosphorus" in passage:
            light += Decimal(nrt) * Decimal(str(self.rates["life_saving_port_call_per_nrt_usd"]))
        return light

    def official_fees_usd(self, nrt, option):
        fees = []
        # Always show Sanitary dues, even at 0 for option types that don't
        # charge it (port-call/single-strait passages) -- the recipient
        # expects to see the line item addressed, not silently dropped.
        sanitary_factor = Decimal(str(option.get("sanitary_transit_factor", 0)))
        sanitary = Decimal(nrt) * Decimal(str(self.rates["sanitary_transit_per_nrt_usd"])) * sanitary_factor
        fees.append(("Sanitary dues", money(sanitary)))

        light_total = Decimal("0")
        transit_factor = Decimal(str(option.get("transit_light_factor", 0)))
        if transit_factor:
            light_total += self.transit_light_dues_usd(nrt) * transit_factor

        for passage in option.get("port_light_passages", []):
            light_total += self.port_light_dues_usd(nrt, passage)

        if light_total:
            fees.append(("Light dues", money(light_total)))
        return fees

    def calculate(self, pda_input):
        option = self.option(pda_input.option_key)
        excluded = set(pda_input.excluded_items or [])
        additional = set(pda_input.additional_items or [])
        lines = []

        # This company's vessels are mostly small and pilotage service is
        # usually not actually performed, so each passage defaults to "not
        # compulsory" -- shown for reference at the tariff rate, but not
        # charged -- unless the office opts a specific passage in (pilotage
        # genuinely happened for that leg), in which case it's charged in
        # full like any other line.
        pilotage = self.pilotage_usd(pda_input.grt, pda_input.tanker, pda_input.overtime)
        for passage in option["passages"]:
            if passage in additional:
                lines.append(("001", "PILOTAGE EXPENSES", passage, pilotage, pilotage / pda_input.eur_usd))
            else:
                label = f"{passage} #USD {fmt_money(pilotage)}# (not compulsory)"
                lines.append(("001", "PILOTAGE EXPENSES", label, Decimal("0"), Decimal("0")))

        # Tugboat escort is likewise opt-in only for this company (no
        # direction is automatically added) -- emitted in the SAME
        # geographic order as option["passages"] itself -- confirmed
        # 14.08.2026: a vessel crosses Canakkale (Dardanelles) before
        # Istanbul (Bosphorus) when heading Northbound, and the reverse
        # when heading Southbound, so escorts must interleave in that same
        # NB:Dardanelles->Bosphorus / SB:Bosphorus->Dardanelles sequence
        # rather than as two disconnected "Bosphorus then Dardanelles"
        # groups.
        tugboat = Decimal(str(self.rates["tugboat_escort_bosphorus_usd"]))
        towage = Decimal(str(self.rates.get("towage_dardanelles_usd", 0)))
        for direction in option["passages"]:
            label = f"Tugboat Escort {direction}"
            if label not in additional:
                continue
            rate = towage if "Dardanelles" in direction else tugboat
            lines.append(("001", "PILOTAGE EXPENSES", label, rate, rate / pda_input.eur_usd))

        for label, usd in self.official_fees_usd(pda_input.nrt, option):
            # Sanitary dues stays visible at 0 when excluded (it's a
            # tariff line the recipient expects to see addressed, even
            # when waived) -- unlike pilotage passages/escorts, which are
            # left out entirely since they're just not being performed.
            if label in excluded:
                if label == "Sanitary dues":
                    usd = Decimal("0")
                else:
                    continue
            lines.append(("002", "VARIOUS OFFICIAL FEES", label, usd, usd / pda_input.eur_usd))

        chamber = Decimal(str(self.rates["chamber_fee_usd"]))
        lines.append(("003", "VARIOUS EXPENSES", "Chamber of Shipping Association fee", chamber, chamber / pda_input.eur_usd))

        if pda_input.attendance_fee_eur_override is not None:
            official_fee_eur = money(pda_input.attendance_fee_eur_override)
            if pda_input.full_official_fee:
                attendance_eur = official_fee_eur
            else:
                attendance_eur = money(official_fee_eur / Decimal("1.4"))
        else:
            official_fee_eur, attendance_eur = self.attendance_fees_eur(
                pda_input.nrt, option, pda_input.full_official_fee
            )
        attendance_usd = attendance_eur * pda_input.eur_usd
        lines.append(("004", "ATTENDANCE FEES", f"> Official Fee EURO {fmt_money(official_fee_eur)}", attendance_usd, attendance_eur))

        total_usd = sum((line[3] for line in lines), Decimal("0"))
        total_eur = sum((line[4] for line in lines), Decimal("0"))
        return {
            "option": option,
            "lines": lines,
            "total_usd": money(total_usd),
            "total_eur": money(total_eur),
        }


def input_from_values(values):
    return PdaInput(
        option_key=values["option_key"],
        to_company=values["to_company"],
        attention=values.get("attention", ""),
        vessel=values["vessel"],
        pda_date=values["pda_date"],
        grt=int(values["grt"]),
        nrt=int(values["nrt"]),
        eur_usd=parse_decimal(values["eur_usd"], "EUR/USD"),
        usd_try=parse_decimal(values["usd_try"], "USD/TRY"),
        tanker=bool(values.get("tanker")),
        overtime=bool(values.get("overtime")),
        excluded_items=values.get("excluded_items") or [],
        additional_items=values.get("additional_items") or [],
        full_official_fee=bool(values.get("full_official_fee")),
        attendance_fee_eur_override=(
            parse_decimal(values["attendance_fee_eur"], "Attendance fee EUR")
            if values.get("attendance_fee_eur")
            else None
        ),
    )


def parse_decimal(text, field_name):
    try:
        return Decimal(str(text).replace(",", "."))
    except Exception as exc:
        raise ValueError(f"{field_name} sayisal olmali") from exc


def calculate_from_values(values, tariff):
    pda_input = input_from_values(values)
    calculator = PdaCalculator(tariff)
    return pda_input, calculator.calculate(pda_input)


# ---------------------------------------------------------------------------
# Excel writing (template-preserving, dynamic row count per PDA type)
# ---------------------------------------------------------------------------

def merge_safe(ws, cell_range):
    for merged_range in list(ws.merged_cells.ranges):
        if str(merged_range) == cell_range:
            return
    ws.merge_cells(cell_range)


# Static parts of the template layout that never move (the info block,
# rows 10-14). Below this, everything is expressed as an offset from
# `base002` (the row the "002 VARIOUS OFFICIAL FEES" header ends up on),
# because that's the only thing that shifts once the pilotage block is
# resized to 1-6 rows -- see rebuild_layout_and_merges().
_STATIC_HEADER_MERGES = [
    "F10:AE10", "C10:D10", "N11:Q11", "F11:M11", "C11:D11", "S11:AE11",
    "F12:M12", "N12:Q12", "S12:AE12", "C12:D12", "N13:Q13", "F13:H13",
    "S13:AE13", "I13:M13", "C13:D13", "F14:H14", "N14:Q14", "C14:D14",
    "I14:M14", "S14:AE14", "D15:X15", "B15:C15", "Y15:AA15", "AB15:AE15",
]

# (row_offset_from_original_row71, merge_template) for everything from the
# "006 EXPENSES ANALYSIS" section down to the bank details at the bottom of
# the sheet. These rows never change in count, they just slide up/down by
# however many pilotage rows were added/removed.
_TAIL_MERGES_FROM_ROW71 = [
    "B71:C71", "D71:AE71", "D72:AE72", "B73:C75", "D73:AE73", "D74:AE74",
    "D75:AE75", "D76:AE76", "B77:C80", "D77:AE77", "D78:AE78", "D79:AE79",
    "D80:AE80", "D81:AE82", "D83:AE84", "D85:AE86", "D87:AE87", "B88:C92",
    "D88:AE88", "D89:AE89", "D90:AE90", "D91:AE92", "D93:AE93", "D94:AE98",
    "B99:C99", "D99:AE99", "D100:G100", "C100:C105", "I100:AE100",
    "D101:G101", "I101:AE101", "I102:AE102", "D102:G102", "I103:AE103",
    "D103:G103", "I104:AE104", "D104:G104", "I105:AE105", "D105:G105",
    "C106:C111", "D106:G106", "I106:AE106", "I107:AE107", "D107:G107",
    "I108:AE108", "D108:G108", "D109:G109", "I109:AE109", "D110:G110",
    "I110:AE110", "I111:AE111", "D111:G111",
]


def _shift_range_str(range_str, row_shift):
    min_col, min_row, max_col, max_row = range_boundaries(range_str)
    return f"{col_letter(min_col)}{min_row + row_shift}:{col_letter(max_col)}{max_row + row_shift}"



MAX_PILOTAGE_ROWS = 8  # 4 passages + 2 tugboat escorts + 2 optional Dardanelles towage


def _copy_row_style(ws, src_row, dst_row, first_col=2, last_col=31):
    """Copy font/border/fill/alignment/number_format cell-by-cell from
    src_row to dst_row (columns B..AE) -- used when growing the pilotage
    block beyond its original 6 template rows, since insert_rows() creates
    blank, unstyled rows."""
    for col in range(first_col, last_col + 1):
        src = ws.cell(src_row, col)
        dst = ws.cell(dst_row, col)
        dst.font = copy(src.font)
        dst.border = copy(src.border)
        dst.fill = copy(src.fill)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format
        dst.protection = copy(src.protection)


def rebuild_layout_and_merges(ws, n_pilotage):
    """Resize the pilotage block to exactly `n_pilotage` detail rows
    (1-MAX_PILOTAGE_ROWS) and rebuild every merged range in the sheet from
    a known-good static layout, rather than trying to incrementally patch
    openpyxl's merged cell bookkeeping (which does not track
    insert_rows/delete_rows at all and breaks in inconsistent ways once
    you fight it after the fact).

    Returns a dict of the key row numbers the caller needs to write into.
    """
    n_pilotage = max(1, min(MAX_PILOTAGE_ROWS, n_pilotage))
    delete_count = 6 - n_pilotage  # positive: shrink: negative: grow past the template's 6 rows

    # openpyxl's delete_rows()/insert_rows() shift CELL values/styles
    # correctly but do NOT move row_dimensions (row heights) along with
    # them -- the height that used to belong to row 71 stays pinned to row
    # index 71 even though that row's actual content (and everything below
    # it) just became row 68. Left alone, every section header below the
    # pilotage block ends up a few points tall instead of ~15-20, and its
    # bold text visually overflows/gets clipped by the row above. Capture
    # heights before deleting/inserting so they can be correctly re-mapped
    # afterwards.
    original_heights = {
        r: (rd.height, rd.customHeight) for r, rd in ws.row_dimensions.items()
    }

    if delete_count > 0:
        ws.delete_rows(16 + n_pilotage, delete_count)

        cutoff = 16 + n_pilotage  # first row number after the kept pilotage rows
        for r in sorted(original_heights):
            if r >= cutoff + delete_count:
                new_r = r - delete_count
                height, custom = original_heights[r]
                if height is not None:
                    ws.row_dimensions[new_r].height = height
    elif delete_count < 0:
        grow_count = -delete_count
        insert_at = 22  # first row past the template's original 6 pilotage rows (16-21)
        # Row 21 (the last of the original 6 template rows) carries a
        # distinctive thick bottom border on columns D:X marking the
        # transition into "002 VARIOUS OFFICIAL FEES". Growing the block
        # means row 21 is no longer the last pilotage row, so: style every
        # new row (and row 21 itself) after the plain interior row 20
        # instead, then move that thick D:X bottom border onto whichever
        # row ends up last. Column C keeps its own thick top+bottom box on
        # every pilotage row regardless (copied along with row 20's style
        # -- not part of this transition border).
        thick_bottom_side = copy(ws.cell(21, 4).border.bottom)  # column D
        ws.insert_rows(insert_at, amount=grow_count)
        for i in range(grow_count):
            _copy_row_style(ws, 20, insert_at + i)
        _copy_row_style(ws, 20, 21)

        new_last_row = 21 + grow_count
        for col in range(4, 25):  # D..X
            cell = ws.cell(new_last_row, col)
            cell.border = replace_border_side(cell.border, bottom=thick_bottom_side)

        for r in sorted(original_heights, reverse=True):
            if r >= insert_at:
                height, custom = original_heights[r]
                if height is not None:
                    ws.row_dimensions[r + grow_count].height = height

    row_shift = n_pilotage - 6  # can be negative, zero, or positive now

    # Wipe every merge and rebuild from scratch at the correct (already
    # value-shifted, since delete_rows physically moved the cells) rows.
    ws.merged_cells.ranges = []

    for rng in _STATIC_HEADER_MERGES:
        merge_safe(ws, rng)

    base = 16  # first pilotage detail row
    for i in range(n_pilotage):
        row = base + i
        merge_safe(ws, f"D{row}:M{row}")
        merge_safe(ws, f"N{row}:X{row}")
        merge_safe(ws, f"Y{row}:AA{row}")
        merge_safe(ws, f"AB{row}:AE{row}")

    row_002 = base + n_pilotage
    row_off1 = row_002 + 1
    row_off2 = row_002 + 2
    row_003 = row_002 + 3
    row_various = row_003 + 1
    row_004 = row_various + 1
    row_attendance = row_004 + 1
    row_total = row_attendance + 1
    row_005 = row_total + 1
    row_disclaimer_start = row_005 + 1
    row_disclaimer_end = row_disclaimer_start + 14  # original block is 15 rows tall
    tail_shift = row_shift

    merge_safe(ws, f"B{row_002}:C{row_002}")
    merge_safe(ws, f"D{row_002}:X{row_002}")
    merge_safe(ws, f"Y{row_002}:AA{row_002}")
    merge_safe(ws, f"AB{row_002}:AE{row_002}")

    merge_safe(ws, f"D{row_off1}:M{row_off1}")
    merge_safe(ws, f"N{row_off1}:X{row_off1}")
    merge_safe(ws, f"Y{row_off1}:AA{row_off1}")
    merge_safe(ws, f"AB{row_off1}:AE{row_off1}")

    merge_safe(ws, f"D{row_off2}:X{row_off2}")
    merge_safe(ws, f"Y{row_off2}:AA{row_off2}")
    merge_safe(ws, f"AB{row_off2}:AE{row_off2}")

    merge_safe(ws, f"B{row_003}:C{row_003}")
    merge_safe(ws, f"D{row_003}:X{row_003}")
    merge_safe(ws, f"Y{row_003}:AA{row_003}")
    merge_safe(ws, f"AB{row_003}:AE{row_003}")

    merge_safe(ws, f"D{row_various}:X{row_various}")
    merge_safe(ws, f"Y{row_various}:AA{row_various}")
    merge_safe(ws, f"AB{row_various}:AE{row_various}")

    merge_safe(ws, f"B{row_004}:C{row_004}")
    merge_safe(ws, f"D{row_004}:X{row_004}")
    merge_safe(ws, f"Y{row_004}:AA{row_004}")
    merge_safe(ws, f"AB{row_004}:AE{row_004}")

    merge_safe(ws, f"D{row_attendance}:X{row_attendance}")
    merge_safe(ws, f"Y{row_attendance}:AA{row_attendance}")
    merge_safe(ws, f"AB{row_attendance}:AE{row_attendance}")

    merge_safe(ws, f"D{row_total}:X{row_total}")
    merge_safe(ws, f"Y{row_total}:AA{row_total}")
    merge_safe(ws, f"AB{row_total}:AE{row_total}")

    merge_safe(ws, f"B{row_005}:C{row_005}")
    merge_safe(ws, f"D{row_005}:AE{row_005}")

    merge_safe(ws, f"D{row_disclaimer_start}:AE{row_disclaimer_end}")

    for rng in _TAIL_MERGES_FROM_ROW71:
        merge_safe(ws, _shift_range_str(rng, tail_shift))

    return {
        "row_002": row_002,
        "row_official": [row_off1, row_off2],
        "row_003": row_003,
        "row_various": row_various,
        "row_004": row_004,
        "row_attendance": row_attendance,
        "row_total": row_total,
        "row_006": 71 + tail_shift,
    }


def replace_border_side(border, left=None, right=None, top=None, bottom=None):
    return Border(
        left=border.left if left is None else left,
        right=border.right if right is None else right,
        top=border.top if top is None else top,
        bottom=border.bottom if bottom is None else bottom,
        diagonal=border.diagonal,
        diagonal_direction=border.diagonal_direction,
        diagonalUp=border.diagonalUp,
        diagonalDown=border.diagonalDown,
        outline=border.outline,
        vertical=border.vertical,
        horizontal=border.horizontal,
    )


def apply_border_fixes(ws):
    thick = Side(style="thick", color="000000")
    no_side = Side(style=None)
    for coord in ("F10", "S11", "S12", "S13", "S14"):
        cell = ws[coord]
        cell.border = replace_border_side(cell.border, right=thick)
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_col == 2 and merged_range.max_col == 3:
            top_left = ws.cell(merged_range.min_row, merged_range.min_col).value
            top_c = ws.cell(merged_range.min_row, 3).value
            if top_left is None and top_c is None and merged_range.max_row > merged_range.min_row:
                anchor = ws.cell(merged_range.min_row, merged_range.min_col)
                anchor.border = replace_border_side(anchor.border, bottom=no_side)
                for col in range(merged_range.min_col, merged_range.max_col + 1):
                    cell = ws.cell(merged_range.max_row, col)
                    cell.border = replace_border_side(cell.border, bottom=no_side)


# The header (logo + company name) and footer (contact info) graphics are
# drawn directly onto the exported PDF page instead of embedded as Excel
# floating pictures. An Excel-anchored picture's on-page size and position
# depend on the sheet's row layout and print scale -- both of which vary
# with pilotage-line count -- which made pixel-accurate placement
# effectively impossible to keep stable (a whole saga of manual
# LibreOffice-measured calibration constants that kept drifting whenever
# the layout changed). Drawing straight onto the final PDF, in fixed PDF
# points, makes both images completely independent of the table's size.
# Rects were measured directly off PDA_PAGE2_STATIC.pdf (A4, 595.44x842.13pt)
# so page 1's header/footer sit at the same size and position as page 2's
# -- re-measure both constants if that static page or either PNG asset is
# ever replaced.
_HEADER_RECT = (0, 0.21, 595.44, 78.78)
_FOOTER_RECT = (78.41, 775.53, 517.03, 809.72)


def _overlay_letterhead_images(pdf_path):
    if not HEADER_IMAGE_PATH.exists() and not FOOTER_IMAGE_PATH.exists():
        return

    import pymupdf

    pdf_path = Path(pdf_path)
    doc = pymupdf.open(str(pdf_path))
    page = doc[0]
    if HEADER_IMAGE_PATH.exists():
        page.insert_image(pymupdf.Rect(*_HEADER_RECT), filename=str(HEADER_IMAGE_PATH))
    if FOOTER_IMAGE_PATH.exists():
        page.insert_image(pymupdf.Rect(*_FOOTER_RECT), filename=str(FOOTER_IMAGE_PATH))
    tmp_path = pdf_path.with_suffix(".overlay.pdf")
    doc.save(str(tmp_path))
    doc.close()
    tmp_path.replace(pdf_path)


def write_template_pda_xlsx(pda_input, result, output_xlsx_path, template_path=DEFAULT_TEMPLATE_PATH):
    import shutil
    if not Path(template_path).exists():
        raise FileNotFoundError(f"Sablon bulunamadi: {template_path}")

    shutil.copyfile(template_path, output_xlsx_path)
    wb = load_workbook(output_xlsx_path)
    ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.worksheets[0]

    pilotage_lines = [line for line in result["lines"] if line[1] == "PILOTAGE EXPENSES"]
    official_lines = [line for line in result["lines"] if line[1] == "VARIOUS OFFICIAL FEES"]
    various_lines = [line for line in result["lines"] if line[1] == "VARIOUS EXPENSES"]
    attendance_lines = [line for line in result["lines"] if line[1] == "ATTENDANCE FEES"]

    n_pilotage = max(1, len(pilotage_lines))
    if n_pilotage > MAX_PILOTAGE_ROWS:
        raise ValueError(
            f"Pilotaj kalemi sayisi (towage dahil) sablonun destekledigi "
            f"{MAX_PILOTAGE_ROWS} satirdan fazla -- detaylar panelinden bir kalemi kaldirin."
        )
    if len(official_lines) > 2:
        raise ValueError("Bu PDA tipi icin resmi ucret kalemi sayisi sablonun destekledigi 2 satirdan fazla.")

    layout = rebuild_layout_and_merges(ws, n_pilotage)
    section_002_row = layout["row_002"]
    official_rows = layout["row_official"]
    section_003_row = layout["row_003"]
    various_row = layout["row_various"]
    section_004_row = layout["row_004"]
    attendance_row = layout["row_attendance"]
    total_row = layout["row_total"]

    ws["F10"] = result["option"]["subject"]
    ws["F11"] = pda_input.to_company
    ws["S11"] = pda_input.attention
    ws["F12"] = pda_input.pda_date
    ws["S12"] = pda_input.vessel
    ws["F13"] = float(pda_input.eur_usd)
    ws["F14"] = float(pda_input.usd_try)
    ws["S13"] = pda_input.grt
    ws["S14"] = pda_input.nrt

    def write_amount(row, usd, eur):
        ws[f"Y{row}"] = float(money(usd))
        ws[f"AB{row}"] = float(money(eur))
        ws[f"Y{row}"].number_format = "#,##0.00"
        ws[f"AB{row}"].number_format = "#,##0.00"

    ws["B15"] = "001"
    ws["D15"] = "PILOTAGE EXPENSES"
    ws["Y15"] = "USD"
    ws["AB15"] = "EURO"
    for i, (_, _, label, usd, eur) in enumerate(pilotage_lines):
        row = 16 + i
        ws[f"C{row}"] = f"- {i+1:02d}"
        ws[f"D{row}"] = label
        if label.startswith("Tugboat Escort"):
            ws[f"N{row}"] = "Compulsory"
        write_amount(row, usd, eur)

    ws[f"B{section_002_row}"] = "002"
    ws[f"D{section_002_row}"] = "VARIOUS OFFICIAL FEES"
    ws[f"Y{section_002_row}"] = "USD"
    ws[f"AB{section_002_row}"] = "EURO"
    for i, row in enumerate(official_rows):
        if i < len(official_lines):
            _, _, label, usd, eur = official_lines[i]
            ws[f"C{row}"] = f"- {i+1:02d}"
            ws[f"D{row}"] = label
            write_amount(row, usd, eur)
        else:
            ws[f"C{row}"] = None
            ws[f"D{row}"] = None
            write_amount(row, 0, 0)

    ws[f"B{section_003_row}"] = "003"
    ws[f"D{section_003_row}"] = "VARIOUS EXPENSES"
    ws[f"Y{section_003_row}"] = "USD"
    ws[f"AB{section_003_row}"] = "EURO"
    if various_lines:
        _, _, label, usd, eur = various_lines[0]
        ws[f"C{various_row}"] = "- 01"
        ws[f"D{various_row}"] = label
        write_amount(various_row, usd, eur)

    ws[f"B{section_004_row}"] = "004"
    ws[f"D{section_004_row}"] = "ATTENDANCE FEES"
    ws[f"Y{section_004_row}"] = "USD"
    ws[f"AB{section_004_row}"] = "EURO"
    if attendance_lines:
        _, _, label, usd, eur = attendance_lines[0]
        ws[f"C{attendance_row}"] = "- 01"
        ws[f"D{attendance_row}"] = label
        ws[f"Y{attendance_row}"] = f"=AB{attendance_row}*F13"
        ws[f"AB{attendance_row}"] = float(money(eur))
        ws[f"Y{attendance_row}"].number_format = "#,##0.00"
        ws[f"AB{attendance_row}"].number_format = "#,##0.00"

    ws[f"D{total_row}"] = "TOTAL"
    ws[f"Y{total_row}"] = f"=AB{total_row}*F13"
    ws[f"AB{total_row}"] = f"=SUM(AB16:AE{total_row - 1})"
    ws[f"Y{total_row}"].number_format = "#,##0.00"
    ws[f"AB{total_row}"].number_format = "#,##0.00"

    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except AttributeError:
        pass

    apply_border_fixes(ws)
    ws.oddHeader.center.text = None
    ws.oddFooter.center.text = None
    # The logo/banner are drawn directly onto the exported PDF instead of
    # embedded as Excel floating pictures -- see _overlay_letterhead_images.

    last_row = ws.max_row + 3
    ws.print_area = f"B1:AE{last_row}"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 2
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    # The reference workbook's own XLSX declares 0 side margins, but
    # whatever produced its reference PDF still rendered it with real
    # (asymmetric) margins -- LibreOffice, unlike that renderer, honors a
    # declared 0 literally and prints edge-to-edge, so these values are
    # picked to reproduce the reference PDF's actual measured margins
    # (~35.5pt/0.49in left, ~60.2pt/0.84in right) rather than the XLSX's
    # own (misleading, for our pipeline) 0/0 attribute values.
    ws.page_margins.left = 0.49
    ws.page_margins.right = 0.84
    # A top margin nudges the whole table down, without touching the
    # header graphic (drawn at a fixed position on the final PDF,
    # independent of this) -- keeps clearance between the two even when a
    # server's font metrics render the table a touch taller/higher than on
    # this dev machine. 0.1in only left ~7pt of clearance locally, which
    # was tight enough to visibly collide on production.
    ws.page_margins.top = 0.3

    wb.save(output_xlsx_path)
    # The PDF's page 1 is everything up to (and including) the page-1
    # footer banner, right before the "006 EXPENSES ANALYSIS" text starts.
    page_break_info = {"split_row": layout["row_006"]}
    return output_xlsx_path, page_break_info


def _export_range_to_single_page_pdf(xlsx_path, first_row, last_row, out_dir, tag):
    """Render just rows [first_row, last_row] of the PDA sheet as its own
    single fitted page, by pointing a scratch copy's print area at that
    range only. Returns the resulting 1-page PDF path."""
    import shutil
    out_dir = Path(out_dir)
    scratch_xlsx = out_dir / f"_scratch_{tag}.xlsx"
    shutil.copyfile(xlsx_path, scratch_xlsx)

    wb = load_workbook(scratch_xlsx)
    ws = wb.worksheets[0]
    ws.print_area = f"B{first_row}:AE{last_row}"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.49
    ws.page_margins.right = 0.84
    ws.page_margins.top = 0.3
    wb.save(scratch_xlsx)

    result = run_soffice(
        ["--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(scratch_xlsx)],
        capture_output=True,
        text=True,
        timeout=120,
    )
    if result.returncode != 0:
        raise RuntimeError(result.stderr or result.stdout or "PDF export basarisiz oldu.")
    part_pdf = out_dir / f"_scratch_{tag}.pdf"
    if not part_pdf.exists():
        raise RuntimeError("PDF dosyasi olusturulamadi.")
    return part_pdf, scratch_xlsx


def export_xlsx_to_pdf(xlsx_path, pdf_dir, page_break_info=None):
    xlsx_path = Path(xlsx_path)
    pdf_dir = Path(pdf_dir)
    final_pdf_path = pdf_dir / (xlsx_path.stem + ".pdf")

    if not page_break_info:
        result = run_soffice(
            ["--headless", "--convert-to", "pdf", "--outdir", str(pdf_dir), str(xlsx_path)],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if result.returncode != 0:
            raise RuntimeError(result.stderr or result.stdout or "PDF export basarisiz oldu.")
        if not final_pdf_path.exists():
            raise RuntimeError("PDF dosyasi olusturulamadi.")
        return final_pdf_path

    from pypdf import PdfReader, PdfWriter

    split_row = page_break_info["split_row"]
    scratch_files = []
    try:
        part1_pdf, s1 = _export_range_to_single_page_pdf(xlsx_path, 1, split_row - 1, pdf_dir, "p1")
        scratch_files += [part1_pdf, s1]
        _overlay_letterhead_images(part1_pdf)

        writer = PdfWriter()
        reader = PdfReader(str(part1_pdf))
        for page in reader.pages:
            writer.add_page(page)
        # Page 2 is always the same fixed reference page (fees breakdown +
        # bank details) -- append it as-is instead of regenerating it from
        # the workbook every time.
        static_reader = PdfReader(str(STATIC_PAGE2_PATH))
        for page in static_reader.pages:
            writer.add_page(page)
        with open(final_pdf_path, "wb") as f:
            writer.write(f)
    finally:
        for f in scratch_files:
            try:
                Path(f).unlink(missing_ok=True)
            except Exception:
                pass

    if not final_pdf_path.exists():
        raise RuntimeError("PDF dosyasi olusturulamadi.")
    return final_pdf_path


def create_outputs_from_values(values, tariff, output_dir, base_name):
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    pda_input, result = calculate_from_values(values, tariff)
    xlsx_path = output_dir / f"{base_name}.xlsx"
    xlsx_path, page_break_info = write_template_pda_xlsx(pda_input, result, xlsx_path)
    pdf_path = export_xlsx_to_pdf(xlsx_path, output_dir, page_break_info)
    return xlsx_path, pdf_path, result
