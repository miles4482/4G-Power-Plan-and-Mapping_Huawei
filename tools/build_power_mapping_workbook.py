#!/usr/bin/env python3
"""Build Huawei_LTE_Power_Mapping.xlsx.

Maps Huawei LTE power parameters (ReferenceSignalPwr, PaPcOff, Pb, bandwidth,
TX channels, CRS ports) to PA power per TX port and back, and budgets a shared
GSM+LTE (GL) PA port when GSM TRXs are added or removed.

Every result in the workbook is a live Excel formula. When LibreOffice is
installed the workbook is recalculated once so that the saved file also carries
the calculated values (for viewers that do not recalculate).
"""

from __future__ import annotations

import argparse
import shutil
import subprocess
import tempfile
from collections import Counter
from datetime import date
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

ROOT = Path(__file__).resolve().parents[1]

# Always ship a versioned workbook name. Bump WORKBOOK_VERSION on every release.
WORKBOOK_VERSION = "1.4.0"
WORKBOOK_DATE = date.today().isoformat()
OUT = ROOT / f"Huawei_LTE_Power_Mapping_v{WORKBOOK_VERSION}.xlsx"
OUT_LATEST = ROOT / "Huawei_LTE_Power_Mapping.xlsx"
DUMPS = [ROOT / "ConfigurationData_1.xlsb", ROOT / "ConfigurationData_2.xlsb"]

# Network practice (from dumps + operator): RRU 40 W/port; typical LTE 20 W/PA (2T → 40 W cell).
RRU_PORT_W_DEFAULT = 40
LTE_W_PER_PA_TYPICAL = 20

CHANGELOG = [
    (
        "1.4.0",
        WORKBOOK_DATE,
        "AI decision engine: when LTE must reduce, first check Pa/Pb scope with RS unchanged; "
        "apply Pa/Pb if in scope; only then fall back to RS change.",
    ),
    (
        "1.3.0",
        "2026-12-01",
        "GL_Adjust: only GSM Power is the user input. Current LTE Tx is calculated from already-given "
        "BW / Tx / Pa / Pb / RS; new LTE = current − GSM. Tx mode kept.",
    ),
    (
        "1.2.0",
        "2026-11-30",
        "Network practice: RRU 40 W/port, typical LTE 20 W/PA (2T=40 W). Dump-backed Cell_Power / "
        "GL_Adjust examples (typical + exceptional ~40 W/PA). Defaults and Guide updated.",
    ),
    (
        "1.1.0",
        "2026-11-30",
        "Add GL_Adjust: LTE-only → GL. Critical inputs are GSM Power (W) and RRU Power (W = current "
        "full LTE Tx). Keeps Tx mode; outputs new LTE power, RS, Pa/Pb and MML.",
    ),
    (
        "1.0.0",
        "2026-11-30",
        "Initial expertise-based mapping: Cell_Power, Power_Mapping, RS_Matrix, "
        "GL_TRX_Addition, Network_Configs, Self_Check (ALL PASS).",
    ),
]

BW_TABLE = [
    (1.4, "CELL_BW_N6", 6),
    (3, "CELL_BW_N15", 15),
    (5, "CELL_BW_N25", 25),
    (10, "CELL_BW_N50", 50),
    (15, "CELL_BW_N75", 75),
    (20, "CELL_BW_N100", 100),
]
# 3GPP TS 36.213 Table 5.2-1: rhoB/rhoA for Pb = 0..3
PB_TABLE = [(0, 1.0, 1.25), (1, 0.8, 1.0), (2, 0.6, 0.75), (3, 0.4, 0.5)]
PA_TABLE = [
    ("DB_6_P_A", -6),
    ("DB_4DOT77_P_A", -4.77),
    ("DB_3_P_A", -3),
    ("DB_1DOT77_P_A", -1.77),
    ("DB0_P_A", 0),
    ("DB1_P_A", 1),
    ("DB2_P_A", 2),
    ("DB3_P_A", 3),
]
# For each Pa, the lowest Pb at which the CRS symbol does not exceed the data
# symbol. Ascending Pa so that MATCH(...,1) finds the highest Pa that fits.
LADDER = [
    (-6, "DB_6_P_A", 3, "Balanced"),
    (-4.77, "DB_4DOT77_P_A", 2, "Balanced"),
    (-3, "DB_3_P_A", 1, "Balanced"),
    (-1.77, "DB_1DOT77_P_A", 1, "Type A-limited"),
    (0, "DB0_P_A", 0, "Balanced"),
    (1, "DB1_P_A", 0, "Type A-limited"),
    (2, "DB2_P_A", 0, "Type A-limited"),
    (3, "DB3_P_A", 0, "Type A-limited"),
]
RRU_CLASSES = [
    ("2x40W", 2, 40, "YOUR NETWORK default — 40 W/port; typical LTE 20 W/PA (2T cell = 40 W)"),
    ("4x40W", 4, 40, "YOUR NETWORK — 40 W/port; typical LTE 20 W/PA (4T cell = 80 W)"),
    ("1x40W", 1, 40, "YOUR NETWORK — 40 W/port; typical LTE 20 W/PA on 1T"),
    ("2x60W", 2, 60, "Generic class"),
    ("2x80W", 2, 80, "Generic class"),
    ("4x60W", 4, 60, "Generic class"),
    ("4x80W", 4, 80, "Generic class"),
    ("1x60W", 1, 60, "Generic class"),
    ("1x80W", 1, 80, "Generic class"),
]
RRU_ROWS = 40

CELL_ROWS = 1000
GL_ROWS = 300

C_INPUT = "#DDEBF7"
C_NORM = "#F2F2F2"
C_CALC = "#FFF9E5"
C_OUT = "#E2EFDA"
C_HEAD = "#1F4E79"

BLOCK = [
    # key, header, number format, width, group
    ("nrb", "N_RB", "0", 7, "norm"),
    ("ntx", "TX\nchannels", "0", 9, "norm"),
    ("crs", "CRS ports\nused", "0", 9, "norm"),
    ("pa", "Pa\n(dB)", "0.00", 7, "norm"),
    ("pb", "Pb", "0", 5, "norm"),
    ("rs", "RS\n(dBm)", "0.0", 7, "norm"),
    ("chk", "Input\ncheck", None, 12, "norm"),
    ("rhoa", "ρA", "0.0000", 8, "calc"),
    ("ratio", "ρB/ρA", "0.00", 7, "calc"),
    ("rhob", "ρB", "0.0000", 8, "calc"),
    ("eprea", "PDSCH EPRE\nType A (dBm)", "0.00", 12, "calc"),
    ("epreb", "PDSCH EPRE\nType B (dBm)", "0.00", 12, "calc"),
    ("pA", "Type A symbol\nper PA (W)", "0.00", 13, "calc"),
    ("pB", "Type B symbol\nper PA (W)", "0.00", 13, "calc"),
    ("lim", "Limiting\nsymbol", None, 10, "calc"),
    ("ppa", "POWER PER PA /\nTX PORT (W)", "0.00", 15, "out"),
    ("ppadbm", "Power per PA\n(dBm)", "0.00", 12, "out"),
    ("tot", "CELL TOTAL\nPOWER (W)", "0.00", 13, "out"),
    ("totdbm", "Cell total\n(dBm)", "0.00", 10, "out"),
    ("pair", "Pa/Pb\npairing", None, 18, "out"),
    ("rslog", "RS per logical\nCRS port (dBm)", "0.0", 14, "out"),
]


def block_formula(key: str, c: dict, r: int) -> str:
    """Excel formula for one power-block column. `c` maps keys to column letters."""

    def x(k):
        return f"${c[k]}{r}"

    ok = f'{x("chk")}="OK"'
    n_b = f'IF({x("crs")}=1,10,8)'
    f = {
        "nrb": (
            f'=IF({x("bw")}="","",IFERROR(INDEX(BW_NRB,MATCH(VALUE({x("bw")}),BW_MHZ,0)),'
            f'IFERROR(INDEX(BW_NRB,MATCH({x("bw")},BW_ENUM,0)),"BW?")))'
        ),
        "ntx": (
            f'=IF({x("tx")}="","",IFERROR(VALUE({x("tx")}),'
            f'IFERROR(VALUE(LEFT({x("tx")},FIND("T",UPPER({x("tx")}))-1)),"Tx?")))'
        ),
        "crs": (
            f'=IF(ISNUMBER({x("ntx")}),MIN({x("ntx")},IF({x("crsin")}="",2,'
            f'IFERROR(VALUE({x("crsin")}),IFERROR(VALUE(RIGHT({x("crsin")},1)),2)))),"")'
        ),
        "pa": (
            f'=IF({x("pain")}="","",IFERROR(VALUE({x("pain")}),'
            f'IFERROR(INDEX(PA_DB,MATCH({x("pain")},PA_ENUM,0)),"Pa?")))'
        ),
        "pb": (
            f'=IF({x("pbin")}="","",IFERROR(IF(ISNUMBER(MATCH(VALUE({x("pbin")}),PB_INDEX,0)),'
            f'VALUE({x("pbin")}),"Pb?"),"Pb?"))'
        ),
        "rs": f'=IF({x("rsin")}="","",IFERROR(VALUE({x("rsin")})/10,"RS?"))',
        "chk": (
            f'=IF(AND({x("bw")}="",{x("tx")}="",{x("pain")}="",{x("pbin")}="",{x("rsin")}=""),"",'
            f'IF(AND(ISNUMBER({x("nrb")}),ISNUMBER({x("ntx")}),ISNUMBER({x("pa")}),'
            f'ISNUMBER({x("pb")}),ISNUMBER({x("rs")})),"OK","Check inputs"))'
        ),
        "rhoa": f'=IF({ok},10^({x("pa")}/10),"")',
        "ratio": (
            f'=IF({ok},IF({x("crs")}=1,INDEX(PB_RATIO_1P,{x("pb")}+1),'
            f'INDEX(PB_RATIO_2P,{x("pb")}+1)),"")'
        ),
        "rhob": f'=IF({ok},{x("rhoa")}*{x("ratio")},"")',
        "eprea": f'=IF({ok},{x("rs")}+{x("pa")},"")',
        "epreb": f'=IF({ok},{x("rs")}+10*LOG10({x("rhob")}),"")',
        "pA": f'=IF({ok},10^(({x("rs")}-30)/10)*12*{x("nrb")}*{x("rhoa")},"")',
        "pB": f'=IF({ok},10^(({x("rs")}-30)/10)*{x("nrb")}*(2+{n_b}*{x("rhob")}),"")',
        "lim": (
            f'=IF({ok},IF(ABS({x("pA")}-{x("pB")})<=0.005*MAX({x("pA")},{x("pB")}),"A = B",'
            f'IF({x("pA")}>{x("pB")},"Type A","Type B")),"")'
        ),
        "ppa": f'=IF({ok},MAX({x("pA")},{x("pB")}),"")',
        "ppadbm": f'=IF({ok},10*LOG10({x("ppa")}*1000),"")',
        "tot": f'=IF({ok},{x("ppa")}*{x("ntx")},"")',
        "totdbm": f'=IF({ok},10*LOG10({x("tot")}*1000),"")',
        "pair": (
            f'=IF({ok},IF({x("lim")}="A = B","Balanced",{x("lim")}&" +"&'
            f'TEXT(ABS(10*LOG10({x("pA")}/{x("pB")})),"0.00")&" dB"),"")'
        ),
        "rslog": f'=IF({ok},{x("rs")}+10*LOG10({x("ntx")}/{x("crs")}),"")',
    }
    return f[key]


def load_network_configs():
    """Distinct (band, duplex, BW, TxRx, CRS, Pa, Pb, RS) combinations in the dumps."""
    dumps = [d for d in DUMPS if d.exists()]
    if not dumps:
        return []
    from pyxlsb import open_workbook

    counter = Counter()
    for path in dumps:
        with open_workbook(str(path)) as wb:
            sheets = {}
            for name in wb.sheets:
                with wb.get_sheet(name) as s:
                    rows = [[c.v for c in row] for row in s.rows()]
                sheets[name.upper()] = (rows[0], rows[1:])
        ch, cell = sheets["CELL"]
        ph, pd = sheets["PDSCHCFG"]
        ah, pa = sheets["CELLDLPCPDSCHPA"]
        ci = {n: i for i, n in enumerate(ch)}
        pi = {n: i for i, n in enumerate(ph)}
        ai = {n: i for i, n in enumerate(ah)}
        pd_map = {(r[pi["*eNodeB Name"]], str(r[pi["*Local cell ID"]])): r for r in pd}
        pa_map = {(r[ai["*eNodeB Name"]], str(r[ai["*Local cell ID"]])): r for r in pa}
        for r in cell:
            key = (r[ci["*eNodeB Name"]], str(r[ci["*Local Cell ID"]]))
            if key not in pd_map or key not in pa_map:
                continue
            counter[
                (
                    int(float(r[ci["Frequency band"]])),
                    str(r[ci["*Cell FDD TDD indication"]]).replace("CELL_", ""),
                    r[ci["Downlink bandwidth"]],
                    r[ci["*Cell transmission and reception mode"]],
                    r[ci["CRS Port Number"]],
                    pa_map[key][ai["PA for even power distribution(dB)"]],
                    int(float(pd_map[key][pi["PB"]])),
                    float(pd_map[key][pi["Reference signal power(0.1dBm)"]]),
                )
            ] += 1
    return sorted(counter.items(), key=lambda kv: (-kv[1], kv[0]))


class Book:
    def __init__(self, path: Path, cache: dict | None):
        self.wb = xlsxwriter.Workbook(str(path))
        self.cache = cache or {}
        self._fmt = {}

    def fmt(self, **props):
        key = tuple(sorted(props.items()))
        if key not in self._fmt:
            self._fmt[key] = self.wb.add_format(props)
        return self._fmt[key]

    def cell(self, bg=None, num=None, bold=False, align="center", color=None, wrap=False):
        props = {"border": 1, "border_color": "#BFBFBF", "align": align, "valign": "vcenter"}
        if bg:
            props["bg_color"] = bg
        if num:
            props["num_format"] = num
        if bold:
            props["bold"] = True
        if color:
            props["font_color"] = color
        if wrap:
            props["text_wrap"] = True
        return self.fmt(**props)

    def head(self, bg=C_HEAD, color="white"):
        return self.fmt(
            bold=True, bg_color=bg, font_color=color, border=1, border_color="#7F7F7F",
            align="center", valign="vcenter", text_wrap=True,
        )

    def f(self, ws, ref: str, formula: str, fmt=None):
        cached = self.cache.get(f"{ws.get_name()}!{ref}")
        if cached is None:
            ws.write_formula(ref, formula, fmt)
        else:
            ws.write_formula(ref, formula, fmt, cached)


GROUP_BG = {"norm": C_NORM, "calc": C_CALC, "out": C_OUT}
GROUP_HEAD = {"norm": "#7F7F7F", "calc": "#BF8F00", "out": "#548235"}


def write_block_headers(b: Book, ws, cols: dict, head_row: int, group_row: int):
    """Column headers and group banners for the power block."""
    spans = {}
    for key, header, _num, width, group in BLOCK:
        letter = cols[key]
        ws.set_column(f"{letter}:{letter}", width)
        ws.write(f"{letter}{head_row}", header, b.head(GROUP_HEAD[group]))
        spans.setdefault(group, []).append(letter)
    titles = {
        "norm": "Normalised inputs",
        "calc": "Formula (per PA / TX channel)",
        "out": "Output",
    }
    for group, letters in spans.items():
        ws.merge_range(
            f"{letters[0]}{group_row}:{letters[-1]}{group_row}", titles[group],
            b.head(GROUP_HEAD[group]),
        )


def write_block_row(b: Book, ws, cols: dict, r: int):
    for key, _header, num, _width, group in BLOCK:
        bold = key in ("ppa", "tot")
        ws_fmt = b.cell(bg=GROUP_BG[group], num=num, bold=bold)
        b.f(ws, f"{cols[key]}{r}", block_formula(key, cols, r), ws_fmt)


def block_cols(first_col: int, inputs: dict) -> dict:
    cols = dict(inputs)
    for i, (key, *_rest) in enumerate(BLOCK):
        cols[key] = xl_col_to_name(first_col + i)
    return cols


# --------------------------------------------------------------------------- #
# Lookup
# --------------------------------------------------------------------------- #
def sheet_lookup(b: Book):
    ws = b.wb.add_worksheet("Lookup")
    ws.set_tab_color("#7F7F7F")
    title = b.fmt(bold=True, font_size=14, font_color=C_HEAD)
    sub = b.fmt(bold=True, font_color=C_HEAD)
    ws.write("A1", "Lookup tables (used by every sheet - edit with care)", title)
    for col, w in zip("ABCDEFGHIJKLMNOPQ", [20, 16, 16, 34, 8, 16, 18, 3, 18, 9, 9, 3, 9, 18, 6, 16, 16]):
        ws.set_column(f"{col}:{col}", w)

    ws.write("A3", "Bandwidth", sub)
    for col, text in zip("ABC", ["Bandwidth (MHz)", "CME value", "N_RB"]):
        ws.write(f"{col}4", text, b.head())
    for i, (mhz, enum, nrb) in enumerate(BW_TABLE):
        r = 5 + i
        ws.write_number(f"A{r}", mhz, b.cell())
        ws.write_string(f"B{r}", enum, b.cell())
        ws.write_number(f"C{r}", nrb, b.cell())

    ws.write("E3", "Pb → ρB/ρA (3GPP TS 36.213 Table 5.2-1)", sub)
    for col, text in zip("EFG", ["Pb", "1 CRS port", "2 or 4 CRS ports"]):
        ws.write(f"{col}4", text, b.head())
    for i, (pb, one, two) in enumerate(PB_TABLE):
        r = 5 + i
        ws.write_number(f"E{r}", pb, b.cell())
        ws.write_number(f"F{r}", one, b.cell(num="0.00"))
        ws.write_number(f"G{r}", two, b.cell(num="0.00"))

    ws.write("I3", "PaPcOff → Pa", sub)
    for col, text in zip("IJK", ["CME value", "Pa (dB)", "ρA"]):
        ws.write(f"{col}4", text, b.head())
    for i, (enum, db) in enumerate(PA_TABLE):
        r = 5 + i
        ws.write_string(f"I{r}", enum, b.cell())
        ws.write_number(f"J{r}", db, b.cell(num="0.00"))
        b.f(ws, f"K{r}", f"=10^(J{r}/10)", b.cell(num="0.0000"))

    ws.write("M3", "Efficient Pa/Pb ladder (lowest Pb whose CRS symbol does not exceed the data symbol)", sub)
    for col, text in zip("MNOPQ", ["Pa (dB)", "PaPcOff", "Pb", "RE-equiv. per RB", "Symbol balance"]):
        ws.write(f"{col}4", text, b.head())
    for i, (db, enum, pb, note) in enumerate(LADDER):
        r = 5 + i
        ws.write_number(f"M{r}", db, b.cell(num="0.00"))
        ws.write_string(f"N{r}", enum, b.cell())
        ws.write_number(f"O{r}", pb, b.cell())
        b.f(
            ws, f"P{r}",
            f"=MAX(12*10^(M{r}/10),2+8*10^(M{r}/10)*INDEX(PB_RATIO_2P,O{r}+1))",
            b.cell(num="0.000"),
        )
        ws.write_string(f"Q{r}", note, b.cell())

    ws.write("A15", "RRU catalogue - rated output power per TX port (YOUR NETWORK default = 40 W/port)", sub)
    ws.write(
        "A16",
        "2x40W / 4x40W listed first. Typical LTE uses 20 W/PA on these ports. Add exact Huawei model names for your band variant.",
        b.fmt(italic=True, font_color="#595959"),
    )
    for col, text in zip("ABCD", ["RRU model / class", "TX ports", "Rated W per TX port", "Notes"]):
        ws.write(f"{col}17", text, b.head())
    for i in range(RRU_ROWS):
        r = 18 + i
        if i < len(RRU_CLASSES):
            model, ports, watts, note = RRU_CLASSES[i]
            ws.write_string(f"A{r}", model, b.cell(bg=C_INPUT))
            ws.write_number(f"B{r}", ports, b.cell(bg=C_INPUT))
            ws.write_number(f"C{r}", watts, b.cell(bg=C_INPUT))
            ws.write_string(f"D{r}", note, b.cell(bg=C_INPUT, align="left"))
        else:
            for col in "ABCD":
                ws.write_blank(f"{col}{r}", None, b.cell(bg=C_INPUT))

    ws.write("F15", "Converters", sub)
    ws.write("F17", "dBm", b.head())
    ws.write("G17", "W", b.head())
    ws.write_number("F18", 43, b.cell(bg=C_INPUT, num="0.0"))
    b.f(ws, "G18", "=10^((F18-30)/10)", b.cell(bg=C_OUT, num="0.00"))
    ws.write("F20", "W", b.head())
    ws.write("G20", "dBm", b.head())
    ws.write_number("F21", 20, b.cell(bg=C_INPUT, num="0.0"))
    b.f(ws, "G21", "=10*LOG10(F21*1000)", b.cell(bg=C_OUT, num="0.00"))
    ws.write("F23", "GSM TRX power from static power level", sub)
    ws.write("F24", "Max TRX power (W)", b.head())
    ws.write("G24", "Power level (2 dB per step)", b.head())
    ws.write("I24", "TRX power (W)", b.head())
    ws.write_number("F25", 20, b.cell(bg=C_INPUT, num="0.0"))
    ws.write_number("G25", 0, b.cell(bg=C_INPUT))
    b.f(ws, "I25", "=F25*10^(-2*G25/10)", b.cell(bg=C_OUT, num="0.00"))
    ws.write(
        "F26",
        "Check the 2 dB step and the power type against GTRXDEV (POWT / POWL) for your BSC release.",
        b.fmt(italic=True, font_color="#595959"),
    )

    names = {
        "BW_MHZ": "$A$5:$A$10",
        "BW_ENUM": "$B$5:$B$10",
        "BW_NRB": "$C$5:$C$10",
        "PB_INDEX": "$E$5:$E$8",
        "PB_RATIO_1P": "$F$5:$F$8",
        "PB_RATIO_2P": "$G$5:$G$8",
        "PA_ENUM": "$I$5:$I$12",
        "PA_DB": "$J$5:$J$12",
        "LAD_PA": "$M$5:$M$12",
        "LAD_ENUM": "$N$5:$N$12",
        "LAD_PB": "$O$5:$O$12",
        "RRU_MODEL": f"$A$18:$A${17 + RRU_ROWS}",
        "RRU_PORT_W": f"$C$18:$C${17 + RRU_ROWS}",
    }
    for name, rng in names.items():
        b.wb.define_name(name, f"=Lookup!{rng}")


# --------------------------------------------------------------------------- #
# Guide
# --------------------------------------------------------------------------- #
GUIDE = [
    ("title", "Huawei LTE power mapping: RS / Pa / Pb ↔ PA power, and GSM+LTE (GL) port budget"),
    ("h", "Version"),
    ("kv", "Workbook version", "__VERSION__"),
    ("kv", "Build date", "__DATE__"),
    ("kv", "File name", "__FILENAME__"),
    ("kv", "Rule", "Always use the versioned file (…_vX.Y.Z.xlsx). Do not edit an unversioned copy for production changes."),
    ("h", "Your network practice (defaults in this workbook)"),
    ("kv", "RRU rated power", "40 W per TX port (2x40W / 4x40W classes in Lookup)."),
    ("kv", "Typical LTE power", "20 W per PA for one LTE cell. 2T → 2×20 = 40 W cell total. 4T → 4×20 = 80 W."),
    ("kv", "Exceptional cases", "Some dump cells use ~40 W/PA (full port). Examples are marked Exceptional in Cell_Power / GL_Adjust."),
    ("h", "Your target workflow (start here: GL_Adjust)"),
    ("p", "LTE-only cell today. You enable GL and assign GSM TRX power. You only enter GSM Power; current LTE Tx is calculated from the cell’s already-given BW / Tx / Pa / Pb / RS. Tx mode stays the same."),
    ("kv", "Only input — GSM Power (W)", "Power you will assign to GSM after GL."),
    ("kv", "Already given", "Bandwidth, TxRxMode, CRS, Pa, Pb, ReferenceSignalPwr — used to calculate current LTE power."),
    ("kv", "Result", "Current LTE (from params) − GSM Power = new LTE power. AI then chooses Pa/Pb or RS."),
    ("h", "AI decision policy (mandatory order)"),
    ("p", "When new LTE power is lower than today’s Tx, do NOT jump to RS. The engine evaluates scope in this order:"),
    ("kv", "STEP 1 — Pa/Pb (RS unchanged)", "Check if a lower efficient Pa/Pb ladder step fits the new LTE W/PA at the SAME ReferenceSignalPwr. If yes → change Pa & Pb only (protects RSRP)."),
    ("kv", "STEP 2 — RS (only if STEP 1 impossible)", "If no lower Pa/Pb fits (already at ladder bottom, or still over budget) → lower ReferenceSignalPwr, keep current Pa/Pb."),
    ("kv", "No change", "If current RS/Pa/Pb already fit the new LTE budget → do nothing."),
    ("h", "What this workbook answers"),
    ("p", "1. LTE-only → GL: enter GSM Power only → AI decides Pa/Pb first, else RS (GL_Adjust)."),
    ("p", "2. How much PA power does an LTE cell use with its present ReferenceSignalPwr, Pa and Pb?  (Cell_Power)"),
    ("p", "3. For a given LTE power per PA port, which RS / Pa / Pb values can be configured?  (Power_Mapping, RS_Matrix)"),
    ("p", "4. Detailed per-port GSM TRX count budget (GL_TRX_Addition)."),
    ("h", "Sheets"),
    ("kv", "GL_Adjust", "PRIMARY. GSM Power only. AI: Pa/Pb scope first (RS fixed), else RS. Dump-backed examples."),
    ("kv", "Cell_Power", "Forward calculation. First rows are real cells from your ConfigurationData dumps (typical 20 W/PA + exceptional ~40 W/PA)."),
    ("kv", "Power_Mapping", "Inverse calculation: enter LTE W per PA port (default 20), bandwidth and TX mode; get RS for every Pa/Pb."),
    ("kv", "RS_Matrix", "Ready table: RS power by PA power and bandwidth for the eight efficient Pa/Pb pairs."),
    ("kv", "GL_TRX_Addition", "Detailed per-port budget (default rated 40 W/port) when you know TRX count and TRX watts."),
    ("kv", "Network_Configs", "Every distinct parameter combination in your two configuration dumps with its cell count and calculated power."),
    ("kv", "Self_Check", "Reference cases with expected results. All rows must show PASS."),
    ("kv", "Lookup", "Bandwidth, Pb and Pa tables, the Pa/Pb ladder, your RRU catalogue (40 W/port first) and unit converters."),
    ("h", "Colours"),
    ("kv", "Blue cells", "Inputs. Type or paste here."),
    ("kv", "Grey cells", "Inputs converted to numbers. 'Check inputs' means a value was not recognised."),
    ("kv", "Yellow cells", "Intermediate formula results."),
    ("kv", "Green cells", "Results."),
    ("h", "Parameters used"),
    ("kv", "PDSCHCfg.ReferenceSignalPwr", "Unit 0.1 dBm (182 = 18.2 dBm). Power of one CRS resource element on one physical TX channel."),
    ("kv", "CellDlpcPdschPa.PaPcOff", "Pa in dB. ρA = 10^(Pa/10) is the PDSCH-to-RS power ratio in symbols without CRS (Type A)."),
    ("kv", "PDSCHCfg.Pb", "Index 0-3. Gives ρB/ρA, the PDSCH power ratio in symbols with CRS (Type B) relative to Type A."),
    ("kv", "Cell.DlBandWidth", "Gives N_RB (6, 15, 25, 50, 75, 100)."),
    ("kv", "Cell.TxRxMode", "Number of physical TX channels (1T, 2T, 4T, 8T, 32T, 64T)."),
    ("kv", "Cell.CrsPortNum", "Number of CRS ports (1, 2 or 4). Selects the ρB/ρA column. Limited to the number of TX channels."),
    ("h", "The model"),
    ("kv", "Type A symbol (no CRS)", "P_A = RS × 12 × N_RB × ρA.  All 12 subcarriers of each RB carry PDSCH."),
    ("kv", "Type B symbol (with CRS)", "P_B = RS × N_RB × (2 + n × ρB).  Per RB the TX channel sends 2 CRS REs and n PDSCH REs: n = 8 with 2 or 4 CRS ports (the other port's 2 CRS REs are muted), n = 10 with 1 CRS port."),
    ("kv", "Power per PA / TX port", "P_PA = MAX(P_A, P_B).  Compare with RRU rating per port (40 W) and your target (typically 20 W)."),
    ("kv", "Cell total power", "P_PA × number of TX channels. Typical 2T = 40 W; exceptional full-port 2T = 80 W."),
    ("kv", "Inverse", "RS_max (dBm) = 10·log10( P_PA in mW ÷ ( N_RB × MAX(12·ρA, 2 + n·ρB) ) ), then rounded DOWN to 0.1 dB so the PA budget is never exceeded."),
    ("kv", "Huawei rule of thumb", "For the balanced pairs (Pa 0/Pb 0, −3/1, −4.77/2, −6/3) the model reduces to RS = P_PA(dBm) − 10·log10(12·N_RB) + 10·log10(1 + Pb)."),
    ("kv", "RS per logical CRS port", "RS + 10·log10(TX channels ÷ CRS ports). Comparable across 2T, 4T and massive MIMO cells; this is the level the UE measures as RSRP reference."),
    ("h", "The efficient Pa/Pb ladder"),
    ("p", "A PA must be sized for the stronger of the two symbol types. A pair is efficient when the CRS symbol does not need more power than the data symbol. For each Pa the lowest such Pb is: 3/0, 2/0, 1/0, 0/0, −1.77/1, −3/1, −4.77/2, −6/3."),
    ("p", "At the same PA power, Pa −3 / Pb 1 gives 3 dB more RS power than Pa 0 / Pb 0 with the same PDSCH power per RE. So when LTE power has to come down, lowering Pa while keeping RS protects RSRP coverage; lowering RS shrinks coverage and data power together."),
    ("h", "GL port budget"),
    ("p", "The limit applies to each PA port, not to the RRU total:   LTE W per PA + GSM W on that port + other carriers on that port + margin ≤ rated W per port (40 W)."),
    ("p", "GSM TRXs are counted on the busiest port: ROUNDUP(TRX count ÷ ports carrying GSM). If a TRX transmits on both ports (transmit diversity, PBT), enter 1 port and the TRX power per port."),
    ("p", "AI policy: STEP 1 = Option B (keep RS, lower Pa/Pb) when a ladder step is in scope. STEP 2 = Option A (lower RS, keep Pa/Pb) only when Pa/Pb cannot absorb the cut. The sheet’s AI Decision / preferred MML always follows this order."),
    ("h", "Checked against your network"),
    ("p", "__NETWORK__"),
    ("h", "Not modelled - check these before applying a change"),
    ("p", "1. RRU rating is your input. Default here is 40 W/port. Confirm from the Huawei hardware description of the exact RRU model and band."),
    ("p", "2. GSM TRX power per port and the TRX-to-port allocation are your inputs. They are not in the LTE dumps."),
    ("p", "3. Features that change the budget are assumed off: GSM/LTE dynamic power sharing, PDSCH power boosting, CRS power boosting or reduction, cell power limit, per-antenna TX power offsets. They are at default in both dumps."),
    ("p", "4. Customised or compact bandwidth uses fewer RBs than the standard value, so the result is conservative for those cells (10 cells in the dumps)."),
    ("p", "5. Power is at the RRU antenna connector. Feeder, combiner and TMA losses are outside the PA budget."),
    ("p", "6. A change of RS power changes RSRP, so check handover, reselection and coverage thresholds. A change of Pb is broadcast in SIB2. Confirm on your release whether MOD PDSCHCFG resets the cell and plan the window accordingly."),
    ("p", "7. The MML text is generated from the sheet values. Review it against your CME before running it."),
]


def _guide_text(text: str, network_note: str, filename: str) -> str:
    return (
        text.replace("__NETWORK__", network_note)
        .replace("__VERSION__", WORKBOOK_VERSION)
        .replace("__DATE__", WORKBOOK_DATE)
        .replace("__FILENAME__", filename)
    )


def stamp_version(b: Book, ws, cell: str = "Z1") -> None:
    """Put a visible version stamp on every sheet."""
    ws.write(
        cell,
        f"v{WORKBOOK_VERSION} | {WORKBOOK_DATE}",
        b.fmt(bold=True, font_color="#595959", align="right"),
    )


def sheet_version(b: Book, filename: str) -> None:
    ws = b.wb.add_worksheet("Version")
    ws.set_tab_color("#595959")
    ws.set_column("A:A", 14)
    ws.set_column("B:B", 14)
    ws.set_column("C:C", 100)
    title = b.fmt(bold=True, font_size=14, font_color=C_HEAD)
    ws.write("A1", "Workbook version history", title)
    ws.write("A3", "Current version", b.fmt(bold=True))
    ws.write("B3", WORKBOOK_VERSION, b.cell(bg=C_OUT, bold=True))
    ws.write("A4", "Build date", b.fmt(bold=True))
    ws.write("B4", WORKBOOK_DATE, b.cell(bg=C_OUT))
    ws.write("A5", "File name", b.fmt(bold=True))
    ws.write("B5", filename, b.cell(bg=C_OUT, align="left"))
    ws.write("A7", "Version", b.head())
    ws.write("B7", "Date", b.head())
    ws.write("C7", "Changes", b.head())
    for i, (ver, day, notes) in enumerate(CHANGELOG):
        r = 8 + i
        ws.write(f"A{r}", ver, b.cell())
        ws.write(f"B{r}", day, b.cell())
        ws.write(f"C{r}", notes, b.cell(align="left"))
    stamp_version(b, ws, "E1")


def sheet_guide(b: Book, network_note: str, filename: str):
    ws = b.wb.add_worksheet("Guide")
    ws.set_tab_color(C_HEAD)
    ws.hide_gridlines(2)
    ws.set_column("A:A", 30)
    ws.set_column("B:B", 125)
    title = b.fmt(bold=True, font_size=15, font_color=C_HEAD)
    h = b.fmt(bold=True, font_size=12, font_color="white", bg_color=C_HEAD, valign="vcenter")
    key = b.fmt(bold=True, valign="top", text_wrap=True)
    txt = b.fmt(valign="top", text_wrap=True)
    r = 0
    for item in GUIDE:
        kind = item[0]
        if kind == "title":
            ws.merge_range(r, 0, r, 1, f"{item[1]}  |  v{WORKBOOK_VERSION}", title)
            ws.set_row(r, 26)
            r += 2
        elif kind == "h":
            r += 1 if r > 2 else 0
            ws.merge_range(r, 0, r, 1, item[1], h)
            ws.set_row(r, 20)
            r += 1
        elif kind == "p":
            text = _guide_text(item[1], network_note, filename)
            ws.merge_range(r, 0, r, 1, text, txt)
            ws.set_row(r, 15 * max(1, -(-len(text) // 150)))
            r += 1
        else:
            ws.write(r, 0, item[1], key)
            ws.write(r, 1, _guide_text(item[2], network_note, filename), txt)
            ws.set_row(r, 15 * max(1, -(-len(item[2]) // 120)))
            r += 1
    stamp_version(b, ws)


# --------------------------------------------------------------------------- #
# Cell_Power
# --------------------------------------------------------------------------- #
CELL_INPUT_HEADERS = [
    ("A", "eNodeB / Site", 16),
    ("B", "Cell name", 18),
    ("C", "Local\nCell ID", 8),
    ("D", "Bandwidth\n(MHz or CME)", 14),
    ("E", "TxRxMode\n(2 or 2T2R)", 11),
    ("F", "CRS ports\n(1/2/4 or CME)", 13),
    ("G", "Pa\n(dB or CME)", 15),
    ("H", "Pb\n(0-3)", 7),
    ("I", "ReferenceSignalPwr\n(0.1 dBm)", 17),
]
CELL_INPUTS = {"bw": "D", "tx": "E", "crsin": "F", "pain": "G", "pbin": "H", "rsin": "I"}

# Real cells from ConfigurationData dumps. Typical ≈20 W/PA; Exceptional ≈40 W/PA (full port).
CELL_EXAMPLES = [
    # Typical ~20 W/PA (2T → ~40 W cell) — dominant L09 5 MHz pattern (~9k cells)
    ("SYSDR98", "Typical 20W/PA — L09 5MHz 2T", 14, "CELL_BW_N25", "2T2R", "CRS_PORT_2", "DB0_P_A", 0, 182),
    ("BMSDR24", "Typical 20W/PA — L09 5MHz 2T Pb1", 11, "CELL_BW_N25", "2T2R", "CRS_PORT_2", "DB0_P_A", 1, 182),
    ("BMSDR48", "Typical 20W/PA — L09 5MHz Pa-3", 12, "CELL_BW_N25", "2T2R", "CRS_PORT_2", "DB_3_P_A", 1, 212),
    ("SYSDRB5", "Typical 20W/PA — L18 20MHz 2T (rare)", 15, "CELL_BW_N100", "2T2R", "CRS_PORT_2", "DB_3_P_A", 1, 152),
    ("SYSDR98", "Typical 20W/PA — L26 20MHz 4T", 71, "CELL_BW_N100", "4T4R", "CRS_PORT_4", "DB_3_P_A", 1, 152),
    ("SYSDR98", "Typical 20W/PA — L09 5MHz 1T", 15, "CELL_BW_N25", "1T2R", "CRS_PORT_2", "DB0_P_A", 0, 182),
    # Exceptional ~40 W/PA (2T → ~80 W cell) — e.g. most L18 20 MHz 2T in dumps
    ("SRSBD02", "Exceptional 40W/PA — L18 20MHz 2T", 11, "CELL_BW_N100", "2T2R", "CRS_PORT_2", "DB_3_P_A", 1, 182),
    ("SYSDRC2", "Exceptional 40W/PA — L18 Pa0/Pb0", 13, "CELL_BW_N100", "2T2R", "CRS_PORT_2", "DB0_P_A", 0, 152),
    ("KSKTD09", "Exceptional 40W/PA — L09 5MHz", 13, "CELL_BW_N25", "2T2R", "CRS_PORT_2", "DB0_P_A", 0, 212),
    ("BMASG12", "Exceptional 40W/PA — L21 15MHz", 21, "CELL_BW_N75", "2T2R", "CRS_PORT_2", "DB_1DOT77_P_A", 1, 182),
]


def write_input_cells(b: Book, ws, r: int, values, letters):
    for letter, value in zip(letters, values):
        fmt = b.cell(bg=C_INPUT, align="left" if letter in "AB" else "center")
        if value == "" or value is None:
            ws.write_blank(f"{letter}{r}", None, fmt)
        elif isinstance(value, str):
            ws.write_string(f"{letter}{r}", value, fmt)
        else:
            ws.write_number(f"{letter}{r}", value, fmt)


def sheet_cell_power(b: Book):
    ws = b.wb.add_worksheet("Cell_Power")
    ws.set_tab_color("#548235")
    cols = block_cols(9, CELL_INPUTS)
    ws.merge_range("A1:I1", "Cell power from RS / Pa / Pb", b.fmt(bold=True, font_size=14, font_color=C_HEAD))
    ws.merge_range(
        "A2:AD2",
        "YOUR NETWORK: RRU 40 W/port; typical LTE 20 W/PA (2T cell total 40 W). First rows = real dump cells "
        "(Typical ~20 W/PA + Exceptional ~40 W/PA). Fill blue columns from CELL / PDSCHCFG / CELLDLPCPDSCHPA. "
        "Compare POWER PER PA with 40 W rated (and your 20 W target). Copy the last row down if you need more than "
        f"{CELL_ROWS} rows.",
        b.fmt(italic=True, font_color="#595959"),
    )
    ws.merge_range("A4:I4", "Inputs", b.head("#2F75B5"))
    for letter, text, width in CELL_INPUT_HEADERS:
        ws.set_column(f"{letter}:{letter}", width)
        ws.write(f"{letter}5", text, b.head("#2F75B5"))
    write_block_headers(b, ws, cols, 5, 4)
    ws.set_row(4, 34)
    letters = [h[0] for h in CELL_INPUT_HEADERS]
    for i in range(CELL_ROWS):
        r = 6 + i
        values = CELL_EXAMPLES[i] if i < len(CELL_EXAMPLES) else [""] * 9
        write_input_cells(b, ws, r, values, letters)
        write_block_row(b, ws, cols, r)
    last = 5 + CELL_ROWS
    ws.freeze_panes(5, 3)
    ws.autofilter(f"A5:{cols['rslog']}{last}")
    ws.conditional_format(
        f"{cols['chk']}6:{cols['chk']}{last}",
        {"type": "cell", "criteria": "==", "value": '"Check inputs"',
         "format": b.fmt(bg_color="#FFC7CE", font_color="#9C0006")},
    )
    ws.conditional_format(
        f"{cols['pair']}6:{cols['pair']}{last}",
        {"type": "text", "criteria": "containing", "value": "Type",
         "format": b.fmt(bg_color="#FFEB9C", font_color="#7F6000")},
    )


# --------------------------------------------------------------------------- #
# Power_Mapping
# --------------------------------------------------------------------------- #
def sheet_power_mapping(b: Book):
    ws = b.wb.add_worksheet("Power_Mapping")
    ws.set_tab_color("#BF8F00")
    ws.hide_gridlines(2)
    widths = [9, 17, 6, 9, 8, 11, 11, 10, 12, 13, 13, 12, 13, 14, 15, 16]
    for i, w in enumerate(widths):
        ws.set_column(i, i, w)
    ws.merge_range("A1:P1", "Power mapping: LTE power per PA port → RS / Pa / Pb", b.fmt(bold=True, font_size=14, font_color=C_HEAD))
    ws.merge_range(
        "A2:P2",
        "YOUR NETWORK default: 20 W per PA (RRU rated 40 W/port). Enter LTE power available on one PA port. "
        "Tables give, for each Pa/Pb pair, the highest ReferenceSignalPwr that stays within that power.",
        b.fmt(italic=True, font_color="#595959"),
    )
    lab = b.cell(align="left", bold=True)
    inp = b.cell(bg=C_INPUT)
    ws.merge_range("A4:B4", "LTE power available per PA port (W)", lab)
    ws.write_number("C4", LTE_W_PER_PA_TYPICAL, inp)
    ws.write("D4", "← typical; exceptional full-port = 40", b.fmt(font_color="#C00000", bold=True))
    ws.merge_range("A5:B5", "Bandwidth (MHz or CME value)", lab)
    ws.write_number("C5", 5, inp)
    ws.merge_range("A6:B6", "TxRxMode (2 or 2T2R)", lab)
    ws.write_number("C6", 2, inp)
    ws.merge_range("A7:B7", "CRS ports (1, 2 or 4)", lab)
    ws.write_number("C7", 2, inp)
    ws.merge_range("A8:B8", "Target RS (0.1 dBm) - optional", lab)
    ws.write_number("C8", 182, inp)

    norm = b.cell(bg=C_NORM)
    ws.merge_range("E4:F4", "N_RB", lab)
    b.f(ws, "G4", '=IFERROR(INDEX(BW_NRB,MATCH(VALUE(C5),BW_MHZ,0)),IFERROR(INDEX(BW_NRB,MATCH(C5,BW_ENUM,0)),"BW?"))', norm)
    ws.merge_range("E5:F5", "TX channels", lab)
    b.f(ws, "G5", '=IFERROR(VALUE(C6),IFERROR(VALUE(LEFT(C6,FIND("T",UPPER(C6))-1)),"Tx?"))', norm)
    ws.merge_range("E6:F6", "CRS ports used", lab)
    b.f(ws, "G6", '=IF(ISNUMBER(G5),MIN(G5,IF(C7="",2,IFERROR(VALUE(C7),IFERROR(VALUE(RIGHT(C7,1)),2)))),"")', norm)
    ws.merge_range("E7:F7", "Available per PA (dBm)", lab)
    b.f(ws, "G7", '=IF(AND(ISNUMBER(C4),C4>0),10*LOG10(C4*1000),"W?")', b.cell(bg=C_NORM, num="0.00"))
    ws.merge_range("E8:F8", "Input check", lab)
    b.f(ws, "G8", '=IF(AND(ISNUMBER(G4),ISNUMBER(G5),ISNUMBER(G6),ISNUMBER(G7)),"OK","Check inputs")', norm)

    ws.merge_range("I4:L4", "Highest Pa that fits at the target RS", b.head("#548235"))
    ws.merge_range("I5:J5", "Pa (dB)", lab)
    b.f(
        ws, "K5",
        '=IF(OR($G$8<>"OK",$C$8=""),"",IFERROR(INDEX(LAD_PA,MATCH(10*LOG10($C$4*1000/(12*$G$4*10^($C$8/100)))+0.000001,LAD_PA,1)),"none fits"))',
        b.cell(bg=C_OUT, num="0.00", bold=True),
    )
    ws.merge_range("I6:J6", "PaPcOff", lab)
    b.f(ws, "K6", '=IF(ISNUMBER(K5),INDEX(LAD_ENUM,MATCH(K5,LAD_PA,0)),"")', b.cell(bg=C_OUT, bold=True))
    ws.merge_range("I7:J7", "Pb", lab)
    b.f(ws, "K7", '=IF(ISNUMBER(K5),INDEX(LAD_PB,MATCH(K5,LAD_PA,0)),"")', b.cell(bg=C_OUT, bold=True))
    ws.merge_range("I8:J8", "Power per PA used (W)", lab)
    b.f(
        ws, "K8",
        '=IF(ISNUMBER(K5),10^(($C$8/10-30)/10)*$G$4*MAX(12*10^(K5/10),2+IF($G$6=1,10,8)*10^(K5/10)*'
        'IF($G$6=1,INDEX(PB_RATIO_1P,K7+1),INDEX(PB_RATIO_2P,K7+1))),"")',
        b.cell(bg=C_OUT, num="0.00", bold=True),
    )

    headers = [
        "Pa\n(dB)", "PaPcOff", "Pb", "ρA", "ρB/ρA", "Type A\nRE-equiv/RB", "Type B\nRE-equiv/RB",
        "Limiting\nsymbol", "Max RS\nexact (dBm)", "RS TO\nCONFIGURE\n(0.1 dBm)", "Power per PA\nat that RS (W)",
        "Cell total\n(W)", "PDSCH EPRE\nType A (dBm)", "RS per logical\nCRS port (dBm)",
        "Power per PA\nat target RS (W)", "Target RS\nfits?",
    ]
    groups = [(0, 2, "Pa / Pb pair", "#2F75B5"), (3, 7, "Formula", "#BF8F00"), (8, 13, "Result for the available power", "#548235"), (14, 15, "Check against target RS", "#7F7F7F")]

    def table(top: int, title: str, pairs):
        ws.merge_range(top - 1, 0, top - 1, 15, title, b.fmt(bold=True, font_size=12, font_color=C_HEAD))
        for c0, c1, text, colour in groups:
            ws.merge_range(top, c0, top, c1, text, b.head(colour))
        for c, text in enumerate(headers):
            colour = next(col for c0, c1, _t, col in groups if c0 <= c <= c1)
            ws.write(top + 1, c, text, b.head(colour))
        ws.set_row(top + 1, 46)
        for i, (pa_expr, pb_expr) in enumerate(pairs):
            r = top + 3 + i  # Excel row number
            ok = '$G$8="OK"'
            n_b = "IF($G$6=1,10,8)"
            b.f(ws, f"A{r}", pa_expr, b.cell(bg=C_INPUT, num="0.00"))
            b.f(ws, f"B{r}", f'=IFERROR(INDEX(PA_ENUM,MATCH(A{r},PA_DB,0)),"")', b.cell(bg=C_INPUT))
            b.f(ws, f"C{r}", pb_expr, b.cell(bg=C_INPUT))
            b.f(ws, f"D{r}", f"=10^(A{r}/10)", b.cell(bg=C_CALC, num="0.0000"))
            b.f(ws, f"E{r}", f'=IF({ok},IF($G$6=1,INDEX(PB_RATIO_1P,C{r}+1),INDEX(PB_RATIO_2P,C{r}+1)),"")', b.cell(bg=C_CALC, num="0.00"))
            b.f(ws, f"F{r}", f"=12*D{r}", b.cell(bg=C_CALC, num="0.000"))
            b.f(ws, f"G{r}", f'=IF({ok},2+{n_b}*D{r}*E{r},"")', b.cell(bg=C_CALC, num="0.000"))
            b.f(ws, f"H{r}", f'=IF({ok},IF(ABS(F{r}-G{r})<=0.005*MAX(F{r},G{r}),"A = B",IF(F{r}>G{r},"Type A","Type B")),"")', b.cell(bg=C_CALC))
            b.f(ws, f"I{r}", f'=IF({ok},10*LOG10($C$4*1000/($G$4*MAX(F{r},G{r}))),"")', b.cell(bg=C_OUT, num="0.000"))
            b.f(ws, f"J{r}", f'=IF({ok},MAX(-600,MIN(500,INT(I{r}*10+0.000001))),"")', b.cell(bg=C_OUT, num="0", bold=True))
            b.f(ws, f"K{r}", f'=IF({ok},10^((J{r}/10-30)/10)*$G$4*MAX(F{r},G{r}),"")', b.cell(bg=C_OUT, num="0.00"))
            b.f(ws, f"L{r}", f'=IF({ok},K{r}*$G$5,"")', b.cell(bg=C_OUT, num="0.00"))
            b.f(ws, f"M{r}", f'=IF({ok},J{r}/10+A{r},"")', b.cell(bg=C_OUT, num="0.00"))
            b.f(ws, f"N{r}", f'=IF({ok},J{r}/10+10*LOG10($G$5/$G$6),"")', b.cell(bg=C_OUT, num="0.0"))
            b.f(ws, f"O{r}", f'=IF(OR(NOT({ok}),$C$8=""),"",10^(($C$8/10-30)/10)*$G$4*MAX(F{r},G{r}))', b.cell(bg=C_NORM, num="0.00"))
            b.f(ws, f"P{r}", f'=IF(O{r}="","",IF(O{r}<=$C$4+0.000000001,"Fits","Over by "&TEXT(O{r}-$C$4,"0.0")&" W"))', b.cell(bg=C_NORM))
        first, last = top + 3, top + 2 + len(pairs)
        ws.conditional_format(
            f"P{first}:P{last}",
            {"type": "cell", "criteria": "==", "value": '"Fits"', "format": b.fmt(bg_color="#C6EFCE", font_color="#006100")},
        )
        ws.conditional_format(
            f"H{first}:H{last}",
            {"type": "cell", "criteria": "==", "value": '"Type B"', "format": b.fmt(bg_color="#FFEB9C", font_color="#7F6000")},
        )
        return last

    ladder_pairs = [
        (f"=INDEX(LAD_PA,{9 - k})", f"=INDEX(LAD_PB,{9 - k})") for k in range(1, 9)
    ]
    last = table(10, "A. Efficient Pa/Pb ladder (use these unless RF policy says otherwise)", ladder_pairs)
    all_pairs = []
    for pb in range(4):
        for k in range(8, 0, -1):
            all_pairs.append((f"=INDEX(PA_DB,{k})", f"={pb}"))
    table(last + 3, "B. All 32 Pa × Pb combinations (yellow = the CRS symbol sets the PA size, so part of the PA is idle in data symbols)", all_pairs)
    ws.freeze_panes(9, 0)


# --------------------------------------------------------------------------- #
# RS_Matrix
# --------------------------------------------------------------------------- #
def sheet_rs_matrix(b: Book):
    ws = b.wb.add_worksheet("RS_Matrix")
    ws.set_tab_color("#BF8F00")
    ws.hide_gridlines(2)
    ws.set_column("A:A", 22)
    ws.set_column("B:G", 11)
    ws.merge_range("A1:G1", "RS power (dBm) by PA power and bandwidth", b.fmt(bold=True, font_size=14, font_color=C_HEAD))
    ws.merge_range(
        "A2:G2",
        "Highest ReferenceSignalPwr, rounded down to 0.1 dB. CME value = table value × 10. "
        "Change the blue power values or the CRS ports as needed.",
        b.fmt(italic=True, font_color="#595959"),
    )
    ws.write("A4", "CRS ports (1, 2 or 4)", b.cell(align="left", bold=True))
    ws.write_number("B4", 2, b.cell(bg=C_INPUT))
    powers = [5, 10, 15, 20, 30, 40, 60, 80]
    r = 6
    for k in range(8, 0, -1):
        ws.merge_range(
            r - 1, 0, r - 1, 6, "", b.head("#2F75B5"),
        )
        b.f(
            ws, f"A{r}",
            f'="Pa "&TEXT(INDEX(LAD_PA,{k}),"0.00")&" dB ("&INDEX(LAD_ENUM,{k})&"),  Pb "&INDEX(LAD_PB,{k})',
            b.head("#2F75B5"),
        )
        ws.write(f"A{r + 1}", "PA power per port (W)  \\  BW (MHz)", b.head())
        for j in range(6):
            col = xl_col_to_name(1 + j)
            b.f(ws, f"{col}{r + 1}", f"=INDEX(BW_MHZ,{j + 1})", b.head())
        for i, p in enumerate(powers):
            rr = r + 2 + i
            ws.write_number(f"A{rr}", p, b.cell(bg=C_INPUT))
            for j in range(6):
                col = xl_col_to_name(1 + j)
                rho = f"10^(INDEX(LAD_PA,{k})/10)"
                ratio = f"IF($B$4=1,INDEX(PB_RATIO_1P,INDEX(LAD_PB,{k})+1),INDEX(PB_RATIO_2P,INDEX(LAD_PB,{k})+1))"
                fac = f"INDEX(BW_NRB,{j + 1})*MAX(12*{rho},2+IF($B$4=1,10,8)*{rho}*{ratio})"
                b.f(
                    ws, f"{col}{rr}",
                    f'=IF(AND(ISNUMBER($A{rr}),$A{rr}>0),INT(10*(10*LOG10($A{rr}*1000/({fac})))+0.000001)/10,"")',
                    b.cell(bg=C_OUT, num="0.0"),
                )
        r += len(powers) + 3


# --------------------------------------------------------------------------- #
# GL_TRX_Addition
# --------------------------------------------------------------------------- #
GL_INPUT_HEADERS = CELL_INPUT_HEADERS + [
    ("J", "RRU model\n(Lookup, optional)", 16),
    ("K", "PA rated power\nper TX port (W)", 14),
    ("L", "TX ports\ncarrying GSM", 10),
    ("M", "GSM TRX\nnow", 8),
    ("N", "GSM TRX\nto add (+)\nor remove (−)", 12),
    ("O", "GSM power\nper TRX (W)", 11),
    ("P", "Other carriers\non the PA (W)", 13),
    ("Q", "Margin\n(W)", 8),
]
GL_EXT = [
    # key, header, num, width, group colour, cell colour
    ("fac", "RE-equiv.\nper PA", "0.0", 10, "#BF8F00", C_CALC),
    ("rated", "Rated W per\nTX port used", "0.0", 12, "#BF8F00", C_CALC),
    ("gate", "Budget\ninput check", None, 16, "#BF8F00", C_CALC),
    ("ltenow", "LTE per PA\nnow (W)", "0.00", 11, "#BF8F00", C_CALC),
    ("trxnow", "GSM TRX on\nbusiest port\nnow", "0", 11, "#BF8F00", C_CALC),
    ("trxaft", "GSM TRX on\nbusiest port\nafter", "0", 11, "#BF8F00", C_CALC),
    ("loadnow", "Port load\nnow (W)", "0.00", 10, "#BF8F00", C_CALC),
    ("loadaft", "Port load after,\nLTE unchanged (W)", "0.00", 15, "#BF8F00", C_CALC),
    ("util", "Port use\nafter (%)", "0%", 9, "#BF8F00", C_CALC),
    ("allow", "LTE ALLOWED\nPER PA (W)", "0.00", 13, "#548235", C_OUT),
    ("status", "STATUS", None, 18, "#548235", C_OUT),
    ("rsmax", "Max RS that\nfits (0.1 dBm)", "0", 12, "#548235", C_OUT),
    ("rshead", "RS headroom\n(dB)", "0.0", 11, "#548235", C_OUT),
    ("rsnew", "A: RS to\nconfigure\n(0.1 dBm)", "0", 11, "#7030A0", C_OUT),
    ("drs", "A: RS change\n(dB)", "0.0", 11, "#7030A0", C_OUT),
    ("lteA", "A: LTE per PA\nafter (W)", "0.00", 12, "#7030A0", C_OUT),
    ("panew", "B: new Pa\n(dB)", "0.00", 9, "#C55A11", C_OUT),
    ("paenum", "B: PaPcOff", None, 16, "#C55A11", C_OUT),
    ("pbnew", "B: Pb", "0", 6, "#C55A11", C_OUT),
    ("lteB", "B: LTE per PA\nafter (W)", "0.00", 12, "#C55A11", C_OUT),
    ("dpdsch", "B: PDSCH\nchange (dB)", "0.00", 11, "#C55A11", C_OUT),
    ("suggest", "AI Decision\n(Pa/Pb first → else RS)", None, 48, "#C00000", C_OUT),
    ("mmlA", "MML for option A", None, 58, "#404040", "#FFFFFF"),
    ("mmlB", "MML for option B", None, 95, "#404040", "#FFFFFF"),
]
GL_EXAMPLES = [
    # site, cell, id, bw, tx, crs, pa, pb, rs, model, rated, ports, now, add, trxW, other, margin
    # Rated 40 W/port; typical LTE already ~20 W/PA so GSM often needs LTE to drop.
    ("SYSDR98", "Typical 20W/PA — no GSM yet", 14, 5, "2T2R", 2, 0, 0, 182, "2x40W", 40, 2, 0, 0, 20, 0, 0),
    ("SYSDR98", "Typical 20W/PA — add 1×20W GSM", 14, 5, "2T2R", 2, 0, 0, 182, "2x40W", 40, 2, 0, 1, 20, 0, 0),
    ("SYSDR98", "Typical 20W/PA — add 2×10W GSM", 14, 5, "2T2R", 2, 0, 0, 182, "2x40W", 40, 2, 0, 2, 10, 0, 0),
    ("SYSDRB5", "Typical 20W/PA L18 — add 1×20W", 15, 20, "2T2R", 2, -3, 1, 152, "2x40W", 40, 2, 0, 1, 20, 0, 0),
    ("SRSBD02", "Exceptional 40W/PA — add 1×20W GSM", 11, 20, "2T2R", 2, -3, 1, 182, "2x40W", 40, 2, 0, 1, 20, 0, 0),
    ("SRSBD02", "Exceptional 40W/PA — GSM fills port", 11, 20, "2T2R", 2, -3, 1, 182, "2x40W", 40, 2, 0, 2, 20, 0, 0),
    ("SYSDR98", "Typical 4T 20W/PA — add 1×20W", 71, 20, "4T4R", 4, -3, 1, 152, "4x40W", 40, 4, 0, 1, 20, 0, 0),
]


def gl_formula(key: str, c: dict, r: int) -> str:
    def x(k):
        return f"${c[k]}{r}"

    ok = f'{x("chk")}="OK"'
    gate = f'{x("gate")}="OK"'
    n_b = f'IF({x("crs")}=1,10,8)'
    reduce_ = f'{x("status")}="REDUCE LTE"'
    f = {
        "fac": f'=IF({ok},{x("nrb")}*MAX(12*{x("rhoa")},2+{n_b}*{x("rhob")}),"")',
        "rated": (
            f'=IF({ok},IF({x("ratedin")}<>"",IFERROR(VALUE({x("ratedin")}),"W?"),'
            f'IFERROR(INDEX(RRU_PORT_W,MATCH({x("model")},RRU_MODEL,0)),"W?")),"")'
        ),
        "gate": (
            f'=IF({x("chk")}="","",IF({x("chk")}<>"OK","Check LTE inputs",'
            f'IF(NOT(ISNUMBER({x("rated")})),"Enter PA rating",'
            f'IF(AND(MAX({x("trxn")},{x("trxn")}+{x("trxadd")})>0,OR(NOT(ISNUMBER({x("gports")})),{x("gports")}<1)),'
            f'"Enter GSM ports","OK"))))'
        ),
        "ltenow": f'=IF({gate},{x("ppa")},"")',
        "trxnow": f'=IF({gate},IF({x("trxn")}>0,ROUNDUP({x("trxn")}/{x("gports")},0),0),"")',
        "trxaft": (
            f'=IF({gate},IF({x("trxn")}+{x("trxadd")}>0,'
            f'ROUNDUP(({x("trxn")}+{x("trxadd")})/{x("gports")},0),0),"")'
        ),
        "loadnow": f'=IF({gate},{x("ppa")}+{x("trxnow")}*{x("trxw")}+{x("other")},"")',
        "loadaft": f'=IF({gate},{x("ppa")}+{x("trxaft")}*{x("trxw")}+{x("other")},"")',
        "util": f'=IF({gate},{x("loadaft")}/{x("rated")},"")',
        "allow": f'=IF({gate},{x("rated")}-{x("margin")}-{x("trxaft")}*{x("trxw")}-{x("other")},"")',
        "status": (
            f'=IF({x("gate")}="","",IF({x("gate")}<>"OK",{x("gate")},'
            f'IF({x("allow")}<=0,"NO ROOM FOR LTE",'
            f'IF({x("ppa")}<={x("allow")}+0.000000001,"OK - no change","REDUCE LTE"))))'
        ),
        "rsmax": (
            f'=IF({gate},IF({x("allow")}>0,MAX(-600,MIN(500,'
            f'INT(10*(10*LOG10({x("allow")}*1000/{x("fac")}))+0.000001))),""),"")'
        ),
        "rshead": f'=IF(ISNUMBER({x("rsmax")}),{x("rsmax")}/10-{x("rs")},"")',
        "rsnew": (
            f'=IF({reduce_},{x("rsmax")},IF({x("status")}="OK - no change",ROUND({x("rs")}*10,1),""))'
        ),
        "drs": f'=IF(ISNUMBER({x("rsnew")}),{x("rsnew")}/10-{x("rs")},"")',
        "lteA": f'=IF(ISNUMBER({x("rsnew")}),10^(({x("rsnew")}/10-30)/10)*{x("fac")},"")',
        "panew": (
            f'=IF({reduce_},IFERROR(INDEX(LAD_PA,MATCH(MIN({x("pa")},'
            f'10*LOG10({x("allow")}*1000/(12*{x("nrb")}*10^({x("rs")}/10))))+0.000001,LAD_PA,1)),"n/a"),"")'
        ),
        "paenum": f'=IF(ISNUMBER({x("panew")}),INDEX(LAD_ENUM,MATCH({x("panew")},LAD_PA,0)),"")',
        "pbnew": f'=IF(ISNUMBER({x("panew")}),INDEX(LAD_PB,MATCH({x("panew")},LAD_PA,0)),"")',
        "lteB": (
            f'=IF(ISNUMBER({x("panew")}),10^(({x("rs")}-30)/10)*{x("nrb")}*MAX(12*10^({x("panew")}/10),'
            f'2+{n_b}*10^({x("panew")}/10)*IF({x("crs")}=1,INDEX(PB_RATIO_1P,{x("pbnew")}+1),'
            f'INDEX(PB_RATIO_2P,{x("pbnew")}+1))),"")'
        ),
        "dpdsch": f'=IF(ISNUMBER({x("panew")}),{x("panew")}-{x("pa")},"")',
        # AI: Pa/Pb in scope only if a STRICTLY lower ladder Pa fits at unchanged RS
        "suggest": (
            f'=IF({reduce_},IF(AND(ISNUMBER({x("panew")}),{x("panew")}<{x("pa")}),'
            f'"AI STEP1: keep RS, change Pa/Pb → "&{x("paenum")}&" / Pb "&{x("pbnew")},'
            f'"AI STEP2: Pa/Pb out of scope → set ReferenceSignalPwr "&{x("rsnew")}),'
            f'IF({x("status")}="NO ROOM FOR LTE","Lower GSM TRX power or count, or use a higher-power RRU",'
            f'IF({x("status")}="OK - no change","AI: no LTE change needed",{x("status")})))'
        ),
        "mmlA": (
            f'=IF(AND({reduce_},OR(NOT(ISNUMBER({x("panew")})),{x("panew")}>={x("pa")}),{x("lcid")}<>""),'
            f'"MOD PDSCHCFG:LocalCellId="&{x("lcid")}&",ReferenceSignalPwr="&{x("rsnew")}&";","")'
        ),
        "mmlB": (
            f'=IF(AND({reduce_},ISNUMBER({x("panew")}),{x("panew")}<{x("pa")},{x("lcid")}<>""),'
            f'"MOD CELLDLPCPDSCHPA:LocalCellId="&{x("lcid")}&",PaPcOff="&{x("paenum")}&'
            f'"; MOD PDSCHCFG:LocalCellId="&{x("lcid")}&",Pb="&{x("pbnew")}&";","")'
        ),
    }
    return f[key]


# --------------------------------------------------------------------------- #
# GL_Adjust — primary sheet for LTE-only → GL (GSM power carved from RRU/LTE)
# --------------------------------------------------------------------------- #
GL_ADJUST_ROWS = 200
# Only GSM Power varies as the user input; BW/Tx/Pa/Pb/RS are already-given cell params.
GL_ADJUST_EXAMPLES = [
    # site, cell, lcid, bw, tx, crs, pa, pb, rs_now, gsm_w, margin
    ("SYSDR98", "Typical 20W/PA L09→GL", 14, 5, "2T2R", 2, 0, 0, 182, 10, 0),
    ("SYSDR98", "Typical 20W/PA L09→GL (20W GSM)", 14, 5, "2T2R", 2, 0, 0, 182, 20, 0),
    ("SYSDRB5", "Typical 20W/PA L18 20MHz→GL", 15, 20, "2T2R", 2, -3, 1, 152, 10, 0),
    ("SYSDR98", "Typical 20W/PA L26 4T→GL", 71, 20, "4T4R", 4, -3, 1, 152, 20, 0),
    ("SRSBD02", "Exceptional 40W/PA L18→GL", 11, 20, "2T2R", 2, -3, 1, 182, 20, 0),
    ("SRSBD02", "Exceptional 40W/PA L18→GL (40W GSM)", 11, 20, "2T2R", 2, -3, 1, 182, 40, 0),
    ("KSKTD09", "Exceptional 40W/PA L09→GL", 13, 5, "2T2R", 2, 0, 0, 212, 20, 0),
    ("BMASG12", "Exceptional 40W/PA L21→GL", 21, 15, "2T2R", 2, -1.77, 1, 182, 20, 0),
]


def sheet_gl_adjust(b: Book):
    """LTE-only → GL. Only GSM Power is the power input; current LTE is calculated from cell params."""
    ws = b.wb.add_worksheet("GL_Adjust")
    ws.set_tab_color("#C00000")
    ws.hide_gridlines(2)

    title = b.fmt(bold=True, font_size=14, font_color=C_HEAD)
    note = b.fmt(italic=True, font_color="#595959", text_wrap=True)
    lab = b.cell(align="left", bold=True)
    inp = b.cell(bg=C_INPUT)
    out = b.cell(bg=C_OUT, bold=True, num="0.00")
    out0 = b.cell(bg=C_OUT, bold=True, num="0")
    out_txt = b.cell(bg=C_OUT, bold=True, align="left")
    calc = b.cell(bg=C_CALC, num="0.00")
    calc0 = b.cell(bg=C_CALC, num="0")
    norm = b.cell(bg=C_NORM)

    widths = {
        "A": 14, "B": 22, "C": 8, "D": 10, "E": 10, "F": 9, "G": 10, "H": 6, "I": 12,
        "J": 12, "K": 9, "L": 12, "M": 12, "N": 12, "O": 10, "P": 12, "Q": 8, "R": 10,
        "S": 6, "T": 12, "U": 10, "V": 12, "W": 14, "X": 10, "Y": 12, "Z": 10,
        "AA": 14, "AB": 48, "AC": 70, "AD": 55,
    }
    for col, w in widths.items():
        ws.set_column(f"{col}:{col}", w)

    ws.merge_range(
        "A1:L1",
        "GL_Adjust — enter GSM Power only; LTE power is calculated, Tx mode kept",
        title,
    )
    ws.merge_range(
        "A2:AD2",
        "YOU ENTER: GSM Power (W). Current LTE is calculated from BW / Tx / Pa / Pb / RS. "
        "AI policy: STEP1 = change Pa/Pb keeping RS if in scope; STEP2 = change RS only if Pa/Pb cannot. "
        "RRU rated 40 W/port. Typical LTE ≈ 20 W/PA. Dump examples below.",
        note,
    )
    ws.set_row(1, 36)

    # Quick panel — GSM Power is the only critical power input
    # Default cell: SYSDRB5-like 20 MHz 2T Pa −3 / Pb 1 / RS 152 → ~20 W/PA
    ws.merge_range("A4:B4", "QUICK CALC — only GSM Power", b.head("#C00000"))
    ws.write("A5", "GSM Power (W) to assign", lab)
    ws.write_number("B5", 10, inp)
    ws.write("C5", "← ONLY POWER INPUT", b.fmt(font_color="#C00000", bold=True))
    ws.write("A6", "Margin (W)", lab)
    ws.write_number("B6", 0, inp)
    ws.write("A7", "Bandwidth (MHz)", lab)
    ws.write_number("B7", 20, inp)
    ws.write("C7", "already given", b.fmt(font_color="#595959", italic=True))
    ws.write("A8", "TxRxMode (keep same)", lab)
    ws.write_string("B8", "2T2R", inp)
    ws.write("A9", "CRS ports", lab)
    ws.write_number("B9", 2, inp)
    ws.write("A10", "Current Pa (dB or CME)", lab)
    ws.write_number("B10", -3, inp)
    ws.write("A11", "Current Pb", lab)
    ws.write_number("B11", 1, inp)
    ws.write("A12", "Current RS (0.1 dBm)", lab)
    ws.write_number("B12", 152, inp)
    ws.write("A13", "Local Cell ID (for MML)", lab)
    ws.write_number("B13", 15, inp)
    ws.write("A14", "RRU rated W/port (ref)", lab)
    ws.write_number("B14", RRU_PORT_W_DEFAULT, norm)
    ws.write("C14", "not an input — hardware ceiling", b.fmt(font_color="#595959", italic=True))

    ws.merge_range("E4:G4", "CALCULATED LTE + RESULT", b.head("#548235"))
    # Normalised cell params
    ws.write("E5", "TX channels (same mode)", lab)
    b.f(
        ws, "F5",
        '=IFERROR(VALUE(B8),IFERROR(VALUE(LEFT(B8,FIND("T",UPPER(B8))-1)),"Tx?"))',
        norm,
    )
    ws.write("E6", "N_RB", lab)
    b.f(
        ws, "F6",
        '=IFERROR(INDEX(BW_NRB,MATCH(VALUE(B7),BW_MHZ,0)),IFERROR(INDEX(BW_NRB,MATCH(B7,BW_ENUM,0)),"BW?"))',
        norm,
    )
    ws.write("E7", "Pa used (dB)", lab)
    b.f(
        ws, "F7",
        '=IFERROR(VALUE(B10),IFERROR(INDEX(PA_DB,MATCH(B10,PA_ENUM,0)),"Pa?"))',
        norm,
    )
    ws.write("E8", "Pb used", lab)
    b.f(ws, "F8", "=B11", norm)
    ws.write("E9", "CRS ports used", lab)
    b.f(ws, "F9", '=MIN(F5,IF(B9="",2,B9))', norm)
    ws.write("E10", "RE-equiv. factor", lab)
    b.f(
        ws, "F10",
        '=IF(OR(NOT(ISNUMBER(F6)),NOT(ISNUMBER(F7))),"",F6*MAX(12*10^(F7/10),'
        '2+IF(F9=1,10,8)*10^(F7/10)*IF(F9=1,INDEX(PB_RATIO_1P,F8+1),INDEX(PB_RATIO_2P,F8+1))))',
        calc,
    )
    # Current LTE from RS/Pa/Pb (forward model)
    ws.write("E11", "Current LTE W/PA (calculated)", lab)
    b.f(
        ws, "F11",
        '=IF(OR(F10="",NOT(ISNUMBER(B12))),"",10^((B12/10-30)/10)*F10)',
        out,
    )
    ws.write("E12", "Current LTE total (W) calculated", lab)
    b.f(ws, "F12", '=IF(AND(ISNUMBER(F11),ISNUMBER(F5)),F11*F5,"")', out)
    ws.write("G12", "← you do NOT enter this", b.fmt(font_color="#548235", bold=True))
    # New LTE after GSM carve
    ws.write("E13", "New LTE total power (W)", lab)
    b.f(ws, "F13", '=IF(ISNUMBER(F12),MAX(0,F12-B5-B6),"")', out)
    ws.write("E14", "New LTE power per PA (W)", lab)
    b.f(ws, "F14", '=IF(AND(ISNUMBER(F13),ISNUMBER(F5),F5>0),F13/F5,"")', out)
    ws.write("E15", "NEW RS (0.1 dBm)", lab)
    b.f(
        ws, "F15",
        '=IF(OR(NOT(ISNUMBER(F14)),F14<=0,F10=""),"NO ROOM",'
        'MAX(-600,MIN(500,INT(10*(10*LOG10(F14*1000/F10))+0.000001))))',
        out0,
    )
    ws.write("E16", "RS change (dB)", lab)
    b.f(ws, "F16", '=IF(ISNUMBER(F15),F15/10-B12/10,"")', out)
    ws.write("E17", "PaPcOff (CME)", lab)
    b.f(ws, "F17", '=IFERROR(INDEX(PA_ENUM,MATCH(F7,PA_DB,0)),"")', out_txt)
    ws.write("E18", "Keep Tx mode", lab)
    b.f(ws, "F18", "=B8", out_txt)
    # STEP1 candidate: lower Pa/Pb at UNCHANGED RS
    ws.write("E19", "STEP1 Pa candidate (RS unchanged)", lab)
    b.f(
        ws, "F19",
        '=IF(OR(NOT(ISNUMBER(F14)),F14<=0,NOT(ISNUMBER(F7))),"",IFERROR(INDEX(LAD_PA,MATCH(MIN(F7,'
        '10*LOG10(F14*1000/(12*F6*10^(B12/100))))+0.000001,LAD_PA,1)),"n/a"))',
        out,
    )
    ws.write("E20", "STEP1 PaPcOff / Pb", lab)
    b.f(
        ws, "F20",
        '=IF(ISNUMBER(F19),INDEX(LAD_ENUM,MATCH(F19,LAD_PA,0))&" / Pb "&INDEX(LAD_PB,MATCH(F19,LAD_PA,0)),"")',
        out_txt,
    )
    ws.write("E21", "Pa/Pb in scope? (RS fixed)", lab)
    b.f(
        ws, "F21",
        '=IF(OR(NOT(ISNUMBER(F12)),F13<=0),"",IF(OR(NOT(ISNUMBER(F15)),F15>=B12),"Not needed — current RS already fits",'
        'IF(AND(ISNUMBER(F19),F19<F7),"YES — change Pa/Pb, keep RS","NO — Pa/Pb cannot absorb cut")))',
        out_txt,
    )
    ws.merge_range("E22:G22", "AI DECISION (Pa/Pb first, then RS)", b.head("#C00000"))
    ws.write("E23", "AI Decision", lab)
    b.f(
        ws, "F23",
        '=IF(NOT(ISNUMBER(F12)),"Check cell params",'
        'IF(F13<=0,"NO ROOM FOR LTE — reduce GSM Power",'
        'IF(AND(ISNUMBER(F14),ISNUMBER(B14),F14>B14),"New LTE W/PA exceeds RRU rating",'
        'IF(OR(NOT(ISNUMBER(F15)),F15>=B12),"AI: no LTE change needed",'
        'IF(AND(ISNUMBER(F19),F19<F7),'
        '"AI STEP1: keep RS "&B12&", set "&F20,'
        '"AI STEP2: Pa/Pb out of scope → set ReferenceSignalPwr "&F15))))',
        out_txt,
    )
    ws.write("E24", "AI preferred MML", lab)
    b.f(
        ws, "F24",
        '=IF(AND(ISNUMBER(F19),F19<F7,ISNUMBER(F15),F15<B12),'
        '"MOD CELLDLPCPDSCHPA:LocalCellId="&B13&",PaPcOff="&INDEX(LAD_ENUM,MATCH(F19,LAD_PA,0))&'
        '"; MOD PDSCHCFG:LocalCellId="&B13&",Pb="&INDEX(LAD_PB,MATCH(F19,LAD_PA,0))&";",'
        'IF(AND(ISNUMBER(F15),F15<B12),'
        '"MOD PDSCHCFG:LocalCellId="&B13&",ReferenceSignalPwr="&F15&";",""))',
        out_txt,
    )
    ws.write("E25", "Fallback MML (RS) — only if STEP1 fails", lab)
    b.f(
        ws, "F25",
        '=IF(OR(NOT(ISNUMBER(F15)),F15>=B12),"",'
        'IF(AND(ISNUMBER(F19),F19<F7),"(not used — STEP1 wins) '
        'MOD PDSCHCFG:LocalCellId="&B13&",ReferenceSignalPwr="&F15&";",'
        '"MOD PDSCHCFG:LocalCellId="&B13&",ReferenceSignalPwr="&F15&";"))',
        out_txt,
    )
    ws.write("E26", "Practice check", lab)
    b.f(
        ws, "F26",
        '=IF(NOT(ISNUMBER(F11)),"",IF(ABS(F11-20)<1.5,"Typical ~20 W/PA",'
        'IF(ABS(F11-40)<2,"Exceptional ~40 W/PA (full port)","Other W/PA")))',
        out_txt,
    )

    # Batch table — J = GSM only critical; L/M = calculated current LTE
    headers = [
        ("A", "Site"), ("B", "Cell"), ("C", "Local\nCell ID"), ("D", "Bandwidth\n(MHz)"),
        ("E", "TxRxMode\n(KEEP)"), ("F", "CRS\nports"), ("G", "Current\nPa"), ("H", "Current\nPb"),
        ("I", "Current RS\n(0.1 dBm)"), ("J", "GSM Power\n(W) CRITICAL"), ("K", "Margin\n(W)"),
        ("L", "Current LTE\ntotal (W) CALC"), ("M", "Current LTE\nW/PA CALC"),
        ("N", "New LTE\ntotal (W)"), ("O", "TX\nchannels"), ("P", "New LTE\nper PA (W)"),
        ("Q", "N_RB"), ("R", "Pa (dB)"), ("S", "Pb"),
        ("T", "STEP2 NEW RS\n(0.1 dBm)"), ("U", "RS change\n(dB)"), ("V", "PaPcOff\n(current)"),
        ("W", "Need reduce?"), ("X", "STEP1 Pa"), ("Y", "STEP1 PaPcOff"), ("Z", "STEP1 Pb"),
        ("AA", "Pa/Pb in\nscope?"), ("AB", "AI Decision\n(Pa/Pb first → else RS)"),
        ("AC", "AI preferred MML"), ("AD", "Fallback MML (RS only)"),
    ]
    ws.merge_range(
        "A28:K28",
        "INPUTS — blue = cell params (already given) + GSM Power (ONLY power input). Dump examples below.",
        b.head("#2F75B5"),
    )
    ws.merge_range(
        "L28:W28",
        "CALC — current LTE from params; new LTE = current − GSM. Tx mode unchanged.",
        b.head("#548235"),
    )
    ws.merge_range(
        "X28:AD28",
        "AI ENGINE — STEP1 Pa/Pb (RS unchanged) if in scope; else STEP2 RS",
        b.head("#C00000"),
    )
    input_cols = set("ABCDEFGHIJK")
    result_cols = set("LMNOPQRSTUVW")
    for letter, text in headers:
        if letter == "J":
            colour = "#C00000"
        elif letter in ("AB", "AC"):
            colour = "#C00000"
        elif letter in input_cols:
            colour = "#2F75B5"
        elif letter in result_cols:
            colour = "#548235"
        else:
            colour = "#C55A11"
        ws.write(f"{letter}29", text, b.head(colour))
    ws.set_row(28, 40)

    for i in range(GL_ADJUST_ROWS):
        r = 30 + i
        if i < len(GL_ADJUST_EXAMPLES):
            write_input_cells(b, ws, r, GL_ADJUST_EXAMPLES[i], list("ABCDEFGHIJK"))
        else:
            write_input_cells(b, ws, r, [""] * 11, list("ABCDEFGHIJK"))
            ws.write_blank(f"J{r}", None, b.cell(bg="#FCE4D6"))

        guard = f'IF(OR(J{r}="",E{r}="",I{r}=""),""'
        # Normalised
        b.f(
            ws, f"O{r}",
            f'={guard},IFERROR(VALUE(E{r}),IFERROR(VALUE(LEFT(E{r},FIND("T",UPPER(E{r}))-1)),"Tx?")))',
            norm,
        )
        b.f(
            ws, f"Q{r}",
            f'={guard},IFERROR(INDEX(BW_NRB,MATCH(VALUE(D{r}),BW_MHZ,0)),IFERROR(INDEX(BW_NRB,MATCH(D{r},BW_ENUM,0)),"BW?")))',
            norm,
        )
        b.f(
            ws, f"R{r}",
            f'={guard},IFERROR(VALUE(G{r}),IFERROR(INDEX(PA_DB,MATCH(G{r},PA_ENUM,0)),"Pa?")))',
            norm,
        )
        b.f(ws, f"S{r}", f'={guard},H{r})', norm)
        crs = f'MIN(O{r},IF(F{r}="",2,IFERROR(VALUE(F{r}),IFERROR(VALUE(RIGHT(F{r},1)),2))))'
        fac = (
            f"Q{r}*MAX(12*10^(R{r}/10),2+IF(({crs})=1,10,8)*10^(R{r}/10)*"
            f"IF(({crs})=1,INDEX(PB_RATIO_1P,S{r}+1),INDEX(PB_RATIO_2P,S{r}+1)))"
        )
        # Current LTE from params
        b.f(
            ws, f"M{r}",
            f'={guard},IF(OR(NOT(ISNUMBER(Q{r})),NOT(ISNUMBER(R{r})),NOT(ISNUMBER(I{r}))),"",'
            f'10^((I{r}/10-30)/10)*({fac})))',
            out,
        )
        b.f(ws, f"L{r}", f'={guard},IF(AND(ISNUMBER(M{r}),ISNUMBER(O{r})),M{r}*O{r},""))', out)
        # New LTE
        b.f(
            ws, f"N{r}",
            f'={guard},IF(ISNUMBER(L{r}),MAX(0,L{r}-J{r}-IF(K{r}="",0,K{r})),""))',
            out,
        )
        b.f(ws, f"P{r}", f'={guard},IF(AND(ISNUMBER(N{r}),ISNUMBER(O{r}),O{r}>0),N{r}/O{r},""))', out)
        # STEP2 candidate RS (only used if Pa/Pb out of scope)
        b.f(
            ws, f"T{r}",
            f'={guard},IF(OR(NOT(ISNUMBER(P{r})),P{r}<=0,NOT(ISNUMBER(Q{r})),NOT(ISNUMBER(R{r}))),"NO ROOM",'
            f'MAX(-600,MIN(500,INT(10*(10*LOG10(P{r}*1000/({fac})))+0.000001)))))',
            out0,
        )
        b.f(ws, f"U{r}", f'={guard},IF(ISNUMBER(T{r}),T{r}/10-I{r}/10,""))', calc)
        b.f(ws, f"V{r}", f'={guard},IFERROR(INDEX(PA_ENUM,MATCH(R{r},PA_DB,0)),""))', out_txt)
        b.f(
            ws, f"W{r}",
            f'={guard},IF(N{r}<=0,"NO ROOM FOR LTE",'
            f'IF(ISNUMBER(T{r}),IF(T{r}<I{r},"NEED REDUCE","OK"),T{r})))',
            out_txt,
        )
        # STEP1: Pa/Pb at unchanged RS
        b.f(
            ws, f"X{r}",
            f'={guard},IF(OR(NOT(ISNUMBER(P{r})),P{r}<=0,NOT(ISNUMBER(R{r}))),"",IFERROR(INDEX(LAD_PA,MATCH(MIN(R{r},'
            f'10*LOG10(P{r}*1000/(12*Q{r}*10^(I{r}/100))))+0.000001,LAD_PA,1)),"n/a")))',
            calc,
        )
        b.f(ws, f"Y{r}", f'=IF(ISNUMBER(X{r}),INDEX(LAD_ENUM,MATCH(X{r},LAD_PA,0)),"")', out_txt)
        b.f(ws, f"Z{r}", f'=IF(ISNUMBER(X{r}),INDEX(LAD_PB,MATCH(X{r},LAD_PA,0)),"")', calc0)
        b.f(
            ws, f"AA{r}",
            f'=IF(W{r}="","",IF(W{r}="OK","Not needed",'
            f'IF(AND(ISNUMBER(X{r}),X{r}<R{r}),"YES — STEP1",'
            f'IF(W{r}="NEED REDUCE","NO — go STEP2",""))))',
            norm,
        )
        b.f(
            ws, f"AB{r}",
            f'=IF(W{r}="","",IF(W{r}="NO ROOM FOR LTE","Reduce GSM Power",'
            f'IF(W{r}="OK","AI: no LTE change needed",'
            f'IF(AND(ISNUMBER(X{r}),X{r}<R{r}),'
            f'"AI STEP1: keep RS "&I{r}&", set "&Y{r}&" / Pb "&Z{r},'
            f'"AI STEP2: Pa/Pb out of scope → set ReferenceSignalPwr "&T{r}))))',
            out_txt,
        )
        # Preferred MML follows AI order
        b.f(
            ws, f"AC{r}",
            f'=IF(AND(ISNUMBER(X{r}),X{r}<R{r},C{r}<>"",W{r}="NEED REDUCE"),'
            f'"MOD CELLDLPCPDSCHPA:LocalCellId="&C{r}&",PaPcOff="&Y{r}&'
            f'"; MOD PDSCHCFG:LocalCellId="&C{r}&",Pb="&Z{r}&";",'
            f'IF(AND(ISNUMBER(T{r}),T{r}<I{r},C{r}<>"",W{r}="NEED REDUCE"),'
            f'"MOD PDSCHCFG:LocalCellId="&C{r}&",ReferenceSignalPwr="&T{r}&";",""))',
            b.cell(bg="#E2EFDA", align="left", bold=True),
        )
        b.f(
            ws, f"AD{r}",
            f'=IF(OR(W{r}<>"NEED REDUCE",AND(ISNUMBER(X{r}),X{r}<R{r})),"",'
            f'IF(AND(ISNUMBER(T{r}),C{r}<>""),"MOD PDSCHCFG:LocalCellId="&C{r}&'
            f'",ReferenceSignalPwr="&T{r}&";",""))',
            b.cell(bg="#FFFFFF", align="left"),
        )

    last = 29 + GL_ADJUST_ROWS
    ws.freeze_panes(29, 3)
    ws.autofilter(f"A29:AD{last}")
    ws.conditional_format(
        f"W30:W{last}",
        {"type": "text", "criteria": "containing", "value": "NEED",
         "format": b.fmt(bg_color="#FFEB9C", font_color="#7F6000")},
    )
    ws.conditional_format(
        f"W30:W{last}",
        {"type": "text", "criteria": "containing", "value": "NO ROOM",
         "format": b.fmt(bg_color="#FFC7CE", font_color="#9C0006")},
    )
    ws.conditional_format(
        f"W30:W{last}",
        {"type": "cell", "criteria": "==", "value": '"OK"',
         "format": b.fmt(bg_color="#C6EFCE", font_color="#006100")},
    )
    ws.conditional_format(
        f"AA30:AA{last}",
        {"type": "text", "criteria": "containing", "value": "YES",
         "format": b.fmt(bg_color="#C6EFCE", font_color="#006100")},
    )
    ws.conditional_format(
        f"AA30:AA{last}",
        {"type": "text", "criteria": "containing", "value": "NO",
         "format": b.fmt(bg_color="#FFEB9C", font_color="#7F6000")},
    )
    ws.conditional_format(
        f"AB30:AB{last}",
        {"type": "text", "criteria": "containing", "value": "STEP1",
         "format": b.fmt(bg_color="#C6EFCE", font_color="#006100")},
    )
    ws.conditional_format(
        f"AB30:AB{last}",
        {"type": "text", "criteria": "containing", "value": "STEP2",
         "format": b.fmt(bg_color="#FFEB9C", font_color="#7F6000")},
    )


def sheet_gl(b: Book):
    ws = b.wb.add_worksheet("GL_TRX_Addition")
    ws.set_tab_color("#7030A0")
    inputs = dict(CELL_INPUTS)
    inputs.update(
        lcid="C", model="J", ratedin="K", gports="L", trxn="M", trxadd="N", trxw="O", other="P", margin="Q"
    )
    cols = block_cols(17, inputs)
    first_ext = 17 + len(BLOCK)
    for i, (key, *_rest) in enumerate(GL_EXT):
        cols[key] = xl_col_to_name(first_ext + i)

    ws.merge_range("A1:Q1", "GL shared PA: LTE power after GSM TRX addition or removal", b.fmt(bold=True, font_size=14, font_color=C_HEAD))
    ws.merge_range(
        "A2:AZ2",
        "YOUR NETWORK: rated 40 W/port. Budget per PA: LTE W/PA + GSM W on busiest port + other + margin ≤ 40. "
        "Examples use real dump cells (typical 20 W/PA and exceptional 40 W/PA). Replace GSM TRX counts/watts as needed.",
        b.fmt(italic=True, font_color="#595959"),
    )
    ws.merge_range("A4:I4", "LTE cell (as in Cell_Power)", b.head("#2F75B5"))
    ws.merge_range("J4:Q4", "RRU and GSM on the same PA", b.head("#2F75B5"))
    for letter, text, width in GL_INPUT_HEADERS:
        ws.set_column(f"{letter}:{letter}", width)
        ws.write(f"{letter}5", text, b.head("#2F75B5"))
    write_block_headers(b, ws, cols, 5, 4)
    first_blk, last_blk = cols[BLOCK[0][0]], cols[BLOCK[-1][0]]
    ws.set_column(f"{first_blk}:{last_blk}", 10, None, {"level": 1, "hidden": True})

    group_titles = {
        "#BF8F00": "Port budget",
        "#548235": "Result",
        "#7030A0": "STEP2 fallback: lower RS",
        "#C55A11": "STEP1: keep RS, lower Pa/Pb",
        "#C00000": "AI Decision (Pa/Pb first → else RS)",
        "#404040": "MML (review before use)",
    }
    run_start, run_colour = 0, GL_EXT[0][4]
    for i in range(1, len(GL_EXT) + 1):
        colour = GL_EXT[i][4] if i < len(GL_EXT) else None
        if colour != run_colour:
            a, z = cols[GL_EXT[run_start][0]], cols[GL_EXT[i - 1][0]]
            if a == z:
                ws.write(f"{a}4", group_titles[run_colour], b.head(run_colour))
            else:
                ws.merge_range(f"{a}4:{z}4", group_titles[run_colour], b.head(run_colour))
            run_start, run_colour = i, colour
    for i, (key, header, _num, width, colour, _bg) in enumerate(GL_EXT):
        letter = cols[key]
        options = {"collapsed": True} if i == 0 else {}
        ws.set_column(f"{letter}:{letter}", width, None, options)
        ws.write(f"{letter}5", header, b.head(colour))
    ws.set_row(4, 48)

    letters = [h[0] for h in GL_INPUT_HEADERS]
    for i in range(GL_ROWS):
        r = 6 + i
        values = GL_EXAMPLES[i] if i < len(GL_EXAMPLES) else [""] * len(letters)
        write_input_cells(b, ws, r, values, letters)
        write_block_row(b, ws, cols, r)
        for key, _header, num, _width, _colour, bg in GL_EXT:
            align = "left" if key in ("suggest", "mmlA", "mmlB") else "center"
            bold = key in ("allow", "status", "rsnew", "paenum", "pbnew")
            b.f(ws, f"{cols[key]}{r}", gl_formula(key, cols, r), b.cell(bg=bg, num=num, align=align, bold=bold))
    last = 5 + GL_ROWS
    ws.freeze_panes(5, 3)
    st = f"{cols['status']}6:{cols['status']}{last}"
    ws.conditional_format(st, {"type": "cell", "criteria": "==", "value": '"REDUCE LTE"', "format": b.fmt(bg_color="#FFEB9C", font_color="#7F6000")})
    ws.conditional_format(st, {"type": "cell", "criteria": "==", "value": '"NO ROOM FOR LTE"', "format": b.fmt(bg_color="#FFC7CE", font_color="#9C0006")})
    ws.conditional_format(st, {"type": "cell", "criteria": "==", "value": '"OK - no change"', "format": b.fmt(bg_color="#C6EFCE", font_color="#006100")})
    ws.conditional_format(
        f"{cols['util']}6:{cols['util']}{last}",
        {"type": "cell", "criteria": ">", "value": 1.0000001, "format": b.fmt(bg_color="#FFC7CE", font_color="#9C0006")},
    )


# --------------------------------------------------------------------------- #
# Network_Configs
# --------------------------------------------------------------------------- #
def sheet_network(b: Book, configs):
    ws = b.wb.add_worksheet("Network_Configs")
    ws.set_tab_color("#548235")
    cols = block_cols(9, CELL_INPUTS)
    n = len(configs)
    first, last = 8, 7 + max(n, 1)
    ws.merge_range("A1:I1", "Parameter combinations in the configuration dumps", b.fmt(bold=True, font_size=14, font_color=C_HEAD))
    ws.merge_range(
        "A2:AD2",
        "One row per distinct combination of band, bandwidth, TxRxMode, CRS ports, Pa, Pb and RS, with the number of "
        "cells that use it. Inputs are the dump values; the power columns are live formulas.",
        b.fmt(italic=True, font_color="#595959"),
    )
    lab = b.cell(align="left", bold=True)
    ws.merge_range("A4:B4", "Cells", lab)
    b.f(ws, "C4", f"=SUM(C{first}:C{last})", b.cell(bg=C_OUT, num="#,##0"))
    ws.merge_range("D4:E4", "Combinations", lab)
    b.f(ws, "F4", f"=COUNT(C{first}:C{last})", b.cell(bg=C_OUT, num="#,##0"))
    ws.merge_range("G4:H4", "Cells with balanced Pa/Pb", lab)
    b.f(
        ws, "I4",
        f'=IF(C4>0,SUMIF({cols["pair"]}{first}:{cols["pair"]}{last},"Balanced",C{first}:C{last})/C4,"")',
        b.cell(bg=C_OUT, num="0.0%"),
    )
    heads = [("A", "Band", 7), ("B", "Duplex", 8), ("C", "Cells", 8)] + CELL_INPUT_HEADERS[3:]
    ws.merge_range("A6:C6", "From dumps", b.head("#2F75B5"))
    ws.merge_range("D6:I6", "Inputs (dump values)", b.head("#2F75B5"))
    for letter, text, width in heads:
        ws.set_column(f"{letter}:{letter}", width)
        ws.write(f"{letter}7", text, b.head("#2F75B5"))
    ws.set_column("D:D", 15)
    ws.set_column("F:F", 13)
    write_block_headers(b, ws, cols, 7, 6)
    ws.set_row(6, 34)
    for i, (key, count) in enumerate(configs):
        r = first + i
        band, duplex, bw, tx, crs, pa, pb, rs = key
        rs_val = int(rs) if float(rs).is_integer() else rs
        write_input_cells(b, ws, r, [band, duplex, count, bw, tx, crs, pa, pb, rs_val], list("ABCDEFGHI"))
        write_block_row(b, ws, cols, r)
    if n:
        ws.autofilter(f"A7:{cols['rslog']}{last}")
        ws.conditional_format(
            f"{cols['pair']}{first}:{cols['pair']}{last}",
            {"type": "text", "criteria": "containing", "value": "Type",
             "format": b.fmt(bg_color="#FFEB9C", font_color="#7F6000")},
        )
    else:
        ws.write("A8", "No ConfigurationData_*.xlsb found when the workbook was built.")
    ws.freeze_panes(7, 3)


# --------------------------------------------------------------------------- #
# Self_Check
# --------------------------------------------------------------------------- #
FORWARD_CASES = [
    # name, source, compare, expected W, tolerance W, bw, tx, crs, pa, pb, rs
    ("20 MHz 2T, Pa -3 / Pb 1, RS 182", "Your daily sheet", "Total", 79.471, 0.01, 20, 2, 2, -3, 1, 182),
    ("20 MHz 2T, Pa -1.77 / Pb 1, RS 169.5", "Your daily sheet", "Total", 79.11, 0.01, 20, 2, 2, -1.77, 1, 169.5),
    ("20 MHz 2T, Pa -1.77 / Pb 0, RS 182", "Your daily sheet", "Total", 114, 0.5, 20, 2, 2, -1.77, 0, 182),
    ("20 MHz 2T, Pa 0 / Pb 0, RS 182", "Your daily sheet", "Total", 159, 0.5, 20, 2, 2, 0, 0, 182),
    ("20 MHz, 20 W PA, Pb 1 → RS 15.2", "Huawei rule of thumb", "Per PA", 20, 0.4, 20, 2, 2, -3, 1, 152),
    ("20 MHz, 40 W PA, Pb 1 → RS 18.2", "Huawei rule of thumb", "Per PA", 40, 0.8, 20, 2, 2, -3, 1, 182),
    ("10 MHz, 20 W PA, Pb 1 → RS 18.2", "Huawei rule of thumb", "Per PA", 20, 0.4, 10, 2, 2, -3, 1, 182),
    ("5 MHz, 20 W PA, Pb 0 → RS 18.2", "Huawei rule of thumb", "Per PA", 20, 0.4, 5, 2, 2, 0, 0, 182),
    ("32T, Pa -3 / Pb 1, RS 6.1 (region 1)", "Same AAU class, two regions", "Total", 78.4, 0.1, 20, "32T32R", 2, -3, 1, 61),
    ("32T, Pa 0 / Pb 0, RS 3.1 (region 2)", "Same AAU class, two regions", "Total", 78.4, 0.1, 20, "32T32R", 2, 0, 0, 31),
    ("1 CRS port, Pa 0 / Pb 1 (10 PDSCH REs)", "3GPP RE count", "Per PA", 19.82, 0.01, 5, 1, 1, 0, 1, 182),
]
INVERSE_CASES = [
    # name, bw, W per PA, pa, pb, crs, expected RS (0.1 dBm)
    ("20 MHz, 20 W, Pa -3 / Pb 1", 20, 20, -3, 1, 2, 152),
    ("20 MHz, 40 W, Pa -3 / Pb 1", 20, 40, -3, 1, 2, 182),
    ("10 MHz, 20 W, Pa -3 / Pb 1", 10, 20, -3, 1, 2, 182),
    ("15 MHz, 30 W, Pa -3 / Pb 1", 15, 30, -3, 1, 2, 182),
    ("5 MHz, 20 W, Pa 0 / Pb 0", 5, 20, 0, 0, 2, 182),
    ("15 MHz, 60 W, Pa 0 / Pb 0", 15, 60, 0, 0, 2, 182),
    ("20 MHz, 20 W, Pa 0 / Pb 0", 20, 20, 0, 0, 2, 122),
]


def sheet_self_check(b: Book):
    ws = b.wb.add_worksheet("Self_Check")
    ws.set_tab_color("#7F7F7F")
    inputs = {"bw": "F", "tx": "G", "crsin": "H", "pain": "I", "pbin": "J", "rsin": "K"}
    cols = block_cols(11, inputs)
    res_col = xl_col_to_name(11 + len(BLOCK))
    n = len(FORWARD_CASES)
    f_first, f_last = 7, 6 + n
    i_head = f_last + 4
    i_first, i_last = i_head + 1, i_head + len(INVERSE_CASES)

    ws.merge_range("A1:E1", "Self check", b.fmt(bold=True, font_size=14, font_color=C_HEAD))
    ws.write("A3", "Overall", b.cell(align="left", bold=True))
    b.f(
        ws, "B3",
        f'=IF(COUNTIF({res_col}{f_first}:{res_col}{f_last},"PASS")+COUNTIF(I{i_first}:I{i_last},"PASS")='
        f'{n + len(INVERSE_CASES)},"ALL PASS","CHECK FAILED ROWS")',
        b.cell(bg=C_OUT, bold=True),
    )
    ws.merge_range("A5:E5", "Forward: parameters → power", b.head())
    ws.merge_range("F5:K5", "Inputs", b.head("#2F75B5"))
    heads = [
        ("A", "Case", 38), ("B", "Source of expected value", 28), ("C", "Compare", 9),
        ("D", "Expected\n(W)", 10), ("E", "Tolerance\n(W)", 10), ("F", "Bandwidth", 10), ("G", "TxRxMode", 10),
        ("H", "CRS ports", 9), ("I", "Pa", 7), ("J", "Pb", 5), ("K", "RS\n(0.1 dBm)", 10),
    ]
    for letter, text, width in heads:
        ws.set_column(f"{letter}:{letter}", width)
        ws.write(f"{letter}6", text, b.head("#2F75B5" if letter >= "F" else C_HEAD))
    write_block_headers(b, ws, cols, 6, 5)
    ws.set_column(f"{res_col}:{res_col}", 9)
    ws.write(f"{res_col}5", "", b.head())
    ws.write(f"{res_col}6", "Result", b.head())
    ws.set_row(5, 34)
    for i, case in enumerate(FORWARD_CASES):
        r = f_first + i
        write_input_cells(b, ws, r, case, list("ABCDEFGHIJK"))
        write_block_row(b, ws, cols, r)
        b.f(
            ws, f"{res_col}{r}",
            f'=IF({cols["chk"]}{r}<>"OK","FAIL",IF(ABS(IF(C{r}="Total",{cols["tot"]}{r},{cols["ppa"]}{r})-D{r})<=E{r},"PASS","FAIL"))',
            b.cell(bg=C_OUT, bold=True),
        )

    ws.merge_range(i_head - 2, 0, i_head - 2, 8, "Inverse: power → RS to configure", b.head())
    inv_heads = ["Case", "Bandwidth (MHz)", "W per PA", "Pa (dB)", "Pb", "CRS ports", "Expected RS\n(0.1 dBm)", "Calculated RS\n(0.1 dBm)", "Result"]
    for c, text in enumerate(inv_heads):
        ws.write(i_head - 1, c, text, b.head("#2F75B5" if c < 6 else C_HEAD))
    ws.set_row(i_head - 1, 34)
    for i, case in enumerate(INVERSE_CASES):
        r = i_first + i
        write_input_cells(b, ws, r, case, list("ABCDEFG"))
        ratio = f"IF(F{r}=1,INDEX(PB_RATIO_1P,E{r}+1),INDEX(PB_RATIO_2P,E{r}+1))"
        fac = f"INDEX(BW_NRB,MATCH(B{r},BW_MHZ,0))*MAX(12*10^(D{r}/10),2+IF(F{r}=1,10,8)*10^(D{r}/10)*{ratio})"
        b.f(ws, f"H{r}", f"=INT(10*(10*LOG10(C{r}*1000/({fac})))+0.000001)", b.cell(bg=C_OUT, num="0"))
        b.f(ws, f"I{r}", f'=IF(H{r}=G{r},"PASS","FAIL")', b.cell(bg=C_OUT, bold=True))
    for rng in (f"{res_col}{f_first}:{res_col}{f_last}", f"I{i_first}:I{i_last}", "B3"):
        ws.conditional_format(rng, {"type": "text", "criteria": "containing", "value": "PASS", "format": b.fmt(bg_color="#C6EFCE", font_color="#006100")})
        ws.conditional_format(rng, {"type": "text", "criteria": "containing", "value": "FAIL", "format": b.fmt(bg_color="#FFC7CE", font_color="#9C0006")})


# --------------------------------------------------------------------------- #
# Build
# --------------------------------------------------------------------------- #
def network_note(configs) -> str:
    if not configs:
        return "No configuration dumps were available when this workbook was built."
    total = sum(count for _k, count in configs)
    return (
        f"Operator practice: RRU 40 W/port; typical LTE 20 W/PA (2T cell = 40 W). "
        f"Model checked on all {total:,} cells in ConfigurationData_1 and ConfigurationData_2 "
        f"({len(configs)} distinct combinations — see Network_Configs). "
        "About 14k cells calculate near 20 W/PA (largest class); ~10k near 40 W/PA (exceptional full-port use, "
        "especially many L18 20 MHz 2T with Pa −3 / Pb 1 / RS 182). "
        "Dominant typical pattern: L09 5 MHz 2T2R, Pa 0 / Pb 0 / RS 182 → ~19.8 W/PA (~40 W cell). "
        "32T massive MIMO cells of both regions give the same 78.4 W (Pa −3 / Pb 1 / RS 6.1 vs Pa 0 / Pb 0 / RS 3.1)."
    )


def build(path: Path, cache: dict | None, configs) -> None:
    b = Book(path, cache)
    b.wb.set_properties(
        {
            "title": f"Huawei LTE Power Mapping v{WORKBOOK_VERSION}",
            "subject": "RS / Pa / Pb power mapping and GL TRx budget",
            "author": "4G-Power-Plan-and-Mapping_Huawei",
            "comments": f"Version {WORKBOOK_VERSION} built {WORKBOOK_DATE}",
        }
    )
    filename = path.name
    sheet_version(b, filename)
    sheet_guide(b, network_note(configs), filename)
    sheet_gl_adjust(b)
    sheet_cell_power(b)
    sheet_power_mapping(b)
    sheet_rs_matrix(b)
    sheet_gl(b)
    sheet_network(b, configs)
    sheet_self_check(b)
    sheet_lookup(b)
    for ws in b.wb.worksheets():
        if ws.get_name() not in ("Guide", "Version"):
            stamp_version(b, ws)
    b.wb.get_worksheet_by_name("GL_Adjust").activate()
    b.wb.close()


def recalculate(path: Path) -> dict | None:
    """Recalculate with LibreOffice and return {'Sheet!A1': value} for formula cells."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    import openpyxl

    with tempfile.TemporaryDirectory() as tmp:
        profile = Path(tmp) / "profile"
        (profile / "user").mkdir(parents=True)
        (profile / "user" / "registrymodifications.xcu").write_text(
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<oor:items xmlns:oor="http://openoffice.org/2001/registry">'
            '<item oor:path="/org.openoffice.Office.Calc/Formula/Load">'
            '<prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>'
            "</oor:items>\n"
        )
        outdir = Path(tmp) / "out"
        subprocess.run(
            [soffice, f"-env:UserInstallation=file://{profile}", "--headless", "--convert-to", "xlsx",
             "--outdir", str(outdir), str(path)],
            check=True, capture_output=True, timeout=600,
        )
        formulas = openpyxl.load_workbook(path, data_only=False)
        values = openpyxl.load_workbook(outdir / path.name, data_only=True)
        cache = {}
        for ws in formulas.worksheets:
            vs = values[ws.title]
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        v = vs[cell.coordinate].value
                        cache[f"{ws.title}!{cell.coordinate}"] = "" if v is None else v
        return cache


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--out",
        type=Path,
        default=OUT,
        help=f"Versioned output path (default: {OUT.name})",
    )
    parser.add_argument("--no-recalc", action="store_true", help="Skip the LibreOffice recalculation pass")
    parser.add_argument(
        "--no-latest-copy",
        action="store_true",
        help="Do not also write Huawei_LTE_Power_Mapping.xlsx as a latest alias",
    )
    args = parser.parse_args()

    out: Path = args.out
    if "v" not in out.stem.lower():
        # Always force a version suffix so unversioned names are never the only artifact.
        out = out.with_name(f"{out.stem}_v{WORKBOOK_VERSION}{out.suffix}")

    configs = load_network_configs()
    build(out, None, configs)
    if not args.no_recalc:
        cache = recalculate(out)
        if cache is None:
            print("LibreOffice not found: values will be calculated when the file is opened in Excel.")
        else:
            build(out, cache, configs)
            print(f"Stored {len(cache):,} calculated values")
    if not args.no_latest_copy:
        shutil.copy2(out, OUT_LATEST)
        print(f"Also wrote latest alias {OUT_LATEST.name}")
    print(f"Wrote {out} (v{WORKBOOK_VERSION}, {len(configs)} network combinations)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
