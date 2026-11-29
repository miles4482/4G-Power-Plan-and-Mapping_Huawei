#!/usr/bin/env python3
"""Build Huawei 4G power-plan review workbook from ConfigurationData dumps."""

from __future__ import annotations

from collections import Counter
from pathlib import Path

import xlsxwriter
from pyxlsb import open_workbook

ROOT = Path("/workspace")
OUT = ROOT / "Huawei_4G_Power_Plan_Review.xlsx"

FILE1 = ROOT / "ConfigurationData_1.xlsb"
FILE2 = ROOT / "ConfigurationData_2.xlsb"

BW_RB = {
    "CELL_BW_N6": 6,
    "CELL_BW_N15": 15,
    "CELL_BW_N25": 25,
    "CELL_BW_N50": 50,
    "CELL_BW_N75": 75,
    "CELL_BW_N100": 100,
}

PA_DB = {
    "DB_6_P_A": -6.0,
    "DB_4DOT77_P_A": -4.77,
    "DB_3_P_A": -3.0,
    "DB_1DOT77_P_A": -1.77,
    "DB0_P_A": 0.0,
    "DB1_P_A": 1.0,
    "DB2_P_A": 2.0,
    "DB3_P_A": 3.0,
}

# 3GPP TS 36.213 Table 5.2-1: rhoB/rhoA vs PB and antenna ports
RHO_B_OVER_A = {
    # PB: {1_or_2_ports: ratio, 4_ports: ratio}
    0: {1: 1.0, 2: 5 / 4},
    1: {1: 4 / 5, 2: 1.0},
    2: {1: 3 / 5, 2: 3 / 4},
    3: {1: 2 / 5, 2: 1 / 2},
}


def load_sheet(path: Path, sheet: str):
    with open_workbook(str(path)) as wb:
        with wb.get_sheet(sheet) as s:
            rows = [[c.v for c in row] for row in s.rows()]
    return rows[0], rows[1:]


def col(header, name):
    return header.index(name)


def summarize_file(path: Path, pa_sheet: str) -> dict:
    cell_h, cell = load_sheet(path, "CELL")
    pd_h, pd = load_sheet(path, "PDSCHCFG")
    pa_h, pa = load_sheet(path, pa_sheet)

    enb_i = col(cell_h, "*eNodeB Name")
    name_i = col(cell_h, "*Cell Name")
    bw_i = col(cell_h, "Downlink bandwidth")
    band_i = col(cell_h, "Frequency band")
    trx_i = col(cell_h, "*Cell transmission and reception mode")
    crs_i = col(cell_h, "CRS Port Number")
    active_i = col(cell_h, "Cell active state")
    maxpwr_i = col(cell_h, "Max transmit power allowed(dBm)")
    multi_i = col(cell_h, "Flag of Multi-RRU Cell")

    rsp_i = col(pd_h, "Reference signal power(0.1dBm)")
    pb_i = col(pd_h, "PB")
    limit_i = col(pd_h, "Cell Power Limit(0.01W)")

    paa_i = col(pa_h, "PA for even power distribution(dB)")
    npreo_i = col(pa_h, "Nominal PDSCH-to-RS-EPRE Offset(dB)")

    rs_vals = [int(r[rsp_i]) for r in pd if r[rsp_i] not in (None, "")]
    gl_count = sum(1 for r in cell if "GL" in str(r[name_i] or ""))

    return {
        "path": path.name,
        "cells": len(cell),
        "enbs": len({r[enb_i] for r in cell}),
        "active": Counter(r[active_i] for r in cell),
        "bw": Counter(r[bw_i] for r in cell),
        "band": Counter(str(r[band_i]) for r in cell),
        "trx": Counter(r[trx_i] for r in cell),
        "crs": Counter(r[crs_i] for r in cell),
        "multi_rru": Counter(r[multi_i] for r in cell),
        "max_tx_filled": sum(1 for r in cell if r[maxpwr_i] not in (None, "")),
        "rs_min": min(rs_vals) / 10 if rs_vals else None,
        "rs_max": max(rs_vals) / 10 if rs_vals else None,
        "rs_mode": Counter(round(v / 10, 1) for v in rs_vals).most_common(5),
        "pb": Counter(str(r[pb_i]) for r in pd),
        "pa": Counter(r[paa_i] for r in pa),
        "npreo": Counter(str(r[npreo_i]) for r in pa),
        "power_limit_nonzero": sum(
            1 for r in pd if r[limit_i] not in (None, "", 0, "0")
        ),
        "gl_named_cells": gl_count,
        "pd_rows": len(pd),
        "pa_rows": len(pa),
        "join_ok": len(cell) == len(pd) == len(pa),
    }


def write_counter(ws, start_row, title, counter: Counter, bold):
    ws.write(start_row, 0, title, bold)
    ws.write(start_row, 1, "Count", bold)
    r = start_row + 1
    for k, v in counter.most_common():
        ws.write(r, 0, str(k))
        ws.write(r, 1, v)
        r += 1
    return r + 1


def estimated_max_tx_dbm(rs_dbm: float, pa_db: float, pb: int, n_rb: int, crs_ports: int) -> float:
    """Planning estimate of cell DL max power from RS / Pa / Pb / BW / CRS ports.

    Uses equal-power-symbol approximation commonly applied for Huawei planning:
      P_max ≈ RS + 10*log10(12*N_RB) + 10*log10(rhoA)
    with rhoA = 10^(Pa/10), and a mild Pb/ports correction via average rho.
    This is a planning estimate — validate against Huawei MaxTxPower / RRU rating.
    """
    import math

    rho_a = 10 ** (pa_db / 10.0)
    port_key = 2 if crs_ports >= 4 else 1
    rho_b = rho_a * RHO_B_OVER_A.get(int(pb), RHO_B_OVER_A[1])[port_key]
    # Weighted average over CRS vs non-CRS OFDM symbols (approx 1/7 CRS symbols)
    rho_avg = (6 / 7) * rho_a + (1 / 7) * rho_b
    return rs_dbm + 10 * math.log10(12 * n_rb) + 10 * math.log10(rho_avg)


def build():
    s1 = summarize_file(FILE1, "CELLDLPCPDSCHPA")
    s2 = summarize_file(FILE2, "CellDlpcPdschPa")

    wb = xlsxwriter.Workbook(str(OUT))
    bold = wb.add_format({"bold": True})
    header = wb.add_format({"bold": True, "bg_color": "#1F4E79", "font_color": "white"})
    warn = wb.add_format({"bg_color": "#FFF2CC"})
    ok = wb.add_format({"bg_color": "#C6EFCE"})
    bad = wb.add_format({"bg_color": "#FFC7CE"})
    wrap = wb.add_format({"text_wrap": True, "valign": "top"})
    section = wb.add_format({"bold": True, "font_size": 12, "font_color": "#1F4E79"})
    num = wb.add_format({"num_format": "0.00"})

    # ---------- 00_Observations ----------
    ws = wb.add_worksheet("00_Observations")
    ws.set_column(0, 0, 28)
    ws.set_column(1, 1, 95)
    ws.write(0, 0, "Huawei 4G Power Plan & Mapping — File Review", section)
    ws.write(1, 0, "Target", bold)
    ws.write(
        1,
        1,
        "GL-mode RRU: GSM TRx addition requires LTE power adjustment. Automate Max Tx / RS / Pa-Pb calculations.",
        wrap,
    )
    ws.write(2, 0, "Reviewed files", bold)
    ws.write(
        2,
        1,
        "ConfigurationData_1.xlsb (33,330 cells / 3,177 eNBs) + ConfigurationData_2.xlsb (5,021 cells / 501 eNBs). No eNB overlap.",
        wrap,
    )

    observations = [
        (
            "What the dumps contain",
            "LTE cell MOs only: CELL + PDSCHCFG + CELLDLPCPDSCHPA/CellDlpcPdschPa. "
            "Joins on eNodeB+LocalCellID are complete (1:1). Useful for current RS Power, Pa, Pb, BW, Tx mode, CRS ports.",
        ),
        (
            "What is missing for Max Tx",
            "No RRU model / per-port hardware power, no SectorEquipment / TXBRANCH mapping, no GSM GTRX power, "
            "no dual-mode power-share MO, no Cell Power Limit populated, Max transmit power allowed always empty.",
        ),
        (
            "GL / shared-RRU signal",
            "File1 has 565 cells with 'GL' in the site name (naming hint only). No MO proves GSM+LTE co-residence or power share. "
            "GSM TRx power cannot be derived from these LTE dumps.",
        ),
        (
            "Tx modes present",
            "File1: mostly 2T2R (18.8k) and 4T4R (12.4k); also 1T2R, 8T8R, 32T32R, 64T64R. "
            "File2: 4T4R, 2T2R, 32T32R. Automation must support 1T/2T/4T/8T/32T/64T.",
        ),
        (
            "Dominant Pa/Pb pattern",
            "File1: Pa=DB_3_P_A + Pb=1 is dominant on 4T; Pa=DB0_P_A + Pb=0 common on 2T. "
            "File2: almost all Pa=DB0_P_A, Pb=0. RS Power mostly 18.2 / 17.2 / 15.2 dBm (stored as 0.1 dBm units).",
        ),
        (
            "Bandwidth mix",
            "N100 (20 MHz), N25 (5 MHz / B8), N75 (15 MHz / B1) dominate. Band 3/8/1/41. "
            "N_RB is available via Downlink bandwidth → calculator can use it.",
        ),
        (
            "Automation readiness",
            "PARTIAL. Current dumps are enough to inventory LTE RS/Pa/Pb/BW/Tx and estimate theoretical cell max power. "
            "They are NOT enough to compute safe LTE power after GSM TRx addition on a shared RRU port.",
        ),
        (
            "Recommended next dumps",
            "Export: RRU / RRUBoard / TXBRANCH (or equivalent), SectorEquipmentFunction + Cell mapping, "
            "GSM GCELL/GTRX/GTRXDEV (PWR), any PowerShare / DualMode / GL power MO, and a RRU catalog "
            "(model → max power per port, e.g. 2x40W / 4x40W).",
        ),
    ]
    ws.write(4, 0, "Finding", header)
    ws.write(4, 1, "Comment", header)
    for i, (k, v) in enumerate(observations, start=5):
        ws.write(i, 0, k, bold)
        ws.write(i, 1, v, wrap)
        ws.set_row(i, 48)

    # ---------- 01_Gap_Analysis ----------
    ws = wb.add_worksheet("01_Gap_Analysis")
    ws.set_column(0, 0, 36)
    ws.set_column(1, 1, 18)
    ws.set_column(2, 2, 55)
    ws.set_column(3, 3, 45)
    for c, t in enumerate(
        ["Required input for target", "Status in dump", "Where / how", "Action"]
    ):
        ws.write(0, c, t, header)

    gaps = [
        ("eNodeB / Local Cell ID / Cell Name", "PRESENT", "CELL", "Key for joins"),
        ("Downlink bandwidth → N_RB", "PRESENT", "CELL.Downlink bandwidth", "Map CELL_BW_N* → RB"),
        ("Frequency band", "PRESENT", "CELL.Frequency band", "Filter L09/L18/L21/L26"),
        ("Tx mode (1T/2T/4T/32T…)", "PRESENT", "CELL transmission and reception mode", "Drive port count"),
        ("CRS Port Number", "PRESENT", "CELL.CRS Port Number", "rhoB/rhoA table lookup"),
        ("RS Power", "PRESENT", "PDSCHCFG Reference signal power (0.1dBm)", "÷10 → dBm"),
        ("Pb", "PRESENT", "PDSCHCFG.PB", "Use with Pa & CRS ports"),
        ("Pa", "PRESENT", "CELLDLPCPDSCHPA PA for even power distribution", "Map enum → dB"),
        ("NPREO (PdschEpreOffset)", "PRESENT", "Nominal PDSCH-to-RS-EPRE Offset", "Optional fine-tune"),
        ("Cell / Max Tx Power MO", "EMPTY", "Max transmit power allowed / Cell Power Limit = 0", "Need RRU calc or fill"),
        ("RRU model / hardware rating", "MISSING", "Not in dump", "Export RRU inventory + catalog"),
        ("Power per port (W / dBm)", "MISSING", "Not in dump", "From RRU catalog × configured ports"),
        ("Cell ↔ RRU / sector / port map", "MISSING", "Not in dump", "SectorEquipment / CellToRF export"),
        ("GSM TRx count & PWR", "MISSING", "Not in dump (LTE-only MOs)", "Export GTRX / GTRXDEV"),
        ("GL dual-mode power share", "MISSING", "Not in dump", "Export power-share / concurrent MO"),
        ("Multi-RRU cell flag", "ALWAYS FALSE", "CELL.Flag of Multi-RRU Cell", "OK for now; watch SFN/multi"),
    ]
    for i, row in enumerate(gaps, start=1):
        status = row[1]
        fmt = ok if status == "PRESENT" else (warn if status in ("EMPTY", "ALWAYS FALSE") else bad)
        for c, v in enumerate(row):
            ws.write(i, c, v, fmt if c == 1 else None)

    # ---------- 02_Formula_Method ----------
    ws = wb.add_worksheet("02_Formula_Method")
    ws.set_column(0, 0, 28)
    ws.set_column(1, 1, 100)
    rows = [
        ("Purpose", "Estimate LTE Max Tx and required RS Power change when GSM TRx is added on a shared GL RRU."),
        (
            "Units note",
            "Huawei PDSCHCFG Reference signal power is stored in 0.1 dBm (179 → 17.9 dBm). "
            "Cell Power Limit is 0.01 W when used.",
        ),
        (
            "Pa map",
            "DB_6_P_A=-6; DB_4DOT77_P_A=-4.77; DB_3_P_A=-3; DB_1DOT77_P_A=-1.77; DB0_P_A=0; DB1/DB2/DB3_P_A=+1/+2/+3",
        ),
        (
            "rhoA / rhoB",
            "rhoA = 10^(Pa/10). rhoB/rhoA from 3GPP 36.213 Table 5.2-1 using Pb and antenna ports (1-or-2 vs 4).",
        ),
        (
            "LTE cell power estimate",
            "P_lte_dbm ≈ RS_dBm + 10*log10(12*N_RB) + 10*log10(rho_avg), "
            "rho_avg ≈ (6/7)*rhoA + (1/7)*rhoB. Convert to watts: P_w = 10^((P_dbm-30)/10).",
        ),
        (
            "Multi-TX / ports",
            "If RRU rating is per port: compare per-port LTE power. If rating is total: use total across TX ports. "
            "Tx mode 2T2R/4T4R/32T32R drives port count. CRS ports drive rhoB table (not always equal to TX count).",
        ),
        (
            "GL shared power (linear)",
            "P_rru_avail_w = P_rru_port_rated_w (or total). "
            "P_gsm_w = sum(10^((P_trx_dbm-30)/10)) over GSM TRx on that port/RRU. "
            "P_lte_allow_w = P_rru_avail_w - P_gsm_w - margin_w. "
            "If P_lte_current_w > P_lte_allow_w → reduce RS Power by "
            "delta_db = 10*log10(P_lte_current_w / P_lte_allow_w).",
        ),
        (
            "TRx addition workflow",
            "1) Identify shared RRU/port for target GSM cell. "
            "2) Current GSM TRx power sum + new TRx power. "
            "3) Recompute LTE allow power. "
            "4) Propose new RS Power (and keep Pa/Pb unless policy changes). "
            "5) Output MML / CME change list for PDSCHCFG.",
        ),
        (
            "Validation",
            "Cross-check against Huawei MaxTxPower / RRU board docs and field CME calculated power. "
            "Massive MIMO (32T/64T) needs product-specific rules — do not use simple port×power without catalog.",
        ),
    ]
    ws.write(0, 0, "Topic", header)
    ws.write(0, 1, "Detail", header)
    for i, (k, v) in enumerate(rows, start=1):
        ws.write(i, 0, k, bold)
        ws.write(i, 1, v, wrap)
        ws.set_row(i, 40)

    # rho table
    ws2 = wb.add_worksheet("02b_rhoB_rhoA_Table")
    ws2.write(0, 0, "Pb", header)
    ws2.write(0, 1, "1 or 2 antenna ports", header)
    ws2.write(0, 2, "4 antenna ports", header)
    for i, pb in enumerate(range(4), start=1):
        ws2.write(i, 0, pb)
        ws2.write(i, 1, RHO_B_OVER_A[pb][1])
        ws2.write(i, 2, RHO_B_OVER_A[pb][2])

    # ---------- 03_Dump_Inventory ----------
    ws = wb.add_worksheet("03_Dump_Inventory")
    ws.set_column(0, 0, 28)
    ws.set_column(1, 2, 22)
    ws.write(0, 0, "Metric", header)
    ws.write(0, 1, "ConfigurationData_1", header)
    ws.write(0, 2, "ConfigurationData_2", header)

    metrics = [
        ("Cells", s1["cells"], s2["cells"]),
        ("Unique eNodeBs", s1["enbs"], s2["enbs"]),
        ("PDSCHCFG rows", s1["pd_rows"], s2["pd_rows"]),
        ("PA rows", s1["pa_rows"], s2["pa_rows"]),
        ("1:1 join OK", str(s1["join_ok"]), str(s2["join_ok"])),
        ("GL-named cells", s1["gl_named_cells"], s2["gl_named_cells"]),
        ("RS Power min (dBm)", s1["rs_min"], s2["rs_min"]),
        ("RS Power max (dBm)", s1["rs_max"], s2["rs_max"]),
        ("Max Tx allowed filled", s1["max_tx_filled"], s2["max_tx_filled"]),
        ("Cell Power Limit nonzero", s1["power_limit_nonzero"], s2["power_limit_nonzero"]),
    ]
    for i, (m, a, b) in enumerate(metrics, start=1):
        ws.write(i, 0, m)
        ws.write(i, 1, a)
        ws.write(i, 2, b)

    r = len(metrics) + 3
    r = write_counter(ws, r, "File1 Tx modes", s1["trx"], bold)
    r = write_counter(ws, r, "File1 BW", s1["bw"], bold)
    r = write_counter(ws, r, "File1 Band", s1["band"], bold)
    r = write_counter(ws, r, "File1 Pa", s1["pa"], bold)
    r = write_counter(ws, r, "File1 Pb", s1["pb"], bold)
    r = write_counter(ws, r, "File2 Tx modes", s2["trx"], bold)
    r = write_counter(ws, r, "File2 Pa", s2["pa"], bold)
    r = write_counter(ws, r, "File2 Pb", s2["pb"], bold)

    # ---------- 04_GL_Calculator ----------
    ws = wb.add_worksheet("04_GL_Power_Calculator")
    ws.set_column(0, 0, 40)
    ws.set_column(1, 1, 18)
    ws.set_column(2, 2, 70)
    ws.write(0, 0, "GL / TRx-addition LTE power calculator (fill yellow inputs)", section)
    ws.write(1, 0, "Parameter", header)
    ws.write(1, 1, "Value", header)
    ws.write(1, 2, "Notes", header)

    inputs = [
        ("RRU model", "RRU5508", "From inventory"),
        ("RRU rated power per port (W)", 40, "Hardware catalog"),
        ("Number of TX ports used by LTE", 2, "From Tx mode / port map"),
        ("RRU rating basis", "PER_PORT", "PER_PORT or TOTAL"),
        ("Current GSM TRx powers (dBm list)", "43,43", "Comma-separated existing TRx"),
        ("New GSM TRx power (dBm)", 43, "TRx being added"),
        ("New GSM TRx count", 1, "How many TRx added"),
        ("Power margin (W)", 1, "Engineering margin"),
        ("LTE RS Power current (dBm)", 18.2, "From PDSCHCFG /10"),
        ("Pa (dB)", 0, "Mapped from PA enum"),
        ("Pb", 0, "From PDSCHCFG"),
        ("N_RB", 25, "From BW map"),
        ("CRS ports", 2, "1/2/4"),
    ]
    for i, (p, v, n) in enumerate(inputs, start=2):
        ws.write(i, 0, p)
        ws.write(i, 1, v, warn)
        ws.write(i, 2, n)

    # formulas in Excel for interactive calc
    # Row refs: B2 model ... B14 crs
    # We'll place computed block starting row 17
    ws.write(16, 0, "Computed", header)
    ws.write(16, 1, "Result", header)
    ws.write(16, 2, "Formula / meaning", header)

    # Helper cells with named positions:
    # B3 rated W, B4 n ports, B5 basis, B6 gsm list, B7 new trx dbm, B8 new count, B9 margin
    # B10 rs, B11 pa, B12 pb, B13 nrb, B14 crs
    formulas = [
        (
            "GSM current power (W)",
            '=IF(B6="",0,SUMPRODUCT(10^((FILTERXML("<t><s>"&SUBSTITUTE(B6,",","</s><s>")&"</s></t>","//s")-30)/10)))',
            "Linear sum of existing GSM TRx (Excel 365/FILTERXML approach may need Power Query; see Python tool)",
        ),
        (
            "GSM new power (W)",
            "=B8*10^((B7-30)/10)",
            "New TRx linear power",
        ),
        (
            "RRU available for LTE+GSM (W)",
            '=IF(UPPER(B5)="TOTAL",B3,B3*B4)',
            "PER_PORT → rated×ports; TOTAL → rated",
        ),
        (
            "LTE allow after TRx add (W)",
            "=MAX(0,B19-B17-B18-B9)",
            "Available − GSM current − GSM new − margin",
        ),
        (
            "rhoA",
            "=10^(B11/10)",
            "From Pa",
        ),
        (
            "rhoB/rhoA",
            '=IF(B14>=4,CHOOSE(B12+1,1.25,1,0.75,0.5),CHOOSE(B12+1,1,0.8,0.6,0.4))',
            "3GPP table",
        ),
        (
            "rho_avg",
            "=(6/7)*B21+(1/7)*B21*B22",
            "CRS symbol weighting approx",
        ),
        (
            "LTE current max estimate (dBm)",
            "=B10+10*LOG10(12*B13)+10*LOG10(B23)",
            "Planning estimate",
        ),
        (
            "LTE current max estimate (W)",
            "=10^((B24-30)/10)",
            "Linear",
        ),
        (
            "RS Power delta required (dB)",
            '=IF(B20<=0,"INSUFFICIENT_RRU",IF(B25<=B20,0,10*LOG10(B25/B20)))',
            "Reduce RS by this amount if positive",
        ),
        (
            "Proposed new RS Power (dBm)",
            '=IF(B26="INSUFFICIENT_RRU","N/A",B10-B26)',
            "Keep Pa/Pb unless policy says otherwise",
        ),
        (
            "Proposed RS for CME (0.1dBm)",
            '=IF(ISNUMBER(B27),ROUND(B27*10,0),"N/A")',
            "PDSCHCFG Reference signal power field",
        ),
    ]
    # Because FILTERXML may not work everywhere, overwrite GSM current with a simpler helper note
    # and provide Python-backed calc. Still keep other formulas.
    formulas[0] = (
        "GSM current power (W) [manual/Python]",
        40,  # default example: two 43 dBm ≈ 20+20=40W — user replaces
        "Replace with linear sum from Python tool or enter manually (Excel FILTERXML not portable)",
    )

    for i, (p, v, n) in enumerate(formulas, start=17):
        ws.write(i, 0, p)
        if isinstance(v, str) and v.startswith("="):
            # Adjust formula row numbers to absolute known rows
            ws.write_formula(i, 1, v)
        else:
            ws.write(i, 1, v, warn if i == 17 else num)
        ws.write(i, 2, n, wrap)
        ws.set_row(i, 30)

    # Fix formula references carefully with explicit cells instead of the messy auto ones
    # Rebuild computed section with correct fixed formulas
    for row in range(17, 29):
        ws.write(row, 0, "")
        ws.write(row, 1, "")
        ws.write(row, 2, "")

    calc_rows = [
        (17, "GSM current power (W)", 40, "Enter linear watts sum of existing TRx (or use Python tool)"),
        (18, "GSM new power (W)", "=B8*10^((B7-30)/10)", "New TRx linear power"),
        (19, "RRU available LTE+GSM (W)", '=IF(UPPER(B5)="TOTAL",B3,B3*B4)', "PER_PORT or TOTAL"),
        (20, "LTE allow after add (W)", "=MAX(0,B19-B17-B18-B9)", "Headroom for LTE"),
        (21, "rhoA", "=10^(B11/10)", "From Pa dB"),
        (22, "rhoB/rhoA", '=IF(B14>=4,CHOOSE(B12+1,5/4,1,3/4,1/2),CHOOSE(B12+1,1,4/5,3/5,2/5))', "3GPP 36.213"),
        (23, "rho_avg", "=(6/7)*B21+(1/7)*B21*B22", "Approx symbol average"),
        (24, "LTE current estimate (dBm)", "=B10+10*LOG10(12*B13)+10*LOG10(B23)", "Planning estimate"),
        (25, "LTE current estimate (W)", "=10^((B24-30)/10)", "Linear watts"),
        (26, "RS delta to reduce (dB)", '=IF(B20<=0,"INSUFFICIENT",IF(B25<=B20,0,10*LOG10(B25/B20)))', "0 means no change"),
        (27, "Proposed RS Power (dBm)", '=IF(B26="INSUFFICIENT","N/A",ROUND(B10-B26,1))', "New RS"),
        (28, "Proposed RS CME (0.1 dBm)", '=IF(ISNUMBER(B27),ROUND(B27*10,0),"N/A")', "PDSCHCFG value"),
    ]
    ws.write(16, 0, "Computed", header)
    ws.write(16, 1, "Result", header)
    ws.write(16, 2, "Notes", header)
    for r, p, v, n in calc_rows:
        ws.write(r, 0, p)
        if isinstance(v, str) and v.startswith("="):
            ws.write_formula(r, 1, v)
        else:
            ws.write(r, 1, v, warn)
        ws.write(r, 2, n, wrap)

    ws.write(30, 0, "Worked example (defaults)", bold)
    ws.write(
        30,
        1,
        "2x40W RRU, 2T LTE on both ports (80W total), two existing GSM 43 dBm TRx (40W) + one new 43 dBm (20W) "
        "→ 20W left for LTE. If LTE estimate > 20W, RS is reduced accordingly.",
        wrap,
    )
    ws.set_row(30, 45)

    # ---------- 05_Required_Exports ----------
    ws = wb.add_worksheet("05_Required_Exports")
    ws.set_column(0, 0, 28)
    ws.set_column(1, 1, 70)
    ws.set_column(2, 2, 40)
    ws.write(0, 0, "Export package", header)
    ws.write(0, 1, "Why needed", header)
    ws.write(0, 2, "Priority", header)
    exports = [
        ("LTE CELL + PDSCHCFG + PA", "Already provided — baseline RS/Pa/Pb/BW/Tx", "HAVE"),
        ("RRU / Board inventory", "Hardware max power per port by model", "P0"),
        ("SectorEquipment / Cell RF map", "Which RRU/port serves which LTE cell & GSM cell", "P0"),
        ("TXBRANCH (port power / attenuation)", "Actual port assignment and configured power", "P0"),
        ("GSM GTRX / GTRXDEV (+PWR)", "Current & planned TRx power on shared RRU", "P0"),
        ("Power share / dual-mode MO", "Vendor GL concurrent power policy if configured", "P1"),
        ("RRU catalog sheet", "Model → rated W, bands, GL capable, ports", "P0"),
        ("Planned TRx addition list", "Site, sector, band, TRx count, target PWR", "P0"),
    ]
    for i, row in enumerate(exports, start=1):
        fmt = ok if row[2] == "HAVE" else (bad if row[2] == "P0" else warn)
        for c, v in enumerate(row):
            ws.write(i, c, v, fmt if c == 2 else None)

    # ---------- 06_Automation_Design ----------
    ws = wb.add_worksheet("06_Automation_Design")
    ws.set_column(0, 0, 24)
    ws.set_column(1, 1, 95)
    design = [
        (
            "Stage 0 — Inputs",
            "Ingest LTE dumps (current), RRU catalog, RF mapping, GSM TRx, planned TRx-add list.",
        ),
        (
            "Stage 1 — Normalize",
            "Map BW→N_RB, PA enum→dB, Tx mode→port count, RS 0.1dBm→dBm, build cell key (eNB, LocalCellID).",
        ),
        (
            "Stage 2 — Estimate LTE Pmax",
            "Compute planning Max Tx from RS/Pa/Pb/N_RB/CRS; optionally override with vendor MaxTx if present.",
        ),
        (
            "Stage 3 — Shared budget",
            "Per RRU/port: rated power − ΣGSM TRx (current+new) − margin = LTE allow.",
        ),
        (
            "Stage 4 — Propose RS",
            "If LTE current > allow, delta_db = 10*log10(current/allow); new_RS = old_RS − delta. Keep Pa/Pb.",
        ),
        (
            "Stage 5 — Outputs",
            "Excel change list + optional MML: MOD PDSCHCFG (ReferenceSignalPower). Flag sites with insufficient RRU headroom.",
        ),
        (
            "Script in repo",
            "tools/lte_power_calc.py — batch calculator once RRU/GSM inputs are supplied; "
            "tools/build_power_review_workbook.py regenerates this review.",
        ),
    ]
    ws.write(0, 0, "Stage", header)
    ws.write(0, 1, "Description", header)
    for i, (k, v) in enumerate(design, start=1):
        ws.write(i, 0, k, bold)
        ws.write(i, 1, v, wrap)
        ws.set_row(i, 36)

    # ---------- 07_Comments_To_Meet_Target ----------
    ws = wb.add_worksheet("07_Comments_To_Meet_Target")
    ws.set_column(0, 0, 18)
    ws.set_column(1, 1, 100)
    comments = [
        (
            "Verdict",
            "Attached files are a good LTE parameter baseline, but they alone cannot deliver GL TRx-addition "
            "power automation. Hardware power and GSM TRx budgets are the blocking gaps.",
        ),
        (
            "Use now",
            "You can already automate: inventory of RS/Pa/Pb/BW/Tx per cell, consistency checks "
            "(unusual Pa/Pb vs Tx mode), and theoretical LTE Max Tx estimates.",
        ),
        (
            "Cannot do yet",
            "Cannot compute how much LTE RS must drop after adding GSM TRx on a shared RRU, because "
            "RRU rating and GSM TRx power/mapping are absent.",
        ),
        (
            "Pa/Pb note",
            "Do not change Pa/Pb for TRx-addition power carve-out unless RF policy requires it. "
            "Primary lever is Reference signal power (and/or RRU power share). Pa/Pb mainly set PDSCH vs CRS balance.",
        ),
        (
            "1T/2T/4T/32T",
            "Port count must come from Tx mode + RF mapping, not CRS ports alone. "
            "32T/64T (Band 41 present in dumps) need Massive MIMO-specific catalog rules.",
        ),
        (
            "File split",
            "Two dumps look like two network regions (no eNB overlap). Automation should accept multiple "
            "ConfigurationData_*.xlsb files and concatenate on the same schema.",
        ),
        (
            "Next ask",
            "Please share: (1) RRU inventory with model & port power, (2) cell-to-RRU mapping, "
            "(3) GSM TRx power export, (4) planned TRx addition list. Then the calculator can produce "
            "site-level LTE RS Power change lists automatically.",
        ),
    ]
    ws.write(0, 0, "Item", header)
    ws.write(0, 1, "Comment", header)
    for i, (k, v) in enumerate(comments, start=1):
        ws.write(i, 0, k, bold)
        ws.write(i, 1, v, wrap)
        ws.set_row(i, 48)

    # Example estimate sanity check sheet using a few sample cells
    ws = wb.add_worksheet("08_Sample_Estimates")
    ws.set_column(0, 8, 16)
    headers = [
        "Source",
        "eNodeB",
        "Cell",
        "Tx",
        "BW",
        "RS_dBm",
        "Pa_dB",
        "Pb",
        "Est_MaxTx_dBm",
    ]
    for c, t in enumerate(headers):
        ws.write(0, c, t, header)

    samples = []
    for path, pa_sheet in [
        (FILE1, "CELLDLPCPDSCHPA"),
        (FILE2, "CellDlpcPdschPa"),
    ]:
        cell_h, cell = load_sheet(path, "CELL")
        pd_h, pd = load_sheet(path, "PDSCHCFG")
        pa_h, pa = load_sheet(path, pa_sheet)
        pd_map = {
            (r[col(pd_h, "*eNodeB Name")], str(r[col(pd_h, "*Local cell ID")])): r
            for r in pd
        }
        pa_map = {
            (r[col(pa_h, "*eNodeB Name")], str(r[col(pa_h, "*Local cell ID")])): r
            for r in pa
        }
        for r in cell[:6]:
            key = (r[col(cell_h, "*eNodeB Name")], str(r[col(cell_h, "*Local Cell ID")]))
            if key not in pd_map or key not in pa_map:
                continue
            bw = r[col(cell_h, "Downlink bandwidth")]
            n_rb = BW_RB.get(bw, 0)
            rs = int(pd_map[key][col(pd_h, "Reference signal power(0.1dBm)")]) / 10
            pb = int(pd_map[key][col(pd_h, "PB")])
            pa_enum = pa_map[key][col(pa_h, "PA for even power distribution(dB)")]
            pa_db = PA_DB.get(pa_enum, 0.0)
            crs = r[col(cell_h, "CRS Port Number")]
            crs_n = int(str(crs).replace("CRS_PORT_", "") or "2")
            est = estimated_max_tx_dbm(rs, pa_db, pb, n_rb, crs_n) if n_rb else None
            samples.append(
                [
                    path.name,
                    key[0],
                    r[col(cell_h, "*Cell Name")],
                    r[col(cell_h, "*Cell transmission and reception mode")],
                    bw,
                    rs,
                    pa_db,
                    pb,
                    round(est, 2) if est is not None else None,
                ]
            )

    for i, row in enumerate(samples, start=1):
        for c, v in enumerate(row):
            ws.write(i, c, v)

    wb.close()
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    build()
