#!/usr/bin/env python3
"""Build Huawei LTE cell power calculator Excel (Inputs → Formula → Output)."""

from pathlib import Path

import xlsxwriter

WORKBOOK_VERSION = "1.0.0"
OUT = Path(f"/workspace/Huawei_LTE_Cell_Power_Calculator_v{WORKBOOK_VERSION}.xlsx")
OUT_LATEST = Path("/workspace/Huawei_LTE_Cell_Power_Calculator.xlsx")

SAMPLES = [
    # bw, tx, pa, pb, rs_01dbm, fill
    (20, 2, -3, 1, 182, "#FFFF99"),
    (20, 2, -1.77, 1, 169.5, "#C6EFCE"),
    (20, 2, -1.77, 0, 182, "#F8CBAD"),
    (20, 2, 0, 0, 182, "#F8CBAD"),
]


def build() -> None:
    wb = xlsxwriter.Workbook(str(OUT))

    title = wb.add_format({"bold": True, "font_size": 14, "font_color": "#1F4E79"})
    section_in = wb.add_format(
        {"bold": True, "align": "center", "valign": "vcenter", "bg_color": "#BDD7EE", "border": 1}
    )
    section_mid = wb.add_format(
        {"bold": True, "align": "center", "valign": "vcenter", "bg_color": "#FFF2CC", "border": 1}
    )
    section_out = wb.add_format(
        {"bold": True, "align": "center", "valign": "vcenter", "bg_color": "#E2EFDA", "border": 1}
    )
    hdr = wb.add_format(
        {
            "bold": True,
            "align": "center",
            "valign": "vcenter",
            "text_wrap": True,
            "bg_color": "#A9D08E",
            "border": 1,
        }
    )
    note = wb.add_format({"text_wrap": True, "valign": "top"})
    bold = wb.add_format({"bold": True})
    border_l = wb.add_format({"border": 1, "align": "left"})
    warn = wb.add_format({"bg_color": "#FFF2CC", "border": 1})

    # -------------------- Power_Calc --------------------
    ws = wb.add_worksheet("Power_Calc")
    ws.hide_gridlines(2)
    ws.set_row(0, 22)
    ws.set_row(2, 40)
    widths = {
        "A": 3,
        "B": 12,
        "C": 12,
        "D": 10,
        "E": 12,
        "F": 18,
        "G": 12,
        "H": 12,
        "I": 12,
        "J": 12,
        "K": 16,
        "L": 14,
        "M": 14,
        "N": 10,
        "P": 14,
        "Q": 14,
    }
    for col, w in widths.items():
        ws.set_column(f"{col}:{col}", w)

    ws.merge_range("B1:N1", "Huawei LTE Cell Power Calculator (Pa / Pb / RS → Max Tx)", title)
    ws.merge_range("B2:F2", "Inputs", section_in)
    ws.merge_range("G2:L2", "Formula here", section_mid)
    ws.merge_range("M2:N2", "Output", section_out)

    headers = [
        ("B", "Bandwidth\n(CELL)"),
        ("C", "TxRxMode\n(CELL)"),
        ("D", "Pa"),
        ("E", "Pb\n(PDSCHCFG)"),
        ("F", "ReferenceSignalPwr\n(PDSCHCFG)"),
        ("G", "EPRE_a\n(dBm)"),
        ("H", "EPRE_b\n(dBm)"),
        ("I", "Type A\n(dBm)"),
        ("J", "Type B\n(dBm)"),
        ("K", "MAX(Type A, Type B)\n(dBm)"),
        ("L", "MAX(Type A, Type B)\n(W)"),
        ("M", "CELL TOTAL\nPOWER"),
        ("N", "Per PA"),
    ]
    for col, text in headers:
        ws.write(f"{col}3", text, hdr)
    ws.write("P3", "NRB (helper)", bold)
    ws.write("Q3", "ρB/ρA (helper)", bold)

    n_sample = len(SAMPLES)
    n_blank = 16
    total_rows = n_sample + n_blank

    def row_formats(fill):
        base = {"border": 1, "align": "center"}
        formats = {
            "input": wb.add_format({**base, "bg_color": "#DDEBF7", "num_format": "0.##"}),
            "g": wb.add_format({**base, "num_format": "0.00"}),
            "h": wb.add_format({**base, "num_format": "0"}),
            "ijk": wb.add_format({**base, "num_format": "0"}),
            "l": wb.add_format({**base, "num_format": "0"}),
            "m": wb.add_format({**base, "num_format": "0.000"}),
            "n": wb.add_format({**base, "num_format": "0"}),
            "helper": wb.add_format({"num_format": "0.##", "font_color": "#808080"}),
        }
        if fill:
            for key in ("input", "g", "h", "ijk", "l", "m", "n"):
                formats[key].set_bg_color(fill)
        return formats

    for i in range(total_rows):
        r = 4 + i
        fill = SAMPLES[i][5] if i < n_sample else None
        fmt = row_formats(fill)

        if i < n_sample:
            bw, tx, pa, pb, rs, _ = SAMPLES[i]
            ws.write_number(f"B{r}", bw, fmt["input"])
            ws.write_number(f"C{r}", tx, fmt["input"])
            ws.write_number(f"D{r}", pa, fmt["input"])
            ws.write_number(f"E{r}", pb, fmt["input"])
            ws.write_number(f"F{r}", rs, fmt["input"])
        else:
            for col in ("B", "C", "D", "E", "F"):
                ws.write_blank(f"{col}{r}", None, fmt["input"])

        nrb = f"VLOOKUP(B{r},'Lookup Tables'!$A$2:$B$7,2,FALSE)"
        ratio = (
            f"IF(C{r}=1,"
            f"VLOOKUP(E{r},'Lookup Tables'!$D$2:$F$5,2,FALSE),"
            f"VLOOKUP(E{r},'Lookup Tables'!$D$2:$F$5,3,FALSE))"
        )
        rho_a = f"10^(D{r}/10)"
        rho_b = f"(({rho_a})*({ratio}))"
        rs_dbm = f"(F{r}/10)"
        guard = f'IF(OR(B{r}="",C{r}="",F{r}=""),""'

        ws.write_formula(f"G{r}", f"={guard},{rs_dbm}+D{r})", fmt["g"])
        ws.write_formula(
            f"H{r}", f"={guard},ROUND({rs_dbm}+10*LOG10({rho_b}),0))", fmt["h"]
        )
        ws.write_formula(
            f"I{r}",
            f"={guard},ROUND({rs_dbm}+10*LOG10(({rho_a})*12*({nrb})),0))",
            fmt["ijk"],
        )
        ws.write_formula(
            f"J{r}",
            f"={guard},ROUND({rs_dbm}+10*LOG10(2*({nrb})+({rho_b})*8*({nrb})),0))",
            fmt["ijk"],
        )
        ws.write_formula(f"K{r}", f"={guard},MAX(I{r},J{r}))", fmt["ijk"])

        # CELL TOTAL from linear Type A/B factors × TX (precise watts)
        fa = f"({rho_a})*12*({nrb})*C{r}"
        fb = f"2*({nrb})*C{r}+({rho_b})*8*({nrb})*C{r}"
        ws.write_formula(
            f"M{r}",
            f"={guard},10^(({rs_dbm}-30)/10)*MAX({fa},{fb}))",
            fmt["m"],
        )
        # Per PA and MAX(W) from precise total (not from rounded MAX dBm)
        ws.write_formula(f"N{r}", f"={guard},ROUND(M{r}/C{r},0))", fmt["n"])
        ws.write_formula(f"L{r}", f"={guard},N{r})", fmt["l"])
        ws.write_formula(f"P{r}", f"={guard},{nrb})", fmt["helper"])
        ws.write_formula(f"Q{r}", f"={guard},{ratio})", fmt["helper"])

    last = 3 + total_rows
    ws.data_validation(f"B4:B{last}", {"validate": "list", "source": "'Lookup Tables'!$A$2:$A$7"})
    ws.data_validation(f"C4:C{last}", {"validate": "list", "source": "1,2,4,8,32,64"})
    ws.data_validation(f"D4:D{last}", {"validate": "list", "source": "-6,-4.77,-3,-1.77,0,1,2,3"})
    ws.data_validation(f"E4:E{last}", {"validate": "list", "source": "'Lookup Tables'!$D$2:$D$5"})

    ws.write("B25", "How to use", bold)
    ws.merge_range(
        "B26:N28",
        "1) Fill blue Inputs: Bandwidth (MHz), TxRxMode, Pa (dB), Pb (0-3), "
        "ReferenceSignalPwr in Huawei 0.1 dBm units (182 = 18.2 dBm).\n"
        "2) Formula columns calculate automatically from Lookup Tables.\n"
        "3) Outputs: CELL TOTAL POWER (W) and Per PA (W/port). "
        "For GL TRx addition use GL_Budget sheet to get LTE allow watts, then reduce RS until TOTAL ≤ allow.",
        note,
    )

    # -------------------- Lookup Tables --------------------
    lk = wb.add_worksheet("Lookup Tables")
    lk_hdr = wb.add_format(
        {"bold": True, "bg_color": "#1F4E79", "font_color": "white", "border": 1}
    )
    lk_cell = wb.add_format({"border": 1, "align": "center"})
    lk.set_column("A:A", 24)
    lk.set_column("B:B", 36)
    lk.set_column("D:D", 14)
    lk.set_column("E:E", 28)
    lk.set_column("F:F", 38)

    lk.write("A1", "Cell Bandwidth (MHz)", lk_hdr)
    lk.write("B1", "Maximum Number of Available RBs", lk_hdr)
    for i, (bw, rb) in enumerate(
        [(1.4, 6), (3, 15), (5, 25), (10, 50), (15, 75), (20, 100)], start=2
    ):
        lk.write_number(f"A{i}", bw, lk_cell)
        lk.write_number(f"B{i}", rb, lk_cell)

    lk.write("D1", "PDSCHCfg.PB", lk_hdr)
    lk.write("E1", "ρB/ρA (One Antenna Port)", lk_hdr)
    lk.write("F1", "ρB/ρA (Two or Four Antenna Ports)", lk_hdr)
    for i, (pb, one, two) in enumerate(
        [(0, 1, 1.25), (1, 0.8, 1), (2, 0.6, 0.75), (3, 0.4, 0.5)], start=2
    ):
        lk.write_number(f"D{i}", pb, lk_cell)
        lk.write_number(f"E{i}", one, lk_cell)
        lk.write_number(f"F{i}", two, lk_cell)

    lk.write("A9", "Pa enum map (from CME / dumps)", bold)
    lk.write("A10", "CME / dump value", lk_hdr)
    lk.write("B10", "Pa (dB)", lk_hdr)
    for i, (enum, db) in enumerate(
        [
            ("DB_6_P_A", -6),
            ("DB_4DOT77_P_A", -4.77),
            ("DB_3_P_A", -3),
            ("DB_1DOT77_P_A", -1.77),
            ("DB0_P_A", 0),
            ("DB1_P_A", 1),
            ("DB2_P_A", 2),
            ("DB3_P_A", 3),
        ],
        start=11,
    ):
        lk.write(f"A{i}", enum, lk_cell)
        lk.write_number(f"B{i}", db, lk_cell)

    # -------------------- Formula_Reference --------------------
    fr = wb.add_worksheet("Formula_Reference")
    fr.set_column("A:A", 28)
    fr.set_column("B:B", 105)
    fr_hdr = wb.add_format({"bold": True, "bg_color": "#1F4E79", "font_color": "white"})
    fr.write("A1", "Field", fr_hdr)
    fr.write("B1", "Excel formula logic", fr_hdr)
    for i, (a, b) in enumerate(
        [
            ("RS_dBm", "ReferenceSignalPwr / 10   (Huawei CME stores 0.1 dBm)"),
            ("ρA", "10^(Pa/10)"),
            ("ρB/ρA", "3GPP 36.213 Table 5.2-1 from Pb + antenna ports"),
            ("ρB", "ρA × (ρB/ρA)"),
            ("EPRE_a", "RS_dBm + Pa"),
            ("EPRE_b", "RS_dBm + 10*LOG10(ρB)   [rounded to integer like your sheet]"),
            ("Type A (dBm)", "RS_dBm + 10*LOG10(ρA × 12 × NRB)"),
            ("Type B (dBm)", "RS_dBm + 10*LOG10(2×NRB + ρB×8×NRB)"),
            ("MAX dBm", "MAX(Type A, Type B)"),
            (
                "CELL TOTAL POWER",
                "10^((RS_dBm-30)/10) × MAX(ρA×12×NRB×Ntx, 2×NRB×Ntx + ρB×8×NRB×Ntx)",
            ),
            ("Per PA / MAX W", "ROUND(CELL TOTAL / TxRxMode, 0)  [use precise total, not rounded MAX dBm]"),
        ],
        start=2,
    ):
        fr.write(f"A{i}", a, bold)
        fr.write(f"B{i}", b, note)
        fr.set_row(i - 1, 26)

    # -------------------- GL_Budget --------------------
    gl = wb.add_worksheet("GL_Budget")
    gl.set_column("A:A", 42)
    gl.set_column("B:B", 18)
    gl.set_column("C:C", 72)
    gl.write("A1", "GL shared RRU — LTE power after GSM TRx addition", title)
    gl.write("A3", "Parameter", hdr)
    gl.write("B3", "Value", hdr)
    gl.write("C3", "Notes", hdr)
    for i, (p, v, n) in enumerate(
        [
            ("RRU rated power per port (W)", 40, "Hardware catalog"),
            ("TX ports used", 2, "From TxRxMode"),
            ("Rating basis (PER_PORT/TOTAL)", "PER_PORT", "PER_PORT multiplies by TX ports"),
            ("Existing GSM TRx linear power (W)", 40, "Sum of existing TRx in watts"),
            ("New GSM TRx power (dBm)", 43, "TRx being added"),
            ("New GSM TRx count", 1, ""),
            ("Engineering margin (W)", 1, ""),
        ],
        start=4,
    ):
        gl.write(f"A{i}", p, border_l)
        gl.write(f"B{i}", v, warn)
        gl.write(f"C{i}", n)

    gl.write("A12", "Computed", hdr)
    gl.write("B12", "Result", hdr)
    gl.write("C12", "Notes", hdr)
    gl.write("A13", "GSM new power (W)", border_l)
    gl.write_formula("B13", "=B9*10^((B8-30)/10)")
    gl.write("C13", "New TRx linear watts")
    gl.write("A14", "RRU available for LTE+GSM (W)", border_l)
    gl.write_formula('B14', '=IF(UPPER(B6)="TOTAL",B4,B4*B5)')
    gl.write("A15", "LTE allow after TRx add (W)", border_l)
    gl.write_formula("B15", "=MAX(0,B14-B7-B13-B10)")
    gl.write("C15", "CELL TOTAL POWER on Power_Calc must be ≤ this value")
    gl.write("A17", "Usage", bold)
    gl.merge_range(
        "A18:C20",
        "If Power_Calc CELL TOTAL > LTE allow, reduce ReferenceSignalPwr. "
        "Approx delta RS (dB) = 10*LOG10(current_total / allow). "
        "New RS_01dBm ≈ ROUND((old_RS_dBm - delta)*10, 0).",
        note,
    )

    ws = wb.get_worksheet_by_name("Power_Calc")
    ws.write(
        "N1",
        f"v{WORKBOOK_VERSION}",
        wb.add_format({"bold": True, "font_color": "#595959", "align": "right"}),
    )
    wb.set_properties(
        {
            "title": f"Huawei LTE Cell Power Calculator v{WORKBOOK_VERSION}",
            "author": "4G-Power-Plan-and-Mapping_Huawei",
        }
    )
    wb.close()
    import shutil

    shutil.copy2(OUT, OUT_LATEST)
    print(f"Wrote {OUT} (v{WORKBOOK_VERSION})")
    print(f"Also wrote latest alias {OUT_LATEST.name}")


if __name__ == "__main__":
    build()
