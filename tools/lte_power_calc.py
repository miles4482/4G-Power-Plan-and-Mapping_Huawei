#!/usr/bin/env python3
"""Huawei LTE / GL shared-RRU power calculator.

Uses LTE ConfigurationData dumps for RS / Pa / Pb / BW / Tx.
Requires additional CSV inputs for RRU rating, cell↔RRU mapping, and GSM TRx
before TRx-addition LTE RS proposals can be produced.
"""

from __future__ import annotations

import argparse
import csv
import math
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple

from pyxlsb import open_workbook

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

RHO_B_OVER_A = {
    0: {1: 1.0, 2: 5 / 4},
    1: {1: 4 / 5, 2: 1.0},
    2: {1: 3 / 5, 2: 3 / 4},
    3: {1: 2 / 5, 2: 1 / 2},
}

TX_PORTS = {
    "1T1R": 1,
    "1T2R": 1,
    "2T2R": 2,
    "2T4R": 2,
    "4T4R": 4,
    "8T8R": 8,
    "32T32R": 32,
    "64T64R": 64,
}


def dbm_to_w(dbm: float) -> float:
    return 10 ** ((dbm - 30.0) / 10.0)


def w_to_dbm(watts: float) -> float:
    if watts <= 0:
        return float("-inf")
    return 10 * math.log10(watts) + 30.0


def rho_avg(pa_db: float, pb: int, crs_ports: int) -> float:
    rho_a = 10 ** (pa_db / 10.0)
    port_key = 2 if crs_ports >= 4 else 1
    ratio = RHO_B_OVER_A.get(int(pb), RHO_B_OVER_A[1])[port_key]
    rho_b = rho_a * ratio
    return (6 / 7) * rho_a + (1 / 7) * rho_b


def estimate_lte_max_dbm(rs_dbm: float, pa_db: float, pb: int, n_rb: int, crs_ports: int) -> float:
    return rs_dbm + 10 * math.log10(12 * n_rb) + 10 * math.log10(rho_avg(pa_db, pb, crs_ports))


def load_xlsb_sheet(path: Path, sheet: str) -> Tuple[List[str], List[List]]:
    with open_workbook(str(path)) as wb:
        with wb.get_sheet(sheet) as s:
            rows = [[c.v for c in row] for row in s.rows()]
    return rows[0], rows[1:]


def _idx(header: List[str], name: str) -> int:
    return header.index(name)


def detect_pa_sheet(path: Path) -> str:
    with open_workbook(str(path)) as wb:
        for name in wb.sheets:
            if name.upper().replace("_", "") == "CELLDLPCPDSCHPA":
                return name
        raise ValueError(f"No CELLDLPCPDSCHPA sheet in {path}")


@dataclass
class LteCell:
    source: str
    enb: str
    local_cell_id: str
    cell_name: str
    band: str
    bw: str
    n_rb: int
    tx_mode: str
    tx_ports: int
    crs_ports: int
    rs_dbm: float
    pa_db: float
    pb: int
    est_max_dbm: float

    @property
    def key(self) -> Tuple[str, str]:
        return self.enb, self.local_cell_id


def load_lte_cells(paths: Iterable[Path]) -> List[LteCell]:
    out: List[LteCell] = []
    for path in paths:
        pa_sheet = detect_pa_sheet(path)
        cell_h, cell = load_xlsb_sheet(path, "CELL")
        pd_h, pd = load_xlsb_sheet(path, "PDSCHCFG")
        pa_h, pa = load_xlsb_sheet(path, pa_sheet)
        pd_map = {
            (r[_idx(pd_h, "*eNodeB Name")], str(r[_idx(pd_h, "*Local cell ID")])): r
            for r in pd
        }
        pa_map = {
            (r[_idx(pa_h, "*eNodeB Name")], str(r[_idx(pa_h, "*Local cell ID")])): r
            for r in pa
        }
        for r in cell:
            enb = r[_idx(cell_h, "*eNodeB Name")]
            lcid = str(r[_idx(cell_h, "*Local Cell ID")])
            key = (enb, lcid)
            if key not in pd_map or key not in pa_map:
                continue
            bw = r[_idx(cell_h, "Downlink bandwidth")]
            n_rb = BW_RB.get(bw or "", 0)
            if not n_rb:
                continue
            rs = float(pd_map[key][_idx(pd_h, "Reference signal power(0.1dBm)")]) / 10.0
            pb = int(pd_map[key][_idx(pd_h, "PB")])
            pa_enum = pa_map[key][_idx(pa_h, "PA for even power distribution(dB)")]
            pa_db = PA_DB.get(pa_enum, 0.0)
            tx = r[_idx(cell_h, "*Cell transmission and reception mode")] or ""
            crs_raw = str(r[_idx(cell_h, "CRS Port Number")] or "CRS_PORT_2")
            crs_ports = int(crs_raw.replace("CRS_PORT_", "") or "2")
            out.append(
                LteCell(
                    source=path.name,
                    enb=enb,
                    local_cell_id=lcid,
                    cell_name=str(r[_idx(cell_h, "*Cell Name")] or ""),
                    band=str(r[_idx(cell_h, "Frequency band")] or ""),
                    bw=bw,
                    n_rb=n_rb,
                    tx_mode=tx,
                    tx_ports=TX_PORTS.get(tx, crs_ports),
                    crs_ports=crs_ports,
                    rs_dbm=rs,
                    pa_db=pa_db,
                    pb=pb,
                    est_max_dbm=estimate_lte_max_dbm(rs, pa_db, pb, n_rb, crs_ports),
                )
            )
    return out


def propose_rs_after_gsm(
    current_rs_dbm: float,
    current_lte_dbm: float,
    rru_rated_w: float,
    rating_basis: str,
    tx_ports: int,
    gsm_trx_dbm: List[float],
    margin_w: float = 1.0,
) -> Dict[str, object]:
    available = rru_rated_w if rating_basis.upper() == "TOTAL" else rru_rated_w * tx_ports
    gsm_w = sum(dbm_to_w(p) for p in gsm_trx_dbm)
    lte_allow_w = max(0.0, available - gsm_w - margin_w)
    lte_cur_w = dbm_to_w(current_lte_dbm)
    if lte_allow_w <= 0:
        return {
            "status": "INSUFFICIENT_RRU",
            "available_w": available,
            "gsm_w": gsm_w,
            "lte_allow_w": lte_allow_w,
            "delta_db": None,
            "new_rs_dbm": None,
            "new_rs_cme_01dbm": None,
        }
    if lte_cur_w <= lte_allow_w:
        delta = 0.0
    else:
        delta = 10 * math.log10(lte_cur_w / lte_allow_w)
    new_rs = round(current_rs_dbm - delta, 1)
    return {
        "status": "OK",
        "available_w": available,
        "gsm_w": gsm_w,
        "lte_allow_w": lte_allow_w,
        "delta_db": round(delta, 2),
        "new_rs_dbm": new_rs,
        "new_rs_cme_01dbm": int(round(new_rs * 10)),
    }


def write_inventory_csv(cells: List[LteCell], path: Path) -> None:
    fields = [
        "source",
        "enb",
        "local_cell_id",
        "cell_name",
        "band",
        "bw",
        "n_rb",
        "tx_mode",
        "tx_ports",
        "crs_ports",
        "rs_dbm",
        "pa_db",
        "pb",
        "est_max_dbm",
        "est_max_w",
    ]
    with path.open("w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        for c in cells:
            w.writerow(
                {
                    "source": c.source,
                    "enb": c.enb,
                    "local_cell_id": c.local_cell_id,
                    "cell_name": c.cell_name,
                    "band": c.band,
                    "bw": c.bw,
                    "n_rb": c.n_rb,
                    "tx_mode": c.tx_mode,
                    "tx_ports": c.tx_ports,
                    "crs_ports": c.crs_ports,
                    "rs_dbm": c.rs_dbm,
                    "pa_db": c.pa_db,
                    "pb": c.pb,
                    "est_max_dbm": round(c.est_max_dbm, 2),
                    "est_max_w": round(dbm_to_w(c.est_max_dbm), 3),
                }
            )


def write_input_templates(out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / "rru_catalog.csv").write_text(
        "rru_model,rated_power_w,rating_basis,ports,gl_capable,notes\n"
        "RRU5508,40,PER_PORT,2,YES,example 2x40W GL RRU\n"
        "RRU5900,40,PER_PORT,4,YES,example 4x40W\n"
    )
    (out_dir / "cell_rru_map.csv").write_text(
        "enb,local_cell_id,rru_id,rru_model,port_ids,tech\n"
        "SITE01,11,RRU-S1-A,RRU5508,0|1,LTE\n"
        "SITE01,GSM1,RRU-S1-A,RRU5508,0|1,GSM\n"
    )
    (out_dir / "gsm_trx.csv").write_text(
        "enb,gsm_cell,rru_id,trx_id,trx_power_dbm,status\n"
        "SITE01,GSM1,RRU-S1-A,TRX0,43,EXISTING\n"
        "SITE01,GSM1,RRU-S1-A,TRX1,43,EXISTING\n"
        "SITE01,GSM1,RRU-S1-A,TRX2,43,PLANNED_ADD\n"
    )
    (out_dir / "README_inputs.md").write_text(
        "# Required inputs for GL TRx-addition LTE power automation\n\n"
        "- `rru_catalog.csv` — hardware max power\n"
        "- `cell_rru_map.csv` — LTE/GSM cell to RRU/port mapping\n"
        "- `gsm_trx.csv` — existing + planned TRx powers\n"
        "- LTE dumps: `ConfigurationData_*.xlsb` (CELL/PDSCHCFG/PA)\n"
    )


def main(argv: Optional[List[str]] = None) -> int:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument(
        "--dumps",
        nargs="+",
        type=Path,
        default=[Path("ConfigurationData_1.xlsb"), Path("ConfigurationData_2.xlsb")],
    )
    p.add_argument("--inventory-out", type=Path, default=Path("out/lte_power_inventory.csv"))
    p.add_argument("--write-templates", type=Path, help="Write sample RRU/GSM input CSVs to dir")
    p.add_argument(
        "--demo-gl",
        action="store_true",
        help="Print a demo GL TRx-addition calculation using first L09 2T cell",
    )
    args = p.parse_args(argv)

    if args.write_templates:
        write_input_templates(args.write_templates)
        print(f"Wrote input templates under {args.write_templates}")

    dumps = [d for d in args.dumps if d.exists()]
    if not dumps:
        print("No ConfigurationData dumps found.")
        return 1

    cells = load_lte_cells(dumps)
    args.inventory_out.parent.mkdir(parents=True, exist_ok=True)
    write_inventory_csv(cells, args.inventory_out)
    print(f"Loaded {len(cells)} LTE cells from {len(dumps)} dump(s)")
    print(f"Wrote {args.inventory_out}")

    if args.demo_gl:
        sample = next((c for c in cells if c.tx_mode == "2T2R" and c.n_rb == 25), cells[0])
        result = propose_rs_after_gsm(
            current_rs_dbm=sample.rs_dbm,
            current_lte_dbm=sample.est_max_dbm,
            rru_rated_w=40,
            rating_basis="PER_PORT",
            tx_ports=sample.tx_ports,
            gsm_trx_dbm=[43, 43, 43],  # 2 existing + 1 new
            margin_w=1.0,
        )
        print("Demo cell:", sample.enb, sample.cell_name, sample.tx_mode, f"RS={sample.rs_dbm}")
        print("Demo GL result:", result)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
