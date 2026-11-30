# 4G-Power-Plan-and-Mapping_Huawei

GL-mode RRU: GSM TRx addition/deletion requires LTE power adjustment. This repo automates Huawei Max Tx mapping from Pa/Pb, RS Power, TX count and RRU per-port power.

## Network practice (defaults)

| Item | Value |
|------|--------|
| RRU rated power | **40 W per TX port** |
| Typical LTE | **20 W per PA** → 2T cell = **40 W** total |
| Exceptional | Some cells use ~**40 W/PA** (full port) — marked in examples |

## Versioning rule

**Always use the versioned workbook** (`…_vX.Y.Z.xlsx`).  
Unversioned names are only a “latest” alias. For production / network changes, open the versioned file and check the **Version** sheet.

| Current | File |
|---------|------|
| **v1.2.0** | `Huawei_LTE_Power_Mapping_v1.2.0.xlsx` |
| v1.1.0 | `Huawei_LTE_Power_Mapping_v1.1.0.xlsx` |
| v1.0.0 | `Huawei_LTE_Power_Mapping_v1.0.0.xlsx` |
| latest alias | `Huawei_LTE_Power_Mapping.xlsx` |

Bump `WORKBOOK_VERSION` in `tools/build_power_mapping_workbook.py` on every release.

## Main deliverable (v1.2.0)

**`Huawei_LTE_Power_Mapping_v1.2.0.xlsx`**

| Sheet | Purpose |
|--------|---------|
| Version | Version number, build date, changelog |
| Guide | Model, parameters, GL budget rules, network practice |
| **GL_Adjust** | **PRIMARY.** LTE-only → GL. Critical inputs: **GSM Power** + **RRU Power (= current LTE cell Tx)**. Keeps Tx mode. Dump-backed examples |
| Cell_Power | Real dump cells (typical 20 W/PA + exceptional ~40 W/PA) → power per PA |
| Power_Mapping | LTE W per PA (default 20) → RS for each Pa/Pb |
| RS_Matrix | Ready RS table by PA power × bandwidth |
| GL_TRX_Addition | Shared PA budget at **40 W/port** (dump examples) |
| Network_Configs | Distinct dump combinations + calculated power |
| Self_Check | Reference cases (must show ALL PASS) |
| Lookup | BW / Pb / Pa tables, RRU catalogue (2x40W / 4x40W first) |

### Your target workflow (LTE-only → GL)

1. Cell runs LTE-only at its current Tx (typical 2T = 40 W = 2×20 W/PA).
2. Add GSM TRx and switch to **GL** mode.
3. Open **GL_Adjust** → enter:
   - **RRU Power (W)** — current LTE cell Tx (typical 40; exceptional full-port 2T = 80)
   - **GSM Power (W)** — power to assign to GSM
4. Sheet keeps **Tx mode** and calculates new LTE total / per-PA, NEW RS, Pa/Pb, MML.

Rebuild:

```bash
pip install -r requirements.txt
python3 tools/build_power_mapping_workbook.py
```

## Source dumps

`ConfigurationData_1.xlsb` / `ConfigurationData_2.xlsb` — LTE CELL + PDSCHCFG + CELLDLPCPDSCHPA.
