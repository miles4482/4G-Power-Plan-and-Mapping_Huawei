# 4G-Power-Plan-and-Mapping_Huawei

GL-mode RRU: GSM TRx addition/deletion requires LTE power adjustment. This repo automates Huawei Max Tx mapping from Pa/Pb, RS Power, TX count and RRU per-port power.

## Versioning rule

**Always use the versioned workbook** (`…_vX.Y.Z.xlsx`).  
Unversioned names are only a “latest” alias. For production / network changes, open the versioned file and check the **Version** sheet.

| Current | File |
|---------|------|
| **v1.1.0** | `Huawei_LTE_Power_Mapping_v1.1.0.xlsx` |
| v1.0.0 | `Huawei_LTE_Power_Mapping_v1.0.0.xlsx` |
| latest alias | `Huawei_LTE_Power_Mapping.xlsx` |

Bump `WORKBOOK_VERSION` in `tools/build_power_mapping_workbook.py` on every release.

## Main deliverable (v1.1.0)

**`Huawei_LTE_Power_Mapping_v1.1.0.xlsx`**

| Sheet | Purpose |
|--------|---------|
| Version | Version number, build date, changelog |
| Guide | Model, parameters, GL budget rules |
| **GL_Adjust** | **PRIMARY.** LTE-only → GL. Critical inputs: **GSM Power (W)** + **RRU Power (W = current full LTE Tx)**. Keeps Tx mode; outputs new LTE power, RS, Pa/Pb + MML |
| Cell_Power | RS / Pa / Pb → power per PA + cell total |
| Power_Mapping | LTE W per PA → RS to configure for each Pa/Pb |
| RS_Matrix | Ready RS table by PA power × bandwidth |
| GL_TRX_Addition | Shared PA budget when GSM TRXs are added/removed (port-level detail) |
| Network_Configs | Distinct dump combinations + calculated power |
| Self_Check | Reference cases (must show ALL PASS) |
| Lookup | BW / Pb / Pa tables, RRU catalogue |

### Your target workflow (LTE-only → GL)

1. Cell runs **LTE-only**, full BW (e.g. 20 MHz), full RRU power.
2. You will add GSM TRx and switch the cell to **GL** mode.
3. Open **GL_Adjust** → enter:
   - **RRU Power (W)** — current full LTE Tx (default = today’s Tx power)
   - **GSM Power (W)** — power you will assign to GSM
4. Sheet keeps **Tx mode the same** and calculates:
   - New LTE total = RRU − GSM (− margin)
   - New LTE per PA, NEW RS (0.1 dBm), Pa/Pb, MML

Rebuild:

```bash
pip install -r requirements.txt
python3 tools/build_power_mapping_workbook.py
```

## Inputs needed for live GL changes

1. **GSM Power (W)** and **RRU Power (W)** — critical (GL_Adjust)
2. Bandwidth, TxRxMode (keep same), current Pa/Pb/RS
3. RRU model → rated W **per TX port** (edit Lookup catalogue) for GL_TRX_Addition detail
4. Cell ↔ RRU / port mapping when using port-level budget

## Source dumps

`ConfigurationData_1.xlsb` / `ConfigurationData_2.xlsb` — LTE CELL + PDSCHCFG + CELLDLPCPDSCHPA.
