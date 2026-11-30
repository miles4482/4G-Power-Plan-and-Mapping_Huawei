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
| **v1.3.0** | `Huawei_LTE_Power_Mapping_v1.3.0.xlsx` |
| v1.2.0 | `Huawei_LTE_Power_Mapping_v1.2.0.xlsx` |
| latest alias | `Huawei_LTE_Power_Mapping.xlsx` |

Bump `WORKBOOK_VERSION` in `tools/build_power_mapping_workbook.py` on every release.

## Main deliverable (v1.3.0)

**`Huawei_LTE_Power_Mapping_v1.3.0.xlsx`**

### GL_Adjust — you enter GSM Power only

1. Paste / keep cell params (BW, TxRxMode, Pa, Pb, RS) — already given.
2. Enter **GSM Power (W)** only.
3. Sheet **calculates current LTE** from those params, then:
   - New LTE = Current LTE − GSM
   - NEW RS / Pa / Pb / MML (Tx mode unchanged)

| Sheet | Purpose |
|--------|---------|
| **GL_Adjust** | **PRIMARY.** Only **GSM Power** input. Current LTE auto-calculated |
| Cell_Power | Real dump cells → power per PA |
| Power_Mapping | LTE W per PA (default 20) → RS |
| RS_Matrix | RS by PA power × bandwidth |
| GL_TRX_Addition | Port budget at 40 W/port |
| Network_Configs / Self_Check / Lookup | Dump combos, ALL PASS checks, tables |

Rebuild:

```bash
pip install -r requirements.txt
python3 tools/build_power_mapping_workbook.py
```

## Source dumps

`ConfigurationData_1.xlsb` / `ConfigurationData_2.xlsb` — LTE CELL + PDSCHCFG + CELLDLPCPDSCHPA.
