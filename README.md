# 4G-Power-Plan-and-Mapping_Huawei

GL-mode RRU: GSM TRx addition/deletion requires LTE power adjustment. This repo automates Huawei Max Tx mapping from Pa/Pb, RS Power, TX count and RRU per-port power.

## Main deliverable

**`Huawei_LTE_Power_Mapping.xlsx`** — live Excel formulas for:

| Sheet | Purpose |
|--------|---------|
| Guide | Model, parameters, GL budget rules |
| Cell_Power | RS / Pa / Pb → power per PA + cell total |
| Power_Mapping | LTE W per PA → RS to configure for each Pa/Pb |
| RS_Matrix | Ready RS table by PA power × bandwidth |
| GL_TRX_Addition | Shared PA budget when GSM TRXs are added/removed |
| Network_Configs | Distinct dump combinations + calculated power |
| Self_Check | Reference cases (must show ALL PASS) |
| Lookup | BW / Pb / Pa tables, RRU catalogue |

Rebuild:

```bash
pip install -r requirements.txt
python3 tools/build_power_mapping_workbook.py
```

## Inputs needed for live GL changes

1. RRU model → rated W **per TX port** (edit Lookup catalogue)
2. Cell ↔ RRU / port mapping
3. GSM TRX count and power on the shared PA
4. Planned TRx addition / removal list

## Source dumps

`ConfigurationData_1.xlsb` / `ConfigurationData_2.xlsb` — LTE CELL + PDSCHCFG + CELLDLPCPDSCHPA.
