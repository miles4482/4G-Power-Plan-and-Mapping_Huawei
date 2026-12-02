# 4G-Power-Plan-and-Mapping_Huawei

GL-mode RRU: GSM TRx addition/deletion requires LTE power adjustment. This repo automates Huawei Max Tx mapping from Pa/Pb, RS Power, TX count and RRU per-port power.

## Network practice (defaults)

| Item | Value |
|------|--------|
| RRU rated power | **40 W per TX port** |
| Typical LTE | **20 W per PA** → 2T cell = **40 W** total |
| Exceptional | Some cells use ~**40 W/PA** (full port) |

## AI decision policy

When LTE power must drop (e.g. after GSM carve):

1. **STEP 1 — Pa/Pb** (keep **RS unchanged**): if a lower Pa/Pb ladder step fits the new W/PA → change Pa & Pb only  
2. **STEP 2 — RS**: only if Pa/Pb is **out of scope** → lower ReferenceSignalPwr  

## Versioning

| Current | File |
|---------|------|
| **v1.4.0** | `Huawei_LTE_Power_Mapping_v1.4.0.xlsx` |
| latest alias | `Huawei_LTE_Power_Mapping.xlsx` |

## GL_Adjust

1. Keep cell params (BW, Tx, Pa, Pb, RS)  
2. Enter **GSM Power only**  
3. Sheet calculates current LTE, new LTE, then **AI Decision** + preferred MML  

Rebuild: `python3 tools/build_power_mapping_workbook.py`
