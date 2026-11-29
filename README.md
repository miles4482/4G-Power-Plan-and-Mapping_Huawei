# 4G-Power-Plan-and-Mapping_Huawei

GL-mode RRU networks: GSM TRx addition requires LTE power adjustment. This repo reviews the provided Huawei LTE dumps and scaffolds Max Tx / RS Power automation.

## Deliverables

| File | Purpose |
|------|---------|
| `Huawei_4G_Power_Plan_Review.xlsx` | Observations, gap analysis, formulas, GL calculator, required exports |
| `tools/lte_power_calc.py` | Batch LTE inventory + GL TRx-addition RS proposal engine |
| `tools/build_power_review_workbook.py` | Regenerates the review workbook from dumps |
| `out/templates/` | Sample `rru_catalog.csv`, `cell_rru_map.csv`, `gsm_trx.csv` |

## Quick start

```bash
pip install -r requirements.txt
python3 tools/build_power_review_workbook.py
python3 tools/lte_power_calc.py --write-templates out/templates --demo-gl
```

## Verdict on attached dumps

`ConfigurationData_1.xlsb` / `ConfigurationData_2.xlsb` contain LTE `CELL` + `PDSCHCFG` + `CELLDLPCPDSCHPA` only.

- **Enough for:** RS Power, Pa, Pb, BW→N_RB, Tx mode (1T/2T/4T/32T…), theoretical Max Tx estimate.
- **Not enough for:** Safe LTE power cut after GSM TRx add on shared RRU (needs RRU rating, cell↔RRU map, GSM TRx PWR).

See workbook sheet `07_Comments_To_Meet_Target`.
