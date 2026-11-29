# 4G-Power-Plan-and-Mapping_Huawei
Target:
Our Network RRU working with GL mode. So, TRx addition and deletion required, power adjustment from LTE side. We are going for Trx addition. So Need LTE power adjustment for our network.
I want power calculations excel automations .

Disclaimer: Huawei Max Tx power calculations required Pa/Pb, Rs Power, How many T (1T/2T,4T,32T & etc), Hardware/RRU power per port
If RRU shared GSM and LTE both, then GSM TRx Power also required


## Power calculator

`Huawei_LTE_Cell_Power_Calculator.xlsx` — Inputs (BW, Tx, Pa, Pb, RS) → formulas → CELL TOTAL / Per PA. Rebuild with `python3 tools/build_cell_power_calculator.py`.
