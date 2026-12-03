# Model and output records

The four main models and six diagnostic models are Vensim-format `.mdl`
files with UTF-8 names. The revised model uses the reported 2024 coal-chemical
hydrogen demand of 405 in units of 10,000 t H2. All runs have a one-year
Euler step. The appendix explains the boundary and shared demand assumptions.

| Scenario | Model | Run_Outputs CSV |
| --- | --- | --- |
| S0 | Model_S0_BAU.mdl | S0_BAU.csv |
| S1 | Model_S1_Policy.mdl | S1_Policy.csv |
| S2 | Model_S2_fix.mdl | S2_fix.csv |
| S3 | Model_S3_final.mdl | S3_final.csv |

Each CSV contains 37 years (2024–2060), 13 core series, three investment shares and three installed capacity stocks. The six diagnostic files use their own baseline. They compare joint removal of blue and green subsidies, carbon-price growth of 500% per year, and three fixed electricity prices (0.10, 0.20 and 0.30 CNY/kWh). The seven reported investment-share series are identified in the workbook's Variable Dictionary.

Five further CSVs support three sensitivity comparisons. The S0 and S3 files ending in `sensitivity_2` set the fixed demand-index increment to zero. The S0 and S3 files ending in `sensitivity_3` start from a grey stock of 2,800 in units of 10,000 t H2. Only S3 has a `sensitivity_4` file, which changes its grey retirement rate to 9.8% and uses the main S0 for comparison. In the separate emission-factor calculation, grey, blue and green output comes directly from the main S0 and S3 CSVs.

Keep the `Data`, `Models`, `Figure_Sources` and `Manuscript` directories together. To check the supplied numbers, run the following commands from their parent directory.

    python -m pip install openpyxl
    python Models/verify_workbook.py
    python Models/verify_revised_results.py

The first check recalculates the workbook's derived values. The second compares the model equations, annual CSV records, workbook and numerical cells in `Manuscript/Supplementary_Data_full_tables.tex`.

To regenerate the annual CSV records, the four numerical worksheets in `Data/Supplementary_Data.xlsx` and the supplementary long tables, run the following commands from the same directory.

    python -m pip install pysd==3.14.3 openpyxl
    python Models/run_revised_models.py
    python Figure_Sources/build_complete_supplementary_data_tables.py

The run script reads the four scenario and six diagnostic models, applies the sensitivity settings, and carries forward the workbook's field definitions and source notes.
