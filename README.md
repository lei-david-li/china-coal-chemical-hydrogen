# Hydrogen supply in China's coal chemical industry

Replication data and code for *How relative costs and capacity turnover shape hydrogen supply in China's coal chemical industry*, by Lei Li and Yanyan Xiang. Version 1.0 contains the files used for the submission. Each annual simulation series spans 2024–2060.

## Data and models

- [Supplementary data workbook](Data/Supplementary_Data.xlsx) and [worksheet guide](Data/README_Data.md). The workbook reports annual output, costs, production shares, demand coverage, emission intensity and sensitivity results. The Variable Dictionary and Source Manifest give units and sources.
- [Vensim models and run instructions](Models/README_Model_Records.md). The ten model files cover four main scenarios and six diagnostic runs. [Annual CSV files](Models/Run_Outputs) include five further sensitivity runs with modified parameters, giving 15 series of 37 annual records each.
- [Supplementary tables in LaTeX](Manuscript/Supplementary_Data_full_tables.tex) and [table-generation script](Figure_Sources/build_complete_supplementary_data_tables.py). These tables can be checked against the workbook and annual CSV files.

## Verify the results

From the top-level directory of the downloaded release, run the following commands with Python 3.

~~~shell
python -m pip install openpyxl
python Models/verify_workbook.py
python Models/verify_revised_results.py
~~~

To rerun the simulations with PySD 3.14.3, follow the [model instructions](Models/README_Model_Records.md). The simulation script writes new annual CSV files and refreshes the numerical worksheets in the downloaded workbook.
