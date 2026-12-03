from __future__ import annotations

from pathlib import Path
import re
from typing import Iterable

import openpyxl


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Data" / "Supplementary_Data.xlsx"
OUT = ROOT / "Manuscript" / "Supplementary_Data_full_tables.tex"


SOURCE_MAP = {
    "vensim数据/灰氢产量.txt": "Vensim export: grey H$_2$ output",
    "vensim数据/蓝氢产量.txt": "Vensim export: blue H$_2$ output",
    "vensim数据/绿氢产量.txt": "Vensim export: green H$_2$ output",
    "vensim数据/灰氢单位成本.txt": "Vensim export: grey H$_2$ unit cost",
    "vensim数据/蓝氢单位成本.txt": "Vensim export: blue H$_2$ unit cost",
    "vensim数据/绿氢单位成本.txt": "Vensim export: green H$_2$ unit cost",
    "vensim数据/灰氢综合成本.txt": "Vensim export: grey H$_2$ comprehensive cost",
    "vensim数据/蓝氢综合成本.txt": "Vensim export: blue H$_2$ comprehensive cost",
    "vensim数据/绿氢综合成本.txt": "Vensim export: green H$_2$ comprehensive cost",
    "vensim数据/绿电价.txt": "Vensim export: green electricity price",
    "vensim数据/碳价.txt": "Vensim export: carbon price",
    "vensim数据/总碳排放量.txt": "Vensim export: total carbon emissions",
    "vensim数据/氢气总需求量.txt": "Vensim export: total hydrogen demand",
    "output/model_audit/demand_normalized_hydrogen_structure.csv": "Processed file: demand-normalized hydrogen structure",
    "output/figures_revision/figure8_extreme_tests_source_data.csv": "Processed file: extreme-condition and sensitivity tests",
}

ROLE_MAP = {
    "Annual export: 灰氢产量": "Annual export: grey H$_2$ output",
    "Annual export: 蓝氢产量": "Annual export: blue H$_2$ output",
    "Annual export: 绿氢产量": "Annual export: green H$_2$ output",
    "Annual export: 灰氢单位成本": "Annual export: grey H$_2$ unit cost",
    "Annual export: 蓝氢单位成本": "Annual export: blue H$_2$ unit cost",
    "Annual export: 绿氢单位成本": "Annual export: green H$_2$ unit cost",
    "Annual export: 灰氢综合成本": "Annual export: grey H$_2$ comprehensive cost",
    "Annual export: 蓝氢综合成本": "Annual export: blue H$_2$ comprehensive cost",
    "Annual export: 绿氢综合成本": "Annual export: green H$_2$ comprehensive cost",
    "Annual export: 绿电价": "Annual export: green electricity price",
    "Annual export: 碳价": "Annual export: carbon price",
    "Annual export: 总碳排放量": "Annual export: total carbon emissions",
    "Annual export: 氢气需求总量": "Annual export: total hydrogen demand",
}

HEADER_MAP = {
    "scenario": "Scenario",
    "year": "Year",
    "grey_hydrogen_output": "Grey H$_2$ output",
    "blue_hydrogen_output": "Blue H$_2$ output",
    "green_hydrogen_output": "Green H$_2$ output",
    "grey_hydrogen_unit_cost": "Grey H$_2$ unit cost",
    "blue_hydrogen_unit_cost": "Blue H$_2$ unit cost",
    "green_hydrogen_unit_cost": "Green H$_2$ unit cost",
    "grey_hydrogen_comprehensive_cost": "Grey H$_2$ comprehensive cost",
    "blue_hydrogen_comprehensive_cost": "Blue H$_2$ comprehensive cost",
    "green_hydrogen_comprehensive_cost": "Green H$_2$ comprehensive cost",
    "green_electricity_price": "Green electricity price",
    "carbon_price": "Carbon price",
    "total_carbon_emissions": "Total CO$_2$ emissions",
    "hydrogen_demand": "Reference demand",
    "demand": "Demand",
    "original_supply": "Unnormalized supply",
    "coverage_ratio": "Coverage ratio",
    "emission_intensity_tCO2_per_tH2": "Emission intensity",
    "grey_h2_share": "Grey H$_2$ share",
    "blue_h2_share": "Blue H$_2$ share",
    "green_h2_share": "Green H$_2$ share",
    "grey_h2_demand_normalized_output": "Grey H$_2$ normalized output",
    "blue_h2_demand_normalized_output": "Blue H$_2$ normalized output",
    "green_h2_demand_normalized_output": "Green H$_2$ normalized output",
    "base_low_carbon_investment_share": "Base low-carbon investment share",
    "zero_subsidy_low_carbon_investment_share": "Zero-subsidy low-carbon investment share",
    "base_grey_investment_share": "Base grey investment share",
    "carbon_500pct_grey_investment_share": "500\\% carbon-price grey investment share",
    "green_share_power_010": "Green share, power price 0.10",
    "green_share_power_020": "Green share, power price 0.20",
    "green_share_power_030": "Green share, power price 0.30",
    "variable": "Variable",
    "unit": "Unit",
    "description": "Description",
    "source_file": "Source file",
    "data_layer": "Data layer",
    "role": "Role",
    "records_used": "Records used",
    "processing_note": "Processing note",
}

LATEX_TEXT_MAP = {
    "10^4 CNY per 10^4 t H2": "$10^4$ CNY per $10^4$ t H$_2$",
    "10^4 t H2": "$10^4$ t H$_2$",
    "10^4 t CO2": "$10^4$ t CO$_2$",
    "CNY/t H2": "CNY/t H$_2$",
    "CNY/t CO2": "CNY/t CO$_2$",
    "t CO2/t H2": "t CO$_2$/t H$_2$",
}


def used_rows(ws) -> list[list[object]]:
    max_r = max_c = 0
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                max_r = max(max_r, cell.row)
                max_c = max(max_c, cell.column)
    rows: list[list[object]] = []
    for r in range(1, max_r + 1):
        rows.append([ws.cell(r, c).value for c in range(1, max_c + 1)])
    return rows


def tex_escape(value: object) -> str:
    if value is None:
        return ""
    text = str(value)
    text = SOURCE_MAP.get(text, ROLE_MAP.get(text, text))
    units = {**LATEX_TEXT_MAP, "H2": r"H$_2$", "CO2": r"CO$_2$"}
    special = {"\\": r"\textbackslash{}", "&": r"\&", "%": r"\%", "$": r"\$",
               "#": r"\#", "_": r"\_", "{": r"\{", "}": r"\}",
               "~": r"\textasciitilde{}", "^": r"\textasciicircum{}"}
    tokens = {**special, **units}
    pattern = "|".join(re.escape(key) for key in sorted(tokens,key=len,reverse=True))
    return re.sub(pattern, lambda match: tokens[match.group()], text)


def tex_variable_name(value: object) -> str:
    """Typeset machine-readable variable names with legal breaks after underscores."""
    text = str(value).replace("_", r"\_\allowbreak{}")
    return rf"{{\scriptsize\ttfamily {text}}}"


def fmt(value: object, kind: str = "default") -> str:
    if value is None:
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if kind == "share":
            return f"{value:.4f}"
        if kind == "electricity":
            return f"{value:.6f}"
        if kind == "price":
            return f"{value:.2f}"
        if abs(value) < 0.00005:
            return "0.0000" if kind == "share" else "0.00"
        return f"{value:.2f}"
    if kind == "variable":
        return tex_variable_name(value)
    if kind == "source":
        return tex_escape(value).replace(r"\_", r"\_\allowbreak{}")
    return tex_escape(value)


def sheet_records(wb, sheet_name: str) -> tuple[list[str], list[dict[str, object]]]:
    rows = used_rows(wb[sheet_name])
    headers = [str(h) for h in rows[0]]
    records = [dict(zip(headers, row)) for row in rows[1:] if any(v is not None for v in row)]
    return headers, records


def table(
    caption: str,
    label: str,
    columns: list[tuple[str, str, str]],
    records: Iterable[dict[str, object]],
    colspec: str,
    landscape: bool = False,
    size: str = r"\scriptsize",
    note: str | None = None,
) -> str:
    lines: list[str] = []
    if landscape:
        lines.append(r"\begin{suppLandscape}")
    lines.extend(
        [
            r"{",
            size,
            r"\setlength{\tabcolsep}{2.5pt}",
            r"\renewcommand{\arraystretch}{1.08}",
            rf"\begin{{longtable}}{{{colspec}}}",
            rf"\caption{{{caption}}}\label{{{label}}}\\",
            r"\toprule",
            " & ".join(rf"\textbf{{{heading}}}" for _key, heading, _kind in columns) + r" \\",
            r"\midrule",
            r"\endfirsthead",
            rf"\caption[]{{{caption} (continued)}}\\",
            r"\toprule",
            " & ".join(rf"\textbf{{{heading}}}" for _key, heading, _kind in columns) + r" \\",
            r"\midrule",
            r"\endhead",
            r"\midrule",
            rf"\multicolumn{{{len(columns)}}}{{r}}{{Continued on next page}}\\",
            r"\endfoot",
            r"\bottomrule",
            r"\endlastfoot",
        ]
    )
    for rec in records:
        cells = [fmt(rec.get(key), kind) for key, _heading, kind in columns]
        lines.append(" & ".join(cells) + r" \\")
    lines.append(r"\end{longtable}")
    if note:
        lines.extend([rf"\noindent\footnotesize\textit{{Note:}} {note}", ""])
    lines.append(r"}")
    if landscape:
        lines.append(r"\end{suppLandscape}")
    lines.append("")
    return "\n".join(lines)


def readme_table(wb) -> str:
    rows = used_rows(wb["README"])
    meta = [(row[0], row[1]) for row in rows[2:11] if row[0]]
    lines = [
        r"\begin{table}[H]",
        r"\centering",
        r"\caption{Scenario records and reporting period.}",
        r"\label{tab:full-readme-summary}",
        r"\small",
        r"\begin{tabularx}{0.94\textwidth}{@{}P{0.28\textwidth}Y@{}}",
        r"\toprule",
        r"\textbf{Item} & \textbf{Content} \\",
        r"\midrule",
    ]
    for key, value in meta:
        lines.append(f"{tex_escape(key)} & {tex_escape(value)} \\\\")
    lines.extend([r"\bottomrule", r"\end{tabularx}", r"\end{table}", ""])
    return "\n".join(lines)


def main() -> None:
    wb = openpyxl.load_workbook(WORKBOOK, data_only=True)
    _, annual = sheet_records(wb, "Annual Outputs")
    _, normalized = sheet_records(wb, "Normalized Results")
    _, extreme = sheet_records(wb, "Extreme Tests")
    _, dictionary = sheet_records(wb, "Variable Dictionary")
    _, manifest = sheet_records(wb, "Source Manifest")

    parts = [
        "% Auto-generated from Supplementary_Data.xlsx by Figure_Sources/build_complete_supplementary_data_tables.py.",
        r"\subsection{Annual data and field definitions}",
        (
            r"Table~\ref{tab:full-readme-summary} identifies the annual records. "
            r"Tables~\ref{tab:full-annual-output-demand}--\ref{tab:full-annual-comprehensive-emissions} "
            r"give output, prices, costs and production emissions. "
            r"Tables~\ref{tab:full-normalized-shares} and~\ref{tab:full-normalized-outputs} distinguish "
            r"the modelled mix from quantities allocated to reference demand. "
            r"Table~\ref{tab:full-extreme-tests} reports investment shares in the diagnostic runs. "
            r"Tables~\ref{tab:full-variable-dictionary} and~\ref{tab:full-source-manifest} "
            r"define the workbook fields and identify their sources. Values in the PDF are rounded."
        ),
        "",
        readme_table(wb),
        table(
            "Modelled hydrogen output and reference demand ($10^4$ t H$_2$).",
            "tab:full-annual-output-demand",
            [
                ("scenario", "Scenario", "default"),
                ("year", "Year", "default"),
                ("grey_hydrogen_output", "Grey H$_2$ output", "default"),
                ("blue_hydrogen_output", "Blue H$_2$ output", "default"),
                ("green_hydrogen_output", "Green H$_2$ output", "default"),
                ("hydrogen_demand", "Reference demand", "default"),
            ],
            annual,
            r"@{}p{0.11\linewidth}p{0.06\linewidth}*{4}{>{\raggedleft\arraybackslash}p{0.17\linewidth}}@{}",
            landscape=False,
            size=r"\footnotesize",
            note=r"All output and demand variables are reported in $10^4$ t H$_2$.",
        ),
        table(
            "Production costs before carbon charges and subsidies (CNY/t H$_2$), electricity and carbon prices.",
            "tab:full-annual-cost-price",
            [
                ("scenario", "Scenario", "default"),
                ("year", "Year", "default"),
                ("grey_hydrogen_unit_cost", "Grey H$_2$ unit cost", "price"),
                ("blue_hydrogen_unit_cost", "Blue H$_2$ unit cost", "price"),
                ("green_hydrogen_unit_cost", "Green H$_2$ unit cost", "price"),
                ("green_electricity_price", "Electricity (CNY/kWh)", "electricity"),
                ("carbon_price", "Carbon (CNY/t CO$_2$)", "price"),
            ],
            annual,
            r"@{}p{0.11\linewidth}p{0.06\linewidth}*{5}{>{\raggedleft\arraybackslash}p{0.135\linewidth}}@{}",
            landscape=False,
            size=r"\footnotesize",
            note=r"Divide the three production-cost columns by 1000 for CNY/kg H$_2$. Electricity prices are shown to six decimal places. The model uses the unrounded prices.",
        ),
        table(
            "Net production costs (CNY/t H$_2$) and hydrogen-production emissions ($10^4$ t CO$_2$).",
            "tab:full-annual-comprehensive-emissions",
            [
                ("scenario", "Scenario", "default"),
                ("year", "Year", "default"),
                ("grey_hydrogen_comprehensive_cost", "Grey net cost", "price"),
                ("blue_hydrogen_comprehensive_cost", "Blue net cost", "price"),
                ("green_hydrogen_comprehensive_cost", "Green net cost", "price"),
                ("total_carbon_emissions", "Production CO$_2$", "default"),
            ],
            annual,
            r"@{}p{0.11\linewidth}p{0.06\linewidth}*{4}{>{\raggedleft\arraybackslash}p{0.17\linewidth}}@{}",
            landscape=False,
            size=r"\footnotesize",
            note=r"Net costs include the applicable carbon charge and subsidy. Divide by 1000 to obtain the CNY/kg H$_2$ used in main-text Figures~\ref{main-fig:5}--\ref{main-fig:9}.",
        ),
        table(
            "Modelled supply, demand coverage, production emission intensity and output shares.",
            "tab:full-normalized-shares",
            [
                ("scenario", "Scenario", "default"),
                ("year", "Year", "default"),
                ("demand", "Demand", "default"),
                ("original_supply", "Modelled supply", "default"),
                ("coverage_ratio", "Coverage (fraction)", "share"),
                ("emission_intensity_tCO2_per_tH2", "Emission intensity", "default"),
                ("grey_h2_share", "Grey share", "share"),
                ("blue_h2_share", "Blue share", "share"),
                ("green_h2_share", "Green share", "share"),
            ],
            normalized,
            r"@{}p{0.09\linewidth}p{0.055\linewidth}*{7}{>{\raggedleft\arraybackslash}p{0.105\linewidth}}@{}",
            landscape=False,
            size=r"\footnotesize",
            note=r"Demand and supply are in $10^4$ t H$_2$. Coverage divides supply by reference demand. Each route share divides its output by total supply. Intensity is in t CO$_2$/t H$_2$. Shares and coverage are fractions.",
        ),
        table(
            "Reference demand allocated by modelled output share ($10^4$ t H$_2$).",
            "tab:full-normalized-outputs",
            [
                ("scenario", "Scenario", "default"),
                ("year", "Year", "default"),
                ("grey_h2_demand_normalized_output", "Grey allocation", "default"),
                ("blue_h2_demand_normalized_output", "Blue allocation", "default"),
                ("green_h2_demand_normalized_output", "Green allocation", "default"),
            ],
            normalized,
            r"@{}p{0.13\linewidth}p{0.07\linewidth}*{3}{>{\raggedleft\arraybackslash}p{0.20\linewidth}}@{}",
            size=r"\footnotesize",
            note=r"Each column is reference demand times the route share in Table~\ref{tab:full-normalized-shares}. For the tonnes actually produced, see Table~\ref{tab:full-annual-output-demand}.",
        ),
        table(
            "Shares of new investment in the six diagnostic runs (fractions).",
            "tab:full-extreme-tests",
            [
                ("year", "Year", "default"),
                ("base_low_carbon_investment_share", "Baseline blue + green", "share"),
                ("zero_subsidy_low_carbon_investment_share", "Both subsidies zero: blue + green", "share"),
                ("base_grey_investment_share", "Baseline grey", "share"),
                ("carbon_500pct_grey_investment_share", r"500\% annual growth: grey", "share"),
                ("green_share_power_010", "Green at 0.10 CNY/kWh", "share"),
                ("green_share_power_020", "Green at 0.20 CNY/kWh", "share"),
                ("green_share_power_030", "Green at 0.30 CNY/kWh", "share"),
            ],
            extreme,
            r"@{}p{0.055\linewidth}*{7}{>{\raggedleft\arraybackslash}p{0.115\linewidth}}@{}",
            landscape=True,
            size=r"\footnotesize",
            note=r"Shares are fractions rounded to four decimal places. With 500\% carbon-price growth the 2027 grey share is $8.27\times10^{-18}$ before rounding.",
        ),
        table(
            "Fields in the annual, diagnostic and sensitivity worksheets.",
            "tab:full-variable-dictionary",
            [
                ("variable", "Model variable", "variable"),
                ("unit", "Unit", "default"),
                ("description", "Description", "default"),
                ("source_file", "Source record", "source"),
                ("data_layer", "Data class", "default"),
            ],
            dictionary,
            r"@{}P{0.26\linewidth}P{0.11\linewidth}P{0.31\linewidth}P{0.16\linewidth}P{0.10\linewidth}@{}",
            landscape=True,
            size=r"\scriptsize",
        ),
        table(
            "Sources for the model outputs, diagnostic tests and derived measures.",
            "tab:full-source-manifest",
            [
                ("source_file", "Source file", "source"),
                ("role", "Role", "default"),
                ("records_used", "Rows reported", "default"),
                ("processing_note", "Processing note", "default"),
            ],
            manifest,
            r"@{}p{0.28\textwidth}p{0.24\textwidth}p{0.09\textwidth}p{0.31\textwidth}@{}",
            size=r"\scriptsize",
        ),
    ]
    OUT.write_text("\n".join(parts), encoding="utf-8")


if __name__ == "__main__":
    main()
