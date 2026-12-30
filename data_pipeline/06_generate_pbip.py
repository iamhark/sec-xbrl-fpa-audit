"""
06_generate_pbip.py
Build 3: SEC XBRL Corporate FP&A & Margin Variance Audit
--------------------------------------------------------
Generates a native, Git-versionable Power BI Project (.pbip) using TMDL (v4.2 / compat 1702)
and PBIR (v4.0 / schema 2.0.0) inside powerbi/.

Architecture:
- Portable M parameter `SEC_WarehouseFolder` pointing to your local `data/warehouse` directory
- Clean 1:* single-direction star schema (dim_company & marked dim_fiscal_period -> facts)
- Explicit auditable DAX measures matching data_pipeline/04_sql_to_dax_tieout.py 1:1
- 3 executive & XBRL audit PBIR pages (1280x720) including 1-click SQL-to-DAX Tie-Out table
"""

from __future__ import annotations

import json
import shutil
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PBI_DIR = ROOT / "powerbi"
PROJECT_NAME = "SEC_FPA_Margin_Audit"
SM_DIR = PBI_DIR / f"{PROJECT_NAME}.SemanticModel"
RP_DIR = PBI_DIR / f"{PROJECT_NAME}.Report"

NAMESPACE = uuid.UUID("9a4c2d18-7b31-4f5e-8c12-3d9a7b6e2026")


def det_uuid(name: str) -> str:
    return str(uuid.uuid5(NAMESPACE, name))


def det_id20(name: str) -> str:
    return uuid.uuid5(NAMESPACE, name).hex[:20]


def write_utf8(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text.replace("\r\n", "\n"), encoding="utf-8")


def write_json(path: Path, obj: dict) -> None:
    write_utf8(path, json.dumps(obj, indent=2) + "\n")


# ---------------------------------------------------------------------------
# 1. Semantic Model (TMDL v4.2 / compat 1702)
# ---------------------------------------------------------------------------
def build_semantic_model() -> None:
    if SM_DIR.exists():
        shutil.rmtree(SM_DIR)

    write_json(
        SM_DIR / ".platform",
        {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
            "metadata": {"type": "SemanticModel", "displayName": "SEC XBRL Corporate FP&A & Margin Variance Audit"},
            "config": {"version": "2.0", "logicalId": det_uuid("sm_platform")},
        },
    )
    write_json(
        SM_DIR / "definition.pbism",
        {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
            "version": "4.2",
            "settings": {"qnaEnabled": False},
        },
    )

    defn = SM_DIR / "definition"
    write_utf8(
        defn / "database.tmdl",
        f"database {det_uuid('db_sec_fpa')}\n"
        "\tcompatibilityLevel: 1702\n"
        "\tcompatibilityMode: powerBI\n"
        "\tlanguage: 1033\n",
    )

    rels = [
        ("rel_ann_comp", "fact_financials_annual.ticker", "dim_company.ticker"),
        ("rel_ann_per", "fact_financials_annual.period_key", "dim_fiscal_period.period_key"),
        ("rel_cust_comp", "audit_xbrl_custom_tags.ticker", "dim_company.ticker"),
        ("rel_cust_per", "audit_xbrl_custom_tags.period_key", "dim_fiscal_period.period_key"),
    ]

    tables = [
        "dim_company",
        "dim_fiscal_period",
        "fact_financials_annual",
        "audit_xbrl_custom_tags",
        "audit_core_line_tag_coverage",
        "audit_amendments_quarantine",
    ]

    model_lines = [
        "model Model",
        "\tculture: en-US",
        "\tdefaultPowerBIDataSourceVersion: powerBI_V3",
        "\tsourceQueryCulture: en-US",
        "\tdiscourageImplicitMeasures",
        "\tannotation __PBI_TimeIntelligenceEnabled = 0",
        "",
        'expression SEC_WarehouseFolder = "<LOCAL_REPO_PATH>/data/warehouse" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]',
        "",
    ]
    for t in tables:
        model_lines.append(f"ref table {t}")
    model_lines.append("")
    for rname, _, _ in rels:
        model_lines.append(f"ref relationship {det_uuid(rname)}")
    write_utf8(defn / "model.tmdl", "\n".join(model_lines) + "\n")

    rel_blocks = []
    for rname, fcol, tcol in rels:
        rel_blocks.append(
            f"relationship {det_uuid(rname)}\n"
            f"\tfromColumn: {fcol}\n"
            f"\ttoColumn: {tcol}\n"
        )
    write_utf8(defn / "relationships.tmdl", "\n".join(rel_blocks))

    tdir = defn / "tables"

    # --- dim_company ---
    write_utf8(
        tdir / "dim_company.tmdl",
        """table dim_company

	column cik
		dataType: int64
		formatString: 0
		sourceColumn: cik
		summarizeBy: none

	column ticker
		dataType: string
		isKey
		sourceColumn: ticker
		summarizeBy: none

	column short_name
		dataType: string
		sourceColumn: short_name
		summarizeBy: none

	column sec_title
		dataType: string
		sourceColumn: sec_title
		summarizeBy: none

	column subsector
		dataType: string
		sourceColumn: subsector
		summarizeBy: none

	column sic
		dataType: int64
		formatString: 0
		sourceColumn: sic
		summarizeBy: none

	column is_focal
		dataType: boolean
		sourceColumn: is_focal
		summarizeBy: none

	column cohort_custom_tag_rate_pct
		dataType: double
		formatString: 0.00
		sourceColumn: cohort_custom_tag_rate_pct
		summarizeBy: none

	partition dim_company = m
		mode: import
		source =
			let
				Source = Csv.Document(File.Contents(SEC_WarehouseFolder & "/dim_company.csv"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
				Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
				Selected = Table.SelectColumns(Headers, {"cik", "ticker", "short_name", "sec_title", "subsector", "sic", "is_focal", "cohort_custom_tag_rate_pct"}),
				Typed = Table.TransformColumnTypes(Selected, {
					{"cik", Int64.Type},
					{"ticker", type text},
					{"short_name", type text},
					{"sec_title", type text},
					{"subsector", type text},
					{"sic", Int64.Type},
					{"is_focal", type logical},
					{"cohort_custom_tag_rate_pct", type number}
				}, "en-US")
			in
				Typed
""",
    )

    # --- dim_fiscal_period (Marked Date/Time Table) ---
    write_utf8(
        tdir / "dim_fiscal_period.tmdl",
        """table dim_fiscal_period
	dataCategory: Time

	column period_key
		dataType: int64
		formatString: 0
		sourceColumn: period_key
		summarizeBy: none

	column calendarized_fy
		dataType: int64
		formatString: 0
		sourceColumn: calendarized_fy
		summarizeBy: none

	column fy_label
		dataType: string
		sourceColumn: fy_label
		sortByColumn: calendarized_fy
		summarizeBy: none

	column period_anchor_date
		dataType: dateTime
		isKey
		formatString: yyyy-mm-dd
		sourceColumn: period_anchor_date
		summarizeBy: none

	column in_analysis_window
		dataType: boolean
		sourceColumn: in_analysis_window
		summarizeBy: none

	partition dim_fiscal_period = m
		mode: import
		source =
			let
				Source = Csv.Document(File.Contents(SEC_WarehouseFolder & "/dim_fiscal_period.csv"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
				Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
				Typed = Table.TransformColumnTypes(Headers, {
					{"period_key", Int64.Type},
					{"calendarized_fy", Int64.Type},
					{"fy_label", type text},
					{"period_anchor_date", type date},
					{"in_analysis_window", type logical}
				}, "en-US")
			in
				Typed
""",
    )

    # --- fact_financials_annual ---
    write_utf8(
        tdir / "fact_financials_annual.tmdl",
        """table fact_financials_annual

	measure 'Total Revenue ($M)' = CALCULATE(SUM(fact_financials_annual[revenue_m]), fact_financials_annual[in_analysis_window] = TRUE())
		formatString: #,##0.00

	measure 'Total Gross Profit ($M)' = CALCULATE(SUM(fact_financials_annual[gross_profit_m]), fact_financials_annual[in_analysis_window] = TRUE())
		formatString: #,##0.00

	measure 'Total EBITDA ($M)' = CALCULATE(SUM(fact_financials_annual[ebitda_m]), fact_financials_annual[in_analysis_window] = TRUE())
		formatString: #,##0.00

	measure 'Total FCF ($M)' = CALCULATE(SUM(fact_financials_annual[fcf_m]), fact_financials_annual[in_analysis_window] = TRUE())
		formatString: #,##0.00

	measure 'Gross Margin %' = DIVIDE([Total Gross Profit ($M)], [Total Revenue ($M)]) * 100
		formatString: 0.00

	measure 'EBITDA Margin %' = DIVIDE([Total EBITDA ($M)], [Total Revenue ($M)]) * 100
		formatString: 0.00

	measure 'FCF Conversion %' = DIVIDE([Total FCF ($M)], [Total EBITDA ($M)]) * 100
		formatString: 0.00

	measure 'Gross Margin YoY (bps)' = CALCULATE(AVERAGE(fact_financials_annual[gm_yoy_bps]), fact_financials_annual[in_analysis_window] = TRUE())
		formatString: +#,##0.0;(#,##0.0);0.0

	measure 'EBITDA Margin YoY (bps)' = CALCULATE(AVERAGE(fact_financials_annual[ebitda_margin_yoy_bps]), fact_financials_annual[in_analysis_window] = TRUE())
		formatString: +#,##0.0;(#,##0.0);0.0

	measure 'Avg CCC (Days)' = CALCULATE(AVERAGE(fact_financials_annual[ccc_days]), fact_financials_annual[in_analysis_window] = TRUE())
		formatString: 0.00

	measure 'Avg DSO (Days)' = CALCULATE(AVERAGE(fact_financials_annual[dso_days]), fact_financials_annual[in_analysis_window] = TRUE())
		formatString: 0.00

	measure 'Avg DIO (Days)' = CALCULATE(AVERAGE(fact_financials_annual[dio_days]), fact_financials_annual[in_analysis_window] = TRUE())
		formatString: 0.00

	measure 'Avg DPO (Days)' = CALCULATE(AVERAGE(fact_financials_annual[dpo_days]), fact_financials_annual[in_analysis_window] = TRUE())
		formatString: 0.00

	column period_key
		dataType: int64
		formatString: 0
		sourceColumn: period_key
		summarizeBy: none

	column ticker
		dataType: string
		sourceColumn: ticker
		summarizeBy: none

	column calendarized_fy
		dataType: int64
		formatString: 0
		sourceColumn: calendarized_fy
		summarizeBy: none

	column period_end_date
		dataType: dateTime
		formatString: yyyy-mm-dd
		sourceColumn: period_end_date
		summarizeBy: none

	column adsh
		dataType: string
		sourceColumn: adsh
		summarizeBy: none

	column in_analysis_window
		dataType: boolean
		sourceColumn: in_analysis_window
		summarizeBy: none

	column revenue_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: revenue_m
		summarizeBy: none

	column cogs_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: cogs_m
		summarizeBy: none

	column gross_profit_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: gross_profit_m
		summarizeBy: none

	column opex_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: opex_m
		summarizeBy: none

	column ebit_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: ebit_m
		summarizeBy: none

	column da_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: da_m
		summarizeBy: none

	column ebitda_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: ebitda_m
		summarizeBy: none

	column net_income_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: net_income_m
		summarizeBy: none

	column cfo_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: cfo_m
		summarizeBy: none

	column capex_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: capex_m
		summarizeBy: none

	column fcf_m
		dataType: double
		formatString: #,##0.00
		sourceColumn: fcf_m
		summarizeBy: none

	column gm_yoy_bps
		dataType: double
		formatString: +#,##0.0;(#,##0.0);0.0
		sourceColumn: gm_yoy_bps
		summarizeBy: none

	column opex_leverage_yoy_bps
		dataType: double
		formatString: +#,##0.0;(#,##0.0);0.0
		sourceColumn: opex_leverage_yoy_bps
		summarizeBy: none

	column ebitda_margin_yoy_bps
		dataType: double
		formatString: +#,##0.0;(#,##0.0);0.0
		sourceColumn: ebitda_margin_yoy_bps
		summarizeBy: none

	column dso_days
		dataType: double
		formatString: 0.00
		sourceColumn: dso_days
		summarizeBy: none

	column dio_days
		dataType: double
		formatString: 0.00
		sourceColumn: dio_days
		summarizeBy: none

	column dpo_days
		dataType: double
		formatString: 0.00
		sourceColumn: dpo_days
		summarizeBy: none

	column ccc_days
		dataType: double
		formatString: 0.00
		sourceColumn: ccc_days
		summarizeBy: none

	partition fact_financials_annual = m
		mode: import
		source =
			let
				Source = Csv.Document(File.Contents(SEC_WarehouseFolder & "/fact_financials_annual.csv"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
				Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
				Selected = Table.SelectColumns(Headers, {
					"period_key", "ticker", "calendarized_fy", "period_end_date", "adsh", "in_analysis_window",
					"revenue_m", "cogs_m", "gross_profit_m", "opex_m", "ebit_m", "da_m", "ebitda_m",
					"net_income_m", "cfo_m", "capex_m", "fcf_m",
					"gm_yoy_bps", "opex_leverage_yoy_bps", "ebitda_margin_yoy_bps",
					"dso_days", "dio_days", "dpo_days", "ccc_days"
				}),
				Typed = Table.TransformColumnTypes(Selected, {
					{"period_key", Int64.Type},
					{"ticker", type text},
					{"calendarized_fy", Int64.Type},
					{"period_end_date", type date},
					{"adsh", type text},
					{"in_analysis_window", type logical},
					{"revenue_m", type number},
					{"cogs_m", type number},
					{"gross_profit_m", type number},
					{"opex_m", type number},
					{"ebit_m", type number},
					{"da_m", type number},
					{"ebitda_m", type number},
					{"net_income_m", type number},
					{"cfo_m", type number},
					{"capex_m", type number},
					{"fcf_m", type number},
					{"gm_yoy_bps", type number},
					{"opex_leverage_yoy_bps", type number},
					{"ebitda_margin_yoy_bps", type number},
					{"dso_days", type number},
					{"dio_days", type number},
					{"dpo_days", type number},
					{"ccc_days", type number}
				}, "en-US")
			in
				Typed
""",
    )

    # --- audit_xbrl_custom_tags ---
    write_utf8(
        tdir / "audit_xbrl_custom_tags.tmdl",
        """table audit_xbrl_custom_tags

	measure 'Custom Tag Rate %' = DIVIDE(SUM(audit_xbrl_custom_tags[custom_line_count]), SUM(audit_xbrl_custom_tags[total_line_count])) * 100
		formatString: 0.00

	measure 'Total Custom Lines' = SUM(audit_xbrl_custom_tags[custom_line_count])
		formatString: #,##0

	column adsh
		dataType: string
		sourceColumn: adsh
		summarizeBy: none

	column ticker
		dataType: string
		sourceColumn: ticker
		summarizeBy: none

	column calendarized_fy
		dataType: int64
		formatString: 0
		sourceColumn: calendarized_fy
		summarizeBy: none

	column period_key
		dataType: int64
		formatString: 0
		sourceColumn: period_key
		summarizeBy: none

	column custom_line_count
		dataType: int64
		formatString: #,##0
		sourceColumn: custom_line_count
		summarizeBy: none

	column total_line_count
		dataType: int64
		formatString: #,##0
		sourceColumn: total_line_count
		summarizeBy: none

	column custom_tag_rate_pct
		dataType: double
		formatString: 0.00
		sourceColumn: custom_tag_rate_pct
		summarizeBy: none

	partition audit_xbrl_custom_tags = m
		mode: import
		source =
			let
				Source = Csv.Document(File.Contents(SEC_WarehouseFolder & "/audit_xbrl_custom_tags.csv"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
				Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
				Selected = Table.SelectColumns(Headers, {"adsh", "ticker", "calendarized_fy", "custom_line_count", "total_line_count", "custom_tag_rate_pct"}),
				Typed = Table.TransformColumnTypes(Selected, {
					{"adsh", type text},
					{"ticker", type text},
					{"calendarized_fy", Int64.Type},
					{"custom_line_count", Int64.Type},
					{"total_line_count", Int64.Type},
					{"custom_tag_rate_pct", type number}
				}, "en-US"),
				Filtered = Table.SelectRows(Typed, each [calendarized_fy] >= 2020 and [calendarized_fy] <= 2025),
				WithKey = Table.AddColumn(Filtered, "period_key", each [calendarized_fy] * 100 + 4, Int64.Type)
			in
				WithKey
""",
    )

    # --- audit_core_line_tag_coverage ---
    write_utf8(
        tdir / "audit_core_line_tag_coverage.tmdl",
        """table audit_core_line_tag_coverage

	measure 'Standard Tag Coverage %' = AVERAGE(audit_core_line_tag_coverage[any_std_pct])
		formatString: 0.0

	measure 'Custom or Derived Break %' = AVERAGE(audit_core_line_tag_coverage[custom_or_omitted_break_pct])
		formatString: 0.0

	column line_label
		dataType: string
		sourceColumn: line_label
		summarizeBy: none

	column primary_us_gaap_tag
		dataType: string
		sourceColumn: primary_us_gaap_tag
		summarizeBy: none

	column primary_std_pct
		dataType: double
		formatString: 0.0
		sourceColumn: primary_std_pct
		summarizeBy: none

	column any_std_pct
		dataType: double
		formatString: 0.0
		sourceColumn: any_std_pct
		summarizeBy: none

	column custom_or_omitted_break_pct
		dataType: double
		formatString: 0.0
		sourceColumn: custom_or_omitted_break_pct
		summarizeBy: none

	partition audit_core_line_tag_coverage = m
		mode: import
		source =
			let
				Source = Csv.Document(File.Contents(SEC_WarehouseFolder & "/audit_core_line_tag_coverage.csv"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
				Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
				Selected = Table.SelectColumns(Headers, {"line_label", "primary_us_gaap_tag", "primary_std_pct", "any_std_pct", "custom_or_omitted_break_pct"}),
				Typed = Table.TransformColumnTypes(Selected, {
					{"line_label", type text},
					{"primary_us_gaap_tag", type text},
					{"primary_std_pct", type number},
					{"any_std_pct", type number},
					{"custom_or_omitted_break_pct", type number}
				}, "en-US")
			in
				Typed
""",
    )

    # --- audit_amendments_quarantine ---
    write_utf8(
        tdir / "audit_amendments_quarantine.tmdl",
        """table audit_amendments_quarantine

	measure 'Quarantined Restatements' = COUNTROWS(audit_amendments_quarantine)
		formatString: #,##0

	measure 'Cohort Restatements' = CALCULATE(COUNTROWS(audit_amendments_quarantine), audit_amendments_quarantine[in_25_cohort] = TRUE())
		formatString: #,##0

	column adsh
		dataType: string
		sourceColumn: adsh
		summarizeBy: none

	column ticker
		dataType: string
		sourceColumn: ticker
		summarizeBy: none

	column company_name
		dataType: string
		sourceColumn: company_name
		summarizeBy: none

	column in_25_cohort
		dataType: boolean
		sourceColumn: in_25_cohort
		summarizeBy: none

	column form
		dataType: string
		sourceColumn: form
		summarizeBy: none

	column filed_date
		dataType: string
		sourceColumn: filed_date
		summarizeBy: none

	column prevrpt
		dataType: int64
		formatString: 0
		sourceColumn: prevrpt
		summarizeBy: none

	column quarantine_action
		dataType: string
		sourceColumn: quarantine_action
		summarizeBy: none

	partition audit_amendments_quarantine = m
		mode: import
		source =
			let
				Source = Csv.Document(File.Contents(SEC_WarehouseFolder & "/audit_amendments_quarantine.csv"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
				Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
				Selected = Table.SelectColumns(Headers, {"adsh", "ticker", "company_name", "in_25_cohort", "form", "filed_date", "prevrpt", "quarantine_action"}),
				Typed = Table.TransformColumnTypes(Selected, {
					{"adsh", type text},
					{"ticker", type text},
					{"company_name", type text},
					{"in_25_cohort", type logical},
					{"form", type text},
					{"filed_date", type text},
					{"prevrpt", Int64.Type},
					{"quarantine_action", type text}
				}, "en-US")
			in
				Typed
""",
    )


# ---------------------------------------------------------------------------
# 2. Report (PBIR v2.0.0 — 3 Executive & Audit Pages)
# ---------------------------------------------------------------------------
def lit(val: str) -> dict:
    return {"expr": {"Literal": {"Value": val}}}


def col_field(entity: str, prop: str) -> dict:
    return {"Column": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}}


def meas_field(entity: str, prop: str) -> dict:
    return {"Measure": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}}


def common_container_objects(title: str) -> dict:
    return {
        "title": [
            {
                "properties": {
                    "show": lit("true"),
                    "text": lit(f"'{title}'"),
                    "fontSize": lit("11D"),
                    "fontColor": lit("'#14213D'"),
                    "titleWrap": lit("true"),
                }
            }
        ],
        "general": [{"properties": {"altText": lit(f"'{title}'")}}],
        "border": [{"properties": {"show": lit("true"), "color": lit("'#CBD5E1'")}}],
        "background": [{"properties": {"show": lit("true"), "color": lit("'#FFFFFF'"), "transparency": lit("0D")}}],
        "padding": [
            {"properties": {"top": lit("4D"), "bottom": lit("4D"), "left": lit("6D"), "right": lit("6D")}}
        ],
    }


def make_banner(vid: str, text: str) -> dict:
    return {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json",
        "name": vid,
        "position": {"x": 0, "y": 0, "z": 10, "height": 48, "width": 1280, "tabOrder": 10},
        "visual": {
            "visualType": "textbox",
            "objects": {
                "general": [
                    {
                        "properties": {
                            "paragraphs": [
                                {
                                    "textRuns": [
                                        {
                                            "value": text,
                                            "textStyle": {
                                                "fontFamily": "Segoe UI Semibold",
                                                "fontSize": "19px",
                                                "color": "#14213D",
                                            },
                                        }
                                    ],
                                    "horizontalTextAlignment": "left",
                                }
                            ]
                        }
                    }
                ]
            },
            "visualContainerObjects": {
                "background": [{"properties": {"show": lit("true"), "color": lit("'#F1F5F9'"), "transparency": lit("0D")}}],
                "border": [{"properties": {"show": lit("false")}}],
                "general": [{"properties": {"altText": lit(f"'{text}'")}}],
            },
        },
    }


def make_slicer(vid: str, x: int, y: int, w: int, h: int, z: int, entity: str, prop: str, label: str) -> dict:
    return {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json",
        "name": vid,
        "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z},
        "visual": {
            "visualType": "slicer",
            "query": {
                "queryState": {
                    "Values": {
                        "projections": [
                            {"field": col_field(entity, prop), "queryRef": f"{entity}.{prop}", "nativeQueryRef": label}
                        ]
                    }
                }
            },
            "objects": {"data": [{"properties": {"mode": lit("'Dropdown'")}}]},
            "visualContainerObjects": common_container_objects(label),
        },
    }


def make_card(vid: str, x: int, y: int, w: int, h: int, z: int, entity: str, meas: str, title: str) -> dict:
    return {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json",
        "name": vid,
        "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z},
        "visual": {
            "visualType": "card",
            "query": {
                "queryState": {
                    "Values": {
                        "projections": [
                            {"field": meas_field(entity, meas), "queryRef": f"{entity}.{meas}", "nativeQueryRef": meas}
                        ]
                    }
                }
            },
            "visualContainerObjects": common_container_objects(title),
        },
    }


def make_line_chart(
    vid: str, x: int, y: int, w: int, h: int, z: int,
    cat_ent: str, cat_col: str, y_ent: str, y_meas: str, title: str,
) -> dict:
    return {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json",
        "name": vid,
        "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z},
        "visual": {
            "visualType": "lineChart",
            "query": {
                "queryState": {
                    "Category": {
                        "projections": [
                            {"field": col_field(cat_ent, cat_col), "queryRef": f"{cat_ent}.{cat_col}", "nativeQueryRef": cat_col}
                        ]
                    },
                    "Y": {
                        "projections": [
                            {"field": meas_field(y_ent, y_meas), "queryRef": f"{y_ent}.{y_meas}", "nativeQueryRef": y_meas}
                        ]
                    },
                }
            },
            "visualContainerObjects": common_container_objects(title),
        },
    }


def make_bar_chart(
    vid: str, x: int, y: int, w: int, h: int, z: int,
    cat_ent: str, cat_col: str, y_ent: str, y_meas: str, title: str,
) -> dict:
    return {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json",
        "name": vid,
        "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z},
        "visual": {
            "visualType": "clusteredBarChart",
            "query": {
                "queryState": {
                    "Category": {
                        "projections": [
                            {"field": col_field(cat_ent, cat_col), "queryRef": f"{cat_ent}.{cat_col}", "nativeQueryRef": cat_col}
                        ]
                    },
                    "Y": {
                        "projections": [
                            {"field": meas_field(y_ent, y_meas), "queryRef": f"{y_ent}.{y_meas}", "nativeQueryRef": y_meas}
                        ]
                    },
                },
                "sortDefinition": {
                    "sort": [{"field": meas_field(y_ent, y_meas), "direction": "Descending"}],
                    "isDefaultSort": False,
                },
            },
            "visualContainerObjects": common_container_objects(title),
        },
    }


def make_table(vid: str, x: int, y: int, w: int, h: int, z: int, columns: list[tuple[str, str, str, str]], title: str) -> dict:
    projs = [
        {
            "field": col_field(ent, prop) if kind == "col" else meas_field(ent, prop),
            "queryRef": f"{ent}.{prop}",
            "nativeQueryRef": disp,
        }
        for kind, ent, prop, disp in columns
    ]
    return {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json",
        "name": vid,
        "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z},
        "visual": {
            "visualType": "tableEx",
            "query": {"queryState": {"Values": {"projections": projs}}},
            "visualContainerObjects": common_container_objects(title),
        },
    }


def build_report() -> None:
    if RP_DIR.exists():
        shutil.rmtree(RP_DIR)

    write_json(
        RP_DIR / ".platform",
        {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
            "metadata": {"type": "Report", "displayName": "SEC XBRL Corporate FP&A & Margin Variance Audit"},
            "config": {"version": "2.0", "logicalId": det_uuid("rp_platform")},
        },
    )
    write_json(
        RP_DIR / "definition.pbir",
        {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
            "version": "4.0",
            "datasetReference": {"byPath": {"path": f"../{PROJECT_NAME}.SemanticModel"}},
        },
    )

    rdef = RP_DIR / "definition"
    write_json(
        rdef / "version.json",
        {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json",
            "version": "2.0.0",
        },
    )
    p1_id = det_id20("page_exec_margin")
    p2_id = det_id20("page_ccc_bridge")
    p3_id = det_id20("page_xbrl_tieout")

    write_json(
        rdef / "report.json",
        {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/3.1.0/schema.json",
            "themeCollection": {
                "baseTheme": {
                    "name": "CY24SU10",
                    "reportVersionAtImport": {"visual": "1.8.95", "report": "2.0.95", "page": "1.3.95"},
                    "type": "SharedResources",
                }
            },
            "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": "AllowSummarized"},
        },
    )

    pages_dir = rdef / "pages"
    write_json(
        pages_dir / "pages.json",
        {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.0.0/schema.json",
            "pageOrder": [p1_id, p2_id, p3_id],
            "activePageName": p1_id,
        },
    )

    pages_spec = [
        (
            p1_id,
            "1. Executive Margin & FCF",
            [
                make_banner(det_id20("p1_hdr"), "SEC XBRL Corporate FP&A Audit — US Retail Trade Margin & Cash Conversion (25 Peers, FY2021–FY2025)"),
                make_slicer(det_id20("p1_s1"), 16, 56, 220, 62, 100, "dim_fiscal_period", "fy_label", "Calendarized FY"),
                make_slicer(det_id20("p1_s2"), 250, 56, 280, 62, 101, "dim_company", "subsector", "Retail Subsector"),
                make_slicer(det_id20("p1_s3"), 544, 56, 200, 62, 102, "dim_company", "is_focal", "Focal 5 Peers"),
                make_card(det_id20("p1_c1"), 16, 128, 300, 76, 200, "fact_financials_annual", "Total Revenue ($M)", "Cohort Revenue ($M)"),
                make_card(det_id20("p1_c2"), 332, 128, 300, 76, 201, "fact_financials_annual", "Gross Margin %", "Wtd Gross Margin %"),
                make_card(det_id20("p1_c3"), 648, 128, 300, 76, 202, "fact_financials_annual", "EBITDA Margin %", "Wtd EBITDA Margin %"),
                make_card(det_id20("p1_c4"), 964, 128, 300, 76, 203, "fact_financials_annual", "FCF Conversion %", "FCF / EBITDA Conversion %"),
                make_line_chart(det_id20("p1_l1"), 16, 216, 620, 232, 300, "dim_fiscal_period", "fy_label", "fact_financials_annual", "EBITDA Margin %", "25-Peer Weighted EBITDA Margin % (2022 Glut -> 2025 Recovery)"),
                make_bar_chart(det_id20("p1_b1"), 652, 216, 612, 232, 301, "dim_company", "ticker", "fact_financials_annual", "EBITDA Margin %", "Retail Peers Ranked by EBITDA Margin %"),
                make_table(
                    det_id20("p1_t1"), 16, 460, 1248, 244, 400,
                    [
                        ("col", "dim_company", "ticker", "Ticker"),
                        ("col", "dim_company", "short_name", "Company"),
                        ("col", "dim_company", "subsector", "Subsector"),
                        ("meas", "fact_financials_annual", "Total Revenue ($M)", "Revenue ($M)"),
                        ("meas", "fact_financials_annual", "Gross Margin %", "Gross Margin %"),
                        ("meas", "fact_financials_annual", "EBITDA Margin %", "EBITDA Margin %"),
                        ("meas", "fact_financials_annual", "Total FCF ($M)", "FCF ($M)"),
                        ("meas", "fact_financials_annual", "FCF Conversion %", "FCF / EBITDA %"),
                    ],
                    "25-Company US Retail Trade Executive Scorecard",
                ),
            ],
        ),
        (
            p2_id,
            "2. Working Capital & CCC",
            [
                make_banner(det_id20("p2_hdr"), "Working Capital Efficiency — Reconciled Average-Balance Cash Conversion Cycle (DSO + DIO - DPO)"),
                make_slicer(det_id20("p2_s1"), 16, 56, 220, 62, 100, "dim_fiscal_period", "fy_label", "Calendarized FY"),
                make_slicer(det_id20("p2_s2"), 250, 56, 280, 62, 101, "dim_company", "subsector", "Retail Subsector"),
                make_card(det_id20("p2_c1"), 16, 128, 300, 76, 200, "fact_financials_annual", "Avg CCC (Days)", "Mean Cash Conv. Cycle (Days)"),
                make_card(det_id20("p2_c2"), 332, 128, 300, 76, 201, "fact_financials_annual", "Avg DSO (Days)", "Mean DSO (Days)"),
                make_card(det_id20("p2_c3"), 648, 128, 300, 76, 202, "fact_financials_annual", "Avg DIO (Days)", "Mean DIO (Days)"),
                make_card(det_id20("p2_c4"), 964, 128, 300, 76, 203, "fact_financials_annual", "Avg DPO (Days)", "Mean DPO (Days)"),
                make_line_chart(det_id20("p2_l1"), 16, 216, 620, 232, 300, "dim_fiscal_period", "fy_label", "fact_financials_annual", "Avg CCC (Days)", "Cohort Mean Cash Conversion Cycle Trend (FY2021–FY2025)"),
                make_bar_chart(det_id20("p2_b1"), 652, 216, 612, 232, 301, "dim_company", "ticker", "fact_financials_annual", "Avg CCC (Days)", "Retail Peers Ranked by Cash Conversion Cycle (Days)"),
                make_table(
                    det_id20("p2_t1"), 16, 460, 1248, 244, 400,
                    [
                        ("col", "dim_fiscal_period", "fy_label", "FY"),
                        ("col", "dim_company", "ticker", "Ticker"),
                        ("col", "fact_financials_annual", "adsh", "SEC ADSH"),
                        ("col", "fact_financials_annual", "gm_yoy_bps", "GM YoY (bps)"),
                        ("col", "fact_financials_annual", "opex_leverage_yoy_bps", "OpEx Lev (bps)"),
                        ("col", "fact_financials_annual", "ebitda_margin_yoy_bps", "EBITDA YoY (bps)"),
                        ("col", "fact_financials_annual", "dso_days", "DSO"),
                        ("col", "fact_financials_annual", "dio_days", "DIO"),
                        ("col", "fact_financials_annual", "dpo_days", "DPO"),
                        ("col", "fact_financials_annual", "ccc_days", "CCC Days"),
                    ],
                    "Auditable Margin Bridge & Average-Balance CCC Ledger (with ADSH Filing Lineage)",
                ),
            ],
        ),
        (
            p3_id,
            "3. XBRL Audit & SQL-DAX Tie-Out",
            [
                make_banner(det_id20("p3_hdr"), "SEC XBRL Custom Extension Tag Audit, Quarantined Restatements & SQL-to-DAX Tie-Out"),
                make_card(det_id20("p3_c1"), 16, 62, 300, 76, 200, "audit_xbrl_custom_tags", "Custom Tag Rate %", "Cohort 10-K Custom Tag %"),
                make_card(det_id20("p3_c2"), 332, 62, 300, 76, 201, "audit_xbrl_custom_tags", "Total Custom Lines", "Cohort Custom Face Lines"),
                make_card(det_id20("p3_c3"), 648, 62, 300, 76, 202, "audit_amendments_quarantine", "Quarantined Restatements", "SIC 5200-5999 Amendments"),
                make_card(det_id20("p3_c4"), 964, 62, 300, 76, 203, "audit_amendments_quarantine", "Cohort Restatements", "25-Peer Cohort Amendments"),
                make_bar_chart(det_id20("p3_b1"), 16, 150, 620, 260, 300, "dim_company", "ticker", "audit_xbrl_custom_tags", "Custom Tag Rate %", "25 Retailers Ranked by 10-K Primary-Statement Custom Tag Rate %"),
                make_bar_chart(det_id20("p3_b2"), 652, 150, 612, 260, 301, "audit_core_line_tag_coverage", "line_label", "audit_core_line_tag_coverage", "Standard Tag Coverage %", "8 Core Financial Lines — Standard US-GAAP Tag Coverage %"),
                make_table(
                    det_id20("p3_t1"), 16, 422, 1248, 282, 400,
                    [
                        ("col", "dim_fiscal_period", "calendarized_fy", "calendarized_fy"),
                        ("meas", "fact_financials_annual", "Total Revenue ($M)", "total_revenue_m"),
                        ("meas", "fact_financials_annual", "Gross Margin %", "wtd_gross_margin_pct"),
                        ("meas", "fact_financials_annual", "Total EBITDA ($M)", "total_ebitda_m"),
                        ("meas", "fact_financials_annual", "EBITDA Margin %", "wtd_ebitda_margin_pct"),
                        ("meas", "fact_financials_annual", "Total FCF ($M)", "total_fcf_m"),
                        ("meas", "fact_financials_annual", "FCF Conversion %", "fcf_conversion_pct"),
                        ("meas", "fact_financials_annual", "Avg CCC (Days)", "avg_ccc_days"),
                        ("meas", "audit_xbrl_custom_tags", "Custom Tag Rate %", "custom_tag_rate_pct"),
                    ],
                    "SQL-to-DAX Tie-Out Export Table (Export CSV -> powerbi/dax_export_tieout.csv -> Verify 0.00% Variance)",
                ),
            ],
        ),
    ]

    for pid, dname, visuals in pages_spec:
        pdir = pages_dir / pid
        write_json(
            pdir / "page.json",
            {
                "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json",
                "name": pid,
                "displayName": dname,
                "displayOption": "FitToPage",
                "height": 720,
                "width": 1280,
            },
        )
        for v in visuals:
            write_json(pdir / "visuals" / v["name"] / "visual.json", v)


def main() -> None:
    PBI_DIR.mkdir(parents=True, exist_ok=True)
    build_semantic_model()
    build_report()

    write_json(
        PBI_DIR / f"{PROJECT_NAME}.pbip",
        {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
            "version": "1.0",
            "artifacts": [{"report": {"path": f"{PROJECT_NAME}.Report"}}],
            "settings": {"enableAutoRecovery": True},
        },
    )
    print(f"Generated Power BI Project: {PBI_DIR / (PROJECT_NAME + '.pbip')}")
    print(f"  SemanticModel (TMDL): {SM_DIR}")
    print(f"  Report (PBIR, 3 pages): {RP_DIR}")


if __name__ == "__main__":
    main()
