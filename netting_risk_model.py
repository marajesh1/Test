#!/usr/bin/env python3
"""Monte Carlo netting risk model using Excel-compatible SpreadsheetML XML files.

No third-party dependencies are required.
"""

from __future__ import annotations

import argparse
import math
import random
import statistics
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Sequence
import xml.etree.ElementTree as ET

NS = {
    "ss": "urn:schemas-microsoft-com:office:spreadsheet",
}


@dataclass
class Config:
    simulations: int
    random_seed: int
    year_progress: float
    sofr_rate: float
    fixed_cost_pct_aum: float
    output_path: Path


REQUIRED_FUND_COLUMNS = [
    "fund_id",
    "fund_name",
    "aum",
    "management_fee_pct",
    "performance_fee_pct",
    "hurdle_type",
    "hurdle_spread_pct",
]

REQUIRED_PM_COLUMNS = [
    "pm_id",
    "pm_name",
    "fund_id",
    "seniority",
    "capital_weight",
    "payout_pct",
    "fixed_salary",
    "ytd_return_pct",
    "drawdown_limit_pct",
    "annual_vol_pct",
    "expected_return_pct",
]


def qname(tag: str) -> str:
    return f"{{{NS['ss']}}}{tag}"


def new_workbook_root() -> ET.Element:
    ET.register_namespace("", NS["ss"])
    wb = ET.Element(qname("Workbook"))
    styles = ET.SubElement(wb, qname("Styles"))

    style_default = ET.SubElement(styles, qname("Style"), {"ID": "Default"})
    ET.SubElement(style_default, qname("Alignment"), {"Vertical": "Bottom"})

    style_header = ET.SubElement(styles, qname("Style"), {"ID": "header"})
    ET.SubElement(style_header, qname("Font"), {"Bold": "1", "Color": "#FFFFFF"})
    ET.SubElement(style_header, qname("Interior"), {"Color": "#1F4E78", "Pattern": "Solid"})
    return wb


def add_sheet(wb: ET.Element, name: str, rows: Sequence[Sequence[object]], header: bool = True) -> None:
    ws = ET.SubElement(wb, qname("Worksheet"), {"Name": name})
    table = ET.SubElement(ws, qname("Table"))

    for r_i, row in enumerate(rows):
        row_el = ET.SubElement(table, qname("Row"))
        for value in row:
            attrs = {}
            if header and r_i == 0:
                attrs["StyleID"] = "header"
            cell = ET.SubElement(row_el, qname("Cell"), attrs)
            data_type = "String"
            if isinstance(value, (int, float)):
                data_type = "Number"
            data = ET.SubElement(cell, qname("Data"), {"Type": data_type})
            data.text = "" if value is None else str(value)


def save_workbook(path: Path, wb: ET.Element) -> None:
    tree = ET.ElementTree(wb)
    tree.write(path, encoding="utf-8", xml_declaration=True)


def create_template(path: Path) -> None:
    wb = new_workbook_root()

    add_sheet(
        wb,
        "Config",
        [
            ["Parameter", "Value", "Description"],
            ["simulations", 20000, "Number of Monte Carlo paths"],
            ["random_seed", 42, "Random seed for reproducibility"],
            ["year_progress", 0.5, "Elapsed year fraction between 0 and 1"],
            ["sofr_rate", 0.05, "SOFR as annual decimal"],
            ["fixed_cost_pct_aum", 0.01, "Other fixed costs as % of total AUM"],
            ["output_path", "hedgefund_netting_output.xml", "Generated output workbook"],
        ],
    )

    add_sheet(
        wb,
        "Funds",
        [
            REQUIRED_FUND_COLUMNS,
            ["F1", "Flagship", 1500000000, 0.02, 0.2, "hard", 0.02],
            ["F2", "Opportunistic", 700000000, 0.015, 0.3, "soft", 0.015],
            ["F3", "RelativeValue", 500000000, 0.01, 0.3, "none", 0.0],
        ],
    )

    add_sheet(
        wb,
        "PMs",
        [
            REQUIRED_PM_COLUMNS,
            ["PM1", "Alice", "F1", "senior", 0.35, 0.18, 600000, 0.04, 0.08, 0.12, 0.13],
            ["PM2", "Bob", "F1", "mid", 0.25, 0.14, 350000, 0.03, 0.07, 0.10, 0.10],
            ["PM3", "Carla", "F1", "junior", 0.40, 0.10, 200000, 0.02, 0.06, 0.14, 0.11],
            ["PM4", "Dan", "F2", "senior", 0.55, 0.22, 650000, 0.01, 0.10, 0.18, 0.15],
            ["PM5", "Eve", "F2", "mid", 0.45, 0.15, 320000, -0.02, 0.08, 0.16, 0.12],
            ["PM6", "Frank", "F3", "senior", 0.60, 0.20, 550000, 0.03, 0.05, 0.08, 0.09],
            ["PM7", "Grace", "F3", "junior", 0.40, 0.10, 180000, 0.01, 0.04, 0.06, 0.07],
        ],
    )

    save_workbook(path, wb)


def parse_sheet_rows(root: ET.Element, sheet_name: str) -> List[List[str]]:
    for ws in root.findall(qname("Worksheet")):
        if ws.attrib.get("Name") == sheet_name:
            table = ws.find(qname("Table"))
            if table is None:
                return []
            rows = []
            for row_el in table.findall(qname("Row")):
                row = []
                for cell in row_el.findall(qname("Cell")):
                    data = cell.find(qname("Data"))
                    row.append(data.text if data is not None and data.text is not None else "")
                rows.append(row)
            return rows
    raise ValueError(f"Missing required sheet: {sheet_name}")


def rows_to_dicts(rows: List[List[str]]) -> List[Dict[str, str]]:
    headers = [h.strip() for h in rows[0]]
    out: List[Dict[str, str]] = []
    for row in rows[1:]:
        if not any(str(x).strip() for x in row):
            continue
        padded = row + [""] * max(0, len(headers) - len(row))
        out.append({headers[i]: padded[i] for i in range(len(headers))})
    return out


def parse_config(config_rows: List[List[str]]) -> Config:
    cfg = {r[0]: r[1] for r in config_rows[1:] if len(r) >= 2 and r[0]}
    return Config(
        simulations=int(float(cfg.get("simulations", "20000"))),
        random_seed=int(float(cfg.get("random_seed", "42"))),
        year_progress=float(cfg.get("year_progress", "0")),
        sofr_rate=float(cfg.get("sofr_rate", "0.05")),
        fixed_cost_pct_aum=float(cfg.get("fixed_cost_pct_aum", "0.01")),
        output_path=Path(cfg.get("output_path", "hedgefund_netting_output.xml")),
    )


def validate_columns(rows: List[Dict[str, str]], required: List[str], sheet_name: str) -> None:
    if not rows:
        raise ValueError(f"Sheet '{sheet_name}' has no data rows.")
    missing = [c for c in required if c not in rows[0]]
    if missing:
        raise ValueError(f"Sheet '{sheet_name}' missing required columns: {missing}")


def quantile(values: List[float], q: float) -> float:
    if not values:
        return 0.0
    s = sorted(values)
    idx = (len(s) - 1) * q
    low = math.floor(idx)
    high = math.ceil(idx)
    if low == high:
        return s[low]
    frac = idx - low
    return s[low] + frac * (s[high] - s[low])


def run_simulation(cfg: Config, funds: List[Dict[str, str]], pms: List[Dict[str, str]]) -> tuple[list[float], list[list[object]]]:
    rng = random.Random(cfg.random_seed)

    pm_by_fund: Dict[str, List[Dict[str, str]]] = {}
    for pm in pms:
        pm_by_fund.setdefault(pm["fund_id"], []).append(pm)

    total_aum = sum(float(f["aum"]) for f in funds)
    fixed_cost = total_aum * cfg.fixed_cost_pct_aum

    pnl_paths: List[float] = []
    fund_pnl_agg = {f["fund_id"]: [0.0, 0.0] for f in funds}  # revenue, pm_comp

    for _ in range(cfg.simulations):
        total_pnl = -fixed_cost
        for fund in funds:
            fund_id = fund["fund_id"]
            aum = float(fund["aum"])
            mgmt_fee_pct = float(fund["management_fee_pct"])
            perf_fee_pct = float(fund["performance_fee_pct"])
            hurdle_type = fund["hurdle_type"].strip().lower()
            hurdle = cfg.sofr_rate + float(fund["hurdle_spread_pct"])

            fund_pms = pm_by_fund.get(fund_id, [])
            if not fund_pms:
                raise ValueError(f"Fund {fund_id} has no PM rows.")

            weights = [float(pm["capital_weight"]) for pm in fund_pms]
            weight_sum = sum(weights)
            weights = [w / weight_sum for w in weights]

            fund_return = 0.0
            pm_comp = 0.0
            for i, pm in enumerate(fund_pms):
                mu = float(pm["expected_return_pct"])
                vol = float(pm["annual_vol_pct"])
                ytd = float(pm["ytd_return_pct"])
                dd_lim = abs(float(pm["drawdown_limit_pct"]))
                payout_pct = float(pm["payout_pct"])
                salary = float(pm["fixed_salary"])

                if cfg.year_progress > 0:
                    rem = max(1.0 - cfg.year_progress, 0.0)
                    annual_ret = ytd + rng.gauss(mu * rem, vol * math.sqrt(rem))
                else:
                    annual_ret = rng.gauss(mu, vol)

                annual_ret = max(annual_ret, -dd_lim)
                fund_return += weights[i] * annual_ret

                excess = max(annual_ret - hurdle, 0.0)
                gross_payout = aum * weights[i] * excess * payout_pct
                pm_comp += max(salary, gross_payout)

            if hurdle_type == "hard":
                perf_base = max(fund_return - hurdle, 0.0)
            elif hurdle_type == "soft":
                perf_base = fund_return if fund_return > hurdle else 0.0
            else:
                perf_base = max(fund_return, 0.0)

            revenue = aum * mgmt_fee_pct + aum * perf_fee_pct * perf_base
            total_pnl += revenue - pm_comp

            fund_pnl_agg[fund_id][0] += revenue
            fund_pnl_agg[fund_id][1] += pm_comp

        pnl_paths.append(total_pnl)

    fund_summary: List[List[object]] = [["fund_id", "mean_revenue", "mean_pm_comp", "mean_fund_pnl"]]
    for fund in funds:
        fid = fund["fund_id"]
        rev = fund_pnl_agg[fid][0] / cfg.simulations
        pmc = fund_pnl_agg[fid][1] / cfg.simulations
        fund_summary.append([fid, rev, pmc, rev - pmc])

    return pnl_paths, fund_summary


def write_output(
    output_path: Path,
    config_rows: List[List[str]],
    fund_rows: List[List[str]],
    pm_rows: List[List[str]],
    pnl_paths: List[float],
    fund_summary_rows: List[List[object]],
) -> None:
    wb = new_workbook_root()
    add_sheet(wb, "Config", config_rows)
    add_sheet(wb, "Funds", fund_rows)
    add_sheet(wb, "PMs", pm_rows)

    summary_rows: List[List[object]] = [["Metric", "Value"]]
    summary_rows.extend(
        [
            ["Simulations", len(pnl_paths)],
            ["Expected Company P/L", statistics.fmean(pnl_paths)],
            ["Median Company P/L", statistics.median(pnl_paths)],
            ["Std Dev Company P/L", statistics.pstdev(pnl_paths)],
            ["Probability of Loss", sum(1 for x in pnl_paths if x < 0) / len(pnl_paths)],
            ["P5 Company P/L", quantile(pnl_paths, 0.05)],
            ["P95 Company P/L", quantile(pnl_paths, 0.95)],
        ]
    )

    path_rows: List[List[object]] = [["Path", "Company_PnL"]]
    for i, pnl in enumerate(pnl_paths, 1):
        path_rows.append([i, pnl])

    add_sheet(wb, "Simulation_Summary", summary_rows)
    add_sheet(wb, "Simulation_Paths", path_rows)
    add_sheet(wb, "Fund_Summary", fund_summary_rows)

    save_workbook(output_path, wb)


def main() -> None:
    parser = argparse.ArgumentParser(description="Netting risk model")
    parser.add_argument("--create-template", type=Path, help="Create template SpreadsheetML file")
    parser.add_argument("--input", type=Path, default=Path("hedgefund_netting_model_template.xml"), help="Input SpreadsheetML file")
    args = parser.parse_args()

    if args.create_template:
        create_template(args.create_template)
        print(f"Template written to {args.create_template}")
        return

    tree = ET.parse(args.input)
    root = tree.getroot()

    config_rows = parse_sheet_rows(root, "Config")
    fund_rows = parse_sheet_rows(root, "Funds")
    pm_rows = parse_sheet_rows(root, "PMs")

    cfg = parse_config(config_rows)
    funds = rows_to_dicts(fund_rows)
    pms = rows_to_dicts(pm_rows)

    validate_columns(funds, REQUIRED_FUND_COLUMNS, "Funds")
    validate_columns(pms, REQUIRED_PM_COLUMNS, "PMs")

    pnl_paths, fund_summary_rows = run_simulation(cfg, funds, pms)
    output_path = cfg.output_path if cfg.output_path.is_absolute() else args.input.parent / cfg.output_path

    write_output(output_path, config_rows, fund_rows, pm_rows, pnl_paths, fund_summary_rows)
    print(f"Simulation complete. Output written to {output_path}")


if __name__ == "__main__":
    main()
