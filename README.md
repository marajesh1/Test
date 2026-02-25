# Hedge Fund Management Company Netting Risk Model

This repository provides a dependency-free Monte Carlo model that reads assumptions from an Excel-compatible SpreadsheetML (`.xml`) workbook and writes back a full management-company P/L distribution workbook.

## What it models
- Multiple funds with distinct management and performance fee terms.
- Hard/soft/no hurdles based on `SOFR + spread`.
- PM-level return simulation using expected return, volatility, YTD, and drawdown floors.
- PM compensation paid only on excess returns, with fixed salary netted against incentive payout.
- Fixed firmwide costs as a percent of total AUM.
- Probability distribution of annual management-company profits/losses.

## Usage

Create a formatted template workbook:

```bash
python3 netting_risk_model.py --create-template hedgefund_netting_model_template.xml
```

Run the model:

```bash
python3 netting_risk_model.py --input hedgefund_netting_model_template.xml
```

The output workbook path is controlled by `Config!output_path` (default `hedgefund_netting_output.xml`).

## Input workbook format

### `Config`
- `simulations`
- `random_seed`
- `year_progress` (0 to 1)
- `sofr_rate`
- `fixed_cost_pct_aum`
- `output_path`

### `Funds`
- `fund_id`
- `fund_name`
- `aum`
- `management_fee_pct`
- `performance_fee_pct`
- `hurdle_type` (`hard`, `soft`, `none`)
- `hurdle_spread_pct`

### `PMs`
- `pm_id`
- `pm_name`
- `fund_id`
- `seniority`
- `capital_weight`
- `payout_pct`
- `fixed_salary`
- `ytd_return_pct`
- `drawdown_limit_pct`
- `annual_vol_pct`
- `expected_return_pct`

## Output workbook tabs
- `Simulation_Summary`
- `Simulation_Paths`
- `Fund_Summary`

## Assumptions
- PM expense per path: `max(fixed_salary, gross_excess_return_payout)`.
- Hard hurdle: perf fee only above hurdle.
- Soft hurdle: once hurdle is exceeded, perf fee applies to full return.
- No hurdle: perf fee applies to positive return.

If you want, I can extend this with PM return correlation, high-water marks, lockups/flows, fee crystallization frequency, or payout-by-seniority lookup tables.
