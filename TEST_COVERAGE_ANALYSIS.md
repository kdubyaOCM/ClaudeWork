# Test Coverage Analysis: PBI Wealth & Lifestyle Optimiser

## Current State

**Test coverage: 0%.** There are no tests, no test infrastructure, no CI/CD, and no
coverage configuration. The entire codebase is a single 1,122-line Python file
(`generate_workbook.py`) with zero automated verification.

The script generates a complex financial modelling Excel workbook with four sheets
(Dashboard, Calc_Engine, Ref_Data, Assumptions_CSV) using `openpyxl`. It contains
embedded Australian tax calculations, salary packaging logic, property investment
projections, EV lease modelling, and battery STC rebate formulas.

---

## Risk Assessment

The absence of tests is particularly concerning because this is a **financial
modelling tool**. Errors in tax brackets, packaging caps, or land tax formulas
silently produce incorrect results that users may rely on for real financial decisions.

### Highest-Risk Areas (by impact of a bug)

| Priority | Area | Why It Matters |
|----------|------|----------------|
| **P0** | Tax bracket formulas (lines 456-461) | Hardcoded progressive tax thresholds and rates appear in multiple places. A typo produces wrong tax calculations. |
| **P0** | Land tax state-based logic (lines 589-597) | Nested IF formulas with 4 state branches. Easy to get a threshold or rate wrong. |
| **P0** | Division 293 tax calculation (lines 483-488) | Complex eligibility check combining taxable income + RFB + super. |
| **P1** | Salary packaging deductions (lines 370-403) | PBI gross-up cap / meal entertainment interaction with FBT Type 2 rate. |
| **P1** | Stamp duty lookup (lines 667-671) | State-specific one-off amounts. Incorrect values directly affect Year 1 cashflow. |
| **P1** | Net Disposable Income formula (lines 697-701) | Aggregates multiple line items; any upstream error compounds here. |
| **P2** | STC battery rebate (lines 639-655) | Deeming period logic depends on date comparison. |
| **P2** | 10-year projection formulas (cumulative cash, super balance) | Compounding errors over 10 years amplify small mistakes. |
| **P3** | Styling / formatting helpers (lines 58-77) | Low financial risk but affects usability. |
| **P3** | Sheet assembly and ordering (lines 1095-1118) | Structural correctness of output file. |

---

## Recommended Test Strategy

### 1. Refactor for Testability (prerequisite)

The current code is monolithic: financial logic is embedded directly as Excel formula
strings inside sheet-building functions. This makes unit testing difficult.

**Recommended refactoring:**

- **Extract financial constants** into a dedicated `constants.py` or a data structure
  (e.g., `TAX_BRACKETS`, `LAND_TAX_BY_STATE`, `STAMP_DUTY_BY_STATE`).
- **Extract formula-generation functions** so that formula strings can be tested
  independently of worksheet construction. For example:
  ```python
  def payg_tax_formula(taxable_income_ref: str) -> str:
      """Return the Excel PAYG tax formula string for a given cell reference."""
      ...
  ```
- **Extract pure-Python calculation functions** for any logic that could be verified
  numerically (e.g., a `calculate_payg_tax(income: float) -> float` function that
  mirrors the Excel formula). This allows testing the math independent of openpyxl.

### 2. Priority Test Suites to Add

#### Suite A: Financial Calculation Correctness (P0 - add first)

Test the **mathematical accuracy** of every financial formula against known-good
reference values from the ATO and state revenue offices.

| Test Case | Description |
|-----------|-------------|
| `test_payg_tax_bracket_boundaries` | Verify tax at $0, $18,200, $18,201, $45,000, $45,001, $135,000, $135,001, $190,000, $190,001, and $300,000. |
| `test_medicare_levy_threshold` | Verify levy is $0 below $31,279 and 2% above. |
| `test_div293_below_threshold` | Verify $0 Div 293 when income+RFB+super < $250k. |
| `test_div293_above_threshold` | Verify correct Div 293 for incomes exceeding $250k. |
| `test_land_tax_qld` | Verify QLD land tax at values below/at/above $600k threshold. |
| `test_land_tax_nsw` | Verify NSW land tax with $1,075,000 frozen threshold. |
| `test_land_tax_vic` | Verify VIC land tax with $300k threshold + COVID surcharge. |
| `test_land_tax_act` | Verify ACT land tax (no threshold, fixed charge + rate). |
| `test_stamp_duty_by_state` | Verify correct duty amounts for each state on $800k. |
| `test_pbi_packaging_deductions` | Verify gross-up calculation: $30,000 / 1.8868 and $5,000 / 1.8868. |
| `test_super_guarantee_rate` | Verify 12% of gross salary. |

#### Suite B: Excel Formula String Correctness (P1)

Verify that the generated formula strings reference the correct cells and use the
correct operators. This catches off-by-one row errors and broken cross-sheet
references.

| Test Case | Description |
|-----------|-------------|
| `test_salary_year1_references_dashboard` | First year salary formula = `=Dashboard!C4`. |
| `test_salary_growth_formula` | Year 2+ salary references previous year * (1+growth). |
| `test_taxable_income_formula` | Verifies `=MAX(0, salary - packaging - ev_deduction)`. |
| `test_net_income_formula_structure` | Verifies correct subtraction chain. |
| `test_ndi_optimised_formula` | Verifies all 5 components are included. |
| `test_ndi_status_quo_formula` | Verifies standalone tax calc on full salary. |
| `test_cross_sheet_references` | All `Ref_Data!` and `Dashboard!` references point to valid cells. |

#### Suite C: Workbook Structure & Integrity (P2)

Verify the output workbook has the correct structure.

| Test Case | Description |
|-----------|-------------|
| `test_workbook_has_four_sheets` | Sheet names match expected list. |
| `test_sheet_order` | Dashboard is first, then Calc_Engine, Ref_Data, Assumptions_CSV. |
| `test_dashboard_is_active` | Dashboard is the active sheet on open. |
| `test_calc_engine_has_10_year_columns` | FY2026 through FY2035 headers present. |
| `test_ref_data_tax_brackets_present` | 5 tax brackets with correct values. |
| `test_assumptions_csv_row_count` | Expected number of assumption rows. |
| `test_data_validations_exist` | PBI, state, EV, scenario dropdowns are present. |
| `test_charts_exist` | 3 charts on Dashboard sheet. |

#### Suite D: Styling & Formatting (P3)

| Test Case | Description |
|-----------|-------------|
| `test_apply_style_sets_font` | Verify `apply_style` sets cell font correctly. |
| `test_apply_style_sets_fill` | Verify fill is applied. |
| `test_style_range_covers_all_cells` | Verify every cell in range is styled. |
| `test_currency_format_applied` | Spot-check that dollar cells have `$#,##0` format. |

#### Suite E: Edge Cases & Regression (P2)

| Test Case | Description |
|-----------|-------------|
| `test_zero_salary` | Script doesn't crash or produce negative values with $0 salary. |
| `test_no_packaging_no_ev` | Status quo scenario produces valid output. |
| `test_max_inputs` | Very high salary ($1M+) doesn't break formulas. |
| `test_all_states_produce_output` | QLD, NSW, VIC, ACT all generate valid land tax rows. |
| `test_battery_date_before_may_2026` | Deeming period = 5. |
| `test_battery_date_after_may_2026` | Deeming period = 4. |
| `test_two_ev_config` | Both EV costs are summed. |

### 3. Recommended Test Infrastructure

```
ClaudeWork/
  generate_workbook.py
  requirements.txt          # openpyxl
  requirements-dev.txt      # pytest, pytest-cov, openpyxl
  pytest.ini                # or pyproject.toml [tool.pytest]
  tests/
    __init__.py
    conftest.py             # shared fixtures (e.g., pre-built workbook)
    test_financial_calcs.py # Suite A
    test_formula_strings.py # Suite B
    test_workbook_structure.py # Suite C
    test_styling.py         # Suite D
    test_edge_cases.py      # Suite E
```

**Key fixture:** A `conftest.py` that generates the workbook once per session and
makes the `wb` (workbook) and individual worksheets available to all tests:

```python
import pytest
from generate_workbook import main
import openpyxl

@pytest.fixture(scope="session")
def workbook(tmp_path_factory):
    """Generate the workbook once and return the openpyxl Workbook object."""
    # Modify main() or call build functions directly
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    from generate_workbook import (
        build_assumptions_csv, build_ref_data,
        build_calc_engine, build_dashboard
    )
    build_assumptions_csv(wb)
    build_ref_data(wb)
    ws_calc, ref_rows = build_calc_engine(wb)
    build_dashboard(wb, ref_rows)
    return wb
```

### 4. Coverage Target

Given the financial nature of this tool, the recommended coverage targets are:

- **Financial calculation logic: 100%** (every bracket, threshold, and rate)
- **Formula generation: 90%+** (every formula-producing code path)
- **Workbook structure: 80%+** (sheet creation, ordering, data validations)
- **Styling: 60%+** (lower priority, test representative samples)

---

## Summary of Recommendations

1. **Immediate action:** Add Suite A (financial calculation tests) — this is where
   bugs cause real-world harm. Extract pure-Python calculation functions to make
   these testable without openpyxl.

2. **Short-term:** Add Suite B (formula string tests) and Suite C (workbook structure
   tests). These catch regressions when the code is modified.

3. **Medium-term:** Refactor the monolithic `generate_workbook.py` into modules
   (`constants.py`, `formulas.py`, `sheets/`) so that individual components can be
   tested and maintained independently.

4. **Ongoing:** Add `pytest.ini` / `pyproject.toml` configuration, set up CI/CD
   (e.g., GitHub Actions) to run tests on every push, and enforce minimum coverage
   thresholds.
