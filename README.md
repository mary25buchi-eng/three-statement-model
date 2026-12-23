# Three-Statement Financial Model

A five-year Excel model that links the income statement, balance sheet and cash flow, with three scenarios and a discounted cash flow valuation.

## Results ($000)

| Scenario | Cash 2030 | EBIT 2030 | Enterprise value |
|---|---:|---:|---:|
| Base | 3,485 | 2,295 | 19,886 |
| Upside | 4,657 | 3,179 | 27,300 |
| Downside | 2,140 | 1,336 | 11,932 |

In the base case, 77% of enterprise value comes from the terminal value. The valuation therefore depends heavily on the discount rate and long-term growth, which is why the Valuation sheet includes a sensitivity table.

## How it works

| Sheet | Purpose |
|---|---|
| Assumptions | Scenario selector and every input |
| Income Statement, Balance Sheet, Cash Flow | Linked statements, 2025 to 2030 |
| Valuation | Free cash flow, enterprise and equity value, sensitivity |

- Choose the scenario in cell B3 of Assumptions.
- The balance sheet has a check row that must be zero every year.
- Interest is charged on opening debt, which avoids a circular reference.
- Cash flows are discounted at year end.

## Check it

`check_model.py` rebuilds the model in Python, tests that every scenario balances and compares the results with the workbook.

```
pip install openpyxl
python check_model.py
```

## Limits

Growth, margins and working capital days are simple assumptions, not estimates for a real company. The model leaves out leases, deferred tax and share issues.

## About this project

This is a portfolio sample, not client or employer work. The company and all figures are invented. It is not investment advice. Prepared with AI assistance.

## Author

Mary Odere, CFA charterholder, ACCA member, MBA
