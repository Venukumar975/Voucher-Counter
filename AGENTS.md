# Agent & Testing Guidelines

Whenever building, modifying, or fixing any feature in this project, follow these mandatory verification rules:

1. **Extensive Real-Like Simulations Using Subagents**
   - Always create and run **multiple subagents** to test features end-to-end against the **actual running backend** (real HTTP uploads and real Excel `.xlsx` parsing/generation).
   - Never rely solely on synthetic unit mocks or assumptions.

2. **Test Coverage Requirements**
   - Subagents must generate diverse, realistic multi-sheet Excel workbooks covering:
     - Multiple sheets (e.g., 12 monthly sheets) with both **B2B + B2C** sections and **default-to-B2C** sheets.
     - **Dynamic Tax Rates**: Same HSN spanning multiple tax rates (e.g., `18%` changing to `28%`, `5%`, `12%`, `0%`, `40%`, string `"18%"` vs numeric `18` / `18.0`).
     - **Header Variations**: Shuffled column orders, mixed/upper/lower case headers, GST naming variants (`Integrated Tax GST`, `Central Tax GST`, `State Tax GST`), and invalid/misaligned header rows.
     - **Data Edge Cases**: Blank quantities, comma-formatted numbers, Excel formula cells, duplicate HSN+rate rows within the same section, and `Total` / `Grand Total` rows that must be ignored during ingestion.
   - Subagents must inspect every generated output sheet (`Sheet-Wise HSN Summary`, `Total B2B`, `Total B2C`) cell-by-cell and verify that all amounts, quantities, taxes, and grand summaries match an independent ground-truth calculation.

3. **Zero Hardcoding**
   - Never hardcode HSN codes, tax rates, column positions, or summary values.
   - Every bug discovered by any subagent must be reported, fixed in code, and re-verified until all simulations pass 100%.
