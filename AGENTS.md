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

3. **Adversarial Bug-Hunting Phase (Break-the-Code Simulations)**
   - Dedicate subagents specifically to **try to break the B2B/B2C HSN grouping logic** by generating tricky, messy, or unexpected Excel workbooks:
     - **Null & Missing Values**: `null`, empty cells, whitespace-only cells, `"-"`, `"N/A"`, or `undefined` in `Total Amount`, `Taxable Amount`, `IGST`, `CGST`, `SGST/UTGST`, `Cess`, `Tax Amount`, `Quantity`, `Tax Rate`, `Description`, or `UQC`.
     - **Structural Edge Cases**: Empty sheets (header only, 0 data rows), sheets with only `B2B Supplies`, sheets with multiple alternating `B2B Supplies` / `B2C Supplies` blocks, extra whitespace/casing in section markers (`"  b2b   supplies  "`), trailing `Total` / `Grand Total` rows, and formula cells with `null` or `0` results.
     - **Missing Optional Columns**: Workbooks omitting optional columns (`Quantity`, `IGST`, `Cess`, `Tax Rate`, `Description`, `UQC`) while keeping required columns.
   - Verify the backend never crashes (`500`), never outputs `NaN` or `Infinity`, and still produces exact totals and clean 3-sheet Excel workbooks.

4. **Zero Hardcoding**
   - Never hardcode HSN codes, tax rates, column positions, or summary values.
   - Every bug discovered by any subagent must be reported to the user first in **simple, plain, non-technical language** (easy for anyone to understand).
   - **Never modify or fix code for newly discovered bugs without explicit user permission** — wait for the user to approve the fix first, then apply it and re-verify until all simulations pass 100%.
