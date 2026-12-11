const express = require('express');
const multer = require('multer');
const ExcelJS = require('exceljs');
const cors = require('cors');
const { Readable } = require('stream');
const app = express();

app.use(cors());
app.use(express.json());

const upload = multer({ storage: multer.memoryStorage() });

// Shared helper to load .csv or .xlsx/.xls buffer into an ExcelJS Workbook
async function loadWorkbook(file) {
    const workbook = new ExcelJS.Workbook();
    if (file.originalname.toLowerCase().endsWith('.csv')) {
        await workbook.csv.read(Readable.from(file.buffer));
    } else {
        await workbook.xlsx.load(file.buffer);
    }
    return workbook;
}

// Safely extract scalar value from an ExcelJS cell (handles formulas, richText, etc.)
function getCellScalar(cell) {
    if (!cell || cell.value === null || cell.value === undefined) return '';
    const val = cell.value;
    if (typeof val === 'object') {
        if (val.result !== undefined) return val.result;
        if (Array.isArray(val.richText)) return val.richText.map(rt => rt.text).join('');
        if (val.text !== undefined) return val.text;
    }
    return val;
}

function parseQuantity(val) {
    if (val === null || val === undefined || val === '') return 0;
    if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
    const cleaned = String(val).replace(/,/g, '').trim();
    if (!cleaned) return 0;
    const num = Number(cleaned);
    return Number.isFinite(num) ? num : 0;
}

app.get('/', (req, res) => {
    res.json({ status: 'ok' });
});

// Helper to parse Alphanumeric Sequences (e.g., "AP20000226001056" -> prefix: "AP20000226", num: 1056)
function parseVoucher(val) {
    if (!val) return null;
    const str = String(val).trim();
    if (!str) return null;
    
    // Finds where the trailing numbers begin
    const match = str.match(/^(.*?)(\d+)$/);
    if (!match) return null;
    
    return {
        full: str,
        prefix: match[1],
        num: parseInt(match[2], 10),
        numStringLength: match[2].length // Essential for preserving leading zeros (e.g., 001056)
    };
}

app.post('/process-ledger', upload.single('file'), async (req, res) => {
    try {
        if (!req.file) return res.status(400).json({ error: 'Please upload a valid spreadsheet file.' });

        const workbook = new ExcelJS.Workbook();
        if (req.file.originalname.endsWith('.csv')) {
            await workbook.csv.read({ buffer: req.file.buffer });
        } else {
            await workbook.xlsx.load(req.file.buffer);
        }

        const worksheet = workbook.worksheets[0];
        
        // Step 1: Collect valid sequences column by column along with their structural positions
        const columnDataMap = {};
        let maxOutputRows = 0;

        worksheet.eachRow((row, rowIndex) => {
            row.eachCell({ includeEmpty: true }, (cell, colIndex) => {
                if (!columnDataMap[colIndex]) {
                    columnDataMap[colIndex] = [];
                }
                const parsed = parseVoucher(cell.value);
                if (parsed) {
                    columnDataMap[colIndex].push({ ...parsed, rowIndex });
                }
            });
        });

        const dashboardMetrics = {};
        const missingVouchersByColumn = {};

        // Step 2: Run sequence tracking evaluation per column
        Object.keys(columnDataMap).forEach(colIndex => {
            const items = columnDataMap[colIndex];
            if (items.length === 0) return;

            // Pick the first item present in the sheet execution timeline order as the starter value
            const starter = items[0];
            const prefix = starter.prefix;
            const padLen = starter.numStringLength;

            // Find the true absolute bound span across data points
            const numericValues = items.map(i => i.num);
            const maxNum = Math.max(...numericValues);
            const minNum = starter.num; // Enforcing sequence iteration starting from the explicit starter value

            // Use a hash-set for fast lookups
            const existingNumsSet = new Set(numericValues);
            const missingList = [];

            // Step 3: Iterate sequentially to detect tracking breaks
            for (let current = minNum; current <= maxNum; current++) {
                if (!existingNumsSet.has(current)) {
                    // Reconstruct the voucher code with leading zeros preserved
                    const reconstructedCode = prefix + String(current).padStart(padLen, '0');
                    
                    // Approximate the physical source page locator (e.g., ~25 items per physical page printout)
                    // Find the nearest surrounding raw index to provide reference boundaries
                    const nextHigherItem = items.find(i => i.num > current);
                    const approximateRow = nextHigherItem ? nextHigherItem.rowIndex : worksheet.rowCount;
                    const estimatedPage = Math.max(1, Math.ceil(approximateRow / 25));

                    missingList.push({
                        voucherCode: reconstructedCode,
                        estimatedPage: estimatedPage
                    });
                }
            }

            // Map stats for reporting metrics back to UI layout card slots
            const columnName = worksheet.getCell(1, parseInt(colIndex)).name || `Column ${colIndex}`;
            dashboardMetrics[columnName] = {
                totalMissing: missingList.length,
                starterValue: starter.full
            };

            missingVouchersByColumn[columnName] = missingList;
            maxOutputRows = Math.max(maxOutputRows, missingList.length);
        });

        // Step 4: Construct the optimized result file download
        const outputWorkbook = new ExcelJS.Workbook();
        const outputWorksheet = outputWorkbook.addWorksheet('Missing Vouchers Summary');

        // Setup headers matching active detected source columns
        const sortedColumnNames = Object.keys(missingVouchersByColumn);
        outputWorksheet.addRow(sortedColumnNames);

        // Bold headers
        outputWorksheet.getRow(1).font = { bold: true };

        // Populate vertical output stacks under unique column chains
        for (let r = 0; r < maxOutputRows; r++) {
            const rowValues = sortedColumnNames.map(colName => {
                const item = missingVouchersByColumn[colName][r];
                return item ? item.voucherCode : '';
            });
            outputWorksheet.addRow(rowValues);
        }

        // Generate response buffer object
        const buffer = await outputWorkbook.xlsx.writeBuffer();

        // Calculate overall system absolute summary metric
        const overallMissingCount = Object.values(missingVouchersByColumn).reduce((acc, curr) => acc + curr.length, 0);

        // Send file bundle combined safely alongside response headers containing structural display string values
        res.setHeader('Access-Control-Expose-Headers', 'X-Dashboard-Metrics, X-Overall-Count');
        res.setHeader('X-Dashboard-Metrics', JSON.stringify(dashboardMetrics));
        res.setHeader('X-Overall-Count', overallMissingCount);
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', 'attachment; filename=missing_vouchers.xlsx');
        
        return res.send(buffer);

    } catch (err) {
        console.error(err);
        res.status(500).json({ error: 'Server processing failed.' });
    }
});

// const PORT = process-env.PORT || 5000;
// app.listen(PORT, () => console.log(`Voucher engine running on port ${PORT}`));
// Inspect uploaded Excel/CSV file and return sheet names + row 1 column headers
app.post('/inspect-excel', upload.single('file'), async (req, res) => {
    try {
        if (!req.file) return res.status(400).json({ error: 'Please upload a valid spreadsheet file.' });

        const workbook = await loadWorkbook(req.file);
        const sheets = workbook.worksheets.map((ws, idx) => {
            const headerRow = ws.getRow(1);
            const headers = [];
            headerRow.eachCell({ includeEmpty: false }, (cell, colNumber) => {
                const text = String(getCellScalar(cell)).trim();
                if (text) {
                    headers.push({ colIndex: colNumber, name: text });
                }
            });
            return {
                name: ws.name || `Sheet${idx + 1}`,
                rowCount: ws.rowCount,
                headers
            };
        });

        return res.json({ sheets });
    } catch (err) {
        console.error('Inspect excel error:', err);
        return res.status(500).json({ error: 'Failed to inspect spreadsheet file.' });
    }
});

// Group by HSN Code column and sum selected Quantity column
app.post('/process-hsn', upload.single('file'), async (req, res) => {
    try {
        if (!req.file) return res.status(400).json({ error: 'Please upload a valid spreadsheet file.' });

        const { sheetName, hsnColIndex, qtyColIndex } = req.body;
        const hsnIdx = parseInt(hsnColIndex, 10);
        const qtyIdx = parseInt(qtyColIndex, 10);

        if (!hsnIdx || !qtyIdx) {
            return res.status(400).json({ error: 'Please select both HSN Code and Quantity columns.' });
        }

        const workbook = await loadWorkbook(req.file);
        const worksheet = sheetName
            ? workbook.worksheets.find(ws => ws.name === sheetName) || workbook.worksheets[0]
            : workbook.worksheets[0];

        if (!worksheet) {
            return res.status(400).json({ error: 'Selected worksheet not found.' });
        }

        const hsnMap = new Map();
        let totalRows = 0;

        worksheet.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return; // Skip header row

            const hsnRaw = getCellScalar(row.getCell(hsnIdx));
            const hsnCode = String(hsnRaw).trim();
            if (!hsnCode) return;

            const qty = parseQuantity(getCellScalar(row.getCell(qtyIdx)));
            totalRows += 1;

            const existing = hsnMap.get(hsnCode);
            if (existing) {
                existing.count += 1;
                existing.totalQty += qty;
            } else {
                hsnMap.set(hsnCode, { count: 1, totalQty: qty });
            }
        });

        const sortedEntries = Array.from(hsnMap.entries()).sort((a, b) =>
            a[0].localeCompare(b[0], undefined, { numeric: true, sensitivity: 'base' })
        );

        const outputWorkbook = new ExcelJS.Workbook();
        const outputSheet = outputWorkbook.addWorksheet('HSN Summary');

        outputSheet.addRow(['Count', 'HSN Code', 'Total Invoiced Qty']);
        outputSheet.getRow(1).font = { bold: true };

        let grandTotalCount = 0;
        let grandTotalQty = 0;
        const summaryRows = [];

        for (const [hsnCode, data] of sortedEntries) {
            const roundedQty = Number(data.totalQty.toFixed(4));
            grandTotalCount += data.count;
            grandTotalQty += data.totalQty;

            outputSheet.addRow([data.count, hsnCode, roundedQty]);
            summaryRows.push({
                count: data.count,
                hsnCode,
                totalInvoicedQty: roundedQty
            });
        }

        const roundedGrandTotalQty = Number(grandTotalQty.toFixed(4));
        const totalRow = outputSheet.addRow([grandTotalCount, 'Grand Total', roundedGrandTotalQty]);
        totalRow.font = { bold: true };

        outputSheet.columns = [
            { width: 12 },
            { width: 20 },
            { width: 22 }
        ];

        const buffer = await outputWorkbook.xlsx.writeBuffer();

        const summaryPayload = {
            uniqueHsnCount: sortedEntries.length,
            totalRows,
            totalInvoicedQty: roundedGrandTotalQty,
            preview: summaryRows.slice(0, 100)
        };

        res.setHeader('Access-Control-Expose-Headers', 'X-HSN-Summary');
        res.setHeader('X-HSN-Summary', JSON.stringify(summaryPayload));
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', 'attachment; filename=hsn_summary.xlsx');

        return res.send(buffer);
    } catch (err) {
        console.error('Process HSN error:', err);
        return res.status(500).json({ error: 'Failed to process HSN summary.' });
    }
});

app.listen(5000, () => console.log(`Voucher engine running on port 5000`));