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

// Safely extract scalar value from an ExcelJS cell (handles formulas, richText, errors, etc.)
function getCellScalar(cell) {
    if (!cell || cell.value === null || cell.value === undefined) return '';
    const val = cell.value;
    if (typeof val === 'object') {
        if (val instanceof Date) return val.toISOString();
        if (val.result !== undefined) {
            if (val.result === null || typeof val.result === 'object') return '';
            return val.result;
        }
        if (Array.isArray(val.richText)) return val.richText.map(rt => rt.text).join('');
        if (val.text !== undefined) return val.text;
        return '';
    }
    return val;
}

function cleanTextField(val) {
    const str = String(val ?? '').trim();
    if (!str || /^(-+|n\/?a|null|undefined)$/i.test(str)) return '';
    return str;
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

// --- GSTR-1 Multi-Sheet HSN Consolidator ---
const GSTR1_HEADER_ALIASES = {
    hsn: ['hsn/sac', 'hsn', 'hsn code', 'hsn/sac code'],
    description: ['description', 'desc'],
    typeOfSupply: ['type of supply', 'supply type'],
    uqc: ['uqc', 'unit'],
    quantity: ['quantity', 'total quantity', 'qty', 'total qty'],
    totalAmount: ['total amount', 'total value', 'total invoice value'],
    taxRate: ['tax rate', 'rate', 'gst rate'],
    taxableAmount: ['taxable amount', 'taxable value'],
    igst: ['igst', 'integrated tax', 'integrated tax amount', 'integrated tax gst', 'igst amount'],
    cgst: ['cgst', 'central tax', 'central tax amount', 'central tax gst', 'cgst amount'],
    sgst: ['sgst/utgst', 'sgst', 'utgst', 'state tax', 'state tax amount', 'state tax gst', 'sgst/utgst amount', 'sgst amount'],
    cess: ['cess', 'cess amount'],
    taxAmount: ['tax amount', 'total tax', 'total tax amount']
};

const GSTR1_KEY_LABELS = {
    hsn: 'HSN/SAC',
    totalAmount: 'Total Amount / Total Value',
    taxRate: 'Tax Rate',
    taxableAmount: 'Taxable Amount',
    taxAmount: 'Tax Amount / Total Tax'
};

const GSTR1_REQUIRED_KEYS = ['hsn', 'totalAmount', 'taxRate', 'taxableAmount', 'taxAmount'];
const GSTR1_MUST_HAVE_CELL_KEYS = ['taxRate', 'totalAmount', 'taxableAmount', 'taxAmount'];
const GSTR1_OUTPUT_HEADERS = [
    'HSN/SAC', 'Description', 'UQC', 'Quantity', 'Total Amount',
    'Tax Rate', 'Taxable Amount', 'IGST', 'CGST', 'SGST/UTGST', 'Cess', 'Tax Amount'
];
const GSTR1_NUMERIC_KEYS = ['quantity', 'totalAmount', 'taxableAmount', 'igst', 'cgst', 'sgst', 'cess', 'taxAmount'];

function normalizeHeaderText(val) {
    return String(val || '').replace(/\s+/g, ' ').trim().toLowerCase();
}

function inspectSheetAtRow(ws, headerRowNumber) {
    const row = ws.getRow(headerRowNumber);
    const colMap = {};
    const rawHeaders = [];
    const unrecognizedHeaders = [];

    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        const raw = String(getCellScalar(cell)).replace(/\s+/g, ' ').trim();
        if (!raw) return;
        rawHeaders.push(raw);
        const norm = normalizeHeaderText(raw);

        let matched = false;
        for (const [key, aliases] of Object.entries(GSTR1_HEADER_ALIASES)) {
            if (aliases.includes(norm)) {
                if (!colMap[key]) colMap[key] = colNumber;
                matched = true;
                break;
            }
        }
        if (!matched) {
            unrecognizedHeaders.push(raw);
        }
    });

    const missingRequired = GSTR1_REQUIRED_KEYS
        .filter(k => !colMap[k])
        .map(k => GSTR1_KEY_LABELS[k] || k);

    return {
        colMap,
        rawHeaders,
        unrecognizedHeaders,
        missingRequired,
        detectedKeys: Object.keys(colMap).filter(k => k !== 'typeOfSupply').sort()
    };
}

function validateWorkbookHeaders(workbook, headerRowNumber) {
    let referenceKeys = null;
    const sheetResults = [];
    const hsnRatesMap = new Map();
    const missingValueIssues = [];
    let totalMissingValueCount = 0;

    for (let idx = 0; idx < workbook.worksheets.length; idx++) {
        const ws = workbook.worksheets[idx];
        const name = ws.name || `Sheet${idx + 1}`;
        const info = inspectSheetAtRow(ws, headerRowNumber);

        let status = 'valid';
        let valid = true;
        const issues = [];

        if (info.rawHeaders.length === 0) {
            status = 'error';
            valid = false;
            issues.push(`No headers found at row ${headerRowNumber}.`);
        } else {
            if (info.missingRequired.length > 0) {
                status = 'error';
                valid = false;
                issues.push(`Missing required header(s): ${info.missingRequired.join(', ')}.`);
            }
            if (info.unrecognizedHeaders.length > 0) {
                status = 'error';
                valid = false;
                issues.push(`Unrecognized column(s): ${info.unrecognizedHeaders.map(h => `"${h}"`).join(', ')}.`);
            }
            if (valid) {
                const keySignature = info.detectedKeys.join('|');
                if (referenceKeys === null) {
                    referenceKeys = keySignature;
                } else if (keySignature !== referenceKeys) {
                    status = 'warning';
                    valid = false;
                    issues.push(`Columns at row ${headerRowNumber} do not match the first sheet.`);
                }
            }
        }

        let hsnRowCount = null;
        let sheetMissingCount = 0;
        if (info.colMap.hsn) {
            hsnRowCount = 0;
            ws.eachRow((row, rowNumber) => {
                if (rowNumber <= headerRowNumber) return;
                const hsn = String(getCellScalar(row.getCell(info.colMap.hsn))).trim();
                if (!hsn) return;
                if (/^(b2b|b2c)\s*supplies$/i.test(hsn)) return;
                if (/^(grand\s*)?total$/i.test(hsn)) return;
                hsnRowCount += 1;

                if (info.colMap.taxRate) {
                    const normRate = normalizeTaxRate(getCellScalar(row.getCell(info.colMap.taxRate)));
                    if (normRate.key !== '') {
                        if (!hsnRatesMap.has(hsn)) hsnRatesMap.set(hsn, new Map());
                        hsnRatesMap.get(hsn).set(normRate.key, normRate.display);
                    }
                }

                // Check must-have value columns for blank / null / '-' / 'N/A'
                const missingCols = [];
                for (const key of GSTR1_MUST_HAVE_CELL_KEYS) {
                    if (!info.colMap[key]) continue;
                    const cellVal = getCellScalar(row.getCell(info.colMap[key]));
                    const isBlank = key === 'taxRate'
                        ? normalizeTaxRate(cellVal).key === ''
                        : cleanTextField(cellVal) === '';
                    if (isBlank) {
                        missingCols.push(GSTR1_KEY_LABELS[key] || key);
                    }
                }
                if (missingCols.length > 0) {
                    sheetMissingCount += 1;
                    totalMissingValueCount += 1;
                    if (missingValueIssues.length < 100) {
                        missingValueIssues.push({
                            sheetName: name,
                            rowNumber,
                            hsn,
                            missingColumns: missingCols
                        });
                    }
                }
            });
        }

        if (valid && sheetMissingCount > 0) {
            status = 'warning';
            issues.push(`${sheetMissingCount} row(s) have blank/missing required values.`);
        }

        sheetResults.push({
            name,
            rowCount: ws.rowCount,
            hsnRowCount,
            sheetMissingCount,
            valid,
            status,
            message: issues.length === 0 ? `All ${info.rawHeaders.length} headers matched at row ${headerRowNumber}` : issues.join(' '),
            detectedHeaders: info.rawHeaders,
            unrecognizedHeaders: info.unrecognizedHeaders,
            colMap: info.colMap
        });
    }

    const multiRateHsns = [];
    for (const [hsn, rateEntries] of hsnRatesMap.entries()) {
        if (rateEntries.size > 1) {
            const rates = Array.from(rateEntries.values()).sort((a, b) => {
                if (typeof a === 'number' && typeof b === 'number') return a - b;
                return String(a).localeCompare(String(b), undefined, { numeric: true });
            });
            multiRateHsns.push({ hsn, rates });
        }
    }
    multiRateHsns.sort((a, b) => a.hsn.localeCompare(b.hsn, undefined, { numeric: true, sensitivity: 'base' }));

    const allHeadersValid = sheetResults.length > 0 && sheetResults.every(s => s.valid);
    const hasMissingValues = totalMissingValueCount > 0;
    const allSheetsValid = allHeadersValid && !hasMissingValues;
    return {
        allSheetsValid,
        allHeadersValid,
        hasMissingValues,
        totalMissingValueCount,
        missingValueIssues,
        sheetResults,
        multiRateHsns
    };
}

function roundMoney(num) {
    return Number((num || 0).toFixed(2));
}

function createEmptyTotals() {
    return {
        quantity: 0,
        totalAmount: 0,
        taxableAmount: 0,
        igst: 0,
        cgst: 0,
        sgst: 0,
        cess: 0,
        taxAmount: 0
    };
}

function addIntoEntry(target, rowData) {
    for (const k of GSTR1_NUMERIC_KEYS) {
        target[k] += rowData[k];
    }
}

function normalizeTaxRate(val) {
    if (val === null || val === undefined || val === '') {
        return { key: '', display: '' };
    }
    if (typeof val === 'number') {
        if (!Number.isFinite(val)) return { key: '', display: '' };
        const clean = Number(val.toFixed(4));
        return { key: String(clean), display: clean };
    }
    const str = String(val).replace(/%/g, '').trim();
    if (!str || /^(-+|n\/?a|null|undefined)$/i.test(str)) return { key: '', display: '' };
    const num = Number(str);
    if (Number.isFinite(num)) {
        const clean = Number(num.toFixed(4));
        return { key: String(clean), display: clean };
    }
    return { key: str.toLowerCase(), display: String(val).trim() };
}

function mergeRowIntoMap(map, hsn, rowData) {
    const normRate = normalizeTaxRate(rowData.taxRate);
    const groupKey = `${hsn}\u0000${normRate.key}`;

    if (!map.has(groupKey)) {
        map.set(groupKey, {
            hsn,
            description: rowData.description,
            uqc: rowData.uqc,
            taxRate: normRate.display,
            ...createEmptyTotals()
        });
    }
    const entry = map.get(groupKey);
    if (!entry.description && rowData.description) entry.description = rowData.description;
    if (!entry.uqc && rowData.uqc) entry.uqc = rowData.uqc;
    addIntoEntry(entry, rowData);
}

function sortHsnEntries(map) {
    return Array.from(map.values()).sort((a, b) => {
        const hsnCmp = a.hsn.localeCompare(b.hsn, undefined, { numeric: true, sensitivity: 'base' });
        if (hsnCmp !== 0) return hsnCmp;
        const rateA = typeof a.taxRate === 'number' ? a.taxRate : Number.MAX_SAFE_INTEGER;
        const rateB = typeof b.taxRate === 'number' ? b.taxRate : Number.MAX_SAFE_INTEGER;
        if (rateA !== rateB) return rateA - rateB;
        return String(a.taxRate).localeCompare(String(b.taxRate));
    });
}

function buildGstr1RowArray(entry) {
    return [
        entry.hsn,
        entry.description || '',
        entry.uqc || '',
        Number(entry.quantity.toFixed(4)),
        roundMoney(entry.totalAmount),
        entry.taxRate !== '' && entry.taxRate !== null && entry.taxRate !== undefined ? entry.taxRate : '',
        roundMoney(entry.taxableAmount),
        roundMoney(entry.igst),
        roundMoney(entry.cgst),
        roundMoney(entry.sgst),
        roundMoney(entry.cess),
        roundMoney(entry.taxAmount)
    ];
}

function buildGstr1TotalArray(label, totals) {
    return [
        label,
        '',
        '',
        Number(totals.quantity.toFixed(4)),
        roundMoney(totals.totalAmount),
        '',
        roundMoney(totals.taxableAmount),
        roundMoney(totals.igst),
        roundMoney(totals.cgst),
        roundMoney(totals.sgst),
        roundMoney(totals.cess),
        roundMoney(totals.taxAmount)
    ];
}

// Styling helpers (only for headings, section banners, and totals — never data rows)
const GSTR1_STYLES = {
    sheetTitle: { fill: 'FFCBD5E1', font: { bold: true, size: 13, color: { argb: 'FF000000' } } },
    colHeader: { fill: 'FFD4A017', font: { bold: true, size: 12, color: { argb: 'FF000000' } } }, // Dark Yellow + Black Bold
    b2b: { fill: 'FFBFDBFE', font: { bold: true, size: 12, color: { argb: 'FF000000' } } },       // Soft Blue
    b2c: { fill: 'FFA7F3D0', font: { bold: true, size: 12, color: { argb: 'FF000000' } } },       // Soft Mint/Teal
    sheetTotal: { fill: 'FFFED7AA', font: { bold: true, size: 12, color: { argb: 'FF000000' } } },// Soft Amber/Peach
    grandTotal: { fill: 'FF86EFAC', font: { bold: true, size: 13, color: { argb: 'FF000000' } } } // Emerald Green
};

function styleStyledRow(row, styleDef, colCount = 12) {
    row.height = 24;
    for (let c = 1; c <= colCount; c++) {
        const cell = row.getCell(c);
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: styleDef.fill } };
        cell.font = styleDef.font;
        cell.alignment = { vertical: 'middle' };
        cell.border = {
            top: { style: 'thin', color: { argb: 'FF334155' } },
            left: { style: 'thin', color: { argb: 'FF334155' } },
            bottom: { style: 'thin', color: { argb: 'FF334155' } },
            right: { style: 'thin', color: { argb: 'FF334155' } }
        };
        if ([5, 7, 8, 9, 10, 11, 12].includes(c) && typeof cell.value === 'number') {
            cell.numFmt = '#,##0.00';
        }
    }
}

function styleDataRow(row, colCount = 12) {
    row.font = { size: 11 };
    for (let c = 1; c <= colCount; c++) {
        const cell = row.getCell(c);
        cell.border = {
            top: { style: 'thin', color: { argb: 'FFD1D5DB' } },
            left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
            bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
            right: { style: 'thin', color: { argb: 'FFD1D5DB' } }
        };
        if ([5, 7, 8, 9, 10, 11, 12].includes(c) && typeof cell.value === 'number') {
            cell.numFmt = '#,##0.00';
        }
    }
}

function writeSectionToWorksheet(ws, sectionLabel, sectionStyle, hsnMap, sectionTotals) {
    const entries = sortHsnEntries(hsnMap);
    if (entries.length === 0) return false;

    const bannerRow = ws.addRow([sectionLabel]);
    styleStyledRow(bannerRow, sectionStyle);

    const headerRow = ws.addRow(GSTR1_OUTPUT_HEADERS);
    styleStyledRow(headerRow, GSTR1_STYLES.colHeader);

    for (const entry of entries) {
        const dataRow = ws.addRow(buildGstr1RowArray(entry));
        styleDataRow(dataRow);
    }

    const totalLabel = sectionLabel.startsWith('B2B') ? 'B2B Total' : 'B2C Total';
    const subRow = ws.addRow(buildGstr1TotalArray(totalLabel, sectionTotals));
    styleStyledRow(subRow, sectionStyle);
    ws.addRow([]); // Blank spacing row after section
    return true;
}

// Inspect multi-sheet GSTR-1 workbook and validate single-row headers across all sheets
app.post('/inspect-gstr1', upload.single('file'), async (req, res) => {
    try {
        if (!req.file) return res.status(400).json({ error: 'Please upload a valid Excel file.' });

        const headerRowNumber = Math.max(1, parseInt(req.body.headerRowNumber, 10) || 9);
        const workbook = await loadWorkbook(req.file);
        const {
            allSheetsValid,
            allHeadersValid,
            hasMissingValues,
            totalMissingValueCount,
            missingValueIssues,
            sheetResults,
            multiRateHsns
        } = validateWorkbookHeaders(workbook, headerRowNumber);

        return res.json({
            headerRowNumber,
            allSheetsValid,
            allHeadersValid,
            hasMissingValues,
            totalMissingValueCount,
            missingValueIssues,
            multiRateHsns,
            sheets: sheetResults.map(({ colMap, ...rest }) => rest)
        });
    } catch (err) {
        console.error('Inspect GSTR1 error:', err);
        return res.status(500).json({ error: 'Failed to inspect workbook.' });
    }
});

// Consolidate all sheets into Sheet 1 (Sheet-Wise HSN Summary) & Sheet 2 (Global HSN Summary)
app.post('/process-gstr1', upload.single('file'), async (req, res) => {
    try {
        if (!req.file) return res.status(400).json({ error: 'Please upload a valid Excel file.' });

        const headerRowNumber = Math.max(1, parseInt(req.body.headerRowNumber, 10) || 9);
        const workbook = await loadWorkbook(req.file);
        const { allSheetsValid, allHeadersValid, hasMissingValues, totalMissingValueCount, sheetResults } = validateWorkbookHeaders(workbook, headerRowNumber);

        if (!allSheetsValid) {
            const errorMsg = !allHeadersValid
                ? `Header validation failed at row ${headerRowNumber}. Please fix the highlighted sheets or change the header row number.`
                : `${totalMissingValueCount} row(s) have blank/missing required values (Tax Rate, Total Amount, Taxable Amount, or Tax Amount). Please fill them in Excel first.`;
            return res.status(400).json({ error: errorMsg });
        }

        const globalB2bMap = new Map();
        const globalB2cMap = new Map();
        const globalB2bTotals = createEmptyTotals();
        const globalB2cTotals = createEmptyTotals();
        const globalTotals = createEmptyTotals();
        const globalUniqueHsns = new Set();
        const perSheetSummaries = [];

        const outputWorkbook = new ExcelJS.Workbook();
        const sheetWiseWs = outputWorkbook.addWorksheet('Sheet-Wise HSN Summary');
        const totalB2bWs = outputWorkbook.addWorksheet('Total B2B');
        const totalB2cWs = outputWorkbook.addWorksheet('Total B2C');

        for (let idx = 0; idx < workbook.worksheets.length; idx++) {
            const ws = workbook.worksheets[idx];
            const sheetInfo = sheetResults[idx];
            const colMap = sheetInfo.colMap;

            const sheetB2bMap = new Map();
            const sheetB2cMap = new Map();
            const sheetB2bTotals = createEmptyTotals();
            const sheetB2cTotals = createEmptyTotals();
            const sheetTotals = createEmptyTotals();
            const sheetUniqueHsns = new Set();

            // Default section is B2C unless a B2B Supplies marker is encountered
            let currentSection = 'B2C';

            ws.eachRow((row, rowNumber) => {
                if (rowNumber <= headerRowNumber) return;

                const hsnRaw = getCellScalar(row.getCell(colMap.hsn));
                const hsn = String(hsnRaw).trim();
                if (!hsn) return;

                if (/^b2b\s*supplies$/i.test(hsn)) {
                    currentSection = 'B2B';
                    return;
                }
                if (/^b2c\s*supplies$/i.test(hsn)) {
                    currentSection = 'B2C';
                    return;
                }
                if (/^(grand\s*)?total$/i.test(hsn)) return;

                const rowData = {
                    description: colMap.description ? cleanTextField(getCellScalar(row.getCell(colMap.description))) : '',
                    uqc: colMap.uqc ? cleanTextField(getCellScalar(row.getCell(colMap.uqc))) : '',
                    taxRate: colMap.taxRate ? getCellScalar(row.getCell(colMap.taxRate)) : '',
                    quantity: colMap.quantity ? parseQuantity(getCellScalar(row.getCell(colMap.quantity))) : 0,
                    totalAmount: colMap.totalAmount ? parseQuantity(getCellScalar(row.getCell(colMap.totalAmount))) : 0,
                    taxableAmount: colMap.taxableAmount ? parseQuantity(getCellScalar(row.getCell(colMap.taxableAmount))) : 0,
                    igst: colMap.igst ? parseQuantity(getCellScalar(row.getCell(colMap.igst))) : 0,
                    cgst: colMap.cgst ? parseQuantity(getCellScalar(row.getCell(colMap.cgst))) : 0,
                    sgst: colMap.sgst ? parseQuantity(getCellScalar(row.getCell(colMap.sgst))) : 0,
                    cess: colMap.cess ? parseQuantity(getCellScalar(row.getCell(colMap.cess))) : 0,
                    taxAmount: colMap.taxAmount ? parseQuantity(getCellScalar(row.getCell(colMap.taxAmount))) : 0
                };

                sheetUniqueHsns.add(hsn);
                globalUniqueHsns.add(hsn);

                if (currentSection === 'B2B') {
                    mergeRowIntoMap(sheetB2bMap, hsn, rowData);
                    addIntoEntry(sheetB2bTotals, rowData);
                    mergeRowIntoMap(globalB2bMap, hsn, rowData);
                    addIntoEntry(globalB2bTotals, rowData);
                } else {
                    mergeRowIntoMap(sheetB2cMap, hsn, rowData);
                    addIntoEntry(sheetB2cTotals, rowData);
                    mergeRowIntoMap(globalB2cMap, hsn, rowData);
                    addIntoEntry(globalB2cTotals, rowData);
                }

                addIntoEntry(sheetTotals, rowData);
                addIntoEntry(globalTotals, rowData);
            });

            // Write sheet section into Sheet 1 (Sheet-Wise HSN Summary)
            const titleRow = sheetWiseWs.addRow([`Sheet: ${sheetInfo.name}`]);
            styleStyledRow(titleRow, GSTR1_STYLES.sheetTitle);

            writeSectionToWorksheet(sheetWiseWs, 'B2B Supplies', GSTR1_STYLES.b2b, sheetB2bMap, sheetB2bTotals);
            writeSectionToWorksheet(sheetWiseWs, 'B2C Supplies', GSTR1_STYLES.b2c, sheetB2cMap, sheetB2cTotals);

            const subtotalRow = sheetWiseWs.addRow(buildGstr1TotalArray(`${sheetInfo.name} Total`, sheetTotals));
            styleStyledRow(subtotalRow, GSTR1_STYLES.sheetTotal);
            sheetWiseWs.addRow([]); // Blank separator row between sheets
            sheetWiseWs.addRow([]);

            perSheetSummaries.push({
                sheetName: sheetInfo.name,
                uniqueHsnCount: sheetUniqueHsns.size,
                totalAmount: roundMoney(sheetTotals.totalAmount),
                taxableAmount: roundMoney(sheetTotals.taxableAmount),
                taxAmount: roundMoney(sheetTotals.taxAmount)
            });
        }

        // Write Sheet 2 (Total B2B across all sheets)
        const b2bTitleRow = totalB2bWs.addRow(['Total B2B - HSN Summary (All Sheets Combined)']);
        styleStyledRow(b2bTitleRow, GSTR1_STYLES.b2b);
        totalB2bWs.addRow([]);

        const b2bHasRows = writeSectionToWorksheet(totalB2bWs, 'B2B Supplies', GSTR1_STYLES.b2b, globalB2bMap, globalB2bTotals);
        if (!b2bHasRows) {
            const emptyB2bRow = totalB2bWs.addRow(['No B2B Supplies found across uploaded sheets.']);
            styleDataRow(emptyB2bRow, 1);
        }

        // Write Sheet 3 (Total B2C across all sheets)
        const b2cTitleRow = totalB2cWs.addRow(['Total B2C - HSN Summary (All Sheets Combined)']);
        styleStyledRow(b2cTitleRow, GSTR1_STYLES.b2c);
        totalB2cWs.addRow([]);

        const b2cHasRows = writeSectionToWorksheet(totalB2cWs, 'B2C Supplies', GSTR1_STYLES.b2c, globalB2cMap, globalB2cTotals);
        if (!b2cHasRows) {
            const emptyB2cRow = totalB2cWs.addRow(['No B2C Supplies found across uploaded sheets.']);
            styleDataRow(emptyB2cRow, 1);
        }

        const colWidths = [16, 26, 12, 12, 18, 12, 18, 15, 15, 15, 12, 16];
        sheetWiseWs.columns = colWidths.map(width => ({ width }));
        totalB2bWs.columns = colWidths.map(width => ({ width }));
        totalB2cWs.columns = colWidths.map(width => ({ width }));

        const buffer = await outputWorkbook.xlsx.writeBuffer();

        const summaryPayload = {
            uniqueHsnCount: globalUniqueHsns.size,
            sheetCount: perSheetSummaries.length,
            perSheetSummaries,
            grandTotals: {
                quantity: Number(globalTotals.quantity.toFixed(4)),
                totalAmount: roundMoney(globalTotals.totalAmount),
                taxableAmount: roundMoney(globalTotals.taxableAmount),
                igst: roundMoney(globalTotals.igst),
                cgst: roundMoney(globalTotals.cgst),
                sgst: roundMoney(globalTotals.sgst),
                cess: roundMoney(globalTotals.cess),
                taxAmount: roundMoney(globalTotals.taxAmount)
            }
        };

        res.setHeader('Access-Control-Expose-Headers', 'X-GSTR1-Summary');
        res.setHeader('X-GSTR1-Summary', JSON.stringify(summaryPayload));
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', 'attachment; filename=gstr1_hsn_consolidated.xlsx');

        return res.send(buffer);
    } catch (err) {
        console.error('Process GSTR1 error:', err);
        return res.status(500).json({ error: 'Failed to consolidate GSTR-1 workbook.' });
    }
});

const PORT = process.env.PORT || 5000;
app.listen(PORT, () => console.log(`Voucher engine running on port ${PORT}`));