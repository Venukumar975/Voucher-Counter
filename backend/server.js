const express = require('express');
const multer = require('multer');
const ExcelJS = require('exceljs');
const cors = require('cors');
const app = express();

app.use(cors());
app.use(express.json());

const upload = multer({ storage: multer.memoryStorage() });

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
app.listen(5000, () => console.log(`Voucher engine running on port 5000`));