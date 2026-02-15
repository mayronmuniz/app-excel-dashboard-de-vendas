
const ExcelJS = require('exceljs');

async function inspectExcel() {
    const workbook = new ExcelJS.Workbook();
    try {
        await workbook.xlsx.readFile('c:/Users/Mayron Muniz/Documents/App-Excel-Dashboard-de-Vendas/dashboard_xbox_finalizado.xlsx');

        // Sheets are 1-indexed in ExcelJS usually, but let's iterate
        workbook.eachSheet(function (worksheet, sheetId) {
            console.log(`\n--- Sheet ${sheetId}: ${worksheet.name} ---`);
            const rows = [];
            worksheet.eachRow({ includeEmpty: false }, function (row, rowNumber) {
                if (rowNumber <= 10) {
                    console.log(`Row ${rowNumber}:`, JSON.stringify(row.values));
                }
            });
        });

    } catch (error) {
        console.error('Error reading excel file:', error);
    }
}

inspectExcel();
