
const ExcelJS = require('exceljs');

async function inspectOtherSheets() {
    const workbook = new ExcelJS.Workbook();
    try {
        await workbook.xlsx.readFile('c:/Users/Mayron Muniz/Documents/App-Excel-Dashboard-de-Vendas/dashboard_xbox_finalizado.xlsx');

        // Sheet 1: Assets
        const sheet1 = workbook.getWorksheet(1);
        if (sheet1) {
            console.log('--- Assets ---');
            const row1 = sheet1.getRow(1).values.slice(1);
            console.log('Row 1:', JSON.stringify(row1));
            const row2 = sheet1.getRow(2).values.slice(1);
            console.log('Row 2:', JSON.stringify(row2));
        }

        // Sheet 3: Calculos
        const sheet3 = workbook.getWorksheet(3);
        if (sheet3) {
            console.log('--- Calculos ---');
            const row1 = sheet3.getRow(1).values.slice(1);
            console.log('Row 1:', JSON.stringify(row1));
            // Check for references to Region
            sheet3.eachRow((row, rowNumber) => {
                if (rowNumber <= 20) console.log(`Row ${rowNumber}:`, JSON.stringify(row.values.slice(1)));
            });
        }

    } catch (error) {
        console.error('Error reading excel file:', error);
    }
}

inspectOtherSheets();
