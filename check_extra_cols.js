
const ExcelJS = require('exceljs');

async function checkExtraColumns() {
    const workbook = new ExcelJS.Workbook();
    try {
        await workbook.xlsx.readFile('c:/Users/Mayron Muniz/Documents/App-Excel-Dashboard-de-Vendas/dashboard_xbox_finalizado.xlsx');

        const sheet = workbook.getWorksheet(2); // Bases
        if (sheet) {
            const firstRow = sheet.getRow(1);
            console.log('Checking columns 14 to 20:');
            for (let i = 14; i <= 20; i++) {
                const val = firstRow.getCell(i).value;
                console.log(`Column ${i}: ${val}`);
            }
        }

    } catch (error) {
        console.error('Error reading excel file:', error);
    }
}

checkExtraColumns();
