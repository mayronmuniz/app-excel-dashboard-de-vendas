
const ExcelJS = require('exceljs');

async function getHeaders() {
    const workbook = new ExcelJS.Workbook();
    try {
        await workbook.xlsx.readFile('c:/Users/Mayron Muniz/Documents/App-Excel-Dashboard-de-Vendas/dashboard_xbox_finalizado.xlsx');

        // Sheet 2 is 'Bases'
        const sheet = workbook.getWorksheet(2);
        if (sheet) {
            const firstRow = sheet.getRow(1).values;
            console.log('Headers:', JSON.stringify(firstRow));
        } else {
            console.log('Sheet 2 not found');
        }

    } catch (error) {
        console.error('Error reading excel file:', error);
    }
}

getHeaders();
