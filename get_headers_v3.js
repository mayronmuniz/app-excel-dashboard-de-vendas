
const ExcelJS = require('exceljs');
const fs = require('fs');

async function getHeaders() {
    const workbook = new ExcelJS.Workbook();
    try {
        await workbook.xlsx.readFile('c:/Users/Mayron Muniz/Documents/App-Excel-Dashboard-de-Vendas/dashboard_xbox_finalizado.xlsx');

        const sheet = workbook.getWorksheet(2); // Bases
        if (sheet) {
            const firstRow = sheet.getRow(1).values;
            // index 0 is usually undefined in ExcelJS row.values
            const headers = firstRow.slice(1);

            console.log('Writing headers to headers.json');
            fs.writeFileSync('c:/Users/Mayron Muniz/Documents/App-Excel-Dashboard-de-Vendas/headers.json', JSON.stringify(headers, null, 2));

            const secondRow = sheet.getRow(2).values;
            const data = secondRow.slice(1);
            fs.writeFileSync('c:/Users/Mayron Muniz/Documents/App-Excel-Dashboard-de-Vendas/data_sample.json', JSON.stringify(data, null, 2));

        } else {
            console.log('Sheet 2 not found');
        }

    } catch (error) {
        console.error('Error reading excel file:', error);
    }
}

getHeaders();
