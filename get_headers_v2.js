
const ExcelJS = require('exceljs');

async function getHeaders() {
    const workbook = new ExcelJS.Workbook();
    try {
        await workbook.xlsx.readFile('c:/Users/Mayron Muniz/Documents/App-Excel-Dashboard-de-Vendas/dashboard_xbox_finalizado.xlsx');

        const sheet = workbook.getWorksheet(2); // Bases
        if (sheet) {
            const firstRow = sheet.getRow(1);
            console.log('Headers:');
            firstRow.eachCell((cell, colNumber) => {
                console.log(`Column ${colNumber}: ${cell.value}`);
            });

            // Preview data (row 2)
            const secondRow = sheet.getRow(2);
            console.log('Data Row 1:');
            secondRow.eachCell((cell, colNumber) => {
                console.log(`Column ${colNumber}: ${cell.value}`);
            });

        } else {
            console.log('Sheet 2 not found');
        }

    } catch (error) {
        console.error('Error reading excel file:', error);
    }
}

getHeaders();
