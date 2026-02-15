
const ExcelJS = require('exceljs');

async function inspectExcel() {
    const workbook = new ExcelJS.Workbook();
    try {
        await workbook.xlsx.readFile('c:/Users/Mayron Muniz/Documents/App-Excel-Dashboard-de-Vendas/dashboard_xbox_finalizado.xlsx');
        
        console.log('Worksheets found:');
        workbook.eachSheet(function(worksheet, sheetId) {
            console.log(sheetId, worksheet.name);
            
            // Preview a few rows from likely data sheets
            if (worksheet.name.toLowerCase().includes('base') || worksheet.name.toLowerCase().includes('dados') || worksheet.name.toLowerCase().includes('data')) {
                console.log(`Preview of ${worksheet.name}:`);
                const rows = [];
                worksheet.eachRow({ includeEmpty: false }, function(row, rowNumber) {
                    if (rowNumber <= 5) {
                        console.log(JSON.stringify(row.values));
                    }
                });
            }
        });

    } catch (error) {
        console.error('Error reading excel file:', error);
    }
}

inspectExcel();
