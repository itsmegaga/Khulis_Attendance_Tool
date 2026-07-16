const ExcelJS = require('exceljs');
const path = require('path');

async function run() {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(path.join(__dirname, 'GPEC - Mobilisation List.xlsx'));
  console.log('Worksheets:', workbook.worksheets.map(w => w.name));
  
  const sheet = workbook.worksheets[0];
  console.log('Row Count:', sheet.rowCount);
  
  // 打印前 5 行
  for (let i = 1; i <= Math.min(10, sheet.rowCount); i++) {
    const row = sheet.getRow(i);
    const vals = [];
    for (let c = 1; c <= 20; c++) {
      vals.push(row.getCell(c).value);
    }
    console.log(`Row ${i}:`, vals);
  }
}

run().catch(console.error);
