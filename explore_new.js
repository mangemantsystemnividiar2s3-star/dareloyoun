
const XLSX = require('xlsx');
const path = require('path');

const file = path.join(__dirname, '3تقرير جديد.xlsx');
const workbook = XLSX.readFile(file);

console.log("Sheet names in workbook:");
console.log(workbook.SheetNames);

workbook.SheetNames.forEach((sheetName) => {
    console.log(`\n--- Sheet: ${sheetName} ---`);
    const worksheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
    console.log("Number of rows:", data.length);
    if (data.length > 0) {
        console.log("First 20 rows:");
        console.log(data.slice(0, 20));
    }
});

