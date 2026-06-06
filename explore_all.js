
const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs');

const files = [
    'تقرير مجمع جديد2.xlsx',
    'تقرير مجمع جديد2 - تحليل كامل.xlsx',
    '2026.xlsx',
    '2025.xlsx',
    '2025-2.xlsx',
    '3تقرير جديد.xlsx',
    '3تقرير جديد - مقارنة كاملة.xlsx',
    'New Microsoft Excel Worksheet.xlsx'
];

files.forEach(fileName => {
    const filePath = path.join(__dirname, fileName);
    if (fs.existsSync(filePath)) {
        console.log('\n' + '='.repeat(80));
        console.log('📄 File:', fileName);
        console.log('='.repeat(80));
        
        try {
            const workbook = XLSX.readFile(filePath);
            console.log('\nSheet names:', workbook.SheetNames);
            
            workbook.SheetNames.forEach((sheetName) => {
                console.log('\n--- Sheet: ' + sheetName + ' ---');
                const worksheet = workbook.Sheets[sheetName];
                const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                console.log('Number of rows:', data.length);
                if (data.length > 0) {
                    console.log('\nFirst 25 rows:');
                    console.log(data.slice(0, 25));
                }
            });
        } catch (err) {
            console.error('Error reading file:', err.message);
        }
    } else {
        console.log('\n❌ File not found:', fileName);
    }
});
