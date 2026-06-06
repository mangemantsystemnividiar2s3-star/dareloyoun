
const XLSX = require('xlsx');
const ExcelJS = require('exceljs');
const path = require('path');

const originalFile = path.join(__dirname, '3تقرير جديد.xlsx');
const newFile = path.join(__dirname, '3تقرير جديد - مقارنة كاملة.xlsx');

// Read original file
const wb = XLSX.readFile(originalFile);
const sheet1Data = XLSX.utils.sheet_to_json(wb.Sheets['اجمال عدد وايراد '], { header: 1 });
const sheet2Data = XLSX.utils.sheet_to_json(wb.Sheets['اعداد 25-26'], { header: 1 });
const sheet3Data = XLSX.utils.sheet_to_json(wb.Sheets['ايراد 2025-2026'], { header: 1 });

// Create new workbook
const workbook = new ExcelJS.Workbook();

// Add original sheets
const sheet1 = workbook.addWorksheet('اجمال عدد وايراد ');
const sheet2 = workbook.addWorksheet('اعداد 25-26');
const sheet3 = workbook.addWorksheet('ايراد 2025-2026');

// Copy original data
function addDataToSheet(sheet, data) {
    data.forEach(row => sheet.addRow(row));
}
addDataToSheet(sheet1, sheet1Data);
addDataToSheet(sheet2, sheet2Data);
addDataToSheet(sheet3, sheet3Data);

// Create comparison sheet
const comparisonSheet = workbook.addWorksheet('مقارنة كاملة');

comparisonSheet.mergeCells('A1:O1');
comparisonSheet.getCell('A1').value = '📊 مقارنة كاملة بين عامي 2025 و 2026';
comparisonSheet.getCell('A1').font = { size: 18, bold: true, color: { argb: 'FFFFFFFF' } };
comparisonSheet.getCell('A1').fill = {
    type: 'gradient',
    gradient: 'angle',
    degree: 0,
    stops: [
        { position: 0, color: { argb: 'FF10B981' } },
        { position: 1, color: { argb: 'FF059669' } }
    ]
};
comparisonSheet.getCell('A1').alignment = { vertical: 'middle', horizontal: 'center' };

// Departments and months
const departments = [
    'عمليات', 'عيادات', 'فحوصات', 'معمل', 'ليزر', 'اقامة', 'كافتريا', 'جفاف', 'ليزك'
];
const months = ['يناير', 'فبراير', 'مارس', 'ابريل', 'مايو'];

// Data arrays - structure: [deptIndex][monthIndex]
const operations2025 = []; 
const operations2026 = [];
const revenue2025 = [];
const revenue2026 = [];

for (let i = 2; i < sheet2Data.length; i++) { // skip first two header rows
    const row = sheet2Data[i];
    operations2026.push([row[1], row[3], row[5], row[7], row[9]]);
    operations2025.push([row[2], row[4], row[6], row[8], row[10]]);
}
for (let i = 2; i < sheet3Data.length; i++) { 
    const row = sheet3Data[i];
    revenue2026.push([row[1], row[3], row[5], row[7], row[9]]);
    revenue2025.push([row[2], row[4], row[6], row[8], row[10]]);
}

// Summary table
comparisonSheet.addRow([]);
comparisonSheet.addRow(['ملخص مقارنة']);
comparisonSheet.addRow(['', '2025', '2026', 'النمو %']);
const totalOps25 = operations2025.reduce((s, d) => s + d.reduce((sm, m) => sm + m, 0), 0);
const totalOps26 = operations2026.reduce((s, d) => s + d.reduce((sm, m) => sm + m, 0), 0);
const totalRev25 = revenue2025.reduce((s, d) => s + d.reduce((sm, m) => sm + m, 0), 0);
const totalRev26 = revenue2026.reduce((s, d) => s + d.reduce((sm, m) => sm + m, 0), 0);
comparisonSheet.addRow(['إجمالي العمليات', totalOps25, totalOps26, ((totalOps26 - totalOps25) / totalOps25 * 100).toFixed(2) + '%']);
comparisonSheet.addRow(['إجمالي الإيرادات', totalRev25, totalRev26, ((totalRev26 - totalRev25) / totalRev25 * 100).toFixed(2) + '%']);

// Comparison per department
comparisonSheet.addRow([]);
comparisonSheet.addRow(['مقارنة حسب القسم']);
comparisonSheet.addRow(['القسم', 'عمليات 2025', 'عمليات 2026', 'نمو العمليات %', 'ايراد 2025', 'ايراد 2026', 'نمو الايراد %']);

for (let d = 0; d < departments.length; d++) {
    const deptOps25 = operations2025[d].reduce((s, m) => s + m, 0);
    const deptOps26 = operations2026[d].reduce((s, m) => s + m, 0);
    const deptRev25 = revenue2025[d].reduce((s, m) => s + m, 0);
    const deptRev26 = revenue2026[d].reduce((s, m) => s + m, 0);
    const opsGrowth = deptOps25 > 0 ? ((deptOps26 - deptOps25) / deptOps25 * 100).toFixed(2) + '%' : 'N/A';
    const revGrowth = deptRev25 > 0 ? ((deptRev26 - deptRev25) / deptRev25 * 100).toFixed(2) + '%' : 'N/A';
    
    comparisonSheet.addRow([departments[d], deptOps25, deptOps26, opsGrowth, deptRev25, deptRev26, revGrowth]);
}

// Monthly comparison
comparisonSheet.addRow([]);
comparisonSheet.addRow(['مقارنة شهريا']);
comparisonSheet.addRow(['الشهر', 'عمليات 2025', 'عمليات 2026', 'نمو العمليات %', 'ايراد 2025', 'ايراد 2026', 'نمو الايراد %']);
for (let m = 0; m < months.length; m++) {
    const monthOps25 = operations2025.reduce((s, d) => s + d[m], 0);
    const monthOps26 = operations2026.reduce((s, d) => s + d[m], 0);
    const monthRev25 = revenue2025.reduce((s, d) => s + d[m], 0);
    const monthRev26 = revenue2026.reduce((s, d) => s + d[m], 0);
    const opsGrowth = monthOps25 > 0 ? ((monthOps26 - monthOps25) / monthOps25 * 100).toFixed(2) + '%' : 'N/A';
    const revGrowth = monthRev25 > 0 ? ((monthRev26 - monthRev25) / monthRev25 * 100).toFixed(2) + '%' : 'N/A';
    
    comparisonSheet.addRow([months[m], monthOps25, monthOps26, opsGrowth, monthRev25, monthRev26, revGrowth]);
}

// Save
workbook.xlsx.writeFile(newFile).then(() => {
    console.log('✅ Comparison Excel file created successfully:', newFile);
});

