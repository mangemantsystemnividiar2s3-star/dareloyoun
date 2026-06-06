
const XLSX = require('xlsx');
const ExcelJS = require('exceljs');
const path = require('path');

const originalFile = path.join(__dirname, 'تقرير مجمع جديد2.xlsx');
const newFile = path.join(__dirname, 'تقرير مجمع جديد2 - تحليل كامل.xlsx');

// Read original file
const wb = XLSX.readFile(originalFile);
const ws1 = XLSX.utils.sheet_to_json(wb.Sheets['اجمال عدد وايراد '], { header: 1 });
const ws2 = XLSX.utils.sheet_to_json(wb.Sheets['اعداد 25-26'], { header: 1 });
const ws3 = XLSX.utils.sheet_to_json(wb.Sheets['ايراد 2025-2026'], { header: 1 });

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
addDataToSheet(sheet1, ws1);
addDataToSheet(sheet2, ws2);
addDataToSheet(sheet3, ws3);

// Create analysis sheet
const analysisSheet = workbook.addWorksheet('تحليل شامل');

analysisSheet.mergeCells('A1:F1');
analysisSheet.getCell('A1').value = '📊 تحليل شامل للمجمع الطبي - يناير حتى مايو 2026';
analysisSheet.getCell('A1').font = { size: 16, bold: true, color: { argb: 'FFFFFFFF' } };
analysisSheet.getCell('A1').fill = {
    type: 'gradient',
    gradient: 'angle',
    degree: 0,
    stops: [
        { position: 0, color: { argb: 'FF667EEA' } },
        { position: 1, color: { argb: 'FF764BA2' } }
    ]
};
analysisSheet.getCell('A1').alignment = { vertical: 'middle', horizontal: 'center' };

// Departments and months
const departments = [
    'عمليات', 'عيادات', 'فحوصات', 'معمل', 'ليزر', 'اقامة', 'كافتريا', 'جفاف', 'ليزك'
];
const months = ['يناير 2026', 'فبراير 2026', 'مارس 2026', 'ابريل 2026', 'مايو 2026'];

// Extract data
const operationsCounts = []; // dept index -> [jan, feb, mar, apr, may]
const operationsAmounts = [];
for (let i = 1; i < ws1.length; i++) {
    const row = ws1[i];
    operationsCounts.push([row[1], row[3], row[5], row[7], row[9]]);
    operationsAmounts.push([row[2], row[4], row[6], row[8], row[10]]);
}

// Totals
const deptTotalCounts = operationsCounts.map(dept => dept.reduce((a, b) => a + b, 0));
const deptTotalAmounts = operationsAmounts.map(dept => dept.reduce((a, b) => a + b, 0));
const monthlyTotalCounts = months.map((_, idx) => operationsCounts.reduce((sum, dept) => sum + dept[idx], 0));
const monthlyTotalAmounts = months.map((_, idx) => operationsAmounts.reduce((sum, dept) => sum + dept[idx], 0));

// Add monthly totals
analysisSheet.addRow([]);
analysisSheet.addRow(['الإحصاءات الشهرية']);
analysisSheet.addRow(['الشهر', 'إجمالي عدد العمليات', 'إجمالي الإيرادات', 'متوسط المبلغ للعملية']);
for (let i = 0; i < months.length; i++) {
    analysisSheet.addRow([
        months[i],
        monthlyTotalCounts[i],
        monthlyTotalAmounts[i],
        monthlyTotalAmounts[i] / monthlyTotalCounts[i]
    ]);
}

// Add department totals
analysisSheet.addRow([]);
analysisSheet.addRow(['الإحصاءات حسب القسم']);
analysisSheet.addRow(['القسم', 'إجمالي عدد العمليات', 'إجمالي الإيرادات', 'متوسط المبلغ للعملية']);
for (let i = 0; i < departments.length; i++) {
    analysisSheet.addRow([
        departments[i],
        deptTotalCounts[i],
        deptTotalAmounts[i],
        deptTotalCounts[i] > 0 ? (deptTotalAmounts[i] / deptTotalCounts[i]) : 0
    ]);
}

// Save
workbook.xlsx.writeFile(newFile).then(() => {
    console.log('✅ Excel file created successfully:', newFile);
});

