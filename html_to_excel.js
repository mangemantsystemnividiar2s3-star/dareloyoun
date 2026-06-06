
const XLSX = require('xlsx');

// Data from the HTML file
const months = ['يناير', 'فبراير', 'مارس', 'ابريل', 'مايو'];
const departments = [
    'عمليات',
    'عيادات',
    'فحوصات',
    'معمل',
    'ليزر',
    'اقامة',
    'كافتريا',
    'جفاف',
    'ليزك'
];
const client_types = ['مستشفيات', 'خاص', 'تعاقدات'];

const operations2025 = [
    [336, 336, 264, 542, 547],
    [2370, 2536, 1621, 2512, 2882],
    [581, 683, 402, 654, 705],
    [149, 162, 125, 233, 217],
    [99, 85, 58, 90, 109],
    [95, 99, 69, 139, 100],
    [0, 0, 0, 0, 0],
    [1, 1, 0, 0, 1],
    [80, 31, 39, 103, 49]
];

const operations2026 = [
    [531, 395, 297, 499, 378],
    [2615, 2276, 1696, 2869, 2327],
    [740, 579, 393, 781, 565],
    [213, 148, 106, 245, 188],
    [79, 78, 48, 92, 56],
    [61, 37, 20, 62, 47],
    [0, 0, 0, 0, 0],
    [2, 5, 5, 1, 5],
    [95, 48, 46, 44, 63]
];

const revenue2025 = [
    [4418640.69, 5263898.48, 3354125.97, 6862487.62, 7536762.67],
    [415608.5, 445424, 272143.5, 469659.5, 519791],
    [430245.25, 519812.6, 281106.35, 475746.35, 529603.6],
    [122285.62, 142733.52, 101656.09, 202800.63, 191557.76],
    [137179, 11588.5, 79662.5, 122715, 162135.5],
    [47072, 93255, 36950, 81654, 59895],
    [29757, 31125, 5880, 34983, 41528],
    [3850, 3850, 0, 0, 3850],
    [355778.48, 135871, 221281.7, 598636.47, 575219.5]
];

const revenue2026 = [
    [7379661.17, 5534646.08, 4919750.37, 7537661.51, 5636385.4],
    [502756.5, 425586, 330010, 603465, 457875],
    [556585.4, 438193.3, 295386.85, 608081.4, 462595],
    [155930.8, 92868.55, 80332.8, 171159.62, 159874.85],
    [135951.5, 142600.5, 84801.5, 143521, 86108.5],
    [32725, 20910, 10755, 33310, 24500],
    [34940, 20459, 9970, 48280, 42060],
    [7700, 13800, 14600, 1125, 15905],
    [442228.2, 216096, 311749, 351249.74, 501683]
];

const client_type_revenue2025 = [12500000, 8500000, 4200000];
const client_type_revenue2026 = [15800000, 9200000, 5100000];

// Calculate totals
const total_ops2025 = operations2025.reduce((sum, dept) => sum + dept.reduce((s, m) => s + m, 0), 0);
const total_ops2026 = operations2026.reduce((sum, dept) => sum + dept.reduce((s, m) => s + m, 0), 0);
const total_rev2025 = revenue2025.reduce((sum, dept) => sum + dept.reduce((s, m) => s + m, 0), 0);
const total_rev2026 = revenue2026.reduce((sum, dept) => sum + dept.reduce((s, m) => s + m, 0), 0);

const ops_growth = ((total_ops2026 - total_ops2025) / total_ops2025 * 100).toFixed(1);
const rev_growth = ((total_rev2026 - total_rev2025) / total_rev2025 * 100).toFixed(1);

const avg_2025 = total_rev2025 / total_ops2025;
const avg_2026 = total_rev2026 / total_ops2026;

// Create workbook
const wb = XLSX.utils.book_new();

// 1. Sheet: الملخص الكلّي
const summary_data = [
    ['المؤشر', '2025', '2026'],
    ['إجمالي العمليات', total_ops2025, total_ops2026],
    ['إجمالي الإيرادات (ج.م)', total_rev2025, total_rev2026],
    ['النمو في العمليات (%)', '-', ops_growth],
    ['النمو في الإيرادات (%)', '-', rev_growth],
    ['متوسط المبلغ للعملية (ج.م)', avg_2025, avg_2026]
];
const ws_summary = XLSX.utils.aoa_to_sheet(summary_data);
XLSX.utils.book_append_sheet(wb, ws_summary, 'الملخص الكلّي');

// 2. Sheet: العمليات الشهرية
const monthly_ops2025 = months.map((_, i) => operations2025.reduce((s, d) => s + d[i], 0));
const monthly_ops2026 = months.map((_, i) => operations2026.reduce((s, d) => s + d[i], 0));
const monthly_rev2025 = months.map((_, i) => revenue2025.reduce((s, d) => s + d[i], 0));
const monthly_rev2026 = months.map((_, i) => revenue2026.reduce((s, d) => s + d[i], 0));

const monthly_data = [
    ['الشهر', 'العمليات 2025', 'الإيرادات 2025 (ج.م)', 'العمليات 2026', 'الإيرادات 2026 (ج.م)']
];
for (let i = 0; i < 5; i++) {
    monthly_data.push([
        months[i],
        monthly_ops2025[i],
        monthly_rev2025[i],
        monthly_ops2026[i],
        monthly_rev2026[i]
    ]);
}
const ws_monthly = XLSX.utils.aoa_to_sheet(monthly_data);
XLSX.utils.book_append_sheet(wb, ws_monthly, 'العمليات الشهرية');

// 3. Sheet: التحليل حسب القسم
const dept_ops2025 = departments.map((_, i) => operations2025[i].reduce((s, m) => s + m, 0));
const dept_ops2026 = departments.map((_, i) => operations2026[i].reduce((s, m) => s + m, 0));
const dept_rev2025 = departments.map((_, i) => revenue2025[i].reduce((s, m) => s + m, 0));
const dept_rev2026 = departments.map((_, i) => revenue2026[i].reduce((s, m) => s + m, 0));

const dept_data = [
    ['القسم', 'العمليات 2025', 'الإيرادات 2025 (ج.م)', 'العمليات 2026', 'الإيرادات 2026 (ج.م)']
];
for (let i = 0; i < departments.length; i++) {
    dept_data.push([
        departments[i],
        dept_ops2025[i],
        dept_rev2025[i],
        dept_ops2026[i],
        dept_rev2026[i]
    ]);
}
const ws_dept = XLSX.utils.aoa_to_sheet(dept_data);
XLSX.utils.book_append_sheet(wb, ws_dept, 'التحليل حسب القسم');

// 4. Sheet: الجهات التعامل
const client_data = [
    ['نوع الجهة', 'الإيرادات 2025 (ج.م)', 'الإيرادات 2026 (ج.م)']
];
for (let i = 0; i < client_types.length; i++) {
    client_data.push([
        client_types[i],
        client_type_revenue2025[i],
        client_type_revenue2026[i]
    ]);
}
const ws_client = XLSX.utils.aoa_to_sheet(client_data);
XLSX.utils.book_append_sheet(wb, ws_client, 'الجهات التعامل');

// 5. Sheet: جدول تفصيلي كامل
// Build header
const detailed_header_row1 = ['الخدمة'];
const detailed_header_row2 = [''];

for (let year of ['2025', '2026']) {
    for (let month of months) {
        detailed_header_row1.push(month + ' ' + year, '');
        detailed_header_row2.push('العمليات', 'الإيرادات');
    }
}

const detailed_data = [detailed_header_row1, detailed_header_row2];

// Department rows
for (let dept_idx = 0; dept_idx < departments.length; dept_idx++) {
    const row = [departments[dept_idx]];
    // 2025
    for (let month_idx = 0; month_idx < 5; month_idx++) {
        row.push(operations2025[dept_idx][month_idx], revenue2025[dept_idx][month_idx]);
    }
    // 2026
    for (let month_idx = 0; month_idx < 5; month_idx++) {
        row.push(operations2026[dept_idx][month_idx], revenue2026[dept_idx][month_idx]);
    }
    detailed_data.push(row);
}

// Total row
const total_row = ['الإجمالي'];
for (let month_idx = 0; month_idx < 5; month_idx++) {
    const total_ops = operations2025.reduce((s, d) => s + d[month_idx], 0);
    const total_rev = revenue2025.reduce((s, d) => s + d[month_idx], 0);
    total_row.push(total_ops, total_rev);
}
for (let month_idx = 0; month_idx < 5; month_idx++) {
    const total_ops = operations2026.reduce((s, d) => s + d[month_idx], 0);
    const total_rev = revenue2026.reduce((s, d) => s + d[month_idx], 0);
    total_row.push(total_ops, total_rev);
}
detailed_data.push(total_row);

const ws_detailed = XLSX.utils.aoa_to_sheet(detailed_data);
XLSX.utils.book_append_sheet(wb, ws_detailed, 'جدول تفصيلي كامل');

// Save file
const file_path = 'c:\\Users\\Admin\\Desktop\\تقرير تحليل ايراد\\جديد\\dashboard_complete.xlsx';
XLSX.writeFile(wb, file_path);
console.log('Excel file created successfully at:', file_path);
