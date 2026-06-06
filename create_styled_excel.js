
const ExcelJS = require('exceljs');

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

// Helper function to get color fills from HTML
const getFill = (color) => ({
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: color }
});

const headerFill = getFill('FF1E293B'); // Dark blue
const totalFill = getFill('FF0F172A'); // Darker blue
const deptFill = getFill('FFF1F5F9'); // Light gray

const border = {
    top: { style: 'thin' },
    left: { style: 'thin' },
    bottom: { style: 'thin' },
    right: { style: 'thin' }
};

async function createStyledExcel() {
    const workbook = new ExcelJS.Workbook();

    // 1. Sheet: الملخص الكلّي
    const ws_summary = workbook.addWorksheet('الملخص الكلّي');

    // Headers
    const headers = ['المؤشر', '2025', '2026'];
    headers.forEach((header, i) => {
        const cell = ws_summary.getCell(1, i + 1);
        cell.value = header;
        cell.fill = headerFill;
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.border = border;
    });

    const summary_rows = [
        ['إجمالي العمليات', total_ops2025, total_ops2026],
        ['إجمالي الإيرادات (ج.م)', total_rev2025, total_rev2026],
        ['النمو في العمليات (%)', '-', ops_growth + '%'],
        ['النمو في الإيرادات (%)', '-', rev_growth + '%'],
        ['متوسط المبلغ للعملية (ج.م)', avg_2025, avg_2026]
    ];

    summary_rows.forEach((row, row_idx) => {
        row.forEach((val, col_idx) => {
            const cell = ws_summary.getCell(row_idx + 2, col_idx + 1);
            cell.value = val;
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
            cell.border = border;
            if (typeof val === 'number' && val >= 1000) {
                cell.numFmt = '#,##0.00';
            }
        });
    });

    // Auto-fit columns
    ws_summary.columns.forEach(column => {
        column.width = 25;
    });

    // 2. Sheet: العمليات الشهرية
    const ws_monthly = workbook.addWorksheet('العمليات الشهرية');

    const monthly_headers = ['الشهر', 'العمليات 2025', 'الإيرادات 2025 (ج.م)', 'العمليات 2026', 'الإيرادات 2026 (ج.م)'];
    monthly_headers.forEach((header, i) => {
        const cell = ws_monthly.getCell(1, i + 1);
        cell.value = header;
        cell.fill = headerFill;
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.border = border;
    });

    const monthly_ops2025 = months.map((_, i) => operations2025.reduce((s, d) => s + d[i], 0));
    const monthly_ops2026 = months.map((_, i) => operations2026.reduce((s, d) => s + d[i], 0));
    const monthly_rev2025 = months.map((_, i) => revenue2025.reduce((s, d) => s + d[i], 0));
    const monthly_rev2026 = months.map((_, i) => revenue2026.reduce((s, d) => s + d[i], 0));

    for (let i = 0; i < 5; i++) {
        const row_data = [
            months[i],
            monthly_ops2025[i],
            monthly_rev2025[i],
            monthly_ops2026[i],
            monthly_rev2026[i]
        ];
        row_data.forEach((val, col_idx) => {
            const cell = ws_monthly.getCell(i + 2, col_idx + 1);
            cell.value = val;
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
            cell.border = border;
            if (typeof val === 'number') {
                cell.numFmt = '#,##0.00';
            }
        });
    }

    ws_monthly.columns.forEach(column => {
        column.width = 20;
    });

    // 3. Sheet: التحليل حسب القسم
    const ws_dept = workbook.addWorksheet('التحليل حسب القسم');

    const dept_headers = ['القسم', 'العمليات 2025', 'الإيرادات 2025 (ج.م)', 'العمليات 2026', 'الإيرادات 2026 (ج.م)'];
    dept_headers.forEach((header, i) => {
        const cell = ws_dept.getCell(1, i + 1);
        cell.value = header;
        cell.fill = headerFill;
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.border = border;
    });

    const dept_ops2025 = departments.map((_, i) => operations2025[i].reduce((s, m) => s + m, 0));
    const dept_ops2026 = departments.map((_, i) => operations2026[i].reduce((s, m) => s + m, 0));
    const dept_rev2025 = departments.map((_, i) => revenue2025[i].reduce((s, m) => s + m, 0));
    const dept_rev2026 = departments.map((_, i) => revenue2026[i].reduce((s, m) => s + m, 0));

    for (let i = 0; i < departments.length; i++) {
        const row_data = [
            departments[i],
            dept_ops2025[i],
            dept_rev2025[i],
            dept_ops2026[i],
            dept_rev2026[i]
        ];
        row_data.forEach((val, col_idx) => {
            const cell = ws_dept.getCell(i + 2, col_idx + 1);
            cell.value = val;
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
            cell.border = border;
            if (col_idx === 0) {
                cell.font = { bold: true };
                cell.fill = deptFill;
            }
            if (typeof val === 'number') {
                cell.numFmt = '#,##0.00';
            }
        });
    }

    ws_dept.columns.forEach(column => {
        column.width = 20;
    });

    // 4. Sheet: الجهات التعامل
    const ws_client = workbook.addWorksheet('الجهات التعامل');

    const client_headers = ['نوع الجهة', 'الإيرادات 2025 (ج.م)', 'الإيرادات 2026 (ج.م)'];
    client_headers.forEach((header, i) => {
        const cell = ws_client.getCell(1, i + 1);
        cell.value = header;
        cell.fill = headerFill;
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.border = border;
    });

    for (let i = 0; i < client_types.length; i++) {
        const row_data = [
            client_types[i],
            client_type_revenue2025[i],
            client_type_revenue2026[i]
        ];
        row_data.forEach((val, col_idx) => {
            const cell = ws_client.getCell(i + 2, col_idx + 1);
            cell.value = val;
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
            cell.border = border;
            if (typeof val === 'number') {
                cell.numFmt = '#,##0.00';
            }
        });
    }

    ws_client.columns.forEach(column => {
        column.width = 25;
    });

    // 5. Sheet: جدول تفصيلي كامل
    const ws_detailed = workbook.addWorksheet('جدول تفصيلي كامل');

    // Merge cells for first header
    ws_detailed.mergeCells('A1:A2');
    const headerA = ws_detailed.getCell('A1');
    headerA.value = 'الخدمة';
    headerA.fill = headerFill;
    headerA.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    headerA.alignment = { horizontal: 'center', vertical: 'middle' };
    headerA.border = border;

    let col = 2; // Start from B
    for (let year of ['2025', '2026']) {
        for (let month of months) {
            ws_detailed.mergeCells(1, col, 1, col + 1);
            const month_cell = ws_detailed.getCell(1, col);
            month_cell.value = month + ' ' + year;
            month_cell.fill = headerFill;
            month_cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            month_cell.alignment = { horizontal: 'center', vertical: 'middle' };
            month_cell.border = border;

            const ops_cell = ws_detailed.getCell(2, col);
            ops_cell.value = 'العمليات';
            ops_cell.fill = headerFill;
            ops_cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            ops_cell.alignment = { horizontal: 'center', vertical: 'middle' };
            ops_cell.border = border;

            const rev_cell = ws_detailed.getCell(2, col + 1);
            rev_cell.value = 'الإيرادات';
            rev_cell.fill = headerFill;
            rev_cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            rev_cell.alignment = { horizontal: 'center', vertical: 'middle' };
            rev_cell.border = border;

            col += 2;
        }
    }

    // Department rows
    for (let dept_idx = 0; dept_idx < departments.length; dept_idx++) {
        const row_num = dept_idx + 3; // Start from row 3
        // First column: department
        const dept_cell = ws_detailed.getCell(row_num, 1);
        dept_cell.value = departments[dept_idx];
        dept_cell.font = { bold: true };
        dept_cell.fill = deptFill;
        dept_cell.alignment = { horizontal: 'center', vertical: 'middle' };
        dept_cell.border = border;

        col = 2;
        // 2025 data
        for (let month_idx = 0; month_idx < 5; month_idx++) {
            const ops = operations2025[dept_idx][month_idx];
            const rev = revenue2025[dept_idx][month_idx];

            const ops_cell = ws_detailed.getCell(row_num, col);
            ops_cell.value = ops;
            ops_cell.alignment = { horizontal: 'center', vertical: 'middle' };
            ops_cell.border = border;
            ops_cell.numFmt = '#,##0';

            const rev_cell = ws_detailed.getCell(row_num, col + 1);
            rev_cell.value = rev;
            rev_cell.alignment = { horizontal: 'center', vertical: 'middle' };
            rev_cell.border = border;
            rev_cell.numFmt = '#,##0.00';

            col += 2;
        }
        // 2026 data
        for (let month_idx = 0; month_idx < 5; month_idx++) {
            const ops = operations2026[dept_idx][month_idx];
            const rev = revenue2026[dept_idx][month_idx];

            const ops_cell = ws_detailed.getCell(row_num, col);
            ops_cell.value = ops;
            ops_cell.alignment = { horizontal: 'center', vertical: 'middle' };
            ops_cell.border = border;
            ops_cell.numFmt = '#,##0';

            const rev_cell = ws_detailed.getCell(row_num, col + 1);
            rev_cell.value = rev;
            rev_cell.alignment = { horizontal: 'center', vertical: 'middle' };
            rev_cell.border = border;
            rev_cell.numFmt = '#,##0.00';

            col += 2;
        }
    }

    // Total row
    const total_row_num = departments.length + 3;
    const total_dept_cell = ws_detailed.getCell(total_row_num, 1);
    total_dept_cell.value = 'الإجمالي';
    total_dept_cell.fill = totalFill;
    total_dept_cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    total_dept_cell.alignment = { horizontal: 'center', vertical: 'middle' };
    total_dept_cell.border = border;

    col = 2;
    // 2025 totals
    for (let month_idx = 0; month_idx < 5; month_idx++) {
        const total_ops = operations2025.reduce((s, d) => s + d[month_idx], 0);
        const total_rev = revenue2025.reduce((s, d) => s + d[month_idx], 0);

        const ops_cell = ws_detailed.getCell(total_row_num, col);
        ops_cell.value = total_ops;
        ops_cell.fill = totalFill;
        ops_cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        ops_cell.alignment = { horizontal: 'center', vertical: 'middle' };
        ops_cell.border = border;
        ops_cell.numFmt = '#,##0';

        const rev_cell = ws_detailed.getCell(total_row_num, col + 1);
        rev_cell.value = total_rev;
        rev_cell.fill = totalFill;
        rev_cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        rev_cell.alignment = { horizontal: 'center', vertical: 'middle' };
        rev_cell.border = border;
        rev_cell.numFmt = '#,##0.00';

        col += 2;
    }
    // 2026 totals
    for (let month_idx = 0; month_idx < 5; month_idx++) {
        const total_ops = operations2026.reduce((s, d) => s + d[month_idx], 0);
        const total_rev = revenue2026.reduce((s, d) => s + d[month_idx], 0);

        const ops_cell = ws_detailed.getCell(total_row_num, col);
        ops_cell.value = total_ops;
        ops_cell.fill = totalFill;
        ops_cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        ops_cell.alignment = { horizontal: 'center', vertical: 'middle' };
        ops_cell.border = border;
        ops_cell.numFmt = '#,##0';

        const rev_cell = ws_detailed.getCell(total_row_num, col + 1);
        rev_cell.value = total_rev;
        rev_cell.fill = totalFill;
        rev_cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        rev_cell.alignment = { horizontal: 'center', vertical: 'middle' };
        rev_cell.border = border;
        rev_cell.numFmt = '#,##0.00';

        col += 2;
    }

    ws_detailed.columns.forEach(column => {
        column.width = 15;
    });
    ws_detailed.getColumn(1).width = 20;

    // Save the workbook
    const file_path = 'c:\\Users\\Admin\\Desktop\\تقرير تحليل ايراد\\جديد\\dashboard_complete.xlsx';
    await workbook.xlsx.writeFile(file_path);
    console.log('Styled Excel file created successfully at:', file_path);
}

createStyledExcel();
