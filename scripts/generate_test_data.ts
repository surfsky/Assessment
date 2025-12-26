import ExcelJS from 'exceljs';

const wb = new ExcelJS.Workbook();

// Sheet 1: 人员情况表
const ws = wb.addWorksheet('人员情况表');

ws.columns = [
    { header: '分管领导', key: 'leader1' },
    { header: '科室长', key: 'leader2' },
    { header: '模块长', key: 'leader3' },
    { header: '副模块长', key: 'leader4' },
    { header: '模块', key: 'module' },
    { header: '模块人员', key: 'person' }
];

const data = [
    ['李选文', '陈如荣', '', '杨翔', '政务综合模块', '陈如荣'],
    ['李选文', '陈如荣', '', '杨翔', '政务综合模块', '杨翔'],
    ['李选文', '陈如荣', '', '杨翔', '政务综合模块', '林乾数'],
    ['李选文', '陈如荣', '', '杨翔', '政务综合模块', '徐瑞泽'],
    ['李选文', '陈如荣', '徐瑞泽', '', '组织监督模块', '徐瑞泽'],
    ['李选文', '陈如荣', '徐瑞泽', '', '组织监督模块', '郑文库'],
];

// Add rows
data.forEach(r => ws.addRow(r));

// Merge cells manually to simulate the user's file
ws.mergeCells('A2:A5');
ws.mergeCells('B2:B5');
ws.mergeCells('D2:D5');
ws.mergeCells('E2:E5');

ws.mergeCells('A6:A7');
ws.mergeCells('B6:B7');
ws.mergeCells('C6:C7');
ws.mergeCells('E6:E7');

// Sheet 2: 指标余留
const wsBalance = wb.addWorksheet('指标余留');
wsBalance.columns = [
    { header: '身份', key: 'role' },
    { header: '姓名', key: 'name' },
    { header: 'A档指标余留', key: 'balanceA' },
    { header: 'B档指标余留', key: 'balanceB' }
];

const balanceData = [
    ['分管领导', '李选文', 0.2, 0.4],
    ['科室长', '陈如荣', 0.1, 0.5],
    ['副模块长', '杨翔', 0.5, 0.0],
    ['模块长', '徐瑞泽', 0.0, 0.0]
];

balanceData.forEach(r => wsBalance.addRow(r));

wb.xlsx.writeFile('test_config.xlsx')
    .then(() => {
        console.log('Test file created: test_config.xlsx');
        return wb.xlsx.writeFile('public/考核模版.xlsx');
    })
    .then(() => console.log('Template file created: public/考核模版.xlsx'))
    .catch(err => console.error(err));
