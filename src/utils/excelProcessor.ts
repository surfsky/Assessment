import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { saveAs } from 'file-saver';


/************************************************************
 * 配置与接口
 ************************************************************/
// Role hierarchy from high to low
const ROLE_HIERARCHY = ['分管领导', '科室长', '模块长', '副模块长'];

interface ModuleData {
  name: string;
  leaders: Record<string, string>; // role -> name
  personnel: string[];
}

interface LeaderTask {
  name: string;
  role: string;
  modules: Set<string>;
}

interface BalanceData {
  a: number;
  b: number;
}

// Configuration for Excel generation
const EXCEL_CONFIG = {
  // Column Widths
  colWidths: {
    index: 8,
    name: 30,
    module: 30,
    score: 25
  },
  // Font Sizes
  fontSizes: {
    title: 16,
    header: 14,
    data: 14,
    footer: 12
  },
  // Row Heights
  rowHeights: {
    title: 60,
    footer: 40
  },
  // Print Settings
  pageSetup: {
    paperSize: 9, // A4
    orientation: 'portrait' as const,
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0 // Auto
  }
};

// Utility to round to 1 decimal place safely
const round1 = (num: number) => Math.round(num * 10) / 10;


/************************************************************
 * 解析 Excel
 ************************************************************/
/**
 * Parses the '指标余留' sheet from the workbook
 */
const parseBalanceSheet = (workbook: ExcelJS.Workbook, log: (msg: string) => void): Record<string, BalanceData> => {
    const balanceMap: Record<string, BalanceData> = {}; 
    const balanceSheet = workbook.getWorksheet('指标余留');
    
    if (balanceSheet) {
        log('正在解析指标余留数据...');
        const balanceCols: Record<string, number> = {};
        
        // Find Headers
        balanceSheet.eachRow((row) => {
            if (Object.keys(balanceCols).length > 0) return;
            row.eachCell((cell, colNumber) => {
                const val = cell.text?.trim();
                if (['身份', '姓名', 'A档指标余留', 'B档指标余留'].includes(val)) {
                    balanceCols[val] = colNumber;
                }
            });
        });
    
        if (balanceCols['身份'] && balanceCols['姓名']) {
            balanceSheet.eachRow((row) => {
                 // Skip Header
                 if (row.getCell(balanceCols['身份']).text?.trim() === '身份') return;
    
                 const role = row.getCell(balanceCols['身份']).text?.trim();
                 const name = row.getCell(balanceCols['姓名']).text?.trim();
                 const balA = parseFloat(row.getCell(balanceCols['A档指标余留']).text?.trim() || '0');
                 const balB = parseFloat(row.getCell(balanceCols['B档指标余留']).text?.trim() || '0');
    
                 if (role && name) {
                     balanceMap[`${role}-${name}`] = { 
                         a: isNaN(balA) ? 0 : balA, 
                         b: isNaN(balB) ? 0 : balB 
                     };
                 }
            });
        } else {
            log('提示："指标余留"表格式不匹配，将忽略余留指标');
        }
      } else {
          log('提示：未找到"指标余留"表，默认余留为0');
      }
      return balanceMap;
}

/**
 * Parses the '人员情况表' sheet
 */
const parsePersonnelSheet = (sheet: ExcelJS.Worksheet, log: (msg: string) => void): Record<string, ModuleData> => {
    log('正在解析人员情况...');
    const modules: Record<string, ModuleData> = {};
    const colMap: Record<string, number> = {};
    
    // Find headers
    sheet.eachRow((row) => {
      if (Object.keys(colMap).length > 0) return;
      row.eachCell((cell, colNumber) => {
        const val = cell.text?.trim();
        if (['分管领导', '科室长', '模块长', '副模块长', '模块', '模块人员'].includes(val)) {
          colMap[val] = colNumber;
        }
      });
    });
  
    if (!colMap['模块'] || !colMap['模块人员']) {
      throw new Error('未找到必要的列："模块" 或 "模块人员"');
    }
  
    // Parse Data
    sheet.eachRow((row) => {
      // Skip likely header row (simple check: if cell value is '模块')
      if (row.getCell(colMap['模块']).text?.trim() === '模块') return;
  
      // Get Module Name (handle merge)
      let moduleCell = row.getCell(colMap['模块']);
      if (moduleCell.isMerged && moduleCell.master !== moduleCell) {
          moduleCell = moduleCell.master;
      }
      const moduleName = moduleCell.text?.trim();
      if (!moduleName) return;
  
      if (!modules[moduleName]) {
        modules[moduleName] = {
          name: moduleName,
          leaders: {},
          personnel: []
        };
      }
  
      // Get Personnel
      const personName = row.getCell(colMap['模块人员']).text?.trim();
      if (personName) {
        modules[moduleName].personnel.push(personName);
      }
  
      // Get Leaders
      ROLE_HIERARCHY.forEach(role => {
        if (colMap[role]) {
          let cell = row.getCell(colMap[role]);
          if (cell.isMerged && cell.master !== cell) {
            cell = cell.master;
          }
          const leaderName = cell.text?.trim();
          if (leaderName) {
            modules[moduleName].leaders[role] = leaderName;
          }
        }
      });
    });
    
    log(`解析完成，共找到 ${Object.keys(modules).length} 个模块`);
    return modules;
}


/************************************************************
 * 计算
 ************************************************************/
/**
 * Identifies scoring tasks for each leader
 */
const identifyLeaderTasks = (modules: Record<string, ModuleData>, log: (msg: string) => void): Record<string, LeaderTask> => {
    const leaderTasks: Record<string, LeaderTask> = {}; // key: "Role-Name"

    Object.values(modules).forEach(mod => {
      Object.entries(mod.leaders).forEach(([role, name]) => {
        const key = `${role}-${name}`;
        if (!leaderTasks[key]) {
          leaderTasks[key] = {
            name,
            role,
            modules: new Set()
          };
        }
        leaderTasks[key].modules.add(mod.name);
      });
    });
  
    log(`需要生成 ${Object.keys(leaderTasks).length} 份打分表`);
    return leaderTasks;
}

/**
 * Filters personnel for a specific task based on rules
 */
const filterPersonnelForTask = (task: LeaderTask, modules: Record<string, ModuleData>): { name: string; module: string }[] => {
    const targetPersonnel: { name: string; module: string }[] = [];
    
    task.modules.forEach(modName => {
      const mod = modules[modName];
      // Filter personnel
      const filtered = mod.personnel.filter(pName => {
        // 1. Exclude self
        if (pName === task.name) return false;

        // 2. Logic based on role
        if (task.role === '分管领导') {
            // All included (except self)
            return true;
        } else if (task.role === '科室长') {
            // Exclude self (already done)
            return true;
        } else if (task.role === '副模块长' || task.role === '模块长') {
            // Exclude superiors
            // Find superiors in this module
            const superiors = new Set<string>();
            // Iterate hierarchy from top down
            for (const r of ROLE_HIERARCHY) {
                if (r === task.role) {
                    break;
                }
                const superiorName = mod.leaders[r];
                if (superiorName) superiors.add(superiorName);
            }
            if (superiors.has(pName)) return false;
        }
        return true;
      });

      filtered.forEach(p => targetPersonnel.push({ name: p, module: modName }));
    });
    return targetPersonnel;
}

/**
 * Calculates quotas for A and B grades
 */
const calculateQuotas = (totalPeople: number, prevBalance: BalanceData) => {
    const quotaA = totalPeople * 0.3;
    const quotaB = totalPeople * 0.4;

    const availableA_Total = round1(quotaA + prevBalance.a);
    const availableB_Total = round1(quotaB + prevBalance.b);

    const countA = Math.floor(availableA_Total);
    const countB = Math.floor(availableB_Total);

    const nextBalanceA = round1(availableA_Total - countA);
    const nextBalanceB = round1(availableB_Total - countB);

    return {
        availableA_Total,
        availableB_Total,
        countA,
        countB,
        nextBalanceA,
        nextBalanceB
    };
}

/************************************************************
 * 生成 Excel
 ************************************************************/
/**
 * Generates a single Excel file for a task
 */
const generateTaskExcel = async (
    zip: JSZip, 
    key: string, 
    task: LeaderTask, 
    targetPersonnel: { name: string; module: string }[],
    prevBalance: BalanceData
): Promise<{ nextA: number, nextB: number }> => {
    const totalPeople = targetPersonnel.length;
    
    // 1. Calculate Quotas
    const quotas = calculateQuotas(totalPeople, prevBalance);

    // 2. Create Workbook
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('评分表', {
      pageSetup: EXCEL_CONFIG.pageSetup
    });

    // 3. Write Content
    writeExcelTitle(ws, task);
    writeExcelHeader(ws);
    writeExcelData(ws, targetPersonnel);
    writeExcelFooter(ws, totalPeople, quotas.countA, quotas.countB, quotas.nextBalanceA, quotas.nextBalanceB);
    writeHiddenCalculationTable(ws, totalPeople + 5, totalPeople, prevBalance, quotas);

    // 4. Set Column Widths
    ws.getColumn(1).width = EXCEL_CONFIG.colWidths.index;
    ws.getColumn(2).width = EXCEL_CONFIG.colWidths.name;
    ws.getColumn(3).width = EXCEL_CONFIG.colWidths.module;
    ws.getColumn(4).width = EXCEL_CONFIG.colWidths.score;

    // 5. Save
    const buffer = await wb.xlsx.writeBuffer();
    zip.file(`${key}.xlsx`, buffer);
    
    return { nextA: quotas.nextBalanceA, nextB: quotas.nextBalanceB };
}

const writeExcelTitle = (ws: ExcelJS.Worksheet, task: LeaderTask) => {
    const moduleListStr = Array.from(task.modules).join('、');
    const title = `${moduleListStr}考核评分档次汇总表`;
    ws.mergeCells('A1:D1');
    const titleCell = ws.getCell('A1');
    titleCell.value = title;
    titleCell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    titleCell.font = { size: EXCEL_CONFIG.fontSizes.title, bold: true, name: '宋体' };
    titleCell.border = { bottom: { style: 'thin' } }; 
    ws.getRow(1).height = EXCEL_CONFIG.rowHeights.title;
}

const writeExcelHeader = (ws: ExcelJS.Worksheet) => {
    const headers = ['序号', '姓名', '所在模块', '评分档次'];
    ws.getRow(2).values = headers;
    ws.getRow(2).font = { size: EXCEL_CONFIG.fontSizes.header, bold: true, name: '宋体' };
    ws.getRow(2).alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getRow(2).height = 30;
    
    // Borders for header
    ['A', 'B', 'C', 'D'].forEach(col => {
        ws.getCell(`${col}2`).border = {
            top: { style: 'thin' },
            left: { style: 'thin' },
            bottom: { style: 'thin' },
            right: { style: 'thin' }
        };
    });
}

const writeExcelData = (ws: ExcelJS.Worksheet, targetPersonnel: { name: string; module: string }[]) => {
    targetPersonnel.forEach((p, index) => {
        const rowIdx = index + 3;
        const row = ws.getRow(rowIdx);
        row.values = [index + 1, p.name, p.module, ''];
        row.height = 25; // Give some breathing room
        
        // Styling
        row.eachCell({ includeEmpty: true }, (cell) => {
            cell.border = {
                top: { style: 'thin' },
                left: { style: 'thin' },
                bottom: { style: 'thin' },
                right: { style: 'thin' }
            };
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
            cell.font = { size: EXCEL_CONFIG.fontSizes.data, name: '宋体' };
        });
    });
}

const writeExcelFooter = (
    ws: ExcelJS.Worksheet, 
    totalPeople: number, 
    countA: number, 
    countB: number, 
    nextBalanceA: number, 
    nextBalanceB: number
) => {
    const footerRowIdx = totalPeople + 3;
    ws.mergeCells(`A${footerRowIdx}:D${footerRowIdx}`);
    const footerCell = ws.getCell(`A${footerRowIdx}`);
    footerCell.value = `共${totalPeople}人，本次可评定A档人员${countA}人，B档人员${countB}人。\n余留A档指标${nextBalanceA}人，B档指标${nextBalanceB}人于下次使用。`;
    footerCell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'left' };
    footerCell.font = { size: EXCEL_CONFIG.fontSizes.footer, name: '宋体' };
    ws.getRow(footerRowIdx).height = EXCEL_CONFIG.rowHeights.footer;
}

const writeHiddenCalculationTable = (
    ws: ExcelJS.Worksheet, 
    startRow: number,
    totalPeople: number,
    prevBalance: BalanceData,
    quotas: { availableA_Total: number, availableB_Total: number, nextBalanceA: number, nextBalanceB: number }
) => {
    const tableRows = 5; // Header + 4 data rows
    
    // Set heights to 0 to hide
    for(let i = 0; i < tableRows; i++) {
        const r = ws.getRow(startRow + i);
        r.hidden = true;
    }

    // Row 1: Header
    ws.getCell(`A${startRow}`).value = '人数';
    ws.getCell(`B${startRow}`).value = totalPeople;
    ws.getCell(`B${startRow}`).alignment = { horizontal: 'center' };
    ws.getCell(`A${startRow}`).border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    ws.getCell(`B${startRow}`).border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    ws.mergeCells(`B${startRow}:C${startRow}`);


    // Row 2: Headers
    const r2 = startRow + 1;
    ws.getCell(`A${r2}`).value = '指标';
    ws.getCell(`B${r2}`).value = 'A档人数';
    ws.getCell(`C${r2}`).value = 'B档人数';
    ['A', 'B', 'C'].forEach(c => {
        const cell = ws.getCell(`${c}${r2}`);
        cell.alignment = { horizontal: 'center' };
        cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    });

    // Row 3: Prev Balance
    const r3 = startRow + 2;
    ws.getCell(`A${r3}`).value = '上次余留指标';
    ws.getCell(`B${r3}`).value = prevBalance.a;
    ws.getCell(`C${r3}`).value = prevBalance.b;
    ['A', 'B', 'C'].forEach(c => {
         const cell = ws.getCell(`${c}${r3}`);
         cell.alignment = { horizontal: 'right' };
         cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    });

    // Row 4: Current Quota (Sum)
    const r4 = startRow + 3;
    ws.getCell(`A${r4}`).value = '本次指标';
    ws.getCell(`B${r4}`).value = quotas.availableA_Total;
    ws.getCell(`C${r4}`).value = quotas.availableB_Total;
    ['A', 'B', 'C'].forEach(c => {
         const cell = ws.getCell(`${c}${r4}`);
         cell.alignment = { horizontal: 'right' };
         cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    });

    // Row 5: Next Balance
    const r5 = startRow + 4;
    ws.getCell(`A${r5}`).value = '本次余留指标';
    ws.getCell(`B${r5}`).value = quotas.nextBalanceA;
    ws.getCell(`C${r5}`).value = quotas.nextBalanceB;
    ['A', 'B', 'C'].forEach(c => {
         const cell = ws.getCell(`${c}${r5}`);
         cell.alignment = { horizontal: 'right' };
         cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    });
}



/**
 * Generates the balance report excel file
 */
const generateBalanceReport = async (
    zip: JSZip, 
    nextBalances: { role: string, name: string, nextA: number, nextB: number }[],
    log: (msg: string) => void
) => {
    log('正在生成本次指标余留表...');
    const wbBalance = new ExcelJS.Workbook();
    const wsBalance = wbBalance.addWorksheet('指标余留');
    
    wsBalance.columns = [
        { header: '身份', key: 'role', width: 15 },
        { header: '姓名', key: 'name', width: 15 },
        { header: 'A档指标余留', key: 'a', width: 15 },
        { header: 'B档指标余留', key: 'b', width: 15 },
    ];
  
    // Add header style
    wsBalance.getRow(1).font = { bold: true };
    wsBalance.getRow(1).alignment = { horizontal: 'center' };
    
    nextBalances.forEach(item => {
        wsBalance.addRow({
            role: item.role,
            name: item.name,
            a: item.nextA,
            b: item.nextB
        });
    });
  
    const balanceBuffer = await wbBalance.xlsx.writeBuffer();
    zip.file(`本次指标余留表.xlsx`, balanceBuffer);
}


export const processAssessmentFile = async (file: File, log: (msg: string) => void) => {
  log('正在读取文件...');
  const arrayBuffer = await file.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(arrayBuffer);

  const sheet = workbook.getWorksheet('人员情况表') || workbook.getWorksheet(1);
  if (!sheet) throw new Error('未找到"人员情况表"或第一个工作表');

  // 1. Parse Data
  const balanceMap = parseBalanceSheet(workbook, log);
  const modules = parsePersonnelSheet(sheet, log);
  const leaderTasks = identifyLeaderTasks(modules, log);

  // 2. Generate Files
  const zip = new JSZip();
  const nextBalances: { role: string, name: string, nextA: number, nextB: number }[] = [];

  for (const key in leaderTasks) {
    const task = leaderTasks[key];
    log(`正在生成：${key}`);

    const targetPersonnel = filterPersonnelForTask(task, modules);

    if (targetPersonnel.length === 0) {
        log(`警告：${key} 没有需要评分的人员，跳过`);
        continue;
    }

    const prevBalance = balanceMap[key] || { a: 0, b: 0 };
    const { nextA, nextB } = await generateTaskExcel(zip, key, task, targetPersonnel, prevBalance);

    // Save for report
    nextBalances.push({
        role: task.role,
        name: task.name,
        nextA,
        nextB
    });
  }

  // 3. Generate Report and Download
  await generateBalanceReport(zip, nextBalances, log);

  log('正在打包下载...');
  const content = await zip.generateAsync({ type: 'blob' });
  saveAs(content, '考核评分表.zip');
};
