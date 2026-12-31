import type { Borders, Fill, Workbook, Worksheet } from 'exceljs';
import { COMPANIES, companyById } from './companies';
import { KIND_LABEL, round2 } from './parse';
import { fyMonths, monthLabel, type Party, type Report } from './report';

export interface ExcelOptions {
  /** Show all 12 months of the year, or only the months that have figures. */
  allMonths: boolean;
  /** Leave "Sale Team Person" blank, or fill it from the earlier report. */
  fillSalesPerson: boolean;
  /** Add the Company Summary, Vouchers and Checks sheets. */
  workings: boolean;
}

const CREAM: Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF2CB' } };
const thin = { style: 'thin' as const, color: { argb: 'FF000000' } };
const BOX: Partial<Borders> = { top: thin, left: thin, bottom: thin, right: thin };
const NUM = '#,##0.00';

/** 1 -> A, 27 -> AA */
export function colName(n: number): string {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

const monthDate = (m: string) => new Date(Date.UTC(+m.slice(0, 4), +m.slice(5) - 1, 1));

/** The report sheet: same columns, order and look as the existing Party Wise Sales workbook. */
function reportSheet(ws: Worksheet, months: string[], parties: Party[], o: ExcelOptions) {
  const FIXED = ['GSTIN', 'Party Name', 'Sale Team Person', 'State', 'Group', 'Region'];
  const lastAmount = 6 + months.length * COMPANIES.length;
  const grand = lastAmount + 1;

  ws.getRow(1).height = 44.25;
  ws.getRow(2).height = 78;
  [20.8, 51.3, 22, 22, 20, 19.4].forEach((w, i) => (ws.getColumn(i + 1).width = w));
  for (let c = 7; c <= lastAmount; c++) ws.getColumn(c).width = 16;
  ws.getColumn(grand).width = 18;

  for (let c = 1; c <= grand; c++) {
    for (const r of [1, 2]) {
      const cell = ws.getCell(r, c);
      cell.fill = CREAM;
      cell.border = BOX;
      cell.font = { name: 'Cambria', size: 11, bold: r === 2 };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
  }
  FIXED.forEach((h, i) => (ws.getCell(2, i + 1).value = h));
  ws.mergeCells(1, 1, 1, 6);
  months.forEach((m, i) => {
    const start = 7 + i * COMPANIES.length;
    ws.getCell(1, start).value = monthDate(m);
    ws.getCell(1, start).numFmt = 'mmm\\ yyyy';
    ws.mergeCells(1, start, 1, start + COMPANIES.length - 1);
    COMPANIES.forEach((c, j) => (ws.getCell(2, start + j).value = c.header));
  });
  ws.getCell(2, grand).value = 'Grand Total';

  parties.forEach((p, i) => {
    const r = i + 3;
    const row = ws.getRow(r);
    row.height = 24;
    const sales = o.fillSalesPerson ? p.salesPerson : '';
    [p.gstin, p.name, sales || null, p.state || null, p.group, p.region || null].forEach((v, c) => {
      const cell = row.getCell(c + 1);
      cell.value = v;
      cell.alignment = { horizontal: c === 1 ? 'left' : 'center', vertical: 'middle' };
    });
    let sum = 0;
    months.forEach((m, mi) =>
      COMPANIES.forEach((c, ci) => {
        const v = p.amounts[m]?.[c.id];
        const cell = row.getCell(7 + mi * COMPANIES.length + ci);
        if (v) {
          cell.value = v;
          sum += v;
        }
        cell.numFmt = NUM;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      }),
    );
    const g = row.getCell(grand);
    g.value = { formula: `SUM(G${r}:${colName(lastAmount)}${r})`, result: round2(sum) };
    g.numFmt = NUM;
    g.alignment = { horizontal: 'center', vertical: 'middle' };
    for (let c = 1; c <= grand; c++) {
      row.getCell(c).border = BOX;
      row.getCell(c).font = { name: 'Calibri', size: 11, bold: c === grand };
    }
  });

  ws.views = [{ state: 'frozen', xSplit: 2, ySplit: 2, topLeftCell: 'C3', activeCell: 'C3', zoomScale: 85 }];
  ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: parties.length + 2, column: grand } };
}

function tableHead(ws: Worksheet, heads: string[], widths: number[]) {
  const row = ws.getRow(1);
  row.height = 26;
  heads.forEach((h, i) => {
    const c = row.getCell(i + 1);
    c.value = h;
    c.fill = CREAM;
    c.border = BOX;
    c.font = { name: 'Cambria', size: 11, bold: true };
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getColumn(i + 1).width = widths[i];
  });
}

function summarySheet(ws: Worksheet, report: Report) {
  const heads = ['Selling company', ...report.months.map(monthLabel), 'Total'];
  tableHead(ws, heads, [46, ...report.months.map(() => 18), 20]);
  const last = colName(report.months.length + 1);
  COMPANIES.forEach((c, i) => {
    const row = ws.getRow(i + 2);
    row.getCell(1).value = c.header.replace(/\s+/g, ' ');
    let sum = 0;
    report.months.forEach((m, j) => {
      const v = round2(report.parties.reduce((s, p) => s + (p.amounts[m]?.[c.id] ?? 0), 0));
      sum += v;
      row.getCell(j + 2).value = v;
    });
    row.getCell(heads.length).value = { formula: `SUM(B${i + 2}:${last}${i + 2})`, result: round2(sum) };
  });
  const end = COMPANIES.length + 2;
  const total = ws.getRow(end);
  total.getCell(1).value = 'Total';
  for (let c = 2; c <= heads.length; c++) {
    const m = report.months[c - 2];
    const v = m ? report.parties.reduce((s, p) => s + Object.values(p.amounts[m] ?? {}).reduce((a, b) => a + b, 0), 0) : report.total;
    total.getCell(c).value = { formula: `SUM(${colName(c)}2:${colName(c)}${end - 1})`, result: round2(v) };
  }
  for (let r = 2; r <= end; r++) {
    for (let c = 1; c <= heads.length; c++) {
      const cell = ws.getCell(r, c);
      cell.border = BOX;
      cell.font = { name: 'Calibri', size: 11, bold: r === end || c === heads.length };
      if (c > 1) cell.numFmt = NUM;
    }
  }
  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 1 }];
}

function vouchersSheet(ws: Worksheet, report: Report) {
  tableHead(
    ws,
    ['Date', 'Selling company', 'Type', 'Voucher no.', 'Party as written', 'GSTIN', 'State', 'Taxable', 'Counted', 'File', 'Row', 'Why not counted'],
    [12, 42, 14, 20, 48, 20, 20, 16, 10, 60, 8, 60],
  );
  for (const l of report.lines) {
    const row = ws.addRow([
      new Date(`${l.date}T00:00:00Z`),
      companyById.get(l.company)!.header.replace(/\s+/g, ' '),
      KIND_LABEL[l.kind],
      l.voucher,
      l.party,
      l.gstin || (l.kind === 'export' ? 'Sales Export' : 'Un - Registered'),
      l.stateUsed,
      l.taxable,
      l.duplicateOf || l.leftOut ? 'No' : 'Yes',
      l.file,
      l.row,
      l.duplicateOf ? `Already in ${l.duplicateOf}` : l.leftOut ?? null,
    ]);
    row.getCell(1).numFmt = 'dd-mmm-yy';
    row.getCell(8).numFmt = NUM;
  }
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: report.lines.length + 1, column: 12 } };
}

function checksSheet(ws: Worksheet, report: Report) {
  tableHead(ws, ['Level', 'What', 'Detail'], [14, 60, 130]);
  const label = { fix: 'Needs action', check: 'Please check', info: 'For information' };
  for (const i of report.issues) {
    const row = ws.addRow([label[i.level], i.title, i.detail]);
    row.alignment = { vertical: 'top', wrapText: true };
  }
  if (!report.issues.length) ws.addRow(['', 'No open points', 'Every file was read and every total matched.']);
}

export function fillWorkbook(wb: Workbook, report: Report, o: ExcelOptions) {
  // The newest year is the one people open the file for.
  for (const y of [...report.years].reverse()) {
    const start = +y.label.slice(3, 7);
    reportSheet(wb.addWorksheet(y.label), o.allMonths ? fyMonths(start) : y.months, y.parties, o);
  }
  if (o.workings) {
    summarySheet(wb.addWorksheet('Company Summary'), report);
    if (report.lines.length) vouchersSheet(wb.addWorksheet('Vouchers'), report);
    checksSheet(wb.addWorksheet('Checks'), report);
  }
}

export async function toExcel(report: Report, o: ExcelOptions): Promise<ArrayBuffer> {
  const { default: ExcelJS } = await import('exceljs');
  const wb = new ExcelJS.Workbook();
  wb.calcProperties.fullCalcOnLoad = true;
  fillWorkbook(wb, report, o);
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}
