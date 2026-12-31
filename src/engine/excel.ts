import type { Border, Borders, Cell, Fill, Workbook, Worksheet } from 'exceljs';
import { COMPANIES, companyById } from './companies';
import { KIND_LABEL, round2 } from './parse';
import { fyMonths, monthLabel, type Party, type Report } from './report';
import { monthWise, stateWise, yearMonths, type ReportKind, type Split } from './summaries';

export interface ExcelOptions {
  /** Show all 12 months of the year, or only the months that have figures. */
  allMonths: boolean;
  /** Leave "Sale Team Person" blank, or fill it from the earlier report. */
  fillSalesPerson: boolean;
  /** Add the Company Summary, Vouchers and Checks sheets. */
  workings: boolean;
}

const CREAM: Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF2CB' } };
const YELLOW: Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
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
      if (p.isNew) cell.fill = YELLOW;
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

// ---------------------------------------------------------------- month wise and state wise

const GREEN_HEAD: Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF38761D' } };
const box = (style: Border['style']): Partial<Borders> => {
  const side = { style, color: { argb: 'FF000000' } };
  return { top: side, left: side, bottom: side, right: side };
};
const HAIR = box('hair');
const CENTRE = { horizontal: 'center' as const, vertical: 'middle' as const };

function heading(cell: Cell, font: string, top: boolean) {
  cell.fill = top ? GREEN_HEAD : YELLOW;
  cell.font = { name: font, size: 11, bold: true, color: { argb: top ? 'FFFFFFFF' : 'FF000000' } };
  cell.alignment = { ...CENTRE, wrapText: true };
  cell.border = BOX;
}

function amount(cell: Cell, value: number | undefined, font: string, border: Partial<Borders>) {
  if (value != null) cell.value = value;
  figure(cell, font, border);
}

/** A live formula, so the totals follow when somebody corrects an amount by hand. */
function total(cell: Cell, formula: string, result: number, font: string, border: Partial<Borders>) {
  cell.value = { formula, result: round2(result) };
  figure(cell, font, border);
}

function figure(cell: Cell, font: string, border: Partial<Borders>) {
  cell.numFmt = NUM;
  cell.font = { name: font, size: 10 };
  cell.alignment = CENTRE;
  cell.border = border;
}

/** "B3+E3+H3…": the same column of every month block. */
const everyNth = (first: number, step: number, count: number, row: number) =>
  Array.from({ length: count }, (_, i) => `${colName(first + i * step)}${row}`).join('+');

const both = (s: Split) => round2((s.group ?? 0) + (s.others ?? 0));

/** Same layout as the existing Month Wise Sales workbook. */
function monthWiseSheet(ws: Worksheet, year: Report['years'][number]) {
  const months = yearMonths(year);
  const end = 2 + months.length * 3;
  ws.getColumn(1).width = 41;
  for (let c = 2; c <= end + 2; c++) ws.getColumn(c).width = 16.44;
  ws.getRow(1).height = 23.25;
  ws.getRow(2).height = 27.6;
  for (let c = 1; c <= end + 2; c++) {
    heading(ws.getCell(1, c), 'Cambria', true);
    heading(ws.getCell(2, c), 'Cambria', false);
  }
  ws.getCell('A1').value = 'Companies Name';
  ws.getCell('A2').value = 'Group';
  months.forEach((m, i) => {
    const c = 2 + i * 3;
    ws.getCell(1, c).value = monthDate(m);
    ws.getCell(1, c).numFmt = 'mmm\\-yy';
    ws.mergeCells(1, c, 1, c + 2);
    ['Columbus Group', 'Others Group', 'Total'].forEach((h, j) => (ws.getCell(2, c + j).value = h));
  });
  ['Columbus Group', 'Others Group', 'Total Sales'].forEach((h, j) => (ws.getCell(1, end + j).value = h));
  ['Columbus Group Total', 'Others Group Total', 'Total Sales'].forEach((h, j) => (ws.getCell(2, end + j).value = h));

  monthWise(year).forEach((row, i) => {
    const r = i + 3;
    ws.getRow(r).height = 18.75;
    const name = ws.getCell(r, 1);
    name.value = row.name;
    name.font = { name: 'Cambria', size: 10 };
    name.alignment = { vertical: 'middle' };
    name.border = HAIR;
    months.forEach((m, k) => {
      const c = 2 + k * 3;
      const s = row.cells[m];
      amount(ws.getCell(r, c), s?.group, 'Calibri', HAIR);
      amount(ws.getCell(r, c + 1), s?.others, 'Calibri', HAIR);
      if (s) total(ws.getCell(r, c + 2), `${colName(c)}${r}+${colName(c + 1)}${r}`, both(s), 'Calibri', HAIR);
      else amount(ws.getCell(r, c + 2), undefined, 'Calibri', HAIR);
    });
    total(ws.getCell(r, end), everyNth(2, 3, months.length, r), row.total.group, 'Calibri', HAIR);
    total(ws.getCell(r, end + 1), everyNth(3, 3, months.length, r), row.total.others, 'Calibri', HAIR);
    total(ws.getCell(r, end + 2), `${colName(end)}${r}+${colName(end + 1)}${r}`, both(row.total), 'Calibri', HAIR);
  });
  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 2, topLeftCell: 'B3', activeCell: 'B3' }];
}

/** Same layout as the existing State Wise Sales workbook. */
function stateWiseSheet(ws: Worksheet, year: Report['years'][number]) {
  const FONT = 'Times New Roman';
  const months = yearMonths(year);
  const end = 4 + months.length * 2;
  const rows = stateWise(year);
  // Wide enough for the longest state name, which is also longer than in the old workbook.
  ws.getColumn(1).width = Math.max(18, ...rows.map((r) => r.state.length + 2));
  ws.getColumn(2).width = 15.33;
  ws.getColumn(3).width = 15.22;
  for (let c = 4; c <= end + 1; c++) ws.getColumn(c).width = 15.78;
  for (let r = 1; r <= rows.length + 2; r++) ws.getRow(r).height = 21.75;
  for (let c = 1; c <= end + 1; c++) {
    heading(ws.getCell(1, c), FONT, true);
    heading(ws.getCell(2, c), FONT, false);
  }
  ws.mergeCells(1, 1, 1, 3);
  ['State Wise', 'Region Wise', 'Sales Category'].forEach((h, j) => (ws.getCell(2, j + 1).value = h));
  months.forEach((m, i) => {
    const c = 4 + i * 2;
    ws.getCell(1, c).value = monthDate(m);
    ws.getCell(1, c).numFmt = 'mmm\\ yyyy';
  });
  ws.getCell(1, end).value = 'Grand Total';
  for (let c = 4; c <= end; c += 2) {
    ws.mergeCells(1, c, 1, c + 1);
    ws.getCell(2, c).value = 'Columbus Group';
    ws.getCell(2, c + 1).value = 'Other Group';
  }

  rows.forEach((row, i) => {
    const r = i + 3;
    [row.state, row.region || null, row.category].forEach((v, j) => {
      const cell = ws.getCell(r, j + 1);
      cell.value = v;
      cell.font = { name: FONT, size: 10 };
      cell.alignment = j ? CENTRE : { vertical: 'middle' };
      cell.border = BOX;
    });
    months.forEach((m, k) => {
      amount(ws.getCell(r, 4 + k * 2), row.cells[m]?.group, FONT, BOX);
      amount(ws.getCell(r, 5 + k * 2), row.cells[m]?.others, FONT, BOX);
    });
    total(ws.getCell(r, end), everyNth(4, 2, months.length, r), row.total.group, FONT, BOX);
    total(ws.getCell(r, end + 1), everyNth(5, 2, months.length, r), row.total.others, FONT, BOX);
  });
  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 2, topLeftCell: 'B3', activeCell: 'B3' }];
}

const FILE_NAME: Record<ReportKind, string> = {
  party: 'Columbus Party Wise Sales',
  month: 'Columbus Month Wise Sales',
  state: 'Columbus State Wise Sales',
};
export const excelName = (report: Report, kind: ReportKind) =>
  `${FILE_NAME[kind]} ${monthLabel(report.months[report.months.length - 1])}.xlsx`;

export function fillWorkbook(wb: Workbook, report: Report, o: ExcelOptions, kind: ReportKind) {
  // The newest year is the one people open the file for.
  for (const y of [...report.years].reverse()) {
    const ws = wb.addWorksheet(y.label);
    if (kind === 'month') monthWiseSheet(ws, y);
    else if (kind === 'state') stateWiseSheet(ws, y);
    else reportSheet(ws, o.allMonths ? fyMonths(+y.label.slice(3, 7)) : y.months, y.parties, o);
  }
  if (kind === 'party' && o.workings) {
    summarySheet(wb.addWorksheet('Company Summary'), report);
    if (report.lines.length) vouchersSheet(wb.addWorksheet('Vouchers'), report);
    checksSheet(wb.addWorksheet('Checks'), report);
  }
}

export async function toExcel(report: Report, o: ExcelOptions, kind: ReportKind = 'party'): Promise<ArrayBuffer> {
  const { default: ExcelJS } = await import('exceljs');
  const wb = new ExcelJS.Workbook();
  wb.calcProperties.fullCalcOnLoad = true;
  fillWorkbook(wb, report, o, kind);
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}
