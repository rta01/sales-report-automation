import { utils, write } from '@e965/xlsx';
import ExcelJS from 'exceljs';
import { zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { COMPANIES, GROUP_PARTIES, identifyCompany } from '../src/engine/companies';
import { toExcel } from '../src/engine/excel';
import { cleanStateName, gstinCheckDigitOk, regionOf, stateFromCode } from '../src/engine/gst';
import { loadFiles, type Loaded } from '../src/engine/load';
import { toDate, toNumber } from '../src/engine/parse';
import { buildReport } from '../src/engine/report';

// All buyers and amounts below are invented.
const CHARS = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ';
const gstin = (first14: string) => [...CHARS].map((c) => first14 + c).find(gstinCheckDigitOk)!;
const DELHI = gstin('07ABCDE1234F1Z');
const KERALA = gstin('32ABCDE1234F1Z');
const MARKETING = '07AACCC4849C2ZU';

type Cells = (string | number | null)[];
const book = (rows: Cells[]) => {
  const wb = utils.book_new();
  utils.book_append_sheet(wb, utils.aoa_to_sheet(rows), 'GSTR-1  -  Voucher Register');
  return new Uint8Array(write(wb, { type: 'array', bookType: 'xlsx' }));
};
const day = (d: number) => 46112 + d; // Excel serial: day(1) = 1 Apr 2026
const heading = (company: string, of: string): Cells[] => [[company], ['Some road, some town'], ['GSTR-1  -  Voucher Register'], ['1-Apr-26 to 30-Apr-26'], ['Vouchers of :', of]];

const saleRows = (company: string, lines: Cells[], total = true): Cells[] => [
  ...heading(company, 'B2B Invoices - 4A, 4B, 4C, 6B, 6C'),
  ['Date', 'Particulars', 'GSTIN/UIN', 'Invoice No.', 'Taxable', 'Integrated Tax', 'Central Tax', 'State Tax', 'Cess Amount', 'Invoice Amount'],
  ['', '', '', '', 'Amount', 'Amount', 'Amount', 'Amount', '', ''],
  ...lines,
  ...(total ? [[null, 'Grand Total', '', '', lines.reduce((s, l) => s + (l[4] as number), 0)] as Cells] : []),
];
const noteRows = (company: string, lines: Cells[]): Cells[] => [
  ...heading(company, 'Credit/Debit Notes(Registered) - 9B'),
  ['Date', 'Particulars', 'GSTIN/UIN', 'Vch Type', 'Vch No.', 'Taxable', 'Integrated Tax', 'Central Tax', 'State Tax'],
  ...lines,
];
const b2cRows = (company: string, state: string, lines: Cells[]): Cells[] => [
  ...heading(company, 'B2C(Small) Invoices - 7'),
  ['Place of Supply :', state],
  ['GST Rate :', '18 %'],
  ['Date', 'Particulars', 'Vch Type', 'Vch No.', 'Taxable', 'Integrated Tax', 'Central Tax', 'State Tax'],
  ...lines,
];

const INTL = 'COLUMBUS INTERNATIONAL SHOES PVT.LTD';
const load = (files: Record<string, Uint8Array>, existing: Loaded[] = []) =>
  loadFiles(Object.entries(files).map(([path, data]) => ({ path, data })), existing, async () => new ArrayBuffer(0));
const reportOf = async (files: Record<string, Uint8Array>) => buildReport((await load(files)).added.map((a) => a.parsed));
const titles = (r: ReturnType<typeof buildReport>) => r.issues.map((i) => i.title).join(' | ');

const SALES: Cells[] = [
  [day(1), 'Alpha Traders', DELHI, '1', 1000.1, 50, null, null],
  [day(2), 'Alpha Traders', DELHI, '2', 2000.2, 100, null, null],
  [day(3), 'Columbus Marketing', MARKETING, '3', 500, 25, null, null],
  [day(4), 'Beta Stores', KERALA, '4', 300, 15, null, null],
];

describe('reading values', () => {
  it('reads numbers however they are written', () => {
    expect(toNumber('4,45,090.90')).toBe(445090.9);
    expect(toNumber('(500.00)')).toBe(-500);
    expect(toNumber('-78,553.00')).toBe(-78553);
    expect(toNumber('Amount')).toBeNull();
  });
  it('reads dates day first', () => {
    expect(toDate(day(1))).toBe('2026-04-01');
    expect(toDate('30-Apr-26')).toBe('2026-04-30');
    expect(toDate('05/04/2026')).toBe('2026-04-05');
    expect(toDate('31/02/2026')).toBeNull();
  });
});

describe('GST', () => {
  it('knows state and region, and catches a mistyped GSTIN', () => {
    expect(stateFromCode('01')).toBe('Jammu And Kashmir');
    expect(regionOf('Chhattisgarh')).toBe('Central');
    expect(cleanStateName('Jammu & Kashmir')).toBe('Jammu And Kashmir');
    for (const p of GROUP_PARTIES) expect(gstinCheckDigitOk(p.gstin)).toBe(true);
    for (const c of COMPANIES) expect(gstinCheckDigitOk(c.gstin)).toBe(true);
    expect(gstinCheckDigitOk('07AACCC4848C2ZU')).toBe(false);
  });
});

describe('which company', () => {
  it.each([
    [['Columbus Premier Shoes Pvt Ltd', 'Baddi, Distt. Solan (H.P.)'], '', 'prem-baddi'],
    [['COLUMBUS PREMIER SHOES PVT.LTD.(UNIT-2', 'Bahadurgarh (HR)'], '', 'prem-bhd'],
    [['COLUMBUS MARKETING PVT.LTD.', 'H-26 Udyog Nagar'], '', 'mktg'],
    [['Galaxy Sports Shoe Company Pvt.Ltd. (H-49)'], '', 'gss-h49'],
    [['Galaxy Footwear Pvt.Ltd.'], 'galaxy Footwear Pvt Ltd  J -37/Sale.xls', 'gfw-j37'],
    [['Hallelu Global Distribution Pvt Limited  (on Line)'], '', 'hgd-online'],
    [['Hallelu Global Distribution Pvt Limited'], 'Hallelu Global Pvt Ltd/Sale.xls', 'hgd'],
    [['V.B.MINERALS & RESINS PVT.LTD.'], '', 'vb'],
  ])('%s %s', (lines, path, id) => expect(identifyCompany(lines, path).id).toBe(id));
});

describe('report', () => {
  it('adds up per party, sets group, state and region, group first', async () => {
    const r = await reportOf({ 'a/Sale.xlsx': book(saleRows(INTL, SALES)) });
    expect(r.total).toBe(3800.3);
    expect(r.groupTotal).toBe(500);
    expect(r.files[0].totalMatches).toBe(true);
    const alpha = r.parties.find((p) => p.gstin === DELHI)!;
    expect(alpha).toMatchObject({ name: 'ALPHA TRADERS', state: 'Delhi', region: 'North', group: 'Others Group', salesPerson: '' });
    expect(alpha.amounts['2026-04'].intl).toBe(3000.3);
    expect(r.parties.find((p) => p.gstin === KERALA)).toMatchObject({ state: 'Kerala', region: 'South' });
    expect(r.parties.slice(0, GROUP_PARTIES.length).every((p) => p.group === 'Columbus Group')).toBe(true);
    expect(r.years[0].label).toBe('FY 2026 - 27');
  });

  it('counts credit notes and B2C once when they are also pasted into the register', async () => {
    const pasted = saleRows(INTL, [
      ...SALES,
      [day(9), 'Walk In', 'TAX INVOICE', '7_x000D_\n', 90, null, 8.1, 8.1],
      [day(8), 'Alpha Traders', DELHI, 'CN/1', -100, -5, null, null],
    ]);
    const files = {
      'a/Credit.xlsx': book(noteRows(INTL, [[day(8), 'Alpha Traders', DELHI, 'Credit Note', 'CN/1', -100, -5]])),
      'a/B2c.xlsx': book(b2cRows(INTL, 'Punjab', [[day(9), 'Walk In', 'TAX INVOICE', '7', 90, null, 8.1, 8.1]])),
    };
    const together = await reportOf({ ...files, 'a/Sale.xlsx': book(pasted) });
    const separate = await reportOf({ ...files, 'a/Sale.xlsx': book(saleRows(INTL, SALES)) });
    expect(together.total).toBe(3790.3);
    expect(separate.total).toBe(3790.3);
    expect(together.parties.find((p) => p.name === 'WALK IN')).toMatchObject({ gstin: 'Un - Registered', state: 'Punjab' });
  });

  it('keeps two equal lines of one bill, and does not confuse a credit note with an invoice of the same number', async () => {
    const twice = [SALES[0], SALES[0]];
    const r = await reportOf({
      'a/Sale.xlsx': book(saleRows(INTL, twice)),
      'a/Credit.xlsx': book(noteRows(INTL, [[day(1), 'Alpha Traders', DELHI, 'Credit Note', '1', -200, -10]])),
    });
    expect(r.total).toBe(1800.2);
  });

  it('ignores the same file added again', async () => {
    const data = book(saleRows(INTL, SALES));
    const first = await load({ 'a/Sale.xlsx': data });
    const second = await load({ 'copy/Sale.xlsx': data }, first.added);
    expect(second).toMatchObject({ added: [], repeats: 1 });
  });

  it('reads a zip with folders', async () => {
    const zip = zipSync({ [`${INTL}/Sale.xlsx`]: book(saleRows(INTL, SALES)), 'x/~$Sale.xlsx': new Uint8Array(3) });
    expect((await reportOf({ 'all.zip': zip })).total).toBe(3800.3);
  });

  it('raises the problems a person must act on', async () => {
    const wrongTotal = saleRows(INTL, SALES, false);
    wrongTotal.push([null, 'Grand Total', '', '', 1]);
    expect(titles(await reportOf({ 'a/Sale.xlsx': book(wrongTotal) }))).toContain('Total does not match');
    expect(titles(await reportOf({ 'Sale.xlsx': book(saleRows('UNKNOWN TRADERS', SALES)) }))).toContain('Which company is');
    expect(titles(await reportOf({ 'a/Credit.xlsx': book(noteRows(INTL, [[day(1), 'A', DELHI, 'Credit Note', '1', -5, -0.25]])) }))).toContain('Sale register missing');
    const bad = DELHI.slice(0, 14) + (DELHI[14] === 'A' ? 'B' : 'A');
    expect(titles(await reportOf({ 'a/Sale.xlsx': book(saleRows(INTL, [[day(1), 'A', bad, '1', 10, 1]])) }))).toContain('GSTIN looks mistyped');
    const revised: Cells[] = [[day(1), 'Alpha Traders', DELHI, '1', 1100, 55]];
    expect(titles(await reportOf({ 'a/Sale.xlsx': book(saleRows(INTL, SALES)), 'b/Sale.xlsx': book(saleRows(INTL, revised)) }))).toContain('Same voucher, two different amounts');
  });
});

describe('party list', () => {
  const partyList = () => book([
    ['GSTIN ', 'Origional Party Name ', 'Sale Team Person', 'State', 'Group', 'Region', 'Columbus International Pvt Ltd'],
    [MARKETING, 'COLUMBUS MARKETING PVT LTD', 'GROUP', 'Delhi', 'Columbus Group', 'North', null],
    [KERALA, 'BETA STORES (KOCHI)', 'RAVI', 'Kerala', 'Others Group', 'South', '9,999.00'],
    [gstin('08ABCDE1234F1Z'), 'NO SALES TRADERS', 'RAVI', 'Rajasthan', 'Others Group', 'North', null],
    ['UN - REGISTERED', 'WALK IN CUSTOMER & CASH', 'ANIL', 'Haryana', 'Others Group', 'North', null],
  ]);
  const sales = () => book(saleRows(INTL, [
    ...SALES,
    [day(5), 'Walk In', 'TAX INVOICE', '5', 40, null, 3.6, 3.6],
    [day(6), 'Walk In Customer', 'TAX INVOICE', '6', 60, null, 5.4, 5.4],
  ]));

  it('lists every party in list order with its sales person; new ones come last', async () => {
    const r = await reportOf({ 'a/Sale.xlsx': sales(), 'list.xlsx': partyList() });
    expect(r.years[0].parties.map((p) => [p.name, p.salesPerson])).toEqual([
      ['COLUMBUS MARKETING PVT LTD', 'GROUP'],
      ['BETA STORES (KOCHI)', 'RAVI'],
      ['NO SALES TRADERS', 'RAVI'],
      ['WALK IN CUSTOMER & CASH', 'ANIL'],
      ['ALPHA TRADERS', ''],
      ['WALK IN', ''],
    ]);
    expect(r.total).toBe(3900.3);
    expect(titles(r)).toContain('New parties, not in your list');
  });
  it('can hide the parties without sales', async () => {
    const { added } = await load({ 'a/Sale.xlsx': sales(), 'list.xlsx': partyList() });
    const r = buildReport(added.map((a) => a.parsed), { listAll: false });
    expect(r.years[0].parties.some((p) => p.name === 'NO SALES TRADERS')).toBe(false);
  });
});

it('leaves out notes and journals without GST unless asked', async () => {
  const { added } = await load({
    'a/Sale.xlsx': book(saleRows(INTL, [...SALES, [day(3), 'Alpha Traders', DELHI, 'DN/1', 700, 0, 0, null]])),
    'a/Credit.xlsx': book(noteRows(INTL, [[day(1), 'Alpha Traders', DELHI, 'Journal', '1', -900], [day(8), 'Alpha Traders', DELHI, 'Credit Note', 'CN/1', -100, -5]])),
  });
  const parsed = added.map((a) => a.parsed);
  expect(buildReport(parsed).total).toBe(3700.3);
  expect(buildReport(parsed, { countUntaxed: true }).total).toBe(3500.3);
});

it('points out an empty company folder in a zip', async () => {
  const zip = zipSync({ 'Galaxy Footwear J -37/': new Uint8Array(0), [`${INTL}/Sale.xlsx`]: book(saleRows(INTL, SALES)) });
  const r = await reportOf({ 'all.zip': zip });
  expect(titles(r)).toContain('Empty folder: Galaxy Footwear J -37');
});

describe('Excel file', () => {
  const april = () => load({ 'a/Sale.xlsx': book(saleRows(INTL, SALES)) });

  it('has the report layout, live totals and no loss', async () => {
    const r = buildReport((await april()).added.map((a) => a.parsed));
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await toExcel(r, { allMonths: true, fillSalesPerson: false, workings: true }));
    const ws = wb.worksheets[0];
    expect(ws.name).toBe('FY 2026 - 27');
    expect(ws.getCell('G2').value).toBe('Columbus International Pvt Ltd');
    expect(ws.getCell('GQ2').value).toBe('Grand Total');
    expect(ws.getCell('GQ3').value).toMatchObject({ formula: 'SUM(G3:GP3)' });
    let sum = 0;
    for (let i = 3; i <= ws.rowCount; i++) sum += (ws.getCell(i, 199).value as { result?: number }).result ?? 0;
    expect(sum).toBeCloseTo(r.total, 2);
  });

  it('can be added back as the earlier report; text amounts are repaired, new registers win', async () => {
    const first = buildReport((await april()).added.map((a) => a.parsed));
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await toExcel(first, { allMonths: false, fillSalesPerson: false, workings: false }));
    const ws = wb.worksheets[0];
    const rowOf = (g: string) => Array.from({ length: ws.rowCount }, (_, i) => i + 1).find((i) => ws.getCell(i, 1).value === g)!;
    ws.getCell(rowOf(DELHI), 7).value = '3,000.30';
    ws.getCell(rowOf(DELHI), 3).value = 'Someone';
    const earlier = new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);

    const alone = await reportOf({ 'old.xlsx': earlier });
    expect(alone.total).toBe(3800.3);
    expect(titles(alone)).toContain('Corrected while reading');

    const withNew = await reportOf({ 'old.xlsx': earlier, 'a/Sale.xlsx': book(saleRows(INTL, SALES)) });
    expect(withNew.total).toBe(3800.3);
    expect(withNew.parties.find((p) => p.gstin === DELHI)!.salesPerson).toBe('Someone');
  });
});
