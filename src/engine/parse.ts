import { read, utils, type WorkBook } from '@e965/xlsx';
import { COMPANIES, identifyCompany, type CompanyId } from './companies';
import { cleanStateName, looksLikeGstin } from './gst';

export type DocKind = 'sale' | 'note' | 'b2c' | 'export';

export const KIND_LABEL: Record<DocKind, string> = {
  sale: 'Sale register',
  note: 'Credit note',
  b2c: 'B2C small',
  export: 'Export',
};

/** One voucher line taken from a register. */
export interface Line {
  /** yyyy-mm-dd */
  date: string;
  party: string;
  /** A GSTIN, or '' for an unregistered or export buyer. */
  gstin: string;
  /** GSTIN column text that is neither blank nor a proper GSTIN (kept for the checks). */
  rawGstin: string;
  voucher: string;
  vchType: string;
  taxable: number;
  igst: number;
  cgst: number;
  /** A credit note, debit note or journal that carries no GST at all. */
  untaxedAdjustment: boolean;
  /** Place of supply, when the file states it (B2C files do). */
  state: string | null;
  kind: DocKind;
  row: number;
}

export interface RegisterFile {
  type: 'register';
  id: string;
  path: string;
  company: CompanyId | null;
  conflict?: CompanyId;
  kind: DocKind;
  lines: Line[];
  /** Total row printed in the file; null when there is none. */
  statedTotal: number | null;
  sum: number;
  notes: string[];
  heading: string;
}

/** An earlier party-wise report, used to carry months, party names and sales persons forward. */
export interface EarlierReport {
  type: 'report';
  /** The copy this browser remembers; anything added by hand is trusted more. */
  saved?: boolean;
  id: string;
  path: string;
  rows: {
    gstin: string;
    party: string;
    salesPerson: string;
    state: string;
    region: string;
    cells: { company: CompanyId; month: string; amount: number }[];
  }[];
  /** Empty for a plain party list, or a sheet that does not say its month. */
  months: string[];
  textNumbers: number;
  repeatedRows: number;
  sum: number;
  /** What the report's own Grand Total column adds up to. */
  statedSum: number | null;
}

export interface UnreadFile {
  type: 'unread';
  id: string;
  path: string;
  reason: string;
  emptyFolder?: boolean;
}

export type ParsedFile = RegisterFile | EarlierReport | UnreadFile;

type Cell = string | number | boolean | null | undefined;
type Row = Cell[];

const text = (c: Cell) =>
  c == null ? '' : String(c).replace(/_x000D_/gi, ' ').replace(/\s+/g, ' ').trim();

/** Accepts 1234.5, "4,45,090.90", "(500)", "-500", "500.00 Cr". Anything else is null. */
export function toNumber(c: Cell): number | null {
  if (typeof c === 'number') return Number.isFinite(c) ? c : null;
  let s = text(c).replace(/[,\s₹]/g, '');
  if (!s) return null;
  let sign = 1;
  if (/^\(.*\)$/.test(s)) {
    sign = -1;
    s = s.slice(1, -1);
  }
  s = s.replace(/(Cr|Dr)\.?$/i, '');
  return /^[-+]?(\d+\.?\d*|\.\d+)$/.test(s) ? sign * Number(s) : null;
}

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const pad = (n: number) => String(n).padStart(2, '0');

function ymd(y: number, m: number, d: number): string | null {
  if (y < 100) y += 2000;
  const t = new Date(Date.UTC(y, m - 1, d));
  const real = t.getUTCMonth() === m - 1 && t.getUTCDate() === d;
  return real && y >= 2000 && y < 2100 ? `${y}-${pad(m)}-${pad(d)}` : null;
}

/** Excel serial, "1-Apr-26", "01/04/2026" (day first) or "2026-04-01" -> yyyy-mm-dd. */
export function toDate(c: Cell, date1904 = false): string | null {
  if (typeof c === 'number') {
    if (c < 20000 || c > 80000) return null;
    const t = new Date(Math.round((c + (date1904 ? 1462 : 0) - 25569) * 86400000));
    return ymd(t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate());
  }
  const s = text(c);
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
  if (m) return ymd(+m[1], +m[2], +m[3]);
  m = /^(\d{1,2})[-/. ]([A-Za-z]{3})[A-Za-z]*[-/. ,]+(\d{2,4})$/.exec(s);
  if (m) {
    const mo = MONTHS.indexOf(m[2].toLowerCase());
    return mo < 0 ? null : ymd(+m[3], mo + 1, +m[1]);
  }
  m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/.exec(s);
  return m ? ymd(+m[3], +m[2], +m[1]) : null;
}

/** Month heading of the report: a date cell or "Apr 2025". -> yyyy-mm */
function toMonth(c: Cell, date1904: boolean): string | null {
  const d = toDate(c, date1904);
  if (d) return d.slice(0, 7);
  const m = /^([A-Za-z]{3})[A-Za-z]*[-/' ]*(\d{2,4})$/.exec(text(c));
  if (!m) return null;
  const mo = MONTHS.indexOf(m[1].toLowerCase());
  const y = +m[2] < 100 ? 2000 + +m[2] : +m[2];
  return mo < 0 ? null : `${y}-${pad(mo + 1)}`;
}

export const round2 = (n: number) => {
  const r = Math.round((n + Number.EPSILON * Math.sign(n)) * 100) / 100;
  return r === 0 ? 0 : r;
};

function sheets(wb: WorkBook): Row[][] {
  return wb.SheetNames.map((n) =>
    utils.sheet_to_json<Row>(wb.Sheets[n], { header: 1, raw: true, defval: null, blankrows: true }),
  );
}

/** sheet_to_json starts at the sheet's first used row; this gives real Excel row numbers. */
const firstRow = (wb: WorkBook, i: number) => {
  const ref = wb.Sheets[wb.SheetNames[i]]['!ref'];
  return ref ? utils.decode_range(ref).s.r : 0;
};

// ---------------------------------------------------------------- registers

interface Cols {
  date: number;
  party: number;
  gstin: number;
  vchType: number;
  voucher: number;
  taxable: number;
  igst: number;
  cgst: number;
  sgst: number;
}

/** Columns are found by heading, never by position: the three kinds of file differ. */
function readHeader(row: Row): Cols | null {
  const h = row.map((c) => text(c).toLowerCase());
  const at = (re: RegExp) => h.findIndex((x) => re.test(x));
  const cols: Cols = {
    date: at(/^date$/),
    party: at(/^particulars|^party/),
    gstin: at(/^gstin/),
    vchType: at(/^(vch|voucher) type/),
    voucher: at(/^(invoice|vch|voucher|bill) (no|num)/),
    taxable: at(/^taxable/),
    igst: at(/^integrated|^igst/),
    cgst: at(/^central|^cgst/),
    sgst: at(/^state|^sgst/),
  };
  return cols.date >= 0 && cols.party >= 0 && cols.taxable >= 0 ? cols : null;
}

function kindOf(s: string): DocKind | null {
  if (/credit|debit/i.test(s)) return 'note';
  if (/b2c/i.test(s)) return 'b2c';
  if (/export/i.test(s)) return 'export';
  if (/b2b|sale|invoice/i.test(s)) return 'sale';
  return null;
}

function parseRegister(rows: Row[], offset: number, path: string, date1904: boolean): RegisterFile | null {
  const headerAt = rows.findIndex((r) => readHeader(r));
  if (headerAt < 0) return null;

  const top = rows.slice(0, headerAt).map((r) => r.map(text).filter(Boolean).join(' ')).filter(Boolean);
  const cut = top.findIndex((l) => /voucher register|vouchers of|^gstr/i.test(l));
  const heading = cut < 0 ? top : top.slice(0, cut);
  const { id: company, conflict } = identifyCompany(heading, path);

  const fileName = path.split('/').pop() ?? path;
  let kind: DocKind = kindOf(fileName) ?? 'sale';
  let mainKind: DocKind | null = null;
  let place: string | null = null;
  let cols: Cols | null = null;
  const lines: Line[] = [];
  const notes: string[] = [];
  let stated: number | null = null;
  let flipped = 0;

  rows.forEach((r, i) => {
    const rowNo = i + offset + 1;
    const label = text(r[0]);
    if (/^vouchers of/i.test(label)) {
      kind = kindOf(text(r[1])) ?? kind;
      mainKind ??= kind;
      return;
    }
    if (/^place of supply/i.test(label)) {
      place = cleanStateName(r.slice(1).map(text).join(' '));
      return;
    }
    const header = readHeader(r);
    if (header) {
      cols = header;
      return;
    }
    if (!cols) return;

    const party = text(r[cols.party]);
    const taxable = toNumber(r[cols.taxable]);
    const date = toDate(r[cols.date], date1904);

    if (/^(grand )?total/i.test(party) || /^(grand )?total/i.test(label)) {
      if (taxable != null) stated = (/grand/i.test(party + label) ? 0 : stated ?? 0) + taxable;
      return;
    }
    if (!date && !party && !label) {
      // An unlabelled total typed under the list.
      if (taxable != null) stated = taxable;
      return;
    }
    if (taxable == null) {
      if (text(r[cols.taxable]) === 'Amount' || (!date && !party)) return;
      if (date && party) notes.push(`Row ${rowNo} (${party}) has no taxable amount, so it adds nothing.`);
      return;
    }
    if (!date) {
      notes.push(`Row ${rowNo} (${party || 'no name'}, ${taxable.toFixed(2)}) has no readable date and was left out.`);
      return;
    }

    const vchType = cols.vchType >= 0 ? text(r[cols.vchType]) : '';
    let amount = taxable;
    if (kind === 'note' && /credit/i.test(vchType) && amount > 0) {
      amount = -amount;
      flipped++;
    }
    const rawG = cols.gstin >= 0 ? text(r[cols.gstin]).toUpperCase() : '';
    const tax = (c: number) => toNumber(r[c]) ?? 0;
    const voucher = cols.voucher >= 0 ? text(r[cols.voucher]) : '';
    const adjustment = kind === 'note' || /journal|credit|debit/i.test(vchType) || /^(CN|DN)\b/i.test(voucher);
    const g = rawG.replace(/[^A-Z0-9]/g, '');
    lines.push({
      date,
      party: party || '(no name)',
      gstin: looksLikeGstin(g) ? g : '',
      rawGstin: looksLikeGstin(g) ? '' : rawG,
      voucher,
      vchType,
      taxable: round2(amount),
      igst: tax(cols.igst),
      cgst: tax(cols.cgst),
      untaxedAdjustment: adjustment && !tax(cols.igst) && !tax(cols.cgst) && !tax(cols.sgst),
      state: place,
      kind,
      row: rowNo,
    });
  });

  if (flipped) notes.push(`${flipped} credit note${flipped > 1 ? 's were' : ' was'} written as a plus amount and treated as a minus.`);
  return {
    type: 'register',
    id: path,
    path,
    company,
    conflict,
    kind: mainKind ?? kind,
    lines,
    statedTotal: flipped ? null : stated,
    sum: round2(lines.reduce((s, l) => s + l.taxable, 0)),
    notes,
    heading: heading[0] ?? '',
  };
}

// ---------------------------------------------------------------- earlier report

const squash = (s: string) => s.toUpperCase().replace(/[^A-Z0-9]/g, '');
const companyByHeader = new Map(COMPANIES.map((c) => [squash(c.header), c.id]));

function parseReportSheet(rows: Row[], date1904: boolean) {
  const at = rows.slice(0, 10).findIndex((r) => {
    const h = r.map((c) => text(c).toLowerCase());
    return /^gstin/.test(h[0] ?? '') && h.some((x) => /party name$/.test(x)) && !h.includes('date');
  });
  if (at < 0) return null;
  const head = rows[at];
  const h = head.map((c) => text(c).toLowerCase());
  const col = (re: RegExp) => h.findIndex((x) => re.test(x));
  const cParty = col(/party name$/);
  const cSales = col(/^sales? (team )?person/);
  const cState = col(/^state/);
  const cRegion = col(/^region/);
  const cGrand = col(/^grand total/);

  const amountCols: { c: number; company: CompanyId; month: string }[] = [];
  let month: string | null = null;
  for (let c = 0; c < head.length; c++) {
    month = (at > 0 ? toMonth(rows[at - 1][c], date1904) : null) ?? month;
    const company = companyByHeader.get(squash(text(head[c])));
    if (company && month) amountCols.push({ c, company, month });
  }

  const out: EarlierReport['rows'] = [];
  const seen = new Set<string>();
  let textNumbers = 0;
  let repeatedRows = 0;
  let stated: number | null = null;
  for (const r of rows.slice(at + 1)) {
    const g = text(r[0]);
    const party = text(r[cParty]);
    if ((!g && !party) || /^(grand )?total/i.test(g + party)) continue;
    if (cGrand >= 0 && amountCols.length) stated = (stated ?? 0) + (toNumber(r[cGrand]) ?? 0);
    const fingerprint = JSON.stringify(r.map(text));
    if (seen.has(fingerprint)) {
      repeatedRows++;
      continue;
    }
    seen.add(fingerprint);
    const cells = amountCols.flatMap(({ c, company, month: m }) => {
      const amount = toNumber(r[c]);
      if (amount == null) return [];
      if (typeof r[c] === 'string') textNumbers++;
      return [{ company, month: m, amount: round2(amount) }];
    });
    out.push({
      gstin: looksLikeGstin(g.toUpperCase()) ? g.toUpperCase() : g,
      party,
      salesPerson: cSales >= 0 ? text(r[cSales]) : '',
      state: cState >= 0 ? text(r[cState]) : '',
      region: cRegion >= 0 ? text(r[cRegion]) : '',
      cells,
    });
  }
  return { rows: out, textNumbers, repeatedRows, stated, months: [...new Set(amountCols.map((a) => a.month))] };
}

// ---------------------------------------------------------------- entry point

export function parseWorkbook(path: string, data: Uint8Array): ParsedFile[] {
  let wb: WorkBook;
  try {
    wb = read(data, { type: 'array', cellFormula: false, cellHTML: false, cellText: false });
  } catch (e) {
    const locked = /password|encrypt/i.test(String(e));
    return [{ type: 'unread', id: path, path, reason: locked ? 'The file is password protected. Remove the password and add it again.' : 'This is not a readable Excel file.' }];
  }
  const date1904 = !!wb.Workbook?.WBProps?.date1904;
  const all = sheets(wb);

  const reports = all.map((rows) => parseReportSheet(rows, date1904)).filter((r) => r != null);
  if (reports.length) {
    const rows = reports.flatMap((r) => r.rows);
    const statedParts = reports.map((r) => r.stated).filter((x) => x != null);
    return [{
      type: 'report',
      id: path,
      path,
      rows,
      months: [...new Set(reports.flatMap((r) => r.months))].sort(),
      textNumbers: reports.reduce((s, r) => s + r.textNumbers, 0),
      repeatedRows: reports.reduce((s, r) => s + r.repeatedRows, 0),
      sum: round2(rows.reduce((s, r) => s + r.cells.reduce((t, c) => t + c.amount, 0), 0)),
      statedSum: statedParts.length ? round2(statedParts.reduce((a, b) => a + b, 0)) : null,
    }];
  }

  const registers = all
    .map((rows, i) => {
      const f = parseRegister(rows, firstRow(wb, i), path, date1904);
      return f && { ...f, id: `${path} [${wb.SheetNames[i]}]` };
    })
    .filter((f) => f != null);
  if (registers.length === 1) return [{ ...registers[0], id: path }];
  if (registers.length) return registers;
  const summary = all.some((rows) => rows.slice(0, 5).some((r) => /^(companies name|state wise)$/i.test(text(r[0]))));
  if (summary) {
    return [{ type: 'unread', id: path, path, reason: 'This is a Month Wise or State Wise report. It holds totals only, so nothing can be built from it. To carry earlier months over, add the Party Wise report.' }];
  }
  return [{ type: 'unread', id: path, path, reason: 'No register found. A register needs Date, Particulars and Taxable columns.' }];
}
