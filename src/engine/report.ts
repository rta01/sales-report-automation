import { COMPANIES, GROUP_GSTINS, GROUP_PARTIES, companyById, type CompanyId } from './companies';
import { gstinCheckDigitOk, looksLikeGstin, regionOf, stateFromCode } from './gst';
import { KIND_LABEL, round2, type DocKind, type EarlierReport, type Line, type ParsedFile, type RegisterFile } from './parse';

export interface Party {
  key: string;
  /** What the GSTIN column shows: a GSTIN, "Un - Registered" or "Sales Export". */
  gstin: string;
  name: string;
  salesPerson: string;
  state: string;
  group: 'Columbus Group' | 'Others Group';
  region: string;
  /** amounts[month][company] */
  amounts: Record<string, Partial<Record<CompanyId, number>>>;
}

export interface CountedLine extends Line {
  company: CompanyId;
  file: string;
  /** Path of the file that already held this entry, when it was not counted again. */
  duplicateOf?: string;
  stateUsed: string;
}

export interface Issue {
  level: 'fix' | 'check' | 'info';
  title: string;
  detail: string;
}

export interface FileResult {
  id: string;
  path: string;
  counted: number;
  duplicates: number;
  countedSum: number;
  /** true = matches the total printed in the file, null = the file has no total. */
  totalMatches: boolean | null;
}

export interface BoxStatus {
  company: CompanyId;
  net: number;
  sale: boolean;
  note: boolean;
  b2c: boolean;
  carried: boolean;
}

export interface Report {
  months: string[];
  years: { label: string; months: string[]; parties: Party[] }[];
  parties: Party[];
  lines: CountedLine[];
  files: FileResult[];
  issues: Issue[];
  boxes: BoxStatus[];
  total: number;
  groupTotal: number;
  hasSalesPersons: boolean;
}

const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
export const monthLabel = (m: string) => `${MONTH_NAMES[+m.slice(5) - 1]} ${m.slice(0, 4)}`;

/** April starts the year: 2026-04 -> 2026, 2026-03 -> 2025. */
const fyStart = (m: string) => +m.slice(0, 4) - (+m.slice(5) < 4 ? 1 : 0);
/** Same wording as the tab in the existing report. */
export const fyLabel = (start: number) => `FY ${start} - ${String((start + 1) % 100).padStart(2, '0')}`;
export const fyMonths = (start: number) =>
  Array.from({ length: 12 }, (_, i) => {
    const m = ((3 + i) % 12) + 1;
    return `${m < 4 ? start + 1 : start}-${String(m).padStart(2, '0')}`;
  });

const rupees = (n: number) => n.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const tidyName = (s: string) => s.replace(/\s+/g, ' ').trim().toUpperCase();
const fileOnly = (p: string) => p.split('/').slice(-2).join(' / ');
const companyName = (id: CompanyId) => {
  const c = companyById.get(id)!;
  return `${c.short} ${c.unit}`;
};
const list = (items: string[], max = 6) =>
  items.length <= max ? items.join(', ') : `${items.slice(0, max).join(', ')} and ${items.length - max} more`;

const buyerKey = (l: Line) => l.gstin || tidyName(l.party);
const voucherKey = (l: Line) => l.voucher.toUpperCase().replace(/\s+/g, '');

/**
 * Tally exports overlap: a sale register often already has the credit notes and B2C
 * bills pasted under it, and the same file can sit in two folders. An entry is counted
 * once per company however many files hold it. Repeats INSIDE one file are kept, because
 * one bill can carry two lines with the same amount.
 */
function removeRepeats(files: RegisterFile[]) {
  const kept = new Map<string, CountedLine[]>();
  const lines: CountedLine[] = [];
  // Sale registers go first, so a separate credit note file is the one reported as "already counted".
  const ordered = [...files].sort((a, b) => Number(a.kind !== 'sale') - Number(b.kind !== 'sale'));
  for (const f of ordered) {
    if (!f.company) continue;
    const seenHere = new Map<string, number>();
    for (const l of f.lines) {
      const key = [f.company, l.date, voucherKey(l), buyerKey(l), l.taxable.toFixed(2)].join('|');
      const nth = seenHere.get(key) ?? 0;
      seenHere.set(key, nth + 1);
      const held = kept.get(key) ?? [];
      kept.set(key, held);
      const line: CountedLine = { ...l, company: f.company, file: f.id, stateUsed: '' };
      const original = held[nth];
      if (original) {
        line.duplicateOf = original.file;
        line.stateUsed = stateFromCode(l.gstin.slice(0, 2)) ?? l.state ?? '';
        // The separate file knows more than the pasted copy.
        if (original.kind === 'sale' && l.kind !== 'sale') original.kind = l.kind;
        original.state ??= l.state;
      } else {
        held.push(line);
      }
      lines.push(line);
    }
  }
  return lines;
}

export function buildReport(parsed: ParsedFile[]): Report {
  const registers = parsed.filter((f): f is RegisterFile => f.type === 'register');
  const earlier = parsed.filter((f): f is EarlierReport => f.type === 'report');
  const issues: Issue[] = [];
  const add = (level: Issue['level'], title: string, detail: string) => issues.push({ level, title, detail });

  // ---- who is who: names and sales persons come from an earlier report when there is one
  const master = new Map<string, { name: string; salesPerson: string }>();
  for (const e of earlier) {
    for (const r of e.rows) {
      if (looksLikeGstin(r.gstin) && !master.has(r.gstin)) master.set(r.gstin, { name: r.party, salesPerson: r.salesPerson });
    }
  }
  const groupNames = new Map(GROUP_PARTIES.map((p) => [p.gstin, p.name]));

  const lines = removeRepeats(registers);
  const counted = lines.filter((l) => !l.duplicateOf);

  // ---- parties
  const parties = new Map<string, Party>();
  const nameVotes = new Map<string, Map<string, number>>();
  const party = (gstin: string, shown: string, name: string, state: string, salesPerson = ''): Party => {
    const key = gstin || `${shown}|${tidyName(name)}|${state}`;
    let p = parties.get(key);
    if (!p) {
      const known = master.get(gstin);
      const isGroup = GROUP_GSTINS.has(gstin);
      p = {
        key,
        gstin: gstin || shown,
        name: groupNames.get(gstin) ?? known?.name ?? tidyName(name),
        salesPerson: known?.salesPerson || salesPerson,
        state,
        group: isGroup ? 'Columbus Group' : 'Others Group',
        region: regionOf(state),
        amounts: {},
      };
      parties.set(key, p);
    }
    return p;
  };
  const addAmount = (p: Party, month: string, company: CompanyId, amount: number) => {
    const m = (p.amounts[month] ??= {});
    m[company] = round2((m[company] ?? 0) + amount);
  };

  // The group list always heads the report.
  for (const g of GROUP_PARTIES) party(g.gstin, '', g.name, stateFromCode(g.gstin.slice(0, 2))!, 'Columbus Group');

  const badGstins = new Map<string, string>();
  const noState = new Set<string>();
  const taxMismatch: string[] = [];
  const oddBuyers = new Set<string>();

  for (const l of counted) {
    const home = stateFromCode(companyById.get(l.company)!.gstin.slice(0, 2))!;
    let state: string | null;
    let shown = '';
    if (l.kind === 'export' && !l.gstin) {
      state = 'Export';
      shown = 'Sales Export';
    } else if (l.gstin) {
      state = stateFromCode(l.gstin.slice(0, 2));
      if (!state || !gstinCheckDigitOk(l.gstin)) badGstins.set(l.gstin, l.party);
      const sameState = state === home;
      if (state && ((l.cgst && !sameState) || (l.igst && sameState))) {
        taxMismatch.push(`${companyName(l.company)} voucher ${l.voucher} (${l.party})`);
      }
    } else {
      // No GSTIN: place of supply if the file gives it; central + state tax means the seller's own state.
      state = l.state ?? (l.cgst ? home : null);
      shown = 'Un - Registered';
      if (!state) noState.add(l.party);
      if (/\d/.test(l.rawGstin)) oddBuyers.add(`${l.rawGstin} (${l.party})`);
    }
    l.stateUsed = state ?? '';
    const p = party(l.gstin, shown, l.party, l.stateUsed);
    addAmount(p, l.date.slice(0, 7), l.company, l.taxable);
    if (!GROUP_GSTINS.has(l.gstin) && !master.has(l.gstin)) {
      const votes = nameVotes.get(p.key) ?? new Map<string, number>();
      nameVotes.set(p.key, votes);
      const n = tidyName(l.party);
      votes.set(n, (votes.get(n) ?? 0) + 1);
    }
  }
  // Companies spell the same buyer differently; the most used spelling wins.
  for (const [key, votes] of nameVotes) {
    parties.get(key)!.name = [...votes].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))[0][0];
  }

  // ---- earlier months
  const saleLoaded = new Set(registers.filter((f) => f.company && f.kind === 'sale').flatMap((f) => f.lines.map((l) => `${f.company}|${l.date.slice(0, 7)}`)));
  const anyLoaded = new Set(counted.map((l) => `${l.company}|${l.date.slice(0, 7)}`));
  const carried = new Map<string, number>();
  const replaced = new Set<string>();
  const overlap = new Set<string>();
  const claimed = new Map<string, string>();
  for (const e of earlier) {
    for (const r of e.rows) {
      const isGstin = looksLikeGstin(r.gstin);
      const state = isGstin ? stateFromCode(r.gstin.slice(0, 2)) ?? r.state : r.state;
      for (const c of r.cells) {
        const slot = `${c.company}|${c.month}`;
        if (saleLoaded.has(slot)) {
          replaced.add(slot);
          continue;
        }
        // Two earlier reports holding the same month: the first one added is used.
        if ((claimed.get(slot) ?? e.id) !== e.id) {
          overlap.add(slot);
          continue;
        }
        claimed.set(slot, e.id);
        const p = party(isGstin ? r.gstin : '', isGstin ? '' : r.gstin || 'Un - Registered', r.party, state, r.salesPerson);
        addAmount(p, c.month, c.company, c.amount);
        carried.set(slot, (carried.get(slot) ?? 0) + c.amount);
      }
    }
    if (e.textNumbers || e.repeatedRows) {
      const parts = [];
      if (e.textNumbers) parts.push(`${e.textNumbers} amounts were stored as text, so Excel left them out of the Grand Total. They are numbers now.`);
      if (e.repeatedRows) parts.push(`${e.repeatedRows} rows were exact copies of other rows and are counted once.`);
      if (e.statedSum != null) parts.push(`Its Grand Total column showed ${rupees(e.statedSum)}; the amounts really add up to ${rupees(e.sum)}.`);
      add('info', `Corrected while reading ${fileOnly(e.path)}`, parts.join(' '));
    }
  }
  const slotName = (s: string) => {
    const [c, m] = s.split('|');
    return `${companyName(c as CompanyId)} ${monthLabel(m)}`;
  };
  if (replaced.size) add('info', 'Earlier figures replaced by the registers you added', list([...replaced].map(slotName)));
  if (overlap.size) add('check', 'Two earlier reports hold the same months', `The first one added was used for ${list([...overlap].map(slotName))}.`);
  const both = [...anyLoaded].filter((s) => carried.has(s));
  if (both.length) {
    add('check', 'Credit notes or B2C added on top of an earlier month', `${list(both.map(slotName))}: no sale register was added, so the earlier figure was kept and these entries were added to it. If the earlier figure already had them, remove those files.`);
  }

  // ---- checks on the files
  for (const f of parsed) {
    if (f.type === 'unread') add('fix', `Not read: ${fileOnly(f.path)}`, f.reason);
    if (f.type !== 'register') continue;
    if (!f.company) add('fix', `Which company is ${fileOnly(f.path)}?`, 'The heading and folder name do not match any of the 16 companies. Choose the company in the file list; until then the file is left out.');
    if (f.conflict) add('check', `Heading and folder disagree: ${fileOnly(f.path)}`, `The heading says ${companyName(f.company!)}, the folder says ${companyName(f.conflict)}. The heading was used.`);
    for (const n of f.notes) add('check', fileOnly(f.path), n);
    const journals = lines.filter((l) => l.file === f.id && !l.duplicateOf && /journal/i.test(l.vchType));
    if (journals.length) {
      const net = round2(journals.reduce((s, l) => s + l.taxable, 0));
      add('check', `Journal entries counted: ${fileOnly(f.path)}`, `${journals.length} journal ${journals.length > 1 ? 'entries' : 'entry'} for ${list([...new Set(journals.map((l) => l.party))])}, together ${rupees(net)}. Remove those rows from the file if they should not reduce sales.`);
    }
    if (f.statedTotal != null && Math.abs(f.statedTotal - f.sum) > 0.05) {
      add('fix', `Total does not match: ${fileOnly(f.path)}`, `The file says ${rupees(f.statedTotal)}, its rows add up to ${rupees(f.sum)}. The rows were used.`);
    }
  }

  // Revised files: same voucher, buyer and date, but another amount in another file.
  const byVoucher = new Map<string, CountedLine>();
  const revised = new Set<string>();
  for (const l of counted) {
    if (!l.voucher) continue;
    const k = [l.company, l.date, voucherKey(l), buyerKey(l)].join('|');
    const other = byVoucher.get(k);
    if (other && other.file !== l.file && other.taxable !== l.taxable) {
      revised.add(`${companyName(l.company)} voucher ${l.voucher}: ${rupees(other.taxable)} and ${rupees(l.taxable)}`);
    } else byVoucher.set(k, l);
  }
  if (revised.size) add('fix', 'Same voucher, two different amounts', `Both were counted. Remove the outdated file. ${list([...revised])}`);

  if (badGstins.size) add('fix', 'GSTIN looks mistyped', `The check digit is wrong for ${list([...badGstins].map(([g, n]) => `${g} (${n})`))}.`);
  if (oddBuyers.size) add('check', 'GSTIN not readable', `Treated as unregistered: ${list([...oddBuyers])}.`);
  if (noState.size) add('fix', 'State unknown', `These buyers have no GSTIN and no place of supply, so State and Region are blank: ${list([...noState])}. Add the B2C file for that company.`);
  if (taxMismatch.length) add('check', 'Tax type does not fit the state', `Central tax was charged to another state, or integrated tax within the state: ${list(taxMismatch)}.`);

  // Months with some registers but not all the usual ones.
  const months = [...new Set([...counted.map((l) => l.date.slice(0, 7)), ...[...carried.keys()].map((k) => k.split('|')[1])])].sort();
  for (const m of [...new Set(counted.map((l) => l.date.slice(0, 7)))].sort()) {
    const has = (c: CompanyId) => saleLoaded.has(`${c}|${m}`) || carried.has(`${c}|${m}`);
    const noteOnly = COMPANIES.filter((c) => !has(c.id) && anyLoaded.has(`${c.id}|${m}`));
    const none = COMPANIES.filter((c) => !has(c.id) && !anyLoaded.has(`${c.id}|${m}`));
    if (noteOnly.length) add('fix', `Sale register missing for ${monthLabel(m)}`, `${list(noteOnly.map((c) => companyName(c.id)), 16)}: only credit notes or B2C were added, so the figure shown is not the full sale.`);
    if (none.length) add('check', `No files for ${monthLabel(m)}`, `${list(none.map((c) => companyName(c.id)), 16)}. Fine if there were no sales.`);
  }

  // ---- order: group list first, then everyone else by name
  const rank = new Map(GROUP_PARTIES.map((p, i) => [p.gstin, i]));
  const all = [...parties.values()].sort((a, b) => {
    const ra = rank.get(a.gstin) ?? 999;
    const rb = rank.get(b.gstin) ?? 999;
    return ra - rb || (a.name < b.name ? -1 : a.name > b.name ? 1 : a.state < b.state ? -1 : 1);
  });

  const years = [...new Set(months.map(fyStart))].sort().map((y) => {
    const ms = months.filter((m) => fyStart(m) === y);
    return { label: fyLabel(y), months: ms, parties: all.filter((p) => rank.has(p.gstin) || ms.some((m) => p.amounts[m])) };
  });

  const partyTotal = (p: Party) => Object.values(p.amounts).reduce((s, m) => s + Object.values(m).reduce((t, v) => t + v, 0), 0);
  const total = round2(all.reduce((s, p) => s + partyTotal(p), 0));
  const groupTotal = round2(all.filter((p) => p.group === 'Columbus Group').reduce((s, p) => s + partyTotal(p), 0));

  // ---- last check: nothing lost and nothing invented between the vouchers and the report
  const source = round2(counted.reduce((s, l) => s + l.taxable, 0) + [...carried.values()].reduce((s, v) => s + v, 0));
  if (Math.abs(source - total) > 0.05) {
    add('fix', 'The report does not balance', `Vouchers add up to ${rupees(source)}, the report to ${rupees(total)}. Do not use this report.`);
  }

  const files: FileResult[] = registers.map((f) => {
    const mine = lines.filter((l) => l.file === f.id);
    const own = mine.filter((l) => !l.duplicateOf);
    return {
      id: f.id,
      path: f.path,
      counted: own.length,
      duplicates: mine.length - own.length,
      countedSum: round2(own.reduce((s, l) => s + l.taxable, 0)),
      totalMatches: f.statedTotal == null ? null : Math.abs(f.statedTotal - f.sum) <= 0.05,
    };
  });

  const boxes: BoxStatus[] = COMPANIES.map(({ id }) => ({
    company: id,
    net: round2(all.reduce((s, p) => s + Object.values(p.amounts).reduce((t, m) => t + (m[id] ?? 0), 0), 0)),
    sale: registers.some((f) => f.company === id && f.kind === 'sale'),
    note: registers.some((f) => f.company === id && f.kind === 'note'),
    b2c: registers.some((f) => f.company === id && f.kind === 'b2c'),
    carried: [...carried.keys()].some((k) => k.startsWith(`${id}|`)),
  }));

  const order = { fix: 0, check: 1, info: 2 };
  issues.sort((a, b) => order[a.level] - order[b.level]);
  return {
    months,
    years,
    parties: all,
    lines,
    files,
    issues,
    boxes,
    total,
    groupTotal,
    hasSalesPersons: [...master.values()].some((m) => m.salesPerson),
  };
}

export const kindLabel = (k: DocKind) => KIND_LABEL[k];
