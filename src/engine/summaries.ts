import type { CompanyId } from './companies';
import { round2 } from './parse';
import { fyMonths, type Party, type Report } from './report';

/** The three reports a person can choose from. */
export type ReportKind = 'party' | 'month' | 'state';

export const REPORT_KINDS: { id: ReportKind; name: string; about: string }[] = [
  { id: 'party', name: 'Party wise', about: 'One row per party, one column per selling company' },
  { id: 'month', name: 'Month wise', about: 'One row per selling company: Columbus Group, Others Group and total for each month' },
  { id: 'state', name: 'State wise', about: 'One row per state: Columbus Group and Other Group for each month' },
];

/** Sales to the group's own companies and to everyone else. A missing side had no entry at all. */
export interface Split {
  group?: number;
  others?: number;
}

/** Row names and order of the existing Month Wise Sales workbook. */
export const MONTH_WISE_ROWS: { id: CompanyId; name: string }[] = [
  { id: 'intl', name: 'Columbus International Shoes Pvt Ltd' },
  { id: 'mktg', name: 'Columbus Marketing Pvt Ltd' },
  { id: 'prem-baddi', name: 'Columbus Premier Shoes Pvt Ltd ( Baddi )' },
  { id: 'prem-bhd', name: 'Columbus Premeir Shoes Pvt Ltd ( Bhadurgarh )' },
  { id: 'gfw-205', name: 'Galaxy Footwear Pvt Ltd ( 205 )' },
  { id: 'gfw-2424', name: 'Galaxy Footwear Pvt Ltd ( 2424 )' },
  { id: 'gfw-j37', name: 'Galaxy Footwear Pvt Ltd ( J -37 )' },
  { id: 'gss-206', name: 'Galaxy Sports Shoes Pvt Ltd ( Unit 2 )' },
  { id: 'gss-h49', name: 'Galaxy Sports Shoe Company Pvt Ltd ( H - 49 )' },
  { id: 'gss-h26', name: 'Galaxy Sports Shoe Company Pvt Ltd ( H - 26 )' },
  { id: 'clm', name: 'Hallelu Clm Footwear Llp' },
  { id: 'hgd', name: 'Hallelu Global Distribution Pvt Ltd' },
  { id: 'hgd-online', name: 'Hallelu Global Distribution Pvt Ltd On Line' },
  { id: 'lajawaab', name: 'Lajawaab Shoes Pvt Ltd' },
  { id: 'manocha', name: 'Manocha Polymers Pvt Ltd' },
  { id: 'vb', name: 'V B Mineral & Resign Pvt Ltd' },
];

export interface MonthWiseRow {
  id: CompanyId;
  name: string;
  cells: Record<string, Split>;
  total: Required<Split>;
}

export interface StateWiseRow {
  state: string;
  region: string;
  category: 'Domestic' | 'Export';
  cells: Record<string, Split>;
  total: Required<Split>;
}

type Year = Report['years'][number];

function put(cells: Record<string, Split>, total: Required<Split>, month: string, p: Party, amount: number) {
  const side = p.group === 'Columbus Group' ? 'group' : 'others';
  const cell = (cells[month] ??= {});
  cell[side] = round2((cell[side] ?? 0) + amount);
  total[side] = round2(total[side] + amount);
}

export function monthWise(year: Year): MonthWiseRow[] {
  return MONTH_WISE_ROWS.map(({ id, name }) => {
    const row: MonthWiseRow = { id, name, cells: {}, total: { group: 0, others: 0 } };
    for (const p of year.parties) {
      for (const m of year.months) {
        const amount = p.amounts[m]?.[id];
        if (amount != null) put(row.cells, row.total, m, p, amount);
      }
    }
    return row;
  });
}

/** Every state that had an entry in the year, by name. Buyers whose state is unknown get a row of their own. */
export function stateWise(year: Year): StateWiseRow[] {
  const rows = new Map<string, StateWiseRow>();
  for (const p of year.parties) {
    for (const m of year.months) {
      for (const amount of Object.values(p.amounts[m] ?? {})) {
        const state = p.state.replace(/ And /g, ' and ') || 'State not known';
        let row = rows.get(state);
        if (!row) {
          row = { state, region: p.region, category: state === 'Export' ? 'Export' : 'Domestic', cells: {}, total: { group: 0, others: 0 } };
          rows.set(state, row);
        }
        put(row.cells, row.total, m, p, amount);
      }
    }
  }
  return [...rows.values()].sort((a, b) => (a.state < b.state ? -1 : 1));
}

/** April to March, as in the existing Month Wise and State Wise workbooks. */
export const yearMonths = (year: Year) => fyMonths(+year.label.slice(3, 7));
