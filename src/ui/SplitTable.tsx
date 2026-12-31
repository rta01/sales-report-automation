import { useState, type ReactNode } from 'react';
import { monthLabel, type Report } from '../engine/report';
import { monthWise, stateWise, type Split } from '../engine/summaries';
import { money } from './format';

interface Row {
  key: string;
  name: string;
  region?: string;
  cells: Record<string, Split>;
  total: Required<Split>;
}

const show = (n: number | undefined) => (n == null ? '' : money(n));

/** Month wise and state wise share one shape: rows with a Columbus Group and an others side per month. */
export function SplitTable({ report, kind, tabs }: { report: Report; kind: 'month' | 'state'; tabs: ReactNode }) {
  const newest = report.years.length - 1;
  const [picked, setPicked] = useState(newest);
  const year = report.years[Math.min(picked, newest)];
  const rows: Row[] = kind === 'month'
    ? monthWise(year).map((r) => ({ ...r, key: r.id }))
    : stateWise(year).map((r) => ({ ...r, key: r.state, name: r.state }));
  const states = kind === 'state';
  const sum = (pick: (r: Row) => Split | undefined): Required<Split> => ({
    group: rows.reduce((s, r) => s + (pick(r)?.group ?? 0), 0),
    others: rows.reduce((s, r) => s + (pick(r)?.others ?? 0), 0),
  });
  const cols = (s: Split | undefined, key: string, bold = false) => [
    <td key={`${key}g`} className={`num${bold ? ' sum' : ''}${(s?.group ?? 0) < 0 ? ' minus' : ''}`}>{show(s?.group)}</td>,
    <td key={`${key}o`} className={`num${bold ? ' sum' : ''}${(s?.others ?? 0) < 0 ? ' minus' : ''}`}>{show(s?.others)}</td>,
    <td key={`${key}t`} className="num sum">{s && money((s.group ?? 0) + (s.others ?? 0))}</td>,
  ];
  const blocks = [...year.months.map((m) => [m, monthLabel(m)]), ['total', 'Total']];

  return (
    <section className="preview">
      <div className="preview-head">
        {tabs}
        {report.years.length > 1 && (
          <div className="filters">
            <label><span>Year</span>
              <select value={Math.min(picked, newest)} onChange={(e) => setPicked(+e.target.value)}>
                {report.years.map((y, i) => <option key={y.label} value={i}>{y.label}</option>)}
              </select>
            </label>
          </div>
        )}
      </div>
      <div className="table-scroll split" tabIndex={0} role="region" aria-label="Report table, scrolls sideways">
        <table>
          <thead>
            <tr>
              <th className="stick" rowSpan={2}>{states ? 'State' : 'Selling company'}</th>
              {states && <th rowSpan={2}>Region</th>}
              {blocks.map(([id, label]) => <th key={id} colSpan={3} className="band">{label}</th>)}
            </tr>
            <tr>
              {blocks.map(([id]) => [
                <th key={`${id}g`} className="num">Columbus Group</th>,
                <th key={`${id}o`} className="num">{states ? 'Other Group' : 'Others Group'}</th>,
                <th key={`${id}t`} className="num">Total</th>,
              ])}
            </tr>
          </thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r.key}>
                <th scope="row" className="stick">{r.name}</th>
                {states && <td>{r.region}</td>}
                {year.months.map((m) => cols(r.cells[m], m))}
                {cols(r.total, 'total', true)}
              </tr>
            ))}
          </tbody>
          <tfoot>
            <tr>
              <th className="stick" scope="row">Total</th>
              {states && <td />}
              {year.months.map((m) => cols(sum((r) => r.cells[m]), m))}
              {cols(sum((r) => r.total), 'total', true)}
            </tr>
          </tfoot>
        </table>
      </div>
    </section>
  );
}
