import { useMemo, useState, type ReactNode } from 'react';
import { COMPANIES } from '../engine/companies';
import { hasSales, monthLabel, type Party, type Report } from '../engine/report';
import { REPORT_KINDS, type ReportKind } from '../engine/summaries';
import { SplitTable } from './SplitTable';
import { money } from './format';

const PAGE = 60;

/** The report on screen: a tab for each of the three, whichever ones are chosen for download. */
export function Preview({ report, showSales, listAll }: { report: Report; showSales: boolean; listAll: boolean }) {
  const [kind, setKind] = useState<ReportKind>('party');
  const tabs = (
    <div className="tabs" role="group" aria-label="Report shown">
      {REPORT_KINDS.map((k) => (
        <button key={k.id} aria-pressed={kind === k.id} onClick={() => setKind(k.id)}>{k.name}</button>
      ))}
    </div>
  );
  return kind === 'party' ? <PartyTable report={report} showSales={showSales} listAll={listAll} tabs={tabs} /> : <SplitTable report={report} kind={kind} tabs={tabs} />;
}

function PartyTable({ report, showSales, listAll, tabs }: { report: Report; showSales: boolean; listAll: boolean; tabs: ReactNode }) {
  const [month, setMonth] = useState('all');
  const [group, setGroup] = useState('all');
  const [query, setQuery] = useState('');
  const [shown, setShown] = useState(PAGE);
  const active = month !== 'all' && report.months.includes(month) ? [month] : report.months;

  const rows = useMemo(() => {
    const inReport = new Set(report.years[report.years.length - 1].parties.map((p) => p.key));
    const q = query.trim().toLowerCase();
    return report.parties
      .filter((p) => (group === 'all' || p.group === group) && (!q || `${p.name} ${p.gstin} ${p.state}`.toLowerCase().includes(q)))
      .map((p: Party) => {
        const cells = COMPANIES.map((c) => active.reduce((s, m) => s + (p.amounts[m]?.[c.id] ?? 0), 0));
        return { p, cells, total: cells.reduce((a, b) => a + b, 0), any: hasSales(p, active) };
      })
      .filter((r) => r.any || (listAll && inReport.has(r.p.key)));
  }, [report, listAll, group, query, active.join()]);

  const totals = COMPANIES.map((_, i) => rows.reduce((s, r) => s + r.cells[i], 0));

  return (
    <section className="preview">
      <div className="preview-head">
        {tabs}
        <div className="filters">
          <label><span>Month</span>
            <select value={month} onChange={(e) => setMonth(e.target.value)}>
              <option value="all">All months together</option>
              {report.months.map((m) => <option key={m} value={m}>{monthLabel(m)}</option>)}
            </select>
          </label>
          <label><span>Group</span>
            <select value={group} onChange={(e) => setGroup(e.target.value)}>
              <option value="all">Both groups</option>
              <option>Columbus Group</option>
              <option>Others Group</option>
            </select>
          </label>
          <label><span>Find</span>
            <input type="search" value={query} placeholder="Party, GSTIN or state" onChange={(e) => { setQuery(e.target.value); setShown(PAGE); }} />
          </label>
        </div>
      </div>
      <div className="table-scroll" tabIndex={0} role="region" aria-label="Report table, scrolls sideways">
        <table>
          <thead>
            <tr>
              <th className="stick">Party name</th>
              <th>GSTIN</th>
              {showSales && <th>Sale team person</th>}
              <th>State</th><th>Group</th><th>Region</th>
              <th className="num">Grand total</th>
              {COMPANIES.map((c) => <th key={c.id} className="num">{c.short}<br />{c.unit}</th>)}
            </tr>
          </thead>
          <tbody>
            {rows.slice(0, shown).map(({ p, cells, total }) => (
              <tr key={p.key} className={p.group === 'Columbus Group' ? 'own' : undefined}>
                <th scope="row" className="stick">{p.isNew && <mark>New</mark>}{p.name}</th>
                <td>{p.gstin}</td>
                {showSales && <td>{p.salesPerson}</td>}
                <td>{p.state}</td><td>{p.group}</td><td>{p.region}</td>
                <td className="num sum">{money(total)}</td>
                {cells.map((v, i) => <td key={COMPANIES[i].id} className={`num${v < 0 ? ' minus' : ''}`}>{v ? money(v) : ''}</td>)}
              </tr>
            ))}
            {!rows.length && <tr><td className="none" colSpan={30}>No party matches. Clear the search or choose another group.</td></tr>}
          </tbody>
          <tfoot>
            <tr>
              <th className="stick" scope="row">Total of {rows.length} parties</th>
              <td colSpan={showSales ? 5 : 4} />
              <td className="num sum">{money(totals.reduce((a, b) => a + b, 0))}</td>
              {totals.map((v, i) => <td key={COMPANIES[i].id} className="num">{v ? money(v) : ''}</td>)}
            </tr>
          </tfoot>
        </table>
      </div>
      {rows.length > shown && <button className="more" onClick={() => setShown(rows.length)}>Show all {rows.length} parties</button>}
    </section>
  );
}
