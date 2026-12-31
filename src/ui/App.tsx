import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { RawFile } from '../engine/archive';
import type { CompanyId } from '../engine/companies';
import { excelName, toExcel } from '../engine/excel';
import { loadFiles, type Loaded } from '../engine/load';
import type { EarlierReport } from '../engine/parse';
import { buildReport, hasSales, monthLabel, partyListOf } from '../engine/report';
import { REPORT_KINDS, type ReportKind } from '../engine/summaries';
import { DropZone } from './DropZone';
import { FileList } from './FileList';
import { Issues } from './Issues';
import { Preview } from './Preview';
import { ReportChoice } from './ReportChoice';
import { Shelf } from './Shelf';
import { download, fromDrop, rarWasm } from './files';
import { money } from './format';
import { readSaved, writeSaved } from './saved';

const nextFrame = () => new Promise<void>((r) => setTimeout(r, 0));

export function App() {
  const [loaded, setLoaded] = useState<Loaded[]>([]);
  const [chosen, setChosen] = useState<Record<string, CompanyId>>({});
  const [busy, setBusy] = useState<string | null>(null);
  const [message, setMessage] = useState<string[]>([]);
  const [dragging, setDragging] = useState(false);
  const [kinds, setKinds] = useState<ReportKind[]>(REPORT_KINDS.map((k) => k.id));
  const [allMonths, setAllMonths] = useState(false);
  const [fillSales, setFillSales] = useState(true);
  const [workings, setWorkings] = useState(true);
  const [listAll, setListAll] = useState(false);
  const [countUntaxed, setCountUntaxed] = useState(true);
  const [saved, setSaved] = useState<EarlierReport | null>(readSaved);
  const remember = useCallback((list: EarlierReport | null) => { writeSaved(list); setSaved(list); }, []);
  const loadedRef = useRef(loaded);
  loadedRef.current = loaded;
  const busyRef = useRef(false);

  const add = useCallback(async (get: () => Promise<RawFile[]>) => {
    if (busyRef.current) return;
    busyRef.current = true;
    setBusy('Opening files');
    setMessage([]);
    try {
      const pending = get();
      await nextFrame();
      const r = await loadFiles(await pending, loadedRef.current, rarWasm, async (i, n, name) => {
        setBusy(`Reading ${i + 1} of ${n}: ${name.split('/').slice(-2).join(' / ')}`);
        await nextFrame();
      });
      setLoaded((old) => [...old, ...r.added]);
      // A new party list replaces the remembered one.
      const list = r.added.map((a) => a.parsed).filter((p): p is EarlierReport => p.type === 'report' && !p.months.length).pop();
      if (list) remember({ ...list, saved: true, id: 'Party list remembered by this browser', path: 'Party list remembered by this browser' });
      const notes = r.problems.map((p) => `${p.path}: ${p.reason}`);
      if (r.repeats) notes.push(`${r.repeats} ${r.repeats > 1 ? 'files were' : 'file was'} already here and not added again.`);
      setMessage(notes);
    } catch (e) {
      setMessage([`The files could not be read. ${e instanceof Error ? e.message : ''}`]);
    } finally {
      busyRef.current = false;
      setBusy(null);
    }
  }, [remember]);

  // Files can be dropped anywhere on the page.
  useEffect(() => {
    let depth = 0;
    const hasFiles = (e: DragEvent) => !!e.dataTransfer?.types.includes('Files');
    const enter = (e: DragEvent) => { if (hasFiles(e)) { depth++; setDragging(true); } };
    const leave = (e: DragEvent) => { if (hasFiles(e) && --depth <= 0) { depth = 0; setDragging(false); } };
    const over = (e: DragEvent) => { if (hasFiles(e)) e.preventDefault(); };
    const drop = (e: DragEvent) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      depth = 0;
      setDragging(false);
      const dt = e.dataTransfer!;
      void add(() => fromDrop(dt));
    };
    window.addEventListener('dragenter', enter);
    window.addEventListener('dragleave', leave);
    window.addEventListener('dragover', over);
    window.addEventListener('drop', drop);
    return () => {
      window.removeEventListener('dragenter', enter);
      window.removeEventListener('dragleave', leave);
      window.removeEventListener('dragover', over);
      window.removeEventListener('drop', drop);
    };
  }, [add]);

  const parsed = useMemo(
    () => loaded.map(({ parsed: p }) => (p.type === 'register' && chosen[p.id] ? { ...p, company: chosen[p.id], conflict: undefined } : p)),
    [loaded, chosen],
  );
  const report = useMemo(() => buildReport(saved ? [...parsed, saved] : parsed, { listAll, countUntaxed }), [parsed, saved, listAll, countUntaxed]);
  const started = loaded.length > 0;
  const ready = report.months.length > 0;
  const party = kinds.includes('party');
  const toFix = report.issues.filter((i) => i.level === 'fix').length;

  const save = async () => {
    try {
      for (const [i, kind] of kinds.entries()) {
        setBusy(kinds.length > 1 ? `Writing Excel file ${i + 1} of ${kinds.length}` : 'Writing the Excel file');
        await nextFrame();
        const data = await toExcel(report, { allMonths, workings, fillSalesPerson: fillSales && report.hasSalesPersons }, kind);
        // Browsers drop downloads that start at the same moment.
        if (i) await new Promise((r) => setTimeout(r, 600));
        download(data, excelName(report, kind));
      }
      // New parties join the remembered list, so their names and sales persons are known next month.
      // Written for the next visit only: this month's new parties stay marked as new on this page.
      if (report.hasPartyList) writeSaved(partyListOf(buildReport(saved ? [...parsed, saved] : parsed, { countUntaxed, listAll: true })));
    } catch (e) {
      setMessage([`The Excel file could not be written. ${e instanceof Error ? e.message : ''}`]);
    } finally {
      setBusy(null);
    }
  };

  return (
    <div className={`app${started ? ' started' : ''}`}>
      <header className="masthead">
        <div className="wrap masthead-row">
          <div className="intro">
            <h1>Columbus Group <span className="keep">party-wise</span> sales</h1>
            <p>
              {ready
                ? `${report.months.length === 1 ? monthLabel(report.months[0]) : `${monthLabel(report.months[0])} to ${monthLabel(report.months[report.months.length - 1])}`}, ${report.parties.filter((p) => hasSales(p, report.months)).length} parties`
                : 'Add the month’s sale registers, credit notes and B2C files. The report is built from them, voucher by voucher.'}
            </p>
          </div>
          <DropZone saved={saved?.rows.length ?? 0} onForget={() => remember(null)} busy={busy} compact={started} dragging={dragging} onAdd={add} />
        </div>
      </header>

      <main>
        <Shelf boxes={report.boxes} started={started} />

        <div className="wrap">
          <div role="status" aria-live="polite">
            {message.length > 0 && (
              <ul className="message">
                {message.map((m) => <li key={m}>{m}</li>)}
              </ul>
            )}
          </div>

          {ready && (
            <section className="result" aria-label="Report">
              <dl className="totals">
                <div><dt>Net sales</dt><dd>{money(report.total)}</dd></div>
                <div><dt>To Columbus Group</dt><dd>{money(report.groupTotal)}</dd></div>
                <div><dt>To Others Group</dt><dd>{money(report.total - report.groupTotal)}</dd></div>
              </dl>
              <ReportChoice chosen={kinds} onChange={setKinds} />
              <div className="export">
                <button className="primary" onClick={save} disabled={!!busy || !kinds.length}>
                  {kinds.length > 1 ? `Download ${kinds.length} Excel files` : 'Download Excel file'}
                </button>
                {!kinds.length && <p className="caution">Choose at least one report</p>}
                {kinds.length > 1 && <p className="hint">If the browser asks, allow several downloads</p>}
                {toFix > 0 && <p className="caution">{toFix} {toFix > 1 ? 'points need' : 'point needs'} action first, see below</p>}
              </div>
              <fieldset className="options">
                <legend className="sr">Settings</legend>
                <label><input type="checkbox" checked={countUntaxed} onChange={(e) => setCountUntaxed(e.target.checked)} /> Count notes and journals without GST</label>
                {party && <label><input type="checkbox" checked={allMonths} onChange={(e) => setAllMonths(e.target.checked)} /> Party wise: show all 12 months</label>}
                {party && <label><input type="checkbox" checked={workings} onChange={(e) => setWorkings(e.target.checked)} /> Party wise: add summary, voucher and check sheets</label>}
                {party && report.hasSalesPersons && (
                  <label><input type="checkbox" checked={fillSales} onChange={(e) => setFillSales(e.target.checked)} /> Party wise: fill Sale Team Person</label>
                )}
                {party && report.hasPartyList && (
                  <label><input type="checkbox" checked={listAll} onChange={(e) => setListAll(e.target.checked)} /> Party wise: also list parties with no sales</label>
                )}
              </fieldset>
            </section>
          )}

          {started && <Issues issues={report.issues} />}
          {ready && <Preview report={report} showSales={fillSales && report.hasSalesPersons} listAll={listAll} />}
          {started && (
            <FileList
              parsed={parsed}
              results={report.files}
              onCompany={(id, c) => setChosen((old) => ({ ...old, [id]: c }))}
              onRemove={(id) => setLoaded((old) => old.filter((l) => l.id !== id))}
              onClear={() => { setLoaded([]); setChosen({}); setMessage([]); }}
            />
          )}

          <footer>
            <p>Files are read inside this browser and never uploaded. Closing the page clears them. Only your party list is remembered, on this computer.</p>
          </footer>
        </div>
      </main>
    </div>
  );
}
