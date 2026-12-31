import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { RawFile } from '../engine/archive';
import type { CompanyId } from '../engine/companies';
import { toExcel } from '../engine/excel';
import { loadFiles, type Loaded } from '../engine/load';
import { buildReport, monthLabel } from '../engine/report';
import { DropZone } from './DropZone';
import { FileList } from './FileList';
import { Issues } from './Issues';
import { Preview } from './Preview';
import { Shelf } from './Shelf';
import { download, fromDrop, rarWasm } from './files';
import { money } from './format';

const nextFrame = () => new Promise<void>((r) => setTimeout(r, 0));

export function App() {
  const [loaded, setLoaded] = useState<Loaded[]>([]);
  const [chosen, setChosen] = useState<Record<string, CompanyId>>({});
  const [busy, setBusy] = useState<string | null>(null);
  const [message, setMessage] = useState<string[]>([]);
  const [dragging, setDragging] = useState(false);
  const [allMonths, setAllMonths] = useState(false);
  const [fillSales, setFillSales] = useState(true);
  const [workings, setWorkings] = useState(true);
  const [listAll, setListAll] = useState(true);
  const [countUntaxed, setCountUntaxed] = useState(false);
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
      const notes = r.problems.map((p) => `${p.path}: ${p.reason}`);
      if (r.repeats) notes.push(`${r.repeats} ${r.repeats > 1 ? 'files were' : 'file was'} already here and not added again.`);
      setMessage(notes);
    } catch (e) {
      setMessage([`The files could not be read. ${e instanceof Error ? e.message : ''}`]);
    } finally {
      busyRef.current = false;
      setBusy(null);
    }
  }, []);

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
  const report = useMemo(() => buildReport(parsed, { listAll, countUntaxed }), [parsed, listAll, countUntaxed]);
  const started = loaded.length > 0;
  const ready = report.months.length > 0;
  const toFix = report.issues.filter((i) => i.level === 'fix').length;

  const save = async () => {
    setBusy('Writing the Excel file');
    await nextFrame();
    try {
      const data = await toExcel(report, { allMonths, workings, fillSalesPerson: fillSales && report.hasSalesPersons });
      const last = monthLabel(report.months[report.months.length - 1]);
      download(data, `Columbus Group Party Wise Sales ${last}.xlsx`);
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
                ? `${report.months.length === 1 ? monthLabel(report.months[0]) : `${monthLabel(report.months[0])} to ${monthLabel(report.months[report.months.length - 1])}`}, ${report.parties.filter((p) => Object.keys(p.amounts).length).length} parties`
                : 'Add the month’s sale registers, credit notes and B2C files. The report is built from them, voucher by voucher.'}
            </p>
          </div>
          <DropZone busy={busy} compact={started} dragging={dragging} onAdd={add} />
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
              <div className="export">
                <button className="primary" onClick={save} disabled={!!busy}>Download Excel report</button>
                {toFix > 0 && <p className="caution">{toFix} {toFix > 1 ? 'points need' : 'point needs'} action first, see below</p>}
              </div>
              <fieldset className="options">
                <legend className="sr">What the Excel file contains</legend>
                <label><input type="checkbox" checked={allMonths} onChange={(e) => setAllMonths(e.target.checked)} /> Show all 12 months, April to March</label>
                <label><input type="checkbox" checked={workings} onChange={(e) => setWorkings(e.target.checked)} /> Add summary, voucher and check sheets</label>
                {report.hasSalesPersons && (
                  <label><input type="checkbox" checked={fillSales} onChange={(e) => setFillSales(e.target.checked)} /> Fill Sale Team Person from your party list</label>
                )}
                {report.hasPartyList && (
                  <label><input type="checkbox" checked={listAll} onChange={(e) => setListAll(e.target.checked)} /> List every party, also those with no sales</label>
                )}
                <label><input type="checkbox" checked={countUntaxed} onChange={(e) => setCountUntaxed(e.target.checked)} /> Count notes and journals without GST</label>
              </fieldset>
            </section>
          )}

          {started && <Issues issues={report.issues} />}
          {ready && <Preview report={report} showSales={fillSales && report.hasSalesPersons} />}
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
            <p>Files are read inside this browser. Nothing is uploaded or stored, and closing the page clears everything.</p>
          </footer>
        </div>
      </main>
    </div>
  );
}
