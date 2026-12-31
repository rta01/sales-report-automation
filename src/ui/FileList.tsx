import { COMPANIES, type CompanyId } from '../engine/companies';
import { KIND_LABEL, type ParsedFile } from '../engine/parse';
import type { FileResult } from '../engine/report';
import { money } from './format';

interface Props {
  parsed: ParsedFile[];
  results: FileResult[];
  onCompany: (id: string, c: CompanyId) => void;
  onRemove: (id: string) => void;
  onClear: () => void;
}

export function FileList({ parsed, results, onCompany, onRemove, onClear }: Props) {
  const byId = new Map(results.map((r) => [r.id, r]));
  return (
    <section className="files">
      <div className="files-head">
        <h2>Files</h2>
        <button className="link" onClick={onClear}>Remove all files</button>
      </div>
      <div className="table-scroll short" tabIndex={0} role="region" aria-label="Files added">
        <table>
          <thead>
            <tr><th>File</th><th>Company</th><th>Type</th><th className="num">Vouchers counted</th><th className="num">File total</th><th>Total check</th><th><span className="sr">Remove</span></th></tr>
          </thead>
          <tbody>
            {parsed.map((f) => {
              const r = byId.get(f.id);
              return (
                <tr key={f.id}>
                  <td className="path">{f.id}</td>
                  {f.type === 'register' && r ? (
                    <>
                      <td>
                        <select aria-label={`Company for ${f.path}`} className={f.company ? '' : 'unset'} value={f.company ?? ''} onChange={(e) => onCompany(f.id, e.target.value as CompanyId)}>
                          {!f.company && <option value="">Choose the company</option>}
                          {COMPANIES.map((c) => <option key={c.id} value={c.id}>{c.short}, {c.unit}</option>)}
                        </select>
                      </td>
                      <td>{KIND_LABEL[f.kind]}</td>
                      <td className="num">{r.counted}{r.duplicates > 0 && <small>{r.duplicates} already counted</small>}{r.leftOut > 0 && <small>{r.leftOut} without GST, left out</small>}</td>
                      <td className="num">{money(f.sum)}</td>
                      <td>{r.totalMatches == null ? 'No total in file' : r.totalMatches ? <span className="good">Matches</span> : <span className="bad">Does not match</span>}</td>
                    </>
                  ) : f.type === 'report' ? (
                    <><td>All companies</td><td>{f.months.length ? 'Earlier report' : 'Party list'}</td><td className="num">{f.rows.length} parties</td><td className="num">{f.months.length > 0 && money(f.sum)}</td><td>{f.months.length > 0 && `${f.months.length} months`}</td></>
                  ) : (
                    <td colSpan={5} className="bad">{f.type === 'unread' ? f.reason : ''}</td>
                  )}
                  <td><button className="link" onClick={() => onRemove(f.id)} aria-label={`Remove ${f.path}`}>Remove</button></td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </section>
  );
}
