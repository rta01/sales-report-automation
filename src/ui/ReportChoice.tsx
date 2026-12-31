import { useEffect, useRef } from 'react';
import { REPORT_KINDS, type ReportKind } from '../engine/summaries';

/** Tick all, some or one. The files are written in the order shown here. */
export function ReportChoice({ chosen, onChange }: { chosen: ReportKind[]; onChange: (k: ReportKind[]) => void }) {
  const all = useRef<HTMLInputElement>(null);
  const some = chosen.length > 0 && chosen.length < REPORT_KINDS.length;
  useEffect(() => { if (all.current) all.current.indeterminate = some; }, [some]);
  const toggle = (id: ReportKind) =>
    onChange(REPORT_KINDS.map((k) => k.id).filter((k) => (k === id ? !chosen.includes(k) : chosen.includes(k))));

  return (
    <fieldset className="choice">
      <legend>Which reports do you want?</legend>
      <ul>
        <li>
          <label>
            <input ref={all} type="checkbox" checked={chosen.length === REPORT_KINDS.length} onChange={(e) => onChange(e.target.checked ? REPORT_KINDS.map((k) => k.id) : [])} />
            <strong>All reports</strong>
            <span>Three separate Excel files</span>
          </label>
        </li>
        {REPORT_KINDS.map((k) => (
          <li key={k.id} className={chosen.includes(k.id) ? 'on' : undefined}>
            <label>
              <input type="checkbox" checked={chosen.includes(k.id)} onChange={() => toggle(k.id)} />
              <strong>{k.name}</strong>
              <span>{k.about}</span>
            </label>
          </li>
        ))}
      </ul>
    </fieldset>
  );
}
