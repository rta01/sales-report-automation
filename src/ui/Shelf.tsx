import { companyById } from '../engine/companies';
import type { BoxStatus } from '../engine/report';
import { money } from './format';

function status(b: BoxStatus): { cls: string; text: string } {
  const extras = [b.note && 'credit note', b.b2c && 'B2C'].filter(Boolean).join(', ');
  if (b.sale) return { cls: 'full', text: `Register${extras ? `, ${extras}` : ''}` };
  if (b.carried) return { cls: 'full', text: 'Earlier report' };
  if (extras) return { cls: 'part', text: `Only ${extras}` };
  return { cls: 'empty', text: 'No file' };
}

/** One shoebox per selling company: it fills when that company's files arrive. */
export function Shelf({ boxes, started }: { boxes: BoxStatus[]; started: boolean }) {
  return (
    <section className="shelf" aria-label="Selling companies">
      <ul className="wrap">
        {boxes.map((b) => {
          const c = companyById.get(b.company)!;
          const s = status(b);
          return (
            <li key={b.company} className={`box ${s.cls}`}>
              <span className="lid">{c.unit}</span>
              <span className="end">
                <span className="tag">
                  <strong>{c.short}</strong>
                  {s.cls !== 'empty' && <span className="amount">{money(b.net)}</span>}
                  {started && <span className="state">{s.text}</span>}
                </span>
              </span>
            </li>
          );
        })}
      </ul>
    </section>
  );
}
