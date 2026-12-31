import type { Issue } from '../engine/report';

const LABEL = { fix: 'Needs action', check: 'Please check', info: 'For information' };

export function Issues({ issues }: { issues: Issue[] }) {
  if (!issues.length) {
    return <p className="all-clear">Every file was read, every total matched and every GSTIN is valid.</p>;
  }
  return (
    <section className="issues">
      <h2>Checks</h2>
      <ul>
        {issues.map((i, n) => (
          <li key={n} className={i.level}>
            <span className="level">{LABEL[i.level]}</span>
            <div>
              <h3>{i.title}</h3>
              <p>{i.detail}</p>
            </div>
          </li>
        ))}
      </ul>
    </section>
  );
}
