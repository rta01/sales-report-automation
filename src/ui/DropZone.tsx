import { useRef } from 'react';
import type { RawFile } from '../engine/archive';
import { fromInput } from './files';

interface Props {
  busy: string | null;
  compact: boolean;
  dragging: boolean;
  onAdd: (get: () => Promise<RawFile[]>) => void;
}

export function DropZone({ busy, compact, dragging, onAdd }: Props) {
  const files = useRef<HTMLInputElement>(null);
  const folder = useRef<HTMLInputElement>(null);
  const picked = (e: React.ChangeEvent<HTMLInputElement>) => {
    const raw = e.target.files?.length ? fromInput(e.target.files) : null;
    if (raw) onAdd(() => raw);
    e.target.value = '';
  };

  return (
    <div className={`drop${dragging ? ' over' : ''}${compact ? ' compact' : ''}`} aria-busy={!!busy}>
      {busy ? (
        <p className="busy" role="status">{busy}</p>
      ) : (
        <>
          <p className="drop-title">{dragging ? 'Let go to add them' : compact ? 'Drop more files here' : 'Drop the zip, rar, folder or Excel files here'}</p>
          <div className="drop-actions">
            <button className="on-dark" onClick={() => files.current?.click()}>Choose files</button>
            <button className="on-dark plain" onClick={() => folder.current?.click()}>Choose a folder</button>
          </div>
          {!compact && <p className="drop-hint">Also add your party list or last month’s report. Every party on it is then shown, with its sales person, and earlier months carry over.</p>}
        </>
      )}
      <input ref={files} type="file" multiple hidden accept=".zip,.rar,.xls,.xlsx,.xlsm,.xlsb" onChange={picked} data-testid="files" />
      <input ref={folder} type="file" hidden onChange={picked} {...{ webkitdirectory: '' }} />
    </div>
  );
}
