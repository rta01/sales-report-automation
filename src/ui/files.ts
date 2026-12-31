import wasmUrl from 'node-unrar-js/esm/js/unrar.wasm?url';
import type { RawFile } from '../engine/archive';

/** Downloaded from this site itself, and only when a .rar is added. */
export const rarWasm = async () => (await fetch(wasmUrl)).arrayBuffer();

const toRaw = async (f: File, path: string): Promise<RawFile> => ({ path, data: new Uint8Array(await f.arrayBuffer()) });

export const fromInput = (list: FileList) =>
  Promise.all([...list].map((f) => toRaw(f, f.webkitRelativePath || f.name)));

/** Reads dropped files and whole dropped folders. */
export async function fromDrop(dt: DataTransfer): Promise<RawFile[]> {
  // Entries must be collected before the first await, or the browser clears them.
  const entries = [...dt.items].map((i) => i.webkitGetAsEntry()).filter((e) => e != null);
  if (!entries.length) return fromInput(dt.files);
  const out: RawFile[] = [];
  const walk = async (e: FileSystemEntry): Promise<void> => {
    const path = e.fullPath.replace(/^\//, '');
    if (e.isFile) {
      const f = await new Promise<File>((ok, no) => (e as FileSystemFileEntry).file(ok, no));
      out.push(await toRaw(f, path));
    } else {
      const reader = (e as FileSystemDirectoryEntry).createReader();
      // readEntries returns at most 100 at a time.
      for (;;) {
        const part = await new Promise<FileSystemEntry[]>((ok, no) => reader.readEntries(ok, no));
        if (!part.length) break;
        for (const x of part) await walk(x);
      }
    }
  };
  for (const e of entries) await walk(e);
  return out;
}

export function download(data: ArrayBuffer, name: string) {
  const url = URL.createObjectURL(new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}
