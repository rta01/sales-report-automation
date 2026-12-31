import { unpack, type RawFile } from './archive';
import { parseWorkbook, type ParsedFile } from './parse';

/** Quick content fingerprint, only used to notice that the same file was added twice. */
function fingerprint(d: Uint8Array): string {
  let a = 0xdeadbeef;
  let b = 0x41c6ce57;
  for (let i = 0; i < d.length; i++) {
    a = Math.imul(a ^ d[i], 2654435761);
    b = Math.imul(b ^ d[i], 1597334677);
  }
  return `${d.length}-${a >>> 0}-${b >>> 0}`;
}

export interface Loaded {
  id: string;
  print: string;
  parsed: ParsedFile;
}

export interface LoadResult {
  added: Loaded[];
  problems: { path: string; reason: string }[];
  /** Files skipped because an identical one is already there. */
  repeats: number;
}

/** Opens archives, reads every workbook and gives each result a unique id. */
export async function loadFiles(
  input: RawFile[],
  existing: Loaded[],
  rarWasm: () => Promise<ArrayBuffer>,
  onProgress: (done: number, total: number, name: string) => void | Promise<void> = () => {},
): Promise<LoadResult> {
  const { files, problems, emptyFolders } = await unpack(input, rarWasm);
  const prints = new Set(existing.map((e) => e.print));
  const ids = new Set(existing.map((e) => e.id));
  const added: Loaded[] = [];
  let repeats = 0;

  for (const [i, f] of files.entries()) {
    await onProgress(i, files.length, f.path);
    const print = fingerprint(f.data);
    if (prints.has(print)) {
      repeats++;
      continue;
    }
    prints.add(print);
    for (const parsed of parseWorkbook(f.path, f.data)) {
      let id = parsed.id;
      for (let n = 2; ids.has(id); n++) id = `${parsed.id} (${n})`;
      ids.add(id);
      added.push({ id, print, parsed: { ...parsed, id } });
    }
  }
  for (const folder of emptyFolders) {
    const id = `${folder}/`;
    if (ids.has(id)) continue;
    ids.add(id);
    added.push({ id, print: id, parsed: { type: 'unread', id, path: id, emptyFolder: true, reason: 'This folder is empty.' } });
  }
  return { added, problems, repeats };
}
