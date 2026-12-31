import { unzip } from 'fflate';

export interface RawFile {
  path: string;
  data: Uint8Array;
}

export interface Unpacked {
  files: RawFile[];
  problems: { path: string; reason: string }[];
  /** Folders inside an archive that hold nothing: usually a forgotten register. */
  emptyFolders: string[];
}

const startsWith = (d: Uint8Array, ...bytes: number[]) => bytes.every((b, i) => d[i] === b);
const isRar = (d: Uint8Array) => startsWith(d, 0x52, 0x61, 0x72, 0x21);
const isZip = (d: Uint8Array) => startsWith(d, 0x50, 0x4b);
const is7z = (d: Uint8Array) => startsWith(d, 0x37, 0x7a, 0xbc, 0xaf);
const isJunk = (p: string) => /(^|\/)(~\$|\.|__MACOSX\/|Thumbs\.db$|desktop\.ini$)/i.test(p);
const isExcelName = (p: string) => /\.(xlsx?|xlsm|xlsb)$/i.test(p);

/** The archive's own name is not useful in a path, so only the folders inside it are kept. */
const inside = (p: string) => p.replace(/\\/g, '/').replace(/^\/+/, '');

const unzipAll = (data: Uint8Array) =>
  new Promise<Record<string, Uint8Array>>((ok, fail) =>
    unzip(data, { filter: (f) => !isJunk(f.name) }, (e, r) => (e ? fail(e) : ok(r))),
  );

/** `rarWasm` supplies the RAR decoder; it is only called when a .rar is added. */
export async function unpack(input: RawFile[], rarWasm: () => Promise<ArrayBuffer>): Promise<Unpacked> {
  const files: RawFile[] = [];
  const problems: Unpacked['problems'] = [];
  const folders = new Set<string>();

  const visit = async (f: RawFile, depth: number): Promise<void> => {
    if (isJunk(f.path)) return;
    if (isExcelName(f.path)) {
      files.push(f);
      return;
    }
    const archive = isRar(f.data) || isZip(f.data);
    if (is7z(f.data)) {
      problems.push({ path: f.path, reason: '7z files are not supported. Save the folder as .zip or .rar and add it again.' });
    } else if (!archive) {
      problems.push({ path: f.path, reason: 'Skipped: not an Excel, .zip or .rar file.' });
    } else if (depth > 3) {
      problems.push({ path: f.path, reason: 'Skipped: too many archives inside each other.' });
    } else {
      try {
        const found: RawFile[] = [];
        if (isRar(f.data)) {
          const { createExtractorFromData } = await import('node-unrar-js');
          const buffer = f.data.slice().buffer;
          const rar = await createExtractorFromData({ data: buffer, wasmBinary: await rarWasm() });
          for (const h of rar.getFileList().fileHeaders) if (h.flags.directory) folders.add(inside(h.name));
          const { files: entries } = rar.extract({ files: (h) => !h.flags.directory && !isJunk(h.name) });
          for (const e of entries) if (e.extraction) found.push({ path: inside(e.fileHeader.name), data: e.extraction });
        } else {
          for (const [name, data] of Object.entries(await unzipAll(f.data))) {
            if (/[\\/]$/.test(name)) folders.add(inside(name).replace(/\/$/, ''));
            else found.push({ path: inside(name), data });
          }
        }
        if (!found.length) problems.push({ path: f.path, reason: 'The archive is empty.' });
        for (const x of found) await visit(x, depth + 1);
      } catch (e) {
        const locked = /password|encrypt/i.test(String(e));
        problems.push({
          path: f.path,
          reason: locked ? 'The archive is password protected. Remove the password and add it again.' : 'The archive could not be opened. It may be damaged or incomplete.',
        });
      }
    }
  };

  for (const f of input) await visit(f, 0);
  const emptyFolders = [...folders].filter((d) => ![...files.map((f) => f.path), ...folders].some((p) => p.startsWith(`${d}/`)));
  return { files, problems, emptyFolders };
}
