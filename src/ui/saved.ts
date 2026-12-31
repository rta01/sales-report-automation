import type { EarlierReport } from '../engine/parse';

const KEY = 'columbus-party-list';

/** Browser storage can be switched off or full, so every call may quietly do nothing. */
export function readSaved(): EarlierReport | null {
  try {
    const list = JSON.parse(localStorage.getItem(KEY) ?? 'null') as EarlierReport | null;
    return list?.type === 'report' && Array.isArray(list.rows) ? list : null;
  } catch {
    return null;
  }
}

export function writeSaved(list: EarlierReport | null) {
  try {
    if (list) localStorage.setItem(KEY, JSON.stringify(list));
    else localStorage.removeItem(KEY);
  } catch {
    // The report still works; the list just has to be added again next time.
  }
}
