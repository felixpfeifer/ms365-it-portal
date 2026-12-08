function cell(v: unknown): string {
  if (v === null || v === undefined) return '';
  const s = typeof v === 'object' ? JSON.stringify(v) : String(v);
  // Neutralise spreadsheet formula injection.
  const safe = /^[=+\-@\t\r]/.test(s) ? `'${s}` : s;
  return /[",\n;]/.test(safe) ? `"${safe.replace(/"/g, '""')}"` : safe;
}

export function toCsv(rows: Record<string, unknown>[], separator: ',' | ';' = ','): string {
  const cols = Array.from(rows.reduce((set, r) => (Object.keys(r).forEach((k) => set.add(k)), set), new Set<string>()));
  return [cols.join(separator), ...rows.map((r) => cols.map((c) => cell(r[c])).join(separator))].join('\n');
}

export function download(filename: string, content: string, type: string) {
  const url = URL.createObjectURL(new Blob([content], { type }));
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

export const downloadCsv = (name: string, rows: Record<string, unknown>[]) =>
  download(`${name}.csv`, '\ufeff' + toCsv(rows), 'text/csv;charset=utf-8');

export const downloadJson = (name: string, data: unknown) =>
  download(`${name}.json`, JSON.stringify(data, null, 2), 'application/json');

export const errMsg = (e: unknown) => (e instanceof Error ? e.message : String(e));

export function formatBytes(n?: number | string | null): string {
  const v = Number(n ?? 0);
  if (!v) return '0 B';
  const u = ['B', 'KB', 'MB', 'GB', 'TB'];
  const i = Math.min(Math.floor(Math.log(v) / Math.log(1024)), u.length - 1);
  return `${(v / 1024 ** i).toFixed(i ? 1 : 0)} ${u[i]}`;
}

export const fmtDate = (s?: string | null) => (s ? new Date(s).toLocaleDateString() : '');
