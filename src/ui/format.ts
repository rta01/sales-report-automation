const f = new Intl.NumberFormat('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
/** 1234567.5 -> 12,34,567.50 */
export const money = (n: number) => f.format(Math.abs(n) < 0.005 ? 0 : n).replace('-', '−');
