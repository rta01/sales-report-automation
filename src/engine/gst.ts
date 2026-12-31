/** GST state codes, spelled the way the report spells them, with the report's regions. */
const STATES: Record<string, [state: string, region: string]> = {
  '01': ['Jammu And Kashmir', 'North'],
  '02': ['Himachal Pradesh', 'North'],
  '03': ['Punjab', 'North'],
  '04': ['Chandigarh', 'North'],
  '05': ['Uttarakhand', 'North'],
  '06': ['Haryana', 'North'],
  '07': ['Delhi', 'North'],
  '08': ['Rajasthan', 'North'],
  '09': ['Uttar Pradesh', 'North'],
  '10': ['Bihar', 'East'],
  '11': ['Sikkim', 'East'],
  '12': ['Arunachal Pradesh', 'East'],
  '13': ['Nagaland', 'East'],
  '14': ['Manipur', 'East'],
  '15': ['Mizoram', 'East'],
  '16': ['Tripura', 'East'],
  '17': ['Meghalaya', 'East'],
  '18': ['Assam', 'East'],
  '19': ['West Bengal', 'East'],
  '20': ['Jharkhand', 'East'],
  '21': ['Odisha', 'East'],
  '22': ['Chhattisgarh', 'Central'],
  '23': ['Madhya Pradesh', 'Central'],
  '24': ['Gujarat', 'West'],
  '25': ['Daman And Diu', 'West'],
  '26': ['Dadra And Nagar Haveli And Daman And Diu', 'West'],
  '27': ['Maharashtra', 'West'],
  '28': ['Andhra Pradesh', 'South'],
  '29': ['Karnataka', 'South'],
  '30': ['Goa', 'West'],
  '31': ['Lakshadweep', 'South'],
  '32': ['Kerala', 'South'],
  '33': ['Tamil Nadu', 'South'],
  '34': ['Puducherry', 'South'],
  '35': ['Andaman And Nicobar Islands', 'South'],
  '36': ['Telangana', 'South'],
  '37': ['Andhra Pradesh', 'South'],
  '38': ['Ladakh', 'North'],
  '97': ['Other Territory', 'Other'],
};

const ALIASES: Record<string, string> = {
  ORISSA: 'Odisha',
  PONDICHERRY: 'Puducherry',
  UTTARANCHAL: 'Uttarakhand',
  CHATTISGARH: 'Chhattisgarh',
  'NEW DELHI': 'Delhi',
  TAMILNADU: 'Tamil Nadu',
};

export const stateFromCode = (code: string) => STATES[code]?.[0] ?? null;

const regionByState = new Map(Object.values(STATES));
export const regionOf = (state: string) =>
  state === 'Export' ? 'Export' : regionByState.get(state) ?? '';

/** "Jammu & Kashmir" -> "Jammu And Kashmir"; unknown text -> null. */
export function cleanStateName(raw: string): string | null {
  const key = raw.toUpperCase().replace(/&/g, ' AND ').replace(/[^A-Z]+/g, ' ').trim();
  if (ALIASES[key]) return ALIASES[key];
  for (const [state] of Object.values(STATES)) if (state.toUpperCase() === key) return state;
  return null;
}

const CHARS = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ';

export const looksLikeGstin = (s: string) => /^\d{2}[A-Z]{5}\d{4}[A-Z][0-9A-Z]{3}$/.test(s);

/** The 15th character of a GSTIN is a check digit, so most typing mistakes can be caught. */
export function gstinCheckDigitOk(g: string): boolean {
  let sum = 0;
  for (let i = 0; i < 14; i++) {
    const p = CHARS.indexOf(g[i]) * (i % 2 === 0 ? 1 : 2);
    sum += Math.floor(p / 36) + (p % 36);
  }
  return CHARS[(36 - (sum % 36)) % 36] === g[14];
}
