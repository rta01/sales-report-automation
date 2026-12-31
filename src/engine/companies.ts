/**
 * The Columbus Group master list.
 *
 * GROUP_PARTIES – every GSTIN that counts as "Columbus Group" when it appears as a buyer.
 * COMPANIES     – the 16 selling companies, in the exact column order of the report.
 *
 * To add a company: add its GSTIN to GROUP_PARTIES, add an entry to COMPANIES,
 * and teach `identifyCompany` how its Tally heading reads.
 */

export interface GroupParty {
  gstin: string;
  name: string;
}

/** One line per distinct GSTIN (units sharing a GSTIN are one party). Order = order in the report. */
export const GROUP_PARTIES: GroupParty[] = [
  { gstin: '07GQHPM7056K1Z8', name: 'COLUMBUS GLOBAL-SHOW ROOM' },
  { gstin: '06AAACO1176E1ZT', name: 'COLUMBUS INTERNATIONAL SHOES PVT LTD' },
  { gstin: '07AACCC4849C2ZU', name: 'COLUMBUS MARKETING PVT LTD' },
  { gstin: '02AADCP5685N1Z0', name: 'COLUMBUS PREMIER SHOES PVT LTD ( BADDI )' },
  { gstin: '06AADCP5685N1ZS', name: 'COLUMBUS PREMEIR SHOES PVT LTD ( BHADURGARH )' },
  { gstin: '06AAACG0957D1Z0', name: 'GALAXY FOOTWEAR PVT LTD ( 205 )' },
  { gstin: '07AAACG0957D1ZY', name: 'GALAXY FOOTWEAR PVT LTD ( UNIT I )' },
  { gstin: '06AAACG4651N1ZG', name: 'GALAXY SPORTS SHOES PVT LTD ( UNIT 2 )' },
  { gstin: '07AAACG4651N1ZE', name: 'GALAXY SPORTS SHOE COMPANY PVT LTD  ( H - 49 )' },
  { gstin: '02AAFFH5039M1ZE', name: 'HALLELU CLM FOOTWEAR LLP' },
  { gstin: '07AACCH6970P1ZX', name: 'HALLELU GLOBAL DISTRIBUTION PVT LTD' },
  { gstin: '06AADCL1417A1Z9', name: 'LAJAWAAB SHOES PVT LTD' },
  { gstin: '06AAACM1294K1ZF', name: 'MANOCHA POLYMERS PVT LTD' },
  { gstin: '06AABCV3194N1ZW', name: 'V B MINERAL & RESIGN PVT LTD' },
];

export const GROUP_GSTINS = new Set(GROUP_PARTIES.map((p) => p.gstin));

export type CompanyId =
  | 'intl' | 'mktg' | 'prem-bhd' | 'prem-baddi'
  | 'gfw-2424' | 'gfw-205' | 'gfw-j37'
  | 'gss-206' | 'gss-h49' | 'gss-h26'
  | 'clm' | 'hgd' | 'hgd-online'
  | 'lajawaab' | 'manocha' | 'vb';

export interface Company {
  id: CompanyId;
  /** Column heading in the Excel report. */
  header: string;
  /** Two-line label used on screen. */
  short: string;
  unit: string;
  gstin: string;
}

export const COMPANIES: Company[] = [
  { id: 'intl', header: 'Columbus International Pvt Ltd', short: 'Columbus International', unit: 'Bahadurgarh', gstin: '06AAACO1176E1ZT' },
  { id: 'mktg', header: 'Columbus Marketing Pvt Ltd', short: 'Columbus Marketing', unit: 'Delhi', gstin: '07AACCC4849C2ZU' },
  { id: 'prem-bhd', header: 'Columbus Premeir Shoes Pvt Ltd - Bhadurgarh', short: 'Columbus Premier', unit: 'Bahadurgarh', gstin: '06AADCP5685N1ZS' },
  { id: 'prem-baddi', header: 'Columbus Premier Shoes Pvt Ltd - Baddi', short: 'Columbus Premier', unit: 'Baddi', gstin: '02AADCP5685N1Z0' },
  { id: 'gfw-2424', header: 'Galaxy Footwear Pvt Ltd - 2424', short: 'Galaxy Footwear', unit: '2424', gstin: '06AAACG0957D1Z0' },
  { id: 'gfw-205', header: 'Galaxy Footwear Pvt Ltd -  205', short: 'Galaxy Footwear', unit: '205', gstin: '06AAACG0957D1Z0' },
  { id: 'gfw-j37', header: 'Galaxy Footwear Pvt Ltd -  J -37', short: 'Galaxy Footwear', unit: 'J-37', gstin: '06AAACG0957D1Z0' },
  { id: 'gss-206', header: 'Galaxy Sports Shoes  Pvt Ltd -  206', short: 'Galaxy Sports Shoes', unit: '206', gstin: '06AAACG4651N1ZG' },
  { id: 'gss-h49', header: 'Galaxy Sports Shoe Company Pvt Ltd  - H - 49', short: 'Galaxy Sports Shoe Co', unit: 'H-49', gstin: '07AAACG4651N1ZE' },
  { id: 'gss-h26', header: 'Galaxy Sports Shoe Company Pvt Ltd  - H - 26', short: 'Galaxy Sports Shoe Co', unit: 'H-26', gstin: '07AAACG4651N1ZE' },
  { id: 'clm', header: 'Hallelu CLM  Footwear LLP', short: 'Hallelu CLM Footwear', unit: 'Baddi', gstin: '02AAFFH5039M1ZE' },
  { id: 'hgd', header: 'Hallelu Global Distribution Pvt Ltd', short: 'Hallelu Global', unit: 'Delhi', gstin: '07AACCH6970P1ZX' },
  { id: 'hgd-online', header: 'Hallelu Global Distribution Pvt Ltd on Line', short: 'Hallelu Global', unit: 'Online', gstin: '07AACCH6970P1ZX' },
  { id: 'lajawaab', header: 'Lajawaab Shoes Pvt Ltd', short: 'Lajawaab Shoes', unit: 'Bahadurgarh', gstin: '06AADCL1417A1Z9' },
  { id: 'manocha', header: 'Manocha Polymers Pvt Ltd', short: 'Manocha Polymers', unit: 'Bahadurgarh', gstin: '06AAACM1294K1ZF' },
  { id: 'vb', header: 'V B Mineral & Resign Pvt Ltd', short: 'V B Mineral & Resin', unit: 'Bahadurgarh', gstin: '06AABCV3194N1ZW' },
];

export const companyById = new Map(COMPANIES.map((c) => [c.id, c]));

/** "Galaxy Sports (H-49)." -> " GALAXY SPORTS H 49 " (padded so whole-word tests are simple). */
const norm = (s: string) => ` ${s.toUpperCase().replace(/[^A-Z0-9]+/g, ' ').trim()} `;

type Guess = { id: CompanyId; sure: boolean } | null;

/**
 * Works out the company from some text. `name` must hold the company name,
 * `all` may add the address lines, which carry the unit (Baddi, 205, H-49 …).
 * `sure: false` means the name matched but nothing said which unit it is.
 */
function guess(name: string, all: string): Guess {
  const n = norm(name);
  const inName = (re: RegExp) => re.test(n);
  const inAll = (re: RegExp) => re.test(n) || re.test(norm(all));
  const unit = (options: [CompanyId, RegExp][], fallback: CompanyId): Guess => {
    // The name line decides first; the address is only a second opinion.
    for (const [id, re] of options) if (inName(re)) return { id, sure: true };
    for (const [id, re] of options) if (inAll(re)) return { id, sure: true };
    return { id: fallback, sure: false };
  };

  if (inName(/ COLUMBUS INTERNATION/)) return { id: 'intl', sure: true };
  if (inName(/ COLUMBUS MARKETING/)) return { id: 'mktg', sure: true };
  if (inName(/ COLUMBUS PREM(IE|EI)R/)) {
    return unit([
      ['prem-baddi', / (BADDI|SOLAN|JHARMAJRI|HIMACHAL|H P|HP) /],
      ['prem-bhd', / (BAHADURGARH|BHADURGARH|BGARH|HSIIDC|HARYANA?|UNIT 2|UNIT II) /],
    ], 'prem-bhd');
  }
  if (inName(/ GALAXY FOOTWEAR/)) {
    return unit([['gfw-2424', / 2424 /], ['gfw-205', / 205 /], ['gfw-j37', / J ?37 /]], 'gfw-205');
  }
  if (inName(/ GALAXY SPORTS? SHOE/)) {
    return unit([['gss-206', / 206 /], ['gss-h49', / H ?49 /], ['gss-h26', / H ?26 /]], 'gss-206');
  }
  if (inName(/ HALLELU CLM/)) return { id: 'clm', sure: true };
  if (inName(/ HALLELU GLOBAL/)) return unit([['hgd-online', / ON ?LINE /]], 'hgd');
  if (inName(/ LAJAWAA?B/)) return { id: 'lajawaab', sure: true };
  if (inName(/ MANOCHA/)) return { id: 'manocha', sure: true };
  if (inName(/ V ?B MIN/)) return { id: 'vb', sure: true };
  return null;
}

export interface Identified {
  id: CompanyId | null;
  /** Set when the heading in the file and the folder name disagree. */
  conflict?: CompanyId;
}

/** Heading lines inside the file come first; the folder and file names fill any gap. */
export function identifyCompany(headingLines: string[], path: string): Identified {
  let heading: Guess = null;
  for (const line of headingLines) {
    heading = guess(line, headingLines.join(' '));
    if (heading) break;
  }
  let folder: Guess = null;
  for (const part of path.split('/').reverse()) {
    const g = guess(part, part);
    if (g && (!folder || (!folder.sure && g.sure))) folder = g;
    if (folder?.sure) break;
  }
  if (heading?.sure) {
    return folder?.sure && folder.id !== heading.id
      ? { id: heading.id, conflict: folder.id }
      : { id: heading.id };
  }
  if (heading) return { id: folder?.sure ? folder.id : heading.id };
  return { id: folder?.id ?? null };
}
