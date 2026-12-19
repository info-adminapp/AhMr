import {
  AttendanceRow,
  MasterDataRow,
  TicketReceiptRow,
  CalculationResult,
  ValidationAnomaly,
  AppSettings
} from '../types';
import { isParticipantName, isStopSignal, KNOWN_ATTENDANCE_CODES } from './parser';

// Helper to normalize names for comparison
export function normalizeName(name: string): string {
  return name
    .toLowerCase()
    .replace(/[^a-z0-9äöüß\u0600-\u06FF]/gi, '') // keep letters, numbers, German umlauts, and Arabic characters
    .trim();
}

// Keep participant name order as-is (first name in Anwesenheitsliste is already Nachname) and add a comma after the first name
export function formatNameLastFirst(name: string): string {
  const trimmed = name.trim();
  if (!trimmed || trimmed.includes(',')) return trimmed;
  const parts = trimmed.split(/\s+/).filter(Boolean);
  if (parts.length <= 1) return trimmed;
  return `${parts[0]}, ${parts.slice(1).join(' ')}`;
}

// Split participant name into { lastName (Name), firstName (Vorname) } with first token = Nachname
export function splitLastAndFirstName(name: string): { lastName: string; firstName: string } {
  const trimmed = name.trim();
  if (!trimmed) return { lastName: '', firstName: '' };
  if (trimmed.includes(',')) {
    const idx = trimmed.indexOf(',');
    return {
      lastName: trimmed.slice(0, idx).trim(),
      firstName: trimmed.slice(idx + 1).trim()
    };
  }
  const parts = trimmed.split(/\s+/).filter(Boolean);
  if (parts.length === 1) {
    return { lastName: parts[0], firstName: '' };
  }
  return {
    lastName: parts[0],
    firstName: parts.slice(1).join(' ')
  };
}

// Split a combined Adresse string (e.g. "Musterstr. 10, 73525 Schwäbisch Gmünd") into street (F5) and PLZ+Ort (F6)
export function splitAdresse(adresse?: string, fallbackStrasse?: string, fallbackPlzOrt?: string): {
  strasse?: string;
  plzOrt?: string;
} {
  if (!adresse || !adresse.trim()) {
    return {
      strasse: fallbackStrasse || undefined,
      plzOrt: fallbackPlzOrt || undefined
    };
  }
  const clean = adresse.trim();
  if (clean.includes('\n')) {
    const lines = clean.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
    return {
      strasse: lines[0] || undefined,
      plzOrt: lines.slice(1).join(', ') || undefined
    };
  }
  if (clean.includes(',')) {
    const idx = clean.indexOf(',');
    const s = clean.slice(0, idx).trim();
    const p = clean.slice(idx + 1).trim();
    return {
      strasse: s || undefined,
      plzOrt: p || undefined
    };
  }
  const plzMatch = clean.match(/^(.*?)\s+(\d{5}\s+.+)$/);
  if (plzMatch) {
    return {
      strasse: plzMatch[1].trim() || undefined,
      plzOrt: plzMatch[2].trim() || undefined
    };
  }
  return {
    strasse: clean,
    plzOrt: fallbackPlzOrt || undefined
  };
}

// Helper to calculate Levenshtein distance
export function getLevenshteinDistance(a: string, b: string): number {
  const matrix = Array.from({ length: a.length + 1 }, () => Array(b.length + 1).fill(0));
  for (let i = 0; i <= a.length; i++) matrix[i][0] = i;
  for (let j = 0; j <= b.length; j++) matrix[0][j] = j;

  for (let i = 1; i <= a.length; i++) {
    for (let j = 1; j <= b.length; j++) {
      if (a[i - 1] === b[j - 1]) {
        matrix[i][j] = matrix[i - 1][j - 1];
      } else {
        matrix[i][j] = Math.min(
          matrix[i - 1][j] + 1,
          matrix[i][j - 1] + 1,
          matrix[i - 1][j - 1] + 1
        );
      }
    }
  }
  return matrix[a.length][b.length];
}

// Normalize name tokens in sorted order so "Nachname Vorname", "Vorname Nachname", and "Nachname, Vorname" match
export function normalizeNameTokensSorted(name: string): string {
  const tokens = name
    .toLowerCase()
    .replace(/,/g, ' ')
    .split(/\s+/)
    .map(part => normalizeName(part))
    .filter(Boolean);
  if (tokens.length === 0) return '';
  return [...tokens].sort().join('|');
}

// Check if names are similar
export function areNamesSimilar(name1: string, name2: string): boolean {
  const n1 = name1.toLowerCase().trim();
  const n2 = name2.toLowerCase().trim();
  if (n1 === n2) return true;
  if (normalizeName(n1) === normalizeName(n2)) return true;

  const sorted1 = normalizeNameTokensSorted(n1);
  const sorted2 = normalizeNameTokensSorted(n2);
  if (sorted1 && sorted1 === sorted2) return true;

  const dist = getLevenshteinDistance(n1, n2);
  const maxLen = Math.max(n1.length, n2.length);
  return maxLen > 0 && (maxLen - dist) / maxLen > 0.85;
}

// Find a matching master data row with token-order & fuzzy logic fallback
export function findMatchingMasterData(
  attendanceName: string,
  masterData: MasterDataRow[]
): MasterDataRow | null {
  const normalizedAttName = normalizeName(attendanceName);

  // 1. Exact or normalized exact match
  let match = masterData.find(row =>
    row.name.toLowerCase().trim() === attendanceName.toLowerCase().trim() ||
    normalizeName(row.name) === normalizedAttName
  );
  if (match) return match;

  // 2. Token-order-insensitive match (e.g. "Nurdogan Sultan" <-> "Sultan Nurdogan" or "Nurdogan, Sultan")
  const sortedAttTokens = normalizeNameTokensSorted(attendanceName);
  if (sortedAttTokens) {
    match = masterData.find(row => normalizeNameTokensSorted(row.name) === sortedAttTokens);
    if (match) return match;
  }

  // 3. Fuzzy match
  match = masterData.find(row => areNamesSimilar(row.name, attendanceName));
  return match || null;
}

// IBAN format helper (kept for Stammdaten table indicator)
export function isValidIban(iban: string): boolean {
  const cleaned = iban.replace(/\s+/g, '').toUpperCase();
  return /^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/.test(cleaned);
}

// Week identifier (gets the Monday YYYY-MM-DD of the week containing a day)
export function getWeekIdentifier(day: number, year: number, month: number): string {
  const date = new Date(year, month, day);
  const dayOfWeek = date.getDay(); // 0 = Sunday, 1 = Monday, ..., 6 = Saturday
  const offset = dayOfWeek === 0 ? -6 : 1 - dayOfWeek;
  const monday = new Date(year, month, day + offset);

  const y = monday.getFullYear();
  const m = String(monday.getMonth() + 1).padStart(2, '0');
  const d = String(monday.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

// Helper to determine if a day is a weekend (Sat/Sun)
export function isWeekend(day: number, year: number, month: number): boolean {
  const date = new Date(year, month, day);
  const dayOfWeek = date.getDay();
  return dayOfWeek === 0 || dayOfWeek === 6;
}

// Extract whole tokens from cells (split on "/", ",", or space/semicolon/plus/pipe — NEVER on "-")
export function getTokens(cellText: string): string[] {
  if (!cellText) return [];
  return cellText
    .toUpperCase()
    .split(/[\/,;\s+|]+/)
    .map(t => t.trim())
    .filter(t => t.length > 0);
}

export type CellCodeType = 'presence' | 'aub_oaw' | 'digital' | 'non_payable' | 'unrecognized' | 'empty';

export interface CellClassification {
  type: CellCodeType;
  isPayablePresence: boolean;
  isAubOaw: boolean;
  isDigital: boolean;
  rawText: string;
  badgeLabel: string;
  tooltip: string;
  unknownTokens: string[];
}

const DEFAULT_PRESENCE_CODES = ['E', 'AG', 'EG', 'F', 'G'];

const DIGITAL_TOKENS = new Set([
  'D', 'G-D', 'E-D', 'AG-D', 'EG-D', 'VG-D', 'VG-DT',
  'GD', 'ED', 'AGD', 'EGD', 'VGD', 'VGDT', 'د'
]);

const NON_PAYABLE_LEGEND_TOKENS = new Set([
  'UE', 'U/E', 'VA', 'VG', 'P', 'SK', 'A', 'WÜ', 'FK', 'AS', 'BR',
  'SMS', '@', 'B', 'KQ', 'JC', 'N', 'غ', 'غياب'
]);

const isAubOawToken = (t: string): boolean =>
  t === 'AUB' ||
  t === 'OAW' ||
  t === 'AUB-F' ||
  t === 'OAW-F' ||
  t.startsWith('AUB-') ||
  t.startsWith('OAW-') ||
  t === 'م' ||
  t === 'مريض';

const isDigitalToken = (t: string): boolean =>
  DIGITAL_TOKENS.has(t) ||
  t.endsWith('-D') ||
  t.endsWith('/D') ||
  t.includes('-د');

// Strict classification of attendance cells:
// - Splits on "/", ",", or space (never on "-") and matches whole codes only.
// - Payable codes: E, AG, EG, F, G (plus Arabic ح / حضور).
// - "G-D", "E-D", "AG-D" are digital appointments -> NOT payable, never match G/E/AG.
// - If a cell has G-D together with AUB or OAW -> nothing is paid for that day.
// - If a cell has AUB/OAW together with a payable code (e.g. "AUB/F") -> that day IS paid.
// - Any token not in the legend is flagged in unknownTokens.
export function classifyAttendanceCell(
  cellText: string | undefined | null,
  allowedPresenceCodes?: string[]
): CellClassification {
  if (!cellText) {
    return {
      type: 'empty',
      isPayablePresence: false,
      isAubOaw: false,
      isDigital: false,
      rawText: '',
      badgeLabel: '',
      tooltip: 'Kein Eintrag: 0 € für diesen Tag',
      unknownTokens: []
    };
  }

  const raw = cellText.trim();
  if (raw === '' || raw === '-' || raw === '—' || raw === '_' || raw === '/' || raw === '.') {
    return {
      type: 'empty',
      isPayablePresence: false,
      isAubOaw: false,
      isDigital: false,
      rawText: raw,
      badgeLabel: '',
      tooltip: 'Kein relevanter Eintrag: 0 € für diesen Tag',
      unknownTokens: []
    };
  }

  const upper = raw.toUpperCase();
  const tokens = getTokens(raw);

  if (tokens.length === 0) {
    return {
      type: 'empty',
      isPayablePresence: false,
      isAubOaw: false,
      isDigital: false,
      rawText: raw,
      badgeLabel: '',
      tooltip: 'Kein Eintrag',
      unknownTokens: []
    };
  }

  const presenceCodes = (allowedPresenceCodes && allowedPresenceCodes.length > 0)
    ? allowedPresenceCodes.map(c => c.toUpperCase().trim())
    : DEFAULT_PRESENCE_CODES;

  const isPresenceToken = (t: string) =>
    presenceCodes.includes(t) || t === 'ح' || t === 'حضور';

  const unknownTokens = tokens.filter(t =>
    !isPresenceToken(t) &&
    !isDigitalToken(t) &&
    !isAubOawToken(t) &&
    !NON_PAYABLE_LEGEND_TOKENS.has(t) &&
    !KNOWN_ATTENDANCE_CODES.has(t)
  );

  const hasDigital = tokens.some(isDigitalToken);
  const hasAubOaw = tokens.some(isAubOawToken);
  const hasPresenceToken = tokens.some(isPresenceToken);
  const hasUnexcused = tokens.some(t => t === 'UE' || t === 'U/E' || t === 'غ' || t === 'غياب') ||
    upper === 'UE' || upper.replace(/\s+/g, '') === 'U/E';

  // 1. Digital / Online Exclusion (including G-D + AUB/OAW)
  if (hasDigital && (hasAubOaw || !hasPresenceToken)) {
    return {
      type: 'digital',
      isPayablePresence: false,
      isAubOaw: false,
      isDigital: true,
      rawText: raw,
      badgeLabel: 'Online/Digital',
      tooltip: hasAubOaw
        ? 'Digital / Online mit AUB/OAW (z.B. G-D + AUB): 0 € Fahrtkosten für diesen Tag'
        : 'Digital / Online (z.B. G-D, E-D, AG-D): 0 € Fahrtkosten für diesen Tag',
      unknownTokens
    };
  }

  // 2. Physical Presence (E, AG, EG, F, G) - including e.g. "AUB/F"
  if (hasPresenceToken) {
    return {
      type: 'presence',
      isPayablePresence: true,
      isAubOaw: false,
      isDigital: false,
      rawText: raw,
      badgeLabel: 'Präsenz',
      tooltip: hasAubOaw
        ? `Abrechenbarer Präsenzcode in [${raw}] (z.B. AUB/F): Tag wird vergütet.`
        : `Abrechenbarer Präsenztag [${raw}]: Fahrtkosten werden für diesen Tag berechnet.`,
      unknownTokens
    };
  }

  // 3. Sickness / Approved Absence (AUB / OAW on their own)
  if (hasAubOaw) {
    return {
      type: 'aub_oaw',
      isPayablePresence: false,
      isAubOaw: true,
      isDigital: false,
      rawText: raw,
      badgeLabel: 'AUB/OAW',
      tooltip: 'AUB / OAW (Vergütung als 1 Tag nur bei voller 5-Tage-Woche Mo–Fr)',
      unknownTokens
    };
  }

  // 4. Unexcused absence or other known non-payable legend code
  if (hasUnexcused || tokens.every(t => NON_PAYABLE_LEGEND_TOKENS.has(t) || KNOWN_ATTENDANCE_CODES.has(t))) {
    return {
      type: 'non_payable',
      isPayablePresence: false,
      isAubOaw: false,
      isDigital: false,
      rawText: raw,
      badgeLabel: hasUnexcused ? 'Unentschuldigt' : 'Kein Anspruch',
      tooltip: hasUnexcused
        ? 'Unentschuldigt gefehlt (UE): 0 € Fahrtkosten'
        : `Legenden-Code [${raw}] ohne Fahrtkostenanspruch: 0 €`,
      unknownTokens
    };
  }

  // 5. Unrecognized / Not in Legend
  return {
    type: 'unrecognized',
    isPayablePresence: false,
    isAubOaw: false,
    isDigital: false,
    rawText: raw,
    badgeLabel: 'Unbekannt',
    tooltip: `Code [${raw}] ist nicht in der Legende (${presenceCodes.join(', ')}, AUB, OAW, G-D, E-D, AG-D, UE). 0 Tage gewertet.`,
    unknownTokens: unknownTokens.length > 0 ? unknownTokens : [raw]
  };
}

// Parse receipt date string into { day, month (0-idx), year }
function parseReceiptDate(datum: string): { day: number; month?: number; year?: number } {
  const s = datum.trim();
  if (!s) return { day: -1 };
  if (s.includes('-')) {
    const parts = s.split('-');
    if (parts.length >= 3) {
      const y = parseInt(parts[0], 10);
      const m = parseInt(parts[1], 10) - 1;
      const d = parseInt(parts[2], 10);
      return { day: isNaN(d) ? -1 : d, month: isNaN(m) ? undefined : m, year: isNaN(y) ? undefined : y };
    }
  } else if (s.includes('.')) {
    const parts = s.split('.');
    if (parts.length >= 2) {
      const d = parseInt(parts[0], 10);
      const m = parseInt(parts[1], 10) - 1;
      const yRaw = parts[2] ? parseInt(parts[2], 10) : NaN;
      const y = !isNaN(yRaw) ? (yRaw < 100 ? 2000 + yRaw : yRaw) : undefined;
      return { day: isNaN(d) ? -1 : d, month: isNaN(m) ? undefined : m, year: y };
    }
  }
  return { day: -1 };
}

// Default Application Settings
export const DEFAULT_APP_SETTINGS: AppSettings = {
  deutschlandTicketCap: 63.00,
  enableCap: true,
  deutschlandTicketDailyRate: 5.00,
  carKmRate: 0.20,
  allowedPresenceCodes: ['E', 'AG', 'EG', 'F', 'G'],
  enableAubOawRule: true,
  ignoreDigitalOnAub: true,
  organizationName: 'Frauenprojekt Schwäbisch Gmünd',
  defaultPurposePrefix: 'Fahrtkosten'
};

// Perform calculations for all participants
export function runCalculation(
  attendance: AttendanceRow[],
  masterData: MasterDataRow[],
  receipts: TicketReceiptRow[],
  year: number,
  month: number, // 0-indexed, 0 = January, 11 = December
  customSettings?: Partial<AppSettings>
): {
  results: CalculationResult[];
  anomalies: ValidationAnomaly[];
  rowBreakdown: { [rowId: string]: { paymentDays: number; betragBerechnet: number } };
} {
  const settings: AppSettings = {
    ...DEFAULT_APP_SETTINGS,
    ...(customSettings || {})
  };

  const resultsMap = new Map<string, CalculationResult>();
  const rowBreakdown: { [rowId: string]: { paymentDays: number; betragBerechnet: number } } = {};
  const anomalies: ValidationAnomaly[] = [];

  // Filter and truncate at any STOP signal
  const cleanAttendance: AttendanceRow[] = [];
  for (const row of attendance) {
    if (!row.name) continue;
    if (isStopSignal(row.name)) break;
    if (
      row.name.trim() !== '' &&
      isParticipantName(row.name) &&
      normalizeName(row.name) !== '' &&
      !row.name.toLowerCase().startsWith('beispiel') &&
      row.name.toLowerCase() !== 'name tnin'
    ) {
      cleanAttendance.push(row);
    }
  }

  const cleanMasterData: MasterDataRow[] = [];
  for (const row of masterData) {
    if (!row.name) continue;
    if (isStopSignal(row.name)) break;
    if (
      row.name.trim() !== '' &&
      isParticipantName(row.name) &&
      normalizeName(row.name) !== '' &&
      !row.name.toLowerCase().startsWith('beispiel') &&
      row.name.toLowerCase() !== 'name tnin'
    ) {
      cleanMasterData.push(row);
    }
  }

  const cleanReceipts: TicketReceiptRow[] = [];
  for (const row of receipts) {
    if (!row.name && !row.datum) continue;
    if ((row.name && isStopSignal(row.name)) || (row.datum && isStopSignal(row.datum))) break;
    if (
      row.name &&
      row.name.trim() !== '' &&
      isParticipantName(row.name) &&
      normalizeName(row.name) !== '' &&
      !row.name.toLowerCase().startsWith('beispiel') &&
      row.name.toLowerCase() !== 'name tnin'
    ) {
      cleanReceipts.push(row);
    }
  }

  const matchedMasterDataIds = new Set<string>();
  const reportedMissingMaster = new Set<string>();
  const reportedSpelling = new Set<string>();
  const reportedUnrecognized = new Set<string>();

  for (const attRow of cleanAttendance) {
    const pName = attRow.name.trim();
    const normPName = normalizeName(pName);
    if (!normPName) continue;

    const masterRow = findMatchingMasterData(pName, cleanMasterData);

    // Identify vehicle and parameters (use defaults for live grid preview if master data is missing)
    const vehicle = masterRow?.verkehrsmittel?.trim() || 'Deutschlandticket';
    const km = masterRow?.km || 0;
    const daysInMonth = new Date(year, month + 1, 0).getDate();

    const countedDays: number[] = [];
    const aubOawDaysByWeek: { [weekId: string]: number[] } = {};
    const stepDetailsArray: string[] = [];
    const rowTriggeredRules: string[] = [];
    const digitalIgnoredDays: number[] = [];
    const aubPartialDays: number[] = [];

    const presenceCodes = (settings.allowedPresenceCodes && settings.allowedPresenceCodes.length > 0)
      ? settings.allowedPresenceCodes.map(c => c.toUpperCase().trim())
      : DEFAULT_PRESENCE_CODES;

    for (let day = 1; day <= daysInMonth; day++) {
      const cell = attRow.days[day];
      if (!cell) continue;
      if (isWeekend(day, year, month)) continue;

      const classification = classifyAttendanceCell(cell, presenceCodes);
      if (classification.type === 'empty') continue;

      // Warn about any unknown token not in the legend (even if cell also had another valid token)
      if (classification.unknownTokens.length > 0) {
        for (const unk of classification.unknownTokens) {
          const anomalyKey = `unrec-${normPName}-${day}-${unk}`;
          if (!reportedUnrecognized.has(anomalyKey)) {
            reportedUnrecognized.add(anomalyKey);
            anomalies.push({
              id: `anomaly-${anomalyKey}-${anomalies.length}`,
              type: 'unrecognized_attendance_code',
              severity: 'warning',
              title: `Code nicht in der Legende (Tag ${String(day).padStart(2, '0')}): "${unk}" (${pName})`,
              description: `Der Eintrag "${cell}" enthält den unbekannten Code "${unk}", der nicht in der Legende steht.`,
              affectedName: pName
            });
          }
        }
      }

      if (classification.type === 'digital') {
        digitalIgnoredDays.push(day);
        stepDetailsArray.push(`Tag ${String(day).padStart(2, '0')}: Code [${cell}] ist digital/online → 0 €.`);
        continue;
      }

      if (classification.type === 'non_payable') {
        stepDetailsArray.push(`Tag ${String(day).padStart(2, '0')}: Code [${cell}] nicht erstattungsfähig → 0 €.`);
        continue;
      }

      if (classification.type === 'presence') {
        countedDays.push(day);
        stepDetailsArray.push(`Tag ${String(day).padStart(2, '0')}: Code [${cell}] als Präsenz anerkannt → +1 Zahlungstag.`);
        continue;
      }

      if (classification.type === 'aub_oaw') {
        if (settings.enableAubOawRule) {
          const weekId = getWeekIdentifier(day, year, month);
          if (!aubOawDaysByWeek[weekId]) aubOawDaysByWeek[weekId] = [];
          aubOawDaysByWeek[weekId].push(day);
          stepDetailsArray.push(`Tag ${String(day).padStart(2, '0')}: Code [${cell}] erfasst als AUB/OAW → Prüfung auf volle Mo–Fr-Woche.`);
        } else {
          stepDetailsArray.push(`Tag ${String(day).padStart(2, '0')}: Code [${cell}] (AUB/OAW) → nicht erstattungsfähig (0 €).`);
        }
        continue;
      }

      // Unrecognized
      stepDetailsArray.push(`Tag ${String(day).padStart(2, '0')}: Code [${cell}] nicht in Legende → 0 Zahlungstage.`);
    }

    if (countedDays.length > 0) {
      rowTriggeredRules.push(`Präsenzcodes (${presenceCodes.join('/')}): Tage ${countedDays.map(d => String(d).padStart(2, '0')).join(', ')}`);
    }
    if (digitalIgnoredDays.length > 0) {
      rowTriggeredRules.push(`Digital/Online ausgeschlossen: Tage ${digitalIgnoredDays.map(d => String(d).padStart(2, '0')).join(', ')}`);
    }

    const isDeutschlandticket = /deutschland/i.test(vehicle);
    const isAuto = /auto/i.test(vehicle) || /pkw/i.test(vehicle);
    const isEinzelticket = /einzel/i.test(vehicle);
    const isNoEntitlement = /kein/i.test(vehicle) || /ohne/i.test(vehicle) || /nein/i.test(vehicle) || /nicht berechtigt/i.test(vehicle);

    // AUB / OAW weekly rule:
    // Paid only if ALL working days (Mon–Fri = 5 days) of that calendar week have AUB/OAW.
    // Counts as 1 payable day (for Deutschlandticket and Auto/Pkw), and the "x" goes on the first day of that week inside the month.
    let totalAubOawPaidDays = 0;
    const activatedWeeksList: string[] = [];
    const aubMarkedDays: number[] = [];

    for (const weekId of Object.keys(aubOawDaysByWeek).sort()) {
      const daysInWeek = [...aubOawDaysByWeek[weekId]].sort((a, b) => a - b);
      if (daysInWeek.length >= 5) {
        const firstDayInMonth = daysInWeek[0];
        if (!isEinzelticket && !isNoEntitlement) {
          totalAubOawPaidDays += 1;
          activatedWeeksList.push(weekId);
          aubMarkedDays.push(firstDayInMonth);
          stepDetailsArray.push(`Woche ab ${weekId}: Alle 5 Werktage (Mo–Fr) AUB/OAW → +1 Zahlungstag (x am Tag ${String(firstDayInMonth).padStart(2, '0')}).`);
          rowTriggeredRules.push(`AUB/OAW-Woche Mo–Fr vollständig (ab ${weekId}) → +1 Tag (x am ${String(firstDayInMonth).padStart(2, '0')}.)`);
        } else {
          stepDetailsArray.push(`Woche ab ${weekId}: Alle 5 Werktage AUB/OAW → bei ${vehicle} nicht erstattungsfähig (0 Tage).`);
          rowTriggeredRules.push(`AUB/OAW-Woche Mo–Fr (ab ${weekId}) → bei ${vehicle} nicht erstattungsfähig`);
        }
      } else {
        aubPartialDays.push(...daysInWeek);
        stepDetailsArray.push(`Woche ab ${weekId}: Nur ${daysInWeek.length}/5 Werktage AUB/OAW → 0 Zahlungstage.`);
      }
    }

    if (aubPartialDays.length > 0) {
      rowTriggeredRules.push(`Unvollständige AUB/OAW-Woche (${aubPartialDays.map(d => String(d).padStart(2, '0')).join(', ')}) → 0 Tage`);
    }

    const dailyRate =
      settings.deutschlandTicketDailyRate !== undefined && !isNaN(Number(settings.deutschlandTicketDailyRate))
        ? Number(settings.deutschlandTicketDailyRate)
        : 5.0;
    const kmRate =
      settings.carKmRate !== undefined && !isNaN(Number(settings.carKmRate))
        ? Number(settings.carKmRate)
        : 0.20;

    let effectivePaymentDays = 0;
    let payableDaysList: number[] = [];
    let dayAmountOverrides: { [day: number]: number } = {};
    let rowBetragBerechnet = 0;

    if (isNoEntitlement) {
      effectivePaymentDays = 0;
      payableDaysList = [];
      rowBetragBerechnet = 0;
      rowTriggeredRules.push('Kein Fahrtkostenanspruch (0,00 €)');
    } else if (isEinzelticket) {
      const targetName = masterRow ? masterRow.name : pName;
      const normalizedTargetName = normalizeName(targetName);
      const receiptByDay: { [day: number]: number } = {};

      cleanReceipts.forEach(r => {
        const matchesName = normalizeName(r.name) === normalizedTargetName || areNamesSimilar(r.name, targetName);
        const isVollstandig = r.status && r.status.trim().toLowerCase() === 'vollständig';
        if (!matchesName || !isVollstandig || !r.betrag || r.betrag <= 0) return;

        const parsedDate = r.datum ? parseReceiptDate(r.datum) : { day: -1 };
        const rDay = parsedDate.day;
        if (rDay < 1 || rDay > daysInMonth) return;
        if (parsedDate.month !== undefined && parsedDate.month !== month) return;
        if (parsedDate.year !== undefined && parsedDate.year !== year) return;

        // Must also be a payable presence day (not AUB/OAW, not digital, not weekend)
        if (countedDays.includes(rDay)) {
          receiptByDay[rDay] = (receiptByDay[rDay] || 0) + r.betrag;
        }
      });

      payableDaysList = Object.keys(receiptByDay).map(Number).sort((a, b) => a - b);
      dayAmountOverrides = receiptByDay;
      effectivePaymentDays = payableDaysList.length;
      rowBetragBerechnet = Object.values(receiptByDay).reduce((sum, v) => sum + v, 0);

      const unreceiptedDays = countedDays.filter(d => !payableDaysList.includes(d));
      if (payableDaysList.length > 0) {
        rowTriggeredRules.push(`Einzelticket mit gültigem Beleg: ${payableDaysList.map(d => `${String(d).padStart(2, '0')}. (${receiptByDay[d].toFixed(2).replace('.', ',')} €)`).join(', ')}`);
      }
      if (unreceiptedDays.length > 0) {
        rowTriggeredRules.push(`Präsenztage ohne Beleg nicht markiert: Tage ${unreceiptedDays.map(d => String(d).padStart(2, '0')).join(', ')}`);
        if (masterRow) {
          anomalies.push({
            id: `missing-receipts-${normPName}-${anomalies.length}`,
            type: 'missing_receipts',
            severity: 'warning',
            title: `Fehlende Einzelticket-Belege für "${masterRow.name}"`,
            description: `Für Präsenztag(e) ${unreceiptedDays.map(d => String(d).padStart(2, '0')).join(', ')} liegen keine vollständigen Einzelticket-Nachweise im gewählten Monat vor.`,
            affectedName: masterRow.name
          });
        }
      }
    } else if (isAuto) {
      // Pkw / Auto: physical presence days + 1 day per full Mon-Fri AUB/OAW week
      payableDaysList = Array.from(new Set([...countedDays, ...aubMarkedDays])).sort((a, b) => a - b);
      effectivePaymentDays = payableDaysList.length;
      rowBetragBerechnet = kmRate * km * effectivePaymentDays;
      const oneWayKm = km / 2;
      rowTriggeredRules.push(`Pkw (${oneWayKm} km einfach × 2 × ${kmRate.toFixed(2).replace('.', ',')} € × ${effectivePaymentDays} Tage)`);
    } else {
      // Deutschlandticket (default): physical presence days + 1 day per full Mon-Fri AUB/OAW week
      payableDaysList = Array.from(new Set([...countedDays, ...aubMarkedDays])).sort((a, b) => a - b);
      effectivePaymentDays = payableDaysList.length;
      rowBetragBerechnet = dailyRate * effectivePaymentDays;
      if (isDeutschlandticket) {
        rowTriggeredRules.push(`Deutschlandticket (${dailyRate.toFixed(2).replace('.', ',')} € × ${effectivePaymentDays} Tage)`);
      }
    }

    // Store live row breakdown for the interactive attendance table
    rowBreakdown[attRow.id] = {
      paymentDays: effectivePaymentDays,
      betragBerechnet: rowBetragBerechnet
    };

    if (!masterRow) {
      if (!reportedMissingMaster.has(normPName)) {
        reportedMissingMaster.add(normPName);
        anomalies.push({
          id: `missing-master-${normPName}-${anomalies.length}`,
          type: 'missing_master_data',
          severity: 'error',
          title: `Fehlt in Stammdaten: "${pName}"`,
          description: `Die Teilnehmerin ist in der Anwesenheitsliste (${countedDays.length} Präsenztag(e) gefunden), fehlt aber in den Stammdaten. Bitte in Stammdaten ergänzen.`,
          affectedName: pName,
          actionLabel: 'Als Stammdaten-Eintrag hinzufügen'
        });
      }
      continue;
    }

    matchedMasterDataIds.add(masterRow.id);

    // Spelling warning
    if (masterRow.name !== pName) {
      if (!reportedSpelling.has(normPName)) {
        reportedSpelling.add(normPName);
        anomalies.push({
          id: `spelling-${normPName}-${anomalies.length}`,
          type: 'spelling_mismatch',
          severity: 'warning',
          title: `Abweichende Schreibweise: "${pName}" vs. "${masterRow.name}"`,
          description: `In der Anwesenheitsliste heißt sie "${pName}", in den Stammdaten jedoch "${masterRow.name}". Bitte prüfen Sie, ob es sich um dieselbe Person handelt.`,
          affectedName: pName
        });
      }
    }

    // Consolidate into resultsMap
    const consolidationKey = masterRow.id;
    const stepsDesc = `**Details für ${attRow.name}:**\n${stepDetailsArray.join('\n')}`;

    if (resultsMap.has(consolidationKey)) {
      const existing = resultsMap.get(consolidationKey)!;
      existing.payableDaysList = Array.from(new Set([...existing.payableDaysList, ...payableDaysList])).sort((a, b) => a - b);
      for (const [dKey, amt] of Object.entries(dayAmountOverrides)) {
        const dNum = Number(dKey);
        existing.dayAmountOverrides[dNum] = (existing.dayAmountOverrides[dNum] || 0) + amt;
      }
      existing.zahlungstage = existing.payableDaysList.length;
      if (isEinzelticket) {
        existing.betragBerechnet = Object.values(existing.dayAmountOverrides).reduce((s, v) => s + v, 0);
      } else if (isAuto) {
        existing.betragBerechnet = kmRate * km * existing.zahlungstage;
      } else if (isNoEntitlement) {
        existing.betragBerechnet = 0;
      } else {
        existing.betragBerechnet = dailyRate * existing.zahlungstage;
      }

      if (!existing.attendanceRowIds) existing.attendanceRowIds = [];
      existing.attendanceRowIds.push(attRow.id);
      if (!existing.attendanceNames) existing.attendanceNames = [];
      if (!existing.attendanceNames.includes(pName)) {
        existing.attendanceNames.push(pName);
      }
      existing.triggeredRules = Array.from(new Set([...existing.triggeredRules, ...rowTriggeredRules]));
      existing.steps.countedDays = Array.from(new Set([...existing.steps.countedDays, ...countedDays])).sort((a, b) => a - b);
      existing.steps.activatedWeeks = Array.from(new Set([...existing.steps.activatedWeeks, ...activatedWeeksList])).sort();
      existing.steps.aubMarkedDays = Array.from(new Set([...existing.steps.aubMarkedDays, ...aubMarkedDays])).sort((a, b) => a - b);
      existing.steps.details += `\n\n${stepsDesc}`;
    } else {
      const masterTokensSorted = normalizeNameTokensSorted(masterRow.name);
      const attTokensSorted = normalizeNameTokensSorted(pName);
      const masterFirstToken = normalizeName(masterRow.name.trim().split(/[\s,]+/)[0] || '');
      const attFirstToken = normalizeName(pName.trim().split(/[\s,]+/)[0] || '');
      const preferAttendanceOrder =
        !masterRow.name.includes(',') &&
        Boolean(masterTokensSorted) &&
        masterTokensSorted === attTokensSorted &&
        masterFirstToken !== attFirstToken;

      resultsMap.set(consolidationKey, {
        attendanceRowIds: [attRow.id],
        attendanceNames: [pName],
        masterRowId: masterRow.id,
        name: preferAttendanceOrder ? pName : masterRow.name,
        verkehrsmittel: vehicle,
        zahlungstage: effectivePaymentDays,
        berechnungsgrundlage: `Berechnet aus Einzeleingaben`,
        betragBerechnet: rowBetragBerechnet,
        betragAusgezahlt: 0,
        deckelAngewendet: false,
        payableDaysList: [...payableDaysList],
        dayAmountOverrides: { ...dayAmountOverrides },
        triggeredRules: [...rowTriggeredRules],
        massnahme: masterRow.massnahme,
        vergabenummer: masterRow.vergabenummer,
        massnahmestandort: masterRow.massnahmestandort,
        seminarleiter: masterRow.seminarleiter,
        adresse: masterRow.adresse,
        aktenzeichen: masterRow.aktenzeichen,
        ...splitAdresse(masterRow.adresse, masterRow.strasse, masterRow.plzOrt),
        kmHinUndRueck: km,
        kmEinfacheStrecke: km / 2,
        steps: {
          countedDays: [...countedDays],
          activatedWeeks: [...activatedWeeksList],
          aubMarkedDays: [...aubMarkedDays],
          details: stepsDesc
        }
      });
    }
  }

  // Finalize results (apply monthly cap)
  const results = Array.from(resultsMap.values()).map(res => {
    const maxCap = Number(settings.deutschlandTicketCap) || 63.00;
    res.deckelAngewendet = settings.enableCap ? res.betragBerechnet > maxCap : false;
    res.betragAusgezahlt = res.deckelAngewendet ? maxCap : res.betragBerechnet;
    res.berechnungsgrundlage = `${res.zahlungstage} Tage (Gesamt)`;

    if (res.deckelAngewendet) {
      res.triggeredRules.push(`Monatsdeckel (${maxCap.toFixed(2).replace('.', ',')} €) angewendet`);
    }

    if (res.attendanceNames && res.attendanceNames.length > 1) {
      const distinctNormalized = new Set(res.attendanceNames.map(n => normalizeName(n)));
      if (distinctNormalized.size > 1) {
        anomalies.push({
          id: `multi-match-${normalizeName(res.name)}-${anomalies.length}`,
          type: 'spelling_mismatch',
          severity: 'warning',
          title: `Zusammenführung: Mehrere Personen?`,
          description: `Für "${res.name}" wurden Daten von verschiedenen Namen aus der Anwesenheitsliste zusammengeführt: ${res.attendanceNames.join(', ')}. Bitte prüfen Sie, ob dies korrekt ist.`,
          affectedName: res.name
        });
      }
    }

    return res;
  });

  return { results, anomalies, rowBreakdown };
}
