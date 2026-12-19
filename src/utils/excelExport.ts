import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import {
  CalculationResult,
  ExcelVerificationReport,
  ExcelVerificationSheetResult,
  FahrtkostenMode
} from '../types';
import { formatNameLastFirst, splitAdresse, splitLastAndFirstName } from './calculation';

export const MONTH_NAMES_DE = [
  'Januar', 'Februar', 'März', 'April', 'Mai', 'Juni',
  'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'
];

const MONTH_SHORT_DE = [
  'Jan', 'Feb', 'Mrz', 'Apr', 'Mai', 'Jun',
  'Jul', 'Aug', 'Sep', 'Okt', 'Nov', 'Dez'
];

// Sanitize worksheet name for Excel (max 31 chars, no \ / ? * [ ] :, unique)
export function sanitizeSheetName(rawName: string, usedNames: Set<string>): string {
  let base = rawName
    .replace(/[\\/?*\[\]:]/g, ' ')
    .replace(/^'+|'+$/g, '')
    .replace(/\s+/g, ' ')
    .trim();

  if (!base) base = 'Teilnehmerin';
  if (base.toLowerCase() === 'tabelle1' || base.toLowerCase() === 'tabelle2' || base.toLowerCase() === 'übersicht') {
    base = `${base}_TN`;
  }

  let candidate = base.slice(0, 31).trim();
  let counter = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const suffix = `_${counter}`;
    candidate = base.slice(0, 31 - suffix.length).trim() + suffix;
    counter++;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

// Escape worksheet name for Excel cross-sheet references
function quoteSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

// Thin border helper
const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FF000000' } },
  left: { style: 'thin', color: { argb: 'FF000000' } },
  bottom: { style: 'thin', color: { argb: 'FF000000' } },
  right: { style: 'thin', color: { argb: 'FF000000' } }
};

const LIGHT_BLUE_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF9BC2E6' }
};

const GRAY_HEADER_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFBFBFBF' }
};

const DARK_HEADER_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF1F2937' }
};

const GREEN_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF92D050' }
};

const ORANGE_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFFC000' }
};

const CURRENCY_FMT = '#,##0.00 "€"';

export interface VorlageMeta {
  massnahme: string;
  vergabenummer: string;
  massnahmestandort: string;
  seminarleiter: string;
}

export interface OverviewMeta extends VorlageMeta {
  rgnr?: string;
}

export const MASSNAHME_PRESETS: {
  massnahme: string;
  vergabenummer: string;
  massnahmestandort: string;
}[] = [
  {
    massnahme: 'Frauenprojekt Aalen',
    vergabenummer: '2024-LRA-V-53-14, Los 1',
    massnahmestandort: 'Stuttgarter Straße 6, 73430 Aalen'
  },
  {
    massnahme: 'Frauenprojekt Ellwangen',
    vergabenummer: '2024-LRA-V-53-14, Los 1',
    massnahmestandort: 'Spitalstraße 17, 73479 Ellwangen'
  },
  {
    massnahme: 'Frauenprojekt Schwäbisch Gmünd',
    vergabenummer: '2024-LRA-V-53-14, Los 2',
    massnahmestandort: 'Sebaldstr. 9, 73525 Schwäbisch Gmünd'
  },
  {
    massnahme: 'Einzelcoaching Aalen',
    vergabenummer: '2026-LRA-V-53-03, Los 1',
    massnahmestandort: 'Aalstr. 14/1, 73430 Aalen'
  },
  {
    massnahme: 'Einzelcoaching Ellwangen',
    vergabenummer: '2026-LRA-V-53-04, Los 1',
    massnahmestandort: 'Spitalstraße 17, 73479 Ellwangen'
  },
  {
    massnahme: 'Einzelcoaching Schwäbisch Gmünd',
    vergabenummer: '2026-LRA-V-53-03, Los 2',
    massnahmestandort: 'Sebaldstr. 9, 73525 Schwäbisch Gmünd'
  },
  {
    massnahme: 'Integration + Aalen',
    vergabenummer: '2024-LRA-V-53-08',
    massnahmestandort: 'Stuttgarter Straße 6, 73430 Aalen'
  },
  {
    massnahme: 'Integration + Schwäbisch Gmünd',
    vergabenummer: '2025-LRA-V-53-04',
    massnahmestandort: 'Sebaldstr. 9, 73525 Schwäbisch Gmünd'
  },
  {
    massnahme: 'Bewerbercafé Aalen',
    vergabenummer: '2025-LRA-V-53-03, Los 1',
    massnahmestandort: 'Stuttgarter Straße 6, 73430 Aalen'
  },
  {
    massnahme: 'Kompass Schwäbisch Gmünd',
    vergabenummer: '',
    massnahmestandort: 'Sebaldstr. 9, 73525 Schwäbisch Gmünd'
  }
];

export const SEMINARLEITER_PRESETS: string[] = [
  'Mrashaha Ahmad',
  'Herr Engalefried',
  'Herr Pflüger',
  'Frau Limani'
];

// Create the lookup sheet Tabelle2 (used when no custom template is uploaded)
function buildTabelle2(wb: ExcelJS.Workbook, results: CalculationResult[] = []): ExcelJS.Worksheet {
  const ws = wb.addWorksheet('Tabelle2');
  ws.columns = [
    { width: 34 },
    { width: 28 },
    { width: 34 }
  ];

  ws.getCell('A1').value = 'Maßnahme';
  ws.getCell('B1').value = 'Vergabenummer';
  ws.getCell('C1').value = 'Maßnahmestandort';
  ['A1', 'B1', 'C1'].forEach(ref => {
    const c = ws.getCell(ref);
    c.font = { name: 'Calibri', size: 10, bold: true };
    c.fill = GRAY_HEADER_FILL;
    c.border = THIN_BORDER;
  });

  const combinedRows: { massnahme: string; vergabenummer: string; massnahmestandort: string }[] = [
    ...MASSNAHME_PRESETS
  ];
  results.forEach(r => {
    const m = r.massnahme?.trim();
    if (!m) return;
    if (!combinedRows.some(row => row.massnahme.toLowerCase() === m.toLowerCase())) {
      combinedRows.push({
        massnahme: m,
        vergabenummer: r.vergabenummer?.trim() || m,
        massnahmestandort: r.massnahmestandort?.trim() || ''
      });
    }
  });

  combinedRows.forEach((preset, idx) => {
    const r = idx + 2;
    ws.getCell(`A${r}`).value = preset.massnahme;
    ws.getCell(`B${r}`).value = preset.vergabenummer;
    ws.getCell(`C${r}`).value = preset.massnahmestandort;
    ['A', 'B', 'C'].forEach(col => {
      const c = ws.getCell(`${col}${r}`);
      c.font = { name: 'Calibri', size: 10 };
      c.border = THIN_BORDER;
    });
  });

  return ws;
}

const QUITTUNG_BLUE = 'FF4A639C';
const QUITTUNG_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFDCE1F2' }
};
const QUITTUNG_WHITE_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFFFFFF' }
};

function intToGermanWords(n: number, isUnitOneFeminine = false): string {
  const ones = [
    '', isUnitOneFeminine ? 'eine' : 'ein', 'zwei', 'drei', 'vier', 'fünf',
    'sechs', 'sieben', 'acht', 'neun', 'zehn', 'elf', 'zwölf', 'dreizehn',
    'vierzehn', 'fünfzehn', 'sechzehn', 'siebzehn', 'achtzehn', 'neunzehn'
  ];
  const tens = [
    '', '', 'zwanzig', 'dreißig', 'vierzig', 'fünfzig',
    'sechzig', 'siebzig', 'achtzig', 'neunzig'
  ];

  if (n === 0) return 'null';
  if (n < 20) return ones[n];
  if (n < 100) {
    const t = Math.floor(n / 10);
    const o = n % 10;
    if (o === 0) return tens[t];
    const unitWord = o === 1 ? 'ein' : ones[o];
    return `${unitWord}und${tens[t]}`;
  }
  if (n < 1000) {
    const h = Math.floor(n / 100);
    const rem = n % 100;
    const hWord = h === 1 ? 'einhundert' : `${ones[h]}hundert`;
    return rem === 0 ? hWord : `${hWord}${intToGermanWords(rem, isUnitOneFeminine)}`;
  }
  if (n < 1000000) {
    const th = Math.floor(n / 1000);
    const rem = n % 1000;
    const thWord = th === 1 ? 'eintausend' : `${intToGermanWords(th)}tausend`;
    return rem === 0 ? thWord : `${thWord}${intToGermanWords(rem, isUnitOneFeminine)}`;
  }
  return String(n);
}

export function amountToGermanWords(amount: number): string {
  const safe = Math.max(0, Math.round(amount * 100));
  const euros = Math.floor(safe / 100);
  const cents = safe % 100;

  const euroWord = intToGermanWords(euros);
  const capEuro = euroWord.charAt(0).toUpperCase() + euroWord.slice(1);
  if (cents === 0) {
    return `${capEuro} Euro`;
  }
  const centWord = intToGermanWords(cents);
  return `${capEuro} Euro ${centWord} Cent`;
}

export function extractCityFromStandort(standort?: string): string {
  if (!standort || !standort.trim()) return '';
  const cleaned = standort.trim();
  const afterComma = cleaned.includes(',') ? cleaned.split(',').slice(1).join(',').trim() : cleaned;
  return afterComma.replace(/^\d{5}\s+/, '').trim() || cleaned;
}

export interface QuittungEntryData {
  day: number;
  amount: number;
  dateStr: string;
  receiptNo: string;
  monthName: string;
  year: number;
  amountInWords: string;
  vonText: string;
  fuerText: string;
  reasonText: string;
  ortDatumText: string;
  fileName: string;
}

export function getParticipantQuittungEntries(
  res: CalculationResult,
  year: number,
  month: number,
  dailyRate: number
): QuittungEntryData[] {
  const isAuto = /auto/i.test(res.verkehrsmittel) || /pkw/i.test(res.verkehrsmittel);
  const isEinzelticket = /einzel/i.test(res.verkehrsmittel);
  const isNoEntitlement =
    /kein/i.test(res.verkehrsmittel) ||
    /ohne/i.test(res.verkehrsmittel) ||
    /nein/i.test(res.verkehrsmittel) ||
    /nicht berechtigt/i.test(res.verkehrsmittel);
  const isDeutschlandticket = !isAuto && !isEinzelticket && !isNoEntitlement;

  const c11Val = isDeutschlandticket ? dailyRate : 0;
  const oneWayKm = isAuto ? (res.kmEinfacheStrecke || 0) : 0;
  const g11Val = isAuto && oneWayKm > 0 ? oneWayKm * 2 * 0.2 : 0;

  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const payableSet = new Set(res.payableDaysList || []);

  const monthName = MONTH_NAMES_DE[month] || String(month + 1);
  const mm = String(month + 1).padStart(2, '0');
  const massnahmeVal = res.massnahme?.trim() || '';
  const presetMatch = massnahmeVal
    ? MASSNAHME_PRESETS.find(p => p.massnahme.toLowerCase() === massnahmeVal.toLowerCase())
    : undefined;
  const standortVal = res.massnahmestandort?.trim() || presetMatch?.massnahmestandort || '';
  const ort = extractCityFromStandort(standortVal);
  const vonText = massnahmeVal ? `AJO e.V. (${massnahmeVal})` : 'AJO e.V.';
  const fuerText = formatNameLastFirst(res.name);
  const safePersonSlug = fuerText
    .replace(/[^\p{L}\p{N}]+/gu, '_')
    .replace(/^_+|_+$/g, '') || 'Teilnehmer';

  const entries: QuittungEntryData[] = [];
  let seq = 1;

  for (let d = 1; d <= daysInMonth; d++) {
    if (!payableSet.has(d)) continue;
    let amount = 0;
    if (isEinzelticket) {
      const price = res.dayAmountOverrides[d] || 0;
      if (price <= 0) continue;
      amount = price;
    } else {
      amount = c11Val + g11Val;
      if (amount <= 0) continue;
    }

    const dd = String(d).padStart(2, '0');
    const dateStr = `${dd}.${mm}.${year}`;
    const receiptNo = `${mm}/${year}-${String(seq).padStart(2, '0')}`;
    const ortDatumText = ort ? `${ort}, ${dateStr}` : dateStr;

    entries.push({
      day: d,
      amount,
      dateStr,
      receiptNo,
      monthName,
      year,
      amountInWords: amountToGermanWords(amount),
      vonText,
      fuerText,
      reasonText: `Fahrtkosten (${monthName} ${year} – ${dateStr})`,
      ortDatumText,
      fileName: `Quittung_${seq}_${safePersonSlug}_${dd}.${mm}.${year}.png`
    });
    seq++;
  }

  return entries;
}

function applyBoxBorder(
  ws: ExcelJS.Worksheet,
  startRow: number,
  endRow: number,
  startCol: number,
  endCol: number,
  styleFn: (r: number, c: number) => Partial<ExcelJS.Borders>
): void {
  for (let r = startRow; r <= endRow; r++) {
    for (let c = startCol; c <= endCol; c++) {
      ws.getCell(r, c).border = styleFn(r, c);
    }
  }
}

// Create one standalone worksheet tab ("Quittung 1", "Quittung 2", ...) for every payable day ("x")
function addQuittungSheetsForParticipant(
  wb: ExcelJS.Workbook,
  participantSheetName: string,
  res: CalculationResult,
  year: number,
  month: number,
  dayItems: { day: number; srcRow: number; amount: number }[],
  nextQuittungNumber: number,
  usedNames: Set<string>
): { sheets: ExcelJS.Worksheet[]; nextNumber: number } {
  if (dayItems.length === 0) return { sheets: [], nextNumber: nextQuittungNumber };

  const monthName = MONTH_NAMES_DE[month] || String(month + 1);
  const mm = String(month + 1).padStart(2, '0');
  const massnahmeVal = res.massnahme?.trim() || '';
  const presetMatch = massnahmeVal
    ? MASSNAHME_PRESETS.find(p => p.massnahme.toLowerCase() === massnahmeVal.toLowerCase())
    : undefined;
  const standortVal = res.massnahmestandort?.trim() || presetMatch?.massnahmestandort || '';
  const ort = extractCityFromStandort(standortVal);
  const vonText = massnahmeVal ? `AJO e.V. (${massnahmeVal})` : 'AJO e.V.';
  const fuerText = formatNameLastFirst(res.name);
  const qSrcSheet = quoteSheetName(participantSheetName);

  const thinBlue: ExcelJS.Border = { style: 'thin', color: { argb: QUITTUNG_BLUE } };
  const medBlue: ExcelJS.Border = { style: 'medium', color: { argb: QUITTUNG_BLUE } };

  const createdSheets: ExcelJS.Worksheet[] = [];
  let currentNumber = nextQuittungNumber;

  dayItems.forEach((item, idx) => {
    let tabName = `Quittung ${currentNumber}`;
    while (usedNames.has(tabName.toLowerCase())) {
      currentNumber++;
      tabName = `Quittung ${currentNumber}`;
    }
    usedNames.add(tabName.toLowerCase());
    currentNumber++;

    const ws = wb.addWorksheet(tabName);
    ws.views = [{ showGridLines: false }];
    ws.pageSetup = {
      paperSize: 9, // A4
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1
    };

    ws.columns = [
      { width: 4 },   // A: left margin
      { width: 15 },  // B: Labels (Nr., EUR in Worten, von, für, Ort/Datum)
      { width: 18 },  // C
      { width: 18 },  // D
      { width: 18 },  // E
      { width: 18 },  // F: Right box starts
      { width: 14 },  // G
      { width: 14 },  // H
      { width: 14 },  // I: Amount value starts
      { width: 14 },  // J: Amount value ends
      { width: 4 }    // K: right margin
    ];

    const dd = String(item.day).padStart(2, '0');
    const dateStr = `${dd}.${mm}.${year}`;
    const receiptNo = `${mm}/${year}-${String(idx + 1).padStart(2, '0')}`;
    const ortDatumStr = ort ? `${ort}, ${dateStr}` : dateStr;

    const rTitle = 2;    // Quittung heading
    const rNetto = 3;    // Netto EUR
    const rMwst = 4;     // + 0 %MwSt./EUR
    const rTotal = 5;    // Nr. | Gesamt EUR
    const rWords = 6;    // EUR in Worten
    const rVon = 7;      // von
    const rFuer = 8;     // für
    const rReason = 9;   // Fahrtkosten (...) dankend erhalten.
    const rOrt = 10;     // Ort/Datum
    const rFooter = 11;  // Buchungsvermerke | Stempel/Unterschrift

    ws.getRow(1).height = 16;
    ws.getRow(rTitle).height = 42;
    ws.getRow(rNetto).height = 34;
    ws.getRow(rMwst).height = 34;
    ws.getRow(rTotal).height = 36;
    ws.getRow(rWords).height = 38;
    ws.getRow(rVon).height = 38;
    ws.getRow(rFuer).height = 38;
    ws.getRow(rReason).height = 38;
    ws.getRow(rOrt).height = 38;
    ws.getRow(rFooter).height = 28;

    // Title Row: "Quittung"
    ws.mergeCells(`F${rTitle}:J${rTitle}`);
    const titleCell = ws.getCell(`F${rTitle}`);
    titleCell.value = 'Quittung';
    titleCell.font = { name: 'Calibri', size: 26, bold: true, color: { argb: QUITTUNG_BLUE } };
    titleCell.alignment = { horizontal: 'right', vertical: 'middle' };

    // Right Box Row 1: Netto EUR (F..J, shaded lavender)
    ws.mergeCells(`F${rNetto}:H${rNetto}`);
    ws.mergeCells(`I${rNetto}:J${rNetto}`);
    const nettoLabel = ws.getCell(`F${rNetto}`);
    nettoLabel.value = 'Netto EUR';
    nettoLabel.font = { name: 'Calibri', size: 11, color: { argb: QUITTUNG_BLUE } };
    nettoLabel.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    const nettoVal = ws.getCell(`I${rNetto}`);
    nettoVal.value = { formula: `${qSrcSheet}!C${item.srcRow}`, result: item.amount };
    nettoVal.numFmt = CURRENCY_FMT;
    nettoVal.font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FF000000' } };
    nettoVal.alignment = { horizontal: 'right', vertical: 'middle' };

    for (let c = 6; c <= 10; c++) {
      ws.getCell(rNetto, c).fill = QUITTUNG_FILL;
    }
    applyBoxBorder(ws, rNetto, rNetto, 6, 10, (_r, c) => ({
      top: medBlue,
      bottom: thinBlue,
      left: c === 6 ? medBlue : undefined,
      right: c === 10 ? medBlue : undefined
    }));

    // Right Box Row 2: + 0 %MwSt./EUR (F..J, shaded lavender)
    ws.mergeCells(`F${rMwst}:H${rMwst}`);
    ws.mergeCells(`I${rMwst}:J${rMwst}`);
    const mwstLabel = ws.getCell(`F${rMwst}`);
    mwstLabel.value = {
      richText: [
        { text: '+   ', font: { name: 'Calibri', size: 11, color: { argb: QUITTUNG_BLUE } } },
        { text: '0', font: { name: 'Calibri', size: 12, bold: true, color: { argb: 'FF000000' } } },
        { text: ' %MwSt./EUR', font: { name: 'Calibri', size: 11, color: { argb: QUITTUNG_BLUE } } }
      ]
    };
    mwstLabel.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    const mwstVal = ws.getCell(`I${rMwst}`);
    mwstVal.value = 0;
    mwstVal.numFmt = CURRENCY_FMT;
    mwstVal.font = { name: 'Calibri', size: 11, color: { argb: 'FF000000' } };
    mwstVal.alignment = { horizontal: 'right', vertical: 'middle' };

    for (let c = 6; c <= 10; c++) {
      ws.getCell(rMwst, c).fill = QUITTUNG_FILL;
    }
    applyBoxBorder(ws, rMwst, rMwst, 6, 10, (_r, c) => ({
      top: thinBlue,
      bottom: medBlue,
      left: c === 6 ? medBlue : undefined,
      right: c === 10 ? medBlue : undefined
    }));

    // Row 3: Nr. (B..E white) | Gesamt EUR (F..J shaded lavender)
    ws.mergeCells(`C${rTotal}:E${rTotal}`);
    ws.mergeCells(`F${rTotal}:H${rTotal}`);
    ws.mergeCells(`I${rTotal}:J${rTotal}`);

    const nrLabel = ws.getCell(`B${rTotal}`);
    nrLabel.value = 'Nr.';
    nrLabel.font = { name: 'Calibri', size: 11, color: { argb: QUITTUNG_BLUE } };
    nrLabel.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    const nrVal = ws.getCell(`C${rTotal}`);
    nrVal.value = receiptNo;
    nrVal.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF000000' } };
    nrVal.alignment = { horizontal: 'left', vertical: 'middle' };

    for (let c = 2; c <= 5; c++) {
      ws.getCell(rTotal, c).fill = QUITTUNG_WHITE_FILL;
    }
    applyBoxBorder(ws, rTotal, rTotal, 2, 5, (_r, c) => ({
      top: medBlue,
      bottom: thinBlue,
      left: c === 2 ? medBlue : undefined,
      right: c === 5 ? medBlue : undefined
    }));

    const totalLabel = ws.getCell(`F${rTotal}`);
    totalLabel.value = 'Gesamt EUR';
    totalLabel.font = { name: 'Calibri', size: 11, bold: true, color: { argb: QUITTUNG_BLUE } };
    totalLabel.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    const totalVal = ws.getCell(`I${rTotal}`);
    totalVal.value = { formula: `I${rNetto}+I${rMwst}`, result: item.amount };
    totalVal.numFmt = CURRENCY_FMT;
    totalVal.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FF000000' } };
    totalVal.alignment = { horizontal: 'right', vertical: 'middle' };

    for (let c = 6; c <= 10; c++) {
      ws.getCell(rTotal, c).fill = QUITTUNG_FILL;
    }
    applyBoxBorder(ws, rTotal, rTotal, 6, 10, (_r, c) => ({
      top: medBlue,
      bottom: thinBlue,
      left: c === 6 ? medBlue : undefined,
      right: c === 10 ? medBlue : undefined
    }));

    // Row 4: EUR in Worten (B..J shaded lavender)
    ws.mergeCells(`C${rWords}:J${rWords}`);
    const wordsLabel = ws.getCell(`B${rWords}`);
    wordsLabel.value = 'EUR\nin Worten';
    wordsLabel.font = { name: 'Calibri', size: 9.5, color: { argb: QUITTUNG_BLUE } };
    wordsLabel.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true, indent: 1 };

    const wordsVal = ws.getCell(`C${rWords}`);
    wordsVal.value = amountToGermanWords(item.amount);
    wordsVal.font = { name: 'Calibri', size: 11.5, bold: true, color: { argb: 'FF000000' } };
    wordsVal.alignment = { horizontal: 'left', vertical: 'middle' };

    for (let c = 2; c <= 10; c++) {
      ws.getCell(rWords, c).fill = QUITTUNG_FILL;
    }
    applyBoxBorder(ws, rWords, rWords, 2, 10, (_r, c) => ({
      top: thinBlue,
      bottom: thinBlue,
      left: c === 2 ? medBlue : undefined,
      right: c === 10 ? medBlue : undefined
    }));

    // Row 5: von -> AJO e.V. (Projekt name)
    ws.mergeCells(`C${rVon}:J${rVon}`);
    const vonLabel = ws.getCell(`B${rVon}`);
    vonLabel.value = 'von';
    vonLabel.font = { name: 'Calibri', size: 10, color: { argb: QUITTUNG_BLUE } };
    vonLabel.alignment = { horizontal: 'left', vertical: 'top', indent: 1 };

    const vonVal = ws.getCell(`C${rVon}`);
    vonVal.value = vonText;
    vonVal.font = { name: 'Calibri', size: 12, color: { argb: 'FF000000' } };
    vonVal.alignment = { horizontal: 'left', vertical: 'middle' };

    for (let c = 2; c <= 10; c++) {
      ws.getCell(rVon, c).fill = QUITTUNG_WHITE_FILL;
    }
    applyBoxBorder(ws, rVon, rVon, 2, 10, (_r, c) => ({
      top: thinBlue,
      bottom: thinBlue,
      left: c === 2 ? medBlue : undefined,
      right: c === 10 ? medBlue : undefined
    }));

    // Row 6: für -> Name, Vorname
    ws.mergeCells(`C${rFuer}:J${rFuer}`);
    const fuerLabel = ws.getCell(`B${rFuer}`);
    fuerLabel.value = 'für';
    fuerLabel.font = { name: 'Calibri', size: 10, color: { argb: QUITTUNG_BLUE } };
    fuerLabel.alignment = { horizontal: 'left', vertical: 'top', indent: 1 };

    const fuerVal = ws.getCell(`C${rFuer}`);
    fuerVal.value = fuerText;
    fuerVal.font = { name: 'Calibri', size: 12, color: { argb: 'FF000000' } };
    fuerVal.alignment = { horizontal: 'left', vertical: 'middle' };

    for (let c = 2; c <= 10; c++) {
      ws.getCell(rFuer, c).fill = QUITTUNG_WHITE_FILL;
    }
    applyBoxBorder(ws, rFuer, rFuer, 2, 10, (_r, c) => ({
      top: thinBlue,
      bottom: thinBlue,
      left: c === 2 ? medBlue : undefined,
      right: c === 10 ? medBlue : undefined
    }));

    // Row 7: Fahrtkosten (Monat Jahr – DD.MM.YYYY) ... dankend erhalten.
    ws.mergeCells(`C${rReason}:G${rReason}`);
    ws.mergeCells(`H${rReason}:J${rReason}`);

    const reasonVal = ws.getCell(`C${rReason}`);
    reasonVal.value = `Fahrtkosten (${monthName} ${year} – ${dateStr})`;
    reasonVal.font = { name: 'Calibri', size: 12, color: { argb: 'FF000000' } };
    reasonVal.alignment = { horizontal: 'left', vertical: 'middle' };

    const thanksVal = ws.getCell(`H${rReason}`);
    thanksVal.value = 'dankend erhalten.';
    thanksVal.font = { name: 'Calibri', size: 11, color: { argb: QUITTUNG_BLUE } };
    thanksVal.alignment = { horizontal: 'right', vertical: 'middle' };

    for (let c = 2; c <= 10; c++) {
      ws.getCell(rReason, c).fill = QUITTUNG_WHITE_FILL;
    }
    applyBoxBorder(ws, rReason, rReason, 2, 10, (_r, c) => ({
      top: thinBlue,
      bottom: thinBlue,
      left: c === 2 ? medBlue : undefined,
      right: c === 10 ? medBlue : undefined
    }));

    // Row 8: Ort/Datum
    ws.mergeCells(`C${rOrt}:J${rOrt}`);
    const ortLabel = ws.getCell(`B${rOrt}`);
    ortLabel.value = 'Ort/Datum';
    ortLabel.font = { name: 'Calibri', size: 10, color: { argb: QUITTUNG_BLUE } };
    ortLabel.alignment = { horizontal: 'left', vertical: 'top', indent: 1 };

    const ortVal = ws.getCell(`C${rOrt}`);
    ortVal.value = ortDatumStr;
    ortVal.font = { name: 'Calibri', size: 12, color: { argb: 'FF000000' } };
    ortVal.alignment = { horizontal: 'left', vertical: 'middle' };

    for (let c = 2; c <= 10; c++) {
      ws.getCell(rOrt, c).fill = QUITTUNG_WHITE_FILL;
    }
    applyBoxBorder(ws, rOrt, rOrt, 2, 10, (_r, c) => ({
      top: thinBlue,
      bottom: medBlue,
      left: c === 2 ? medBlue : undefined,
      right: c === 10 ? medBlue : undefined
    }));

    // Footer row outside bottom border
    ws.mergeCells(`B${rFooter}:E${rFooter}`);
    ws.mergeCells(`F${rFooter}:J${rFooter}`);
    const footerLeft = ws.getCell(`B${rFooter}`);
    footerLeft.value = 'Buchungsvermerke';
    footerLeft.font = { name: 'Calibri', size: 10, color: { argb: QUITTUNG_BLUE } };
    footerLeft.alignment = { horizontal: 'left', vertical: 'top' };

    const footerRight = ws.getCell(`F${rFooter}`);
    footerRight.value = 'Stempel/Unterschrift des Empfängers';
    footerRight.font = { name: 'Calibri', size: 10, color: { argb: QUITTUNG_BLUE } };
    footerRight.alignment = { horizontal: 'left', vertical: 'top' };

    createdSheets.push(ws);
  });

  return { sheets: createdSheets, nextNumber: currentNumber };
}

// Build a faithful participant sheet matching Vorlage_Fahrtkostenabrechnung_D-Ticket.xlsx
function buildTemplateSheetForParticipant(
  wb: ExcelJS.Workbook,
  sheetName: string,
  res: CalculationResult,
  year: number,
  month: number,
  dailyRate: number = 5
): { ws: ExcelJS.Worksheet; quittungItems: { day: number; srcRow: number; amount: number }[] } {
  const ws = wb.addWorksheet(sheetName);
  ws.pageSetup = {
    paperSize: 9, // A4
    orientation: 'landscape',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 1
  };

  ws.columns = [
    { width: 6 },   // A: Tag / label left
    { width: 15 },  // B: Anspruch FK* x
    { width: 13 },  // C: Kosten
    { width: 30 },  // D: Betrag erhalten (Unterschrift)
    { width: 14 },  // E: Labels right / Gesamt
    { width: 22 },  // F: Monat / Name / Adresse / Betrag
    { width: 12 },  // G: Einfache Strecke / Betrag in Höhe von line
    { width: 12 },  // H: km / ausgezahlt
    { width: 17 },  // I: Datum/Unterschrift label
    { width: 24 },  // J: Unterschrift line
    { width: 6 }    // K: Unterschrift line extension
  ];

  // Title Row 1
  const azVal = res.aktenzeichen?.trim();
  ws.mergeCells('B1:E1');
  ws.getCell('B1').value = azVal ? `Fahrtkostenabrechnung AZ: ${azVal}` : 'Fahrtkostenabrechnung AZ: (Aktenzeichen)';
  ws.getCell('B1').font = { name: 'Calibri', size: 12, bold: true };
  ws.getCell('B1').alignment = { horizontal: 'center', vertical: 'middle' };

  ws.getCell('J1').value = 'Nachweise/Belege:';
  ws.getCell('J1').font = { name: 'Calibri', size: 10, bold: true };
  ws.getRow(1).height = 22;

  // Header metadata Rows 3-6
  const leftLabels: [number, string][] = [
    [3, 'Maßnahme:'],
    [4, 'Vergabenummer:'],
    [5, 'Maßnahmestandort:'],
    [6, 'Seminarleiter/in:']
  ];
  leftLabels.forEach(([r, label]) => {
    ws.mergeCells(`A${r}:B${r}`);
    ws.mergeCells(`C${r}:D${r}`);
    const lc = ws.getCell(`A${r}`);
    lc.value = label;
    lc.font = { name: 'Calibri', size: 10 };
    lc.alignment = { vertical: 'middle' };
  });

  const massnahmeVal = res.massnahme?.trim() || '';
  const presetMatch = massnahmeVal
    ? MASSNAHME_PRESETS.find(p => p.massnahme.toLowerCase() === massnahmeVal.toLowerCase())
    : undefined;
  const vergabeVal = res.vergabenummer?.trim() || presetMatch?.vergabenummer || '';
  const standortVal = res.massnahmestandort?.trim() || presetMatch?.massnahmestandort || '';
  const leiterVal = res.seminarleiter?.trim() || '';
  const addr = splitAdresse(res.adresse, res.strasse, res.plzOrt);

  // C3 dropdown & value
  ws.getCell('C3').value = massnahmeVal || null;
  ws.getCell('C3').font = { name: 'Calibri', size: 10 };
  ws.getCell('C3').dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: ['Tabelle2!$A$2:$A$50']
  };

  // C4 & C5 written as fixed values from Stammdaten so Excel never overwrites Vergabenummer/Standort on load or edit
  ws.getCell('C4').value = vergabeVal || null;
  ws.getCell('C4').font = { name: 'Calibri', size: 10 };

  ws.getCell('C5').value = standortVal || null;
  ws.getCell('C5').font = { name: 'Calibri', size: 10 };

  // C6 Seminarleiter/in
  ws.getCell('C6').value = leiterVal || null;
  ws.getCell('C6').font = { name: 'Calibri', size: 10 };

  // Right header metadata F3..F6
  ws.getCell('E3').value = 'Monat:';
  ws.getCell('E3').font = { name: 'Calibri', size: 10 };
  ws.getCell('F3').value = new Date(Date.UTC(year, month, 1));
  ws.getCell('F3').numFmt = 'mmm yy';
  ws.getCell('F3').font = { name: 'Calibri', size: 10 };
  ws.getCell('F3').alignment = { horizontal: 'left', vertical: 'middle' };

  ws.getCell('E4').value = 'Name:';
  ws.getCell('E4').font = { name: 'Calibri', size: 10 };
  ws.getCell('F4').value = formatNameLastFirst(res.name);
  ws.getCell('F4').font = { name: 'Calibri', size: 10 };

  ws.getCell('E5').value = 'Adresse:';
  ws.getCell('E5').font = { name: 'Calibri', size: 10 };
  ws.getCell('F5').value = addr.strasse || null;
  ws.getCell('F5').font = { name: 'Calibri', size: 10 };
  ws.getCell('F6').value = addr.plzOrt || null;
  ws.getCell('F6').font = { name: 'Calibri', size: 10 };

  // Transport mode blocks Rows 9-11
  // Left block: Öffentliche Verkehrsmittel (A9:C11)
  ws.mergeCells('A9:C9');
  ws.getCell('A9').value = 'Öffentliche Verkehrsmittel (Berechnung):';
  ws.getCell('A9').font = { name: 'Calibri', size: 10, bold: true };
  ws.getCell('A9').fill = GRAY_HEADER_FILL;
  ['A9', 'B9', 'C9'].forEach(ref => { ws.getCell(ref).border = THIN_BORDER; });

  ws.mergeCells('A10:B10');
  ws.getCell('A10').value = 'Kosten Deutschlandticket';
  ws.getCell('A10').font = { name: 'Calibri', size: 10 };
  ['A10', 'B10', 'C10'].forEach(ref => { ws.getCell(ref).border = THIN_BORDER; });

  ws.mergeCells('A11:B11');
  ws.getCell('A11').value = 'Gesamt:';
  ws.getCell('A11').font = { name: 'Calibri', size: 10 };
  ['A11', 'B11'].forEach(ref => { ws.getCell(ref).border = THIN_BORDER; });

  const isAuto = /auto/i.test(res.verkehrsmittel) || /pkw/i.test(res.verkehrsmittel);
  const isEinzelticket = /einzel/i.test(res.verkehrsmittel);
  const isNoEntitlement = /kein/i.test(res.verkehrsmittel) || /ohne/i.test(res.verkehrsmittel) || /nein/i.test(res.verkehrsmittel) || /nicht berechtigt/i.test(res.verkehrsmittel);
  const isDeutschlandticket = !isAuto && !isEinzelticket && !isNoEntitlement;

  const c11Val = isDeutschlandticket ? dailyRate : 0;
  const c11Cell = ws.getCell('C11');
  c11Cell.value = c11Val;
  c11Cell.numFmt = CURRENCY_FMT;
  c11Cell.font = { name: 'Calibri', size: 10, bold: true };
  c11Cell.fill = LIGHT_BLUE_FILL;
  c11Cell.border = THIN_BORDER;
  c11Cell.alignment = { horizontal: 'right', vertical: 'middle' };

  // Right block: Privat - Pkw (E9:H11)
  ws.mergeCells('E9:H9');
  ws.getCell('E9').value = 'Privat - Pkw (Berechnung):';
  ws.getCell('E9').font = { name: 'Calibri', size: 10, bold: true };
  ws.getCell('E9').fill = GRAY_HEADER_FILL;
  ['E9', 'F9', 'G9', 'H9'].forEach(ref => { ws.getCell(ref).border = THIN_BORDER; });

  ws.mergeCells('E10:F10');
  ws.getCell('E10').value = 'Einfache Strecke:';
  ws.getCell('E10').font = { name: 'Calibri', size: 10 };
  const oneWayKm = isAuto ? (res.kmEinfacheStrecke || 0) : null;
  ws.getCell('G10').value = isAuto && oneWayKm !== null && oneWayKm > 0 ? oneWayKm : null;
  ws.getCell('G10').font = { name: 'Calibri', size: 10 };
  ws.getCell('G10').alignment = { horizontal: 'right', vertical: 'middle' };
  ws.getCell('H10').value = 'km';
  ws.getCell('H10').font = { name: 'Calibri', size: 10 };
  ['E10', 'F10', 'G10', 'H10'].forEach(ref => { ws.getCell(ref).border = THIN_BORDER; });

  ws.mergeCells('E11:F11');
  ws.getCell('E11').value = 'Gesamt:';
  ws.getCell('E11').font = { name: 'Calibri', size: 10 };
  ['E11', 'F11', 'H11'].forEach(ref => { ws.getCell(ref).border = THIN_BORDER; });

  const g11Expected = isAuto && oneWayKm ? oneWayKm * 2 * 0.2 : 0;
  const g11Cell = ws.getCell('G11');
  g11Cell.value = { formula: 'G10*2*0.2', result: g11Expected };
  g11Cell.numFmt = CURRENCY_FMT;
  g11Cell.font = { name: 'Calibri', size: 10, bold: true };
  g11Cell.fill = LIGHT_BLUE_FILL;
  g11Cell.border = THIN_BORDER;
  g11Cell.alignment = { horizontal: 'right', vertical: 'middle' };

  // Main Table Header Row 13
  ws.getRow(13).height = 20;
  const headers: [string, string, 'left' | 'center' | 'right'][] = [
    ['A13', 'Tag', 'left'],
    ['C13', 'Kosten', 'left'],
    ['D13', 'Betrag erhalten (Unterschrift):', 'left']
  ];
  headers.forEach(([ref, text, align]) => {
    const c = ws.getCell(ref);
    c.value = text;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = DARK_HEADER_FILL;
    c.border = THIN_BORDER;
    c.alignment = { horizontal: align, vertical: 'middle' };
  });

  const b13 = ws.getCell('B13');
  b13.value = {
    richText: [
      { text: 'Anspruch FK* ', font: { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } } },
      { text: 'x', font: { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFF0000' } } }
    ]
  };
  b13.fill = DARK_HEADER_FILL;
  b13.border = THIN_BORDER;
  b13.alignment = { horizontal: 'center', vertical: 'middle' };

  // Days 01 to 31 (Rows 14 to 44)
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const payableSet = new Set(res.payableDaysList || []);
  const quittungItems: { day: number; srcRow: number; amount: number }[] = [];
  let runningRawSum = 0;

  for (let d = 1; d <= 31; d++) {
    const r = 13 + d;
    ws.getRow(r).height = 15;

    const dayCell = ws.getCell(`A${r}`);
    dayCell.value = d;
    dayCell.numFmt = '00';
    dayCell.font = { name: 'Calibri', size: 9 };
    dayCell.alignment = { horizontal: 'left', vertical: 'middle' };
    dayCell.border = THIN_BORDER;

    const markCell = ws.getCell(`B${r}`);
    markCell.font = { name: 'Calibri', size: 9, bold: true };
    markCell.fill = LIGHT_BLUE_FILL;
    markCell.alignment = { horizontal: 'center', vertical: 'middle' };
    markCell.border = THIN_BORDER;
    markCell.dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"x"']
    };

    const costCell = ws.getCell(`C${r}`);
    costCell.font = { name: 'Calibri', size: 9 };
    costCell.numFmt = CURRENCY_FMT;
    costCell.alignment = { horizontal: 'right', vertical: 'middle' };
    costCell.border = THIN_BORDER;

    const isPayableDay = d <= daysInMonth && payableSet.has(d);

    if (isEinzelticket && isPayableDay && (res.dayAmountOverrides[d] || 0) > 0) {
      const price = res.dayAmountOverrides[d];
      markCell.value = 'x';
      // Write actual ticket price directly into C{r}, replacing formula in that cell only
      costCell.value = price;
      runningRawSum += price;
      quittungItems.push({ day: d, srcRow: r, amount: price });
    } else if (!isEinzelticket && isPayableDay) {
      markCell.value = 'x';
      const expectedDayCost = c11Val + g11Expected;
      costCell.value = {
        formula: `IF(B${r}="x",$C$11+$G$11,0)`,
        result: expectedDayCost
      };
      runningRawSum += expectedDayCost;
      quittungItems.push({ day: d, srcRow: r, amount: expectedDayCost });
    } else {
      markCell.value = null;
      costCell.value = {
        formula: `IF(B${r}="x",$C$11+$G$11,0)`,
        result: 0
      };
    }

    const sigCell = ws.getCell(`D${r}`);
    sigCell.value = null;
    sigCell.border = THIN_BORDER;
  }

  // Rows 45-48: Auszahlungsbetrag, 1. Ä., 2. Ä., Gesamt
  const cappedTotal = Math.min(63, runningRawSum);

  ws.mergeCells('A45:B45');
  ws.getCell('A45').value = 'Auszahlungsbetrag:';
  ws.getCell('A45').font = { name: 'Calibri', size: 10 };
  ['A45', 'B45', 'D45'].forEach(ref => { ws.getCell(ref).border = THIN_BORDER; });
  const c45 = ws.getCell('C45');
  c45.value = { formula: 'MIN(63,SUM(C14:C44))', result: cappedTotal };
  c45.numFmt = CURRENCY_FMT;
  c45.font = { name: 'Calibri', size: 10 };
  c45.alignment = { horizontal: 'right', vertical: 'middle' };
  c45.border = THIN_BORDER;

  ws.mergeCells('A46:B46');
  ws.getCell('A46').value = '1. Ä. - noch auszuzahlen:';
  ws.getCell('A46').font = { name: 'Calibri', size: 9 };
  ['A46', 'B46'].forEach(ref => {
    ws.getCell(ref).fill = GREEN_FILL;
    ws.getCell(ref).border = THIN_BORDER;
  });
  ws.getCell('C46').numFmt = CURRENCY_FMT;
  ws.getCell('C46').border = THIN_BORDER;
  ws.getCell('D46').border = THIN_BORDER;

  ws.mergeCells('A47:B47');
  ws.getCell('A47').value = '2. Ä. - noch auszuzahlen:';
  ws.getCell('A47').font = { name: 'Calibri', size: 9 };
  ['A47', 'B47'].forEach(ref => {
    ws.getCell(ref).fill = ORANGE_FILL;
    ws.getCell(ref).border = THIN_BORDER;
  });
  ws.getCell('C47').numFmt = CURRENCY_FMT;
  ws.getCell('C47').border = THIN_BORDER;
  ws.getCell('D47').border = THIN_BORDER;

  ws.mergeCells('A48:B48');
  ws.getCell('A48').value = 'Gesamt:';
  ws.getCell('A48').font = { name: 'Calibri', size: 10, bold: true };
  ['A48', 'B48', 'D48'].forEach(ref => {
    ws.getCell(ref).border = {
      top: { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'double', color: { argb: 'FF000000' } },
      left: { style: 'thin', color: { argb: 'FF000000' } },
      right: { style: 'thin', color: { argb: 'FF000000' } }
    };
  });
  const c48 = ws.getCell('C48');
  c48.value = { formula: 'SUM(C45:C47)', result: cappedTotal };
  c48.numFmt = CURRENCY_FMT;
  c48.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFF0000' } };
  c48.alignment = { horizontal: 'right', vertical: 'middle' };
  c48.border = {
    top: { style: 'thin', color: { argb: 'FF000000' } },
    bottom: { style: 'double', color: { argb: 'FF000000' } },
    left: { style: 'thin', color: { argb: 'FF000000' } },
    right: { style: 'thin', color: { argb: 'FF000000' } }
  };

  // Signature blocks on right side (rows 20, 26, 32, 38, 44)
  [20, 26, 32, 38, 44].forEach(r => {
    ws.mergeCells(`E${r}:F${r}`);
    ws.getCell(`E${r}`).value = 'Betrag in Höhe von :';
    ws.getCell(`E${r}`).font = { name: 'Calibri', size: 9 };
    ws.getCell(`G${r}`).border = { bottom: { style: 'medium', color: { argb: 'FF000000' } } };
    ws.getCell(`H${r}`).value = 'ausgezahlt';
    ws.getCell(`H${r}`).font = { name: 'Calibri', size: 9 };
    ws.getCell(`I${r}`).value = 'Datum/Unterschrift:';
    ws.getCell(`I${r}`).font = { name: 'Calibri', size: 9 };
    ws.mergeCells(`J${r}:K${r}`);
    ws.getCell(`J${r}`).border = { bottom: { style: 'medium', color: { argb: 'FF000000' } } };
    ws.getCell(`K${r}`).border = { bottom: { style: 'medium', color: { argb: 'FF000000' } } };
  });

  // Bottom right Gesamt / kontrolliert block (rows 47-48)
  ws.getCell('G47').value = 'Betrag';
  ws.getCell('G47').font = { name: 'Calibri', size: 9, bold: true };
  ws.getCell('G47').alignment = { horizontal: 'center' };

  ws.getCell('E48').value = 'Gesamt:';
  ws.getCell('E48').font = { name: 'Calibri', size: 10, bold: true };
  ws.getCell('F48').value = { formula: 'C48', result: cappedTotal };
  ws.getCell('F48').numFmt = CURRENCY_FMT;
  ws.getCell('F48').font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFF0000' } };
  ws.getCell('F48').alignment = { horizontal: 'right', vertical: 'middle' };

  ws.getCell('G48').value = 'kontrolliert';
  ws.getCell('G48').font = { name: 'Calibri', size: 9, bold: true };
  ws.getCell('G48').alignment = { horizontal: 'center' };

  ws.getCell('I48').value = 'Datum/Unterschrift:';
  ws.getCell('I48').font = { name: 'Calibri', size: 9 };
  ws.mergeCells('J48:K48');
  ws.getCell('J48').border = { bottom: { style: 'medium', color: { argb: 'FF000000' } } };
  ws.getCell('K48').border = { bottom: { style: 'medium', color: { argb: 'FF000000' } } };

  // Footer *Erklärung (Rows 50-53)
  ws.getCell('A50').value = '*Erklärung:';
  ws.getCell('A50').font = { name: 'Calibri', size: 9, bold: true, underline: true };

  ws.getCell('A51').value =
    'Wenn TN entschuldigt sind, erhalten Sie 5,00 € für das Deutschlandticket (x eintragen), Einzelfahrscheine und km-Pauschale dürfen nicht abgerechnet werden. TN die unentschuldigt fehlen, erhalten keine Fahrtkosten.';
  ws.getCell('A51').font = { name: 'Calibri', size: 8 };

  ws.getCell('A52').value = 'Datum der Aktualisierung: 01.09.2026';
  ws.getCell('A52').font = { name: 'Calibri', size: 8, bold: true };

  ws.getCell('J53').value = '1. Änderung: grün - 2. Änderung: orange';
  ws.getCell('J53').font = { name: 'Calibri', size: 8 };
  ws.getCell('J53').alignment = { horizontal: 'right' };

  return { ws, quittungItems };
}

// Clone an uploaded template worksheet preserving styles, formulas, merges, and dataValidations
function cloneUploadedTemplateSheet(
  wb: ExcelJS.Workbook,
  src: ExcelJS.Worksheet,
  targetName: string
): ExcelJS.Worksheet {
  const target = wb.addWorksheet(targetName);

  // Copy sheet properties, views, pageSetup
  if (src.properties) target.properties = { ...src.properties };
  if (src.views) target.views = JSON.parse(JSON.stringify(src.views));
  if (src.pageSetup) target.pageSetup = JSON.parse(JSON.stringify(src.pageSetup));

  // Copy column definitions (guard against sparse arrays)
  if (Array.isArray(src.columns)) {
    target.columns = src.columns.map(col =>
      col
        ? {
            width: col.width,
            hidden: col.hidden,
            style: col.style ? JSON.parse(JSON.stringify(col.style)) : undefined
          }
        : {}
    );
  }

  // Copy rows, heights, cell values, formulas, styles
  src.eachRow({ includeEmpty: true }, (srcRow, rowNumber) => {
    const destRow = target.getRow(rowNumber);
    if (srcRow.height) destRow.height = srcRow.height;
    destRow.hidden = srcRow.hidden;

    srcRow.eachCell({ includeEmpty: true }, (srcCell, colNumber) => {
      // Skip slave merged cells (ExcelJS handles via master cell + mergeCells)
      if (srcCell.isMerged && srcCell.master && srcCell.master.address !== srcCell.address) {
        return;
      }

      const destCell = destRow.getCell(colNumber);
      try {
        if (srcCell.style) {
          destCell.style = JSON.parse(JSON.stringify(srcCell.style));
        }
      } catch {
        // ignore unserializable style
      }
      if (srcCell.numFmt) {
        destCell.numFmt = srcCell.numFmt;
      }

      let cellFormula: string | undefined;
      try {
        cellFormula = srcCell.formula;
      } catch {
        cellFormula = undefined;
      }

      if (cellFormula) {
        destCell.value = {
          formula: cellFormula,
          result: srcCell.result
        };
      } else if (srcCell.value !== null && srcCell.value !== undefined) {
        destCell.value = srcCell.value;
      }
    });
  });

  // Explicitly re-apply all merged cells
  const merges: string[] = (src.model as any)?.merges || [];
  for (const m of merges) {
    try {
      target.mergeCells(m);
    } catch {
      // ignore duplicate merge if any
    }
  }

  // Explicitly copy all dataValidations (dropdowns)
  const dvModel = (src as any).dataValidations?.model;
  if (dvModel && (target as any).dataValidations?.add) {
    for (const [address, dv] of Object.entries(dvModel)) {
      (target as any).dataValidations.add(address, JSON.parse(JSON.stringify(dv)));
    }
  }

  // Explicitly clear any copied sheet protection
  delete (target as any).sheetProtection;
  if ((target as any).model) {
    delete (target as any).model.sheetProtection;
  }

  return target;
}

// Fill participant data into a cloned uploaded template sheet without overwriting calculation formulas except Einzelticket paid rows and C45
function populateClonedParticipantSheet(
  ws: ExcelJS.Worksheet,
  res: CalculationResult,
  year: number,
  month: number,
  dailyRate: number = 5
): { day: number; srcRow: number; amount: number }[] {
  const azVal = res.aktenzeichen?.trim();
  const massnahmeVal = res.massnahme?.trim() || '';
  const presetMatch = massnahmeVal
    ? MASSNAHME_PRESETS.find(p => p.massnahme.toLowerCase() === massnahmeVal.toLowerCase())
    : undefined;
  const vergabeVal = res.vergabenummer?.trim() || presetMatch?.vergabenummer || '';
  const standortVal = res.massnahmestandort?.trim() || presetMatch?.massnahmestandort || '';
  const leiterVal = res.seminarleiter?.trim() || '';
  const addr = splitAdresse(res.adresse, res.strasse, res.plzOrt);

  // Update AZ title cell in Row 1 if Aktenzeichen is provided
  if (azVal) {
    const titleRef = ['B1', 'A1', 'C1'].find(ref => {
      const txt = String(ws.getCell(ref).value ?? '');
      return /fahrtkostenabrechnung|aktenzeichen|\baz\b/i.test(txt);
    }) || 'B1';
    ws.getCell(titleRef).value = `Fahrtkostenabrechnung AZ: ${azVal}`;
  }

  // C3..C6 written as fixed values from Stammdaten so Excel never overwrites Vergabenummer/Standort on load or edit
  ws.getCell('C3').value = massnahmeVal || null;
  ws.getCell('C4').value = vergabeVal || null;
  ws.getCell('C5').value = standortVal || null;
  ws.getCell('C6').value = leiterVal || null;

  // F3: First day of month formatted as in template
  const f3 = ws.getCell('F3');
  f3.value = new Date(Date.UTC(year, month, 1));
  if (!f3.numFmt) f3.numFmt = 'mmm yy';

  ws.getCell('F4').value = formatNameLastFirst(res.name);
  ws.getCell('F5').value = addr.strasse || null;
  ws.getCell('F6').value = addr.plzOrt || null;

  const isAuto = /auto/i.test(res.verkehrsmittel) || /pkw/i.test(res.verkehrsmittel);
  const isEinzelticket = /einzel/i.test(res.verkehrsmittel);
  const isNoEntitlement = /kein/i.test(res.verkehrsmittel) || /ohne/i.test(res.verkehrsmittel) || /nein/i.test(res.verkehrsmittel) || /nicht berechtigt/i.test(res.verkehrsmittel);
  const isDeutschlandticket = !isAuto && !isEinzelticket && !isNoEntitlement;

  if (isDeutschlandticket) {
    ws.getCell('C11').value = dailyRate;
    ws.getCell('G10').value = null;
  } else if (isAuto) {
    ws.getCell('C11').value = 0;
    ws.getCell('G10').value = res.kmEinfacheStrecke && res.kmEinfacheStrecke > 0 ? res.kmEinfacheStrecke : 0;
  } else {
    ws.getCell('C11').value = 0;
    ws.getCell('G10').value = null;
  }

  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const payableSet = new Set(res.payableDaysList || []);
  const oneWayKmCloned = isAuto ? (res.kmEinfacheStrecke || 0) : 0;
  const dailyAutoCostCloned = isAuto && oneWayKmCloned > 0 ? oneWayKmCloned * 2 * 0.2 : 0;
  const quittungItemsCloned: { day: number; srcRow: number; amount: number }[] = [];

  for (let d = 1; d <= 31; d++) {
    const r = 13 + d;
    const isPayableDay = d <= daysInMonth && payableSet.has(d);
    const markCell = ws.getCell(`B${r}`);
    const costCell = ws.getCell(`C${r}`);

    if (isEinzelticket && isPayableDay && (res.dayAmountOverrides[d] || 0) > 0) {
      const price = res.dayAmountOverrides[d];
      markCell.value = 'x';
      costCell.value = price;
      quittungItemsCloned.push({ day: d, srcRow: r, amount: price });
    } else if (!isEinzelticket && isPayableDay) {
      markCell.value = 'x';
      const expectedDayCost = isAuto ? dailyAutoCostCloned : (isDeutschlandticket ? dailyRate : 0);
      quittungItemsCloned.push({ day: d, srcRow: r, amount: expectedDayCost });
    } else {
      markCell.value = null;
    }
  }

  // Monthly cap in C45
  const existingC45Result = res.betragAusgezahlt;
  ws.getCell('C45').value = {
    formula: 'MIN(63,SUM(C14:C44))',
    result: existingC45Result
  };

  return quittungItemsCloned;
}

// Resolve Übersicht header fields from explicit user selection or participants' Stammdaten
function resolveOverviewMeta(
  results: CalculationResult[],
  override?: Partial<OverviewMeta>
): OverviewMeta {
  const firstNonEmpty = (getter: (r: CalculationResult) => string | undefined): string => {
    for (const r of results) {
      const v = getter(r)?.trim();
      if (v) return v;
    }
    return '';
  };

  return {
    rgnr: override?.rgnr?.trim() ?? '',
    massnahme: override?.massnahme !== undefined ? override.massnahme : firstNonEmpty(r => r.massnahme),
    vergabenummer: override?.vergabenummer !== undefined ? override.vergabenummer : firstNonEmpty(r => r.vergabenummer),
    massnahmestandort: override?.massnahmestandort !== undefined ? override.massnahmestandort : firstNonEmpty(r => r.massnahmestandort),
    seminarleiter: override?.seminarleiter !== undefined ? override.seminarleiter : firstNonEmpty(r => r.seminarleiter)
  };
}

// Build "Übersicht" sheet matching Übersicht_FK-Abrechnung_JC.pdf
function buildOverviewSheet(
  wb: ExcelJS.Workbook,
  entries: { result: CalculationResult; sheetName?: string }[],
  year: number,
  month: number,
  options?: {
    overviewMeta?: Partial<OverviewMeta>;
    linkToParticipantSheets?: boolean;
  }
): ExcelJS.Worksheet {
  const linkToParticipantSheets = options?.linkToParticipantSheets ?? true;
  const meta = resolveOverviewMeta(
    entries.map(e => e.result),
    options?.overviewMeta
  );

  const ws = wb.addWorksheet('Übersicht');
  ws.views = [{ showGridLines: false }];
  ws.pageSetup = {
    paperSize: 9, // A4
    orientation: 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 1
  };

  ws.columns = [
    { width: 9 },   // A: lfd. Nr.
    { width: 24 },  // B: Name (Nachname)
    { width: 24 },  // C: Vorname
    { width: 18 },  // D: Monat/Jahr
    { width: 16 }   // E: Betrag
  ];

  // Row 1: Title
  ws.mergeCells('A1:E1');
  const title = ws.getCell('A1');
  title.value = meta.rgnr
    ? `Übersicht Fahrtkostenabrechnung zu RgNr. ${meta.rgnr}`
    : 'Übersicht Fahrtkostenabrechnung zu RgNr.';
  title.font = { name: 'Calibri', size: 11, bold: true };
  title.alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(1).height = 20;
  ws.getRow(2).height = 10;

  // Rows 3-6: Metadata (label in A:B, value in C:E matching the PDF alignment)
  const metaRows: [number, string, string][] = [
    [3, 'Maßnahme:', meta.massnahme],
    [4, 'Vergabenummer:', meta.vergabenummer],
    [5, 'Maßnahmestandort:', meta.massnahmestandort],
    [6, 'Seminarleiter/in:', meta.seminarleiter]
  ];
  metaRows.forEach(([r, label, val]) => {
    ws.getRow(r).height = 16;
    ws.mergeCells(`A${r}:B${r}`);
    ws.mergeCells(`C${r}:E${r}`);
    const lc = ws.getCell(`A${r}`);
    lc.value = label;
    lc.font = { name: 'Calibri', size: 10 };
    lc.alignment = { horizontal: 'left', vertical: 'middle' };
    const vc = ws.getCell(`C${r}`);
    vc.value = val || '';
    vc.font = { name: 'Calibri', size: 10 };
    vc.alignment = { horizontal: 'left', vertical: 'middle' };
  });

  ws.getRow(7).height = 12;

  // Row 8: Table Header
  const headerRowNum = 8;
  const headerRow = ws.getRow(headerRowNum);
  headerRow.height = 18;
  ['lfd. Nr.', 'Name', 'Vorname', 'Monat/Jahr', 'Betrag'].forEach((h, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true };
    cell.fill = GRAY_HEADER_FILL;
    cell.border = THIN_BORDER;
    cell.alignment = { horizontal: 'left', vertical: 'middle' };
  });

  // Body rows: minimum 33 grid rows, numbered only for filled participant rows
  const startRow = 9;
  const totalGridRows = Math.max(33, entries.length);
  const lastGridRow = startRow + totalGridRows - 1;
  const monthYearLabel = `${MONTH_SHORT_DE[month] || String(month + 1)} ${year}`;

  for (let idx = 0; idx < totalGridRows; idx++) {
    const r = startRow + idx;
    const row = ws.getRow(r);
    row.height = 16;

    const entry = entries[idx];
    row.getCell(1).value = entry ? `${idx + 1}.` : null;
    row.getCell(1).font = { name: 'Calibri', size: 10 };
    row.getCell(1).alignment = { horizontal: 'left', vertical: 'middle' };

    if (entry) {
      const { result, sheetName } = entry;
      const { lastName, firstName } = splitLastAndFirstName(result.name);

      row.getCell(2).value = lastName;
      row.getCell(2).font = { name: 'Calibri', size: 10 };
      row.getCell(2).alignment = { horizontal: 'left', vertical: 'middle' };

      row.getCell(3).value = firstName;
      row.getCell(3).font = { name: 'Calibri', size: 10 };
      row.getCell(3).alignment = { horizontal: 'left', vertical: 'middle' };

      row.getCell(4).value = monthYearLabel;
      row.getCell(4).font = { name: 'Calibri', size: 10 };
      row.getCell(4).alignment = { horizontal: 'left', vertical: 'middle' };

      if (linkToParticipantSheets && sheetName) {
        const qSheet = quoteSheetName(sheetName);
        row.getCell(5).value = {
          formula: `${qSheet}!C45`,
          result: result.betragAusgezahlt
        };
      } else {
        row.getCell(5).value = result.betragAusgezahlt;
      }
      row.getCell(5).font = { name: 'Calibri', size: 10 };
      row.getCell(5).numFmt = CURRENCY_FMT;
      row.getCell(5).alignment = { horizontal: 'right', vertical: 'middle' };
    } else {
      row.getCell(2).value = null;
      row.getCell(3).value = null;
      row.getCell(4).value = null;
      row.getCell(5).value = null;
    }

    for (let c = 1; c <= 5; c++) {
      row.getCell(c).border = THIN_BORDER;
    }
  }

  // Total Row (Gesamt:)
  const totalRowNum = lastGridRow + 1;
  const totalRow = ws.getRow(totalRowNum);
  totalRow.height = 18;
  totalRow.getCell(1).value = 'Gesamt:';
  totalRow.getCell(1).font = { name: 'Calibri', size: 10, bold: true };
  totalRow.getCell(1).alignment = { horizontal: 'left', vertical: 'middle' };
  totalRow.getCell(2).value = null;
  totalRow.getCell(3).value = null;
  totalRow.getCell(4).value = null;

  const totalSum = entries.reduce((s, e) => s + e.result.betragAusgezahlt, 0);
  totalRow.getCell(5).value = {
    formula: `SUM(E${startRow}:E${lastGridRow})`,
    result: totalSum
  };
  totalRow.getCell(5).numFmt = CURRENCY_FMT;
  totalRow.getCell(5).font = { name: 'Calibri', size: 10, bold: true };
  totalRow.getCell(5).alignment = { horizontal: 'right', vertical: 'middle' };

  for (let c = 1; c <= 5; c++) {
    totalRow.getCell(c).border = {
      top: { style: 'medium', color: { argb: 'FF000000' } },
      bottom: { style: 'medium', color: { argb: 'FF000000' } },
      left: { style: 'thin', color: { argb: 'FF000000' } },
      right: { style: 'thin', color: { argb: 'FF000000' } }
    };
  }

  // Footer matching PDF
  const noteRowNum = totalRowNum + 3;
  ws.mergeCells(`A${noteRowNum}:C${noteRowNum}`);
  ws.getCell(`A${noteRowNum}`).value = 'Beträge wurden korrekt übertragen.';
  ws.getCell(`A${noteRowNum}`).font = { name: 'Calibri', size: 10 };

  const sigRowNum = totalRowNum + 6;
  ws.mergeCells(`A${sigRowNum}:B${sigRowNum}`);
  ws.getCell(`A${sigRowNum}`).value = 'Datum/Unterschrift:';
  ws.getCell(`A${sigRowNum}`).font = { name: 'Calibri', size: 10 };
  ws.getCell(`C${sigRowNum}`).border = {
    bottom: { style: 'thin', color: { argb: 'FF000000' } }
  };

  return ws;
}

// Reopen generated workbook buffer to verify formulas, dropdowns, and merged cells survived
export async function verifyGeneratedWorkbook(
  buffer: ArrayBuffer,
  expectedParticipantSheets: string[],
  expectOverview: boolean
): Promise<ExcelVerificationReport> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);

  const errors: string[] = [];
  const hasTabelle2 = Boolean(wb.getWorksheet('Tabelle2'));
  const hasOverview = Boolean(wb.getWorksheet('Übersicht'));

  if (!hasTabelle2) errors.push('Nachschlageblatt "Tabelle2" fehlt.');
  if (expectOverview && !hasOverview) errors.push('Blatt "Übersicht" fehlt.');

  const sheets: ExcelVerificationSheetResult[] = [];

  for (const name of expectedParticipantSheets) {
    const ws = wb.getWorksheet(name);
    if (!ws) {
      errors.push(`Teilnehmerblatt "${name}" fehlt.`);
      continue;
    }

    const c4Formula = ws.getCell('C4').formula || '';
    const c5Formula = ws.getCell('C5').formula || '';
    const g11Formula = ws.getCell('G11').formula || '';
    const c45Formula = ws.getCell('C45').formula || '';
    const c48Formula = ws.getCell('C48').formula || '';
    const c14Cell = ws.getCell('C14');
    const c14FormulaOrValue = c14Cell.formula ? `=${c14Cell.formula}` : String(c14Cell.value ?? '');

    const dvModel = (ws as any).dataValidations?.model || {};
    const dropdownCount = Object.keys(dvModel).length;
    const mergedCellCount = ((ws.model as any)?.merges || []).length;

    const formulasIntact =
      !c4Formula &&
      !c5Formula &&
      Boolean(g11Formula) &&
      c45Formula.toUpperCase().includes('MIN(63,SUM(C14:C44))') &&
      Boolean(c48Formula);

    if (!formulasIntact) {
      errors.push(`Formeln auf Blatt "${name}" unvollständig (C4=${c4Formula}, C5=${c5Formula}, G11=${g11Formula}, C45=${c45Formula}, C48=${c48Formula}).`);
    }
    if (dropdownCount === 0) {
      errors.push(`Dropdowns (Data Validation) auf Blatt "${name}" fehlen.`);
    }
    if (mergedCellCount === 0) {
      errors.push(`Verbundene Zellen (Merged Cells) auf Blatt "${name}" fehlen.`);
    }

    sheets.push({
      sheetName: name,
      formulasIntact,
      c4Formula,
      c5Formula,
      g11Formula,
      c45Formula,
      c48Formula,
      c14FormulaOrValue,
      dropdownCount,
      mergedCellCount
    });
  }

  return {
    verified: errors.length === 0,
    hasTabelle2,
    hasOverview,
    participantSheetCount: sheets.length,
    sheets,
    errors
  };
}

// Normalize OOXML zip paths & namespace prefixes (e.g. <x:workbook>, /xl/worksheets/Tabelle1.xml, uppercase paths)
// so ExcelJS loads third-party .xlsx files from Excel/LibreOffice/Google Sheets/Numbers reliably
export async function normalizeXlsxBufferForExcelJS(rawBuffer: ArrayBuffer): Promise<ArrayBuffer> {
  const srcZip = await JSZip.loadAsync(rawBuffer);
  const outZip = new JSZip();

  const findEntryCaseInsensitive = (targetPath: string) => {
    const cleanTarget = targetPath.replace(/^\/+/, '').replace(/\\/g, '/').toLowerCase();
    for (const [name, entry] of Object.entries(srcZip.files)) {
      if (!entry.dir && name.replace(/^\/+/, '').replace(/\\/g, '/').toLowerCase() === cleanTarget) {
        return entry;
      }
    }
    return null;
  };

  // Strip main spreadsheet namespace prefix like <x:workbook or <s:worksheet while keeping r: / mc: / etc.
  const stripMainXmlPrefix = (xml: string, rootTag: string): string => {
    const m = xml.match(new RegExp(`<([a-zA-Z0-9_-]+):${rootTag}\\b`));
    if (!m) return xml;
    const prefix = m[1];
    let updated = xml
      .replace(new RegExp(`<${prefix}:`, 'g'), '<')
      .replace(new RegExp(`</${prefix}:`, 'g'), '</');
    if (updated.includes(`xmlns:${prefix}=`) && !updated.includes('xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"')) {
      updated = updated.replace(`xmlns:${prefix}=`, 'xmlns=');
    }
    return updated;
  };

  // Copy all entries first with normalized slash paths
  const pathMap = new Map<string, string>(); // lowercase -> original entry name
  for (const [name, entry] of Object.entries(srcZip.files)) {
    if (entry.dir) continue;
    const normalizedName = name.replace(/^\/+/, '').replace(/\\/g, '/');
    pathMap.set(normalizedName.toLowerCase(), name);
  }

  // Locate workbook xml path via _rels/.rels or default xl/workbook.xml
  let workbookPath = 'xl/workbook.xml';
  const rootRelsEntry = findEntryCaseInsensitive('_rels/.rels');
  if (rootRelsEntry) {
    const rootRelsXml = await rootRelsEntry.async('string');
    const wbMatch = rootRelsXml.match(/Target=["']([^"']*workbook[^"']*\.xml)["']/i);
    if (wbMatch) {
      workbookPath = wbMatch[1].replace(/^\/+/, '').replace(/\\/g, '/');
    }
  }

  const workbookEntry = findEntryCaseInsensitive(workbookPath) || findEntryCaseInsensitive('xl/workbook.xml');
  const wbDir = workbookPath.includes('/') ? workbookPath.slice(0, workbookPath.lastIndexOf('/')) : '';
  const wbFile = workbookPath.includes('/') ? workbookPath.slice(workbookPath.lastIndexOf('/') + 1) : workbookPath;
  const wbRelsPath = wbDir ? `${wbDir}/_rels/${wbFile}.rels` : `_rels/${wbFile}.rels`;
  const wbRelsEntry = findEntryCaseInsensitive(wbRelsPath) || findEntryCaseInsensitive('xl/_rels/workbook.xml.rels');

  // Map non-standard worksheet paths (e.g. xl/worksheets/Tabelle1.xml -> xl/worksheets/sheet1.xml)
  const wsRemap = new Map<string, string>(); // lowercase old path -> new path xl/worksheets/sheetN.xml
  let nextSheetIdx = 1;

  if (wbRelsEntry) {
    let relsXml = await wbRelsEntry.async('string');
    relsXml = relsXml.replace(/Target=["']([^"']+)["']/gi, (full, target) => {
      const cleanT = target.replace(/\\/g, '/').replace(/^\/+/, '');
      const resolvedLower = (cleanT.startsWith('xl/') ? cleanT : `xl/${cleanT}`).toLowerCase();
      const isWorksheetTarget =
        /worksheets\/[^/]+\.xml$/i.test(resolvedLower) ||
        /\/sheet\d+\.xml$/i.test(resolvedLower);
      if (!isWorksheetTarget) return full;

      // Always map to xl/worksheets/sheet{N}.xml so ExcelJS regex matches!
      const standardRel = `worksheets/sheet${nextSheetIdx}.xml`;
      const standardFull = `xl/${standardRel}`;
      wsRemap.set(resolvedLower, standardFull);

      // Also check corresponding rels file
      const lastSlash = resolvedLower.lastIndexOf('/');
      const dir = resolvedLower.slice(0, lastSlash);
      const file = resolvedLower.slice(lastSlash + 1);
      wsRemap.set(`${dir}/_rels/${file}.rels`, `xl/worksheets/_rels/sheet${nextSheetIdx}.xml.rels`);

      nextSheetIdx++;
      return `Target="${standardRel}"`;
    });
    outZip.file('xl/_rels/workbook.xml.rels', relsXml);
  }

  if (workbookEntry) {
    let wbXml = await workbookEntry.async('string');
    wbXml = stripMainXmlPrefix(wbXml, 'workbook');
    // Strip workbook/file-sharing read-only protection from uploaded templates
    wbXml = wbXml
      .replace(/<workbookProtection\b[^>]*\/>/gi, '')
      .replace(/<workbookProtection\b[^>]*>[\s\S]*?<\/workbookProtection>/gi, '')
      .replace(/<fileSharing\b[^>]*\/>/gi, '')
      .replace(/<fileSharing\b[^>]*>[\s\S]*?<\/fileSharing>/gi, '');
    outZip.file('xl/workbook.xml', wbXml);
  }

  for (const [name, entry] of Object.entries(srcZip.files)) {
    if (entry.dir) continue;
    const norm = name.replace(/^\/+/, '').replace(/\\/g, '/');
    const lower = norm.toLowerCase();

    // Skip already handled workbook & workbook rels
    if (workbookEntry && lower === workbookEntry.name.replace(/^\/+/, '').replace(/\\/g, '/').toLowerCase()) continue;
    if (wbRelsEntry && lower === wbRelsEntry.name.replace(/^\/+/, '').replace(/\\/g, '/').toLowerCase()) continue;

    let destPath = wsRemap.get(lower) || norm;

    // Normalize standard OOXML root entry casing for ExcelJS exact switch cases
    if (lower === '_rels/.rels') destPath = '_rels/.rels';
    else if (lower === 'xl/sharedstrings.xml') destPath = 'xl/sharedStrings.xml';
    else if (lower === 'xl/styles.xml') destPath = 'xl/styles.xml';
    else if (lower === 'docprops/app.xml') destPath = 'docProps/app.xml';
    else if (lower === 'docprops/core.xml') destPath = 'docProps/core.xml';
    else if (lower === '[content_types].xml') destPath = '[Content_Types].xml';
    else if (/^xl\/worksheets\/sheet(\d+)\.xml$/i.test(lower) && !wsRemap.has(lower)) {
      destPath = lower;
    } else if (/^xl\/worksheets\/_rels\/sheet(\d+)\.xml\.rels$/i.test(lower) && !wsRemap.has(lower)) {
      destPath = lower;
    }

    if (destPath.endsWith('.xml')) {
      let txt = await entry.async('string');
      if (destPath.startsWith('xl/worksheets/sheet')) {
        txt = stripMainXmlPrefix(txt, 'worksheet');
        txt = txt
          .replace(/<sheetProtection\b[^>]*\/>/gi, '')
          .replace(/<sheetProtection\b[^>]*>[\s\S]*?<\/sheetProtection>/gi, '');
      } else if (destPath === 'xl/styles.xml') {
        txt = stripMainXmlPrefix(txt, 'styleSheet');
      } else if (destPath === 'xl/sharedStrings.xml') {
        txt = stripMainXmlPrefix(txt, 'sst');
      }
      outZip.file(destPath, txt);
    } else {
      const u8 = await entry.async('uint8array');
      outZip.file(destPath, u8);
    }
  }

  return await outZip.generateAsync({ type: 'arraybuffer' });
}

// Validate an uploaded custom .xlsx template immediately on upload
export async function validateUploadedTemplate(rawBuffer: ArrayBuffer): Promise<{
  valid: boolean;
  sheetCount: number;
  sheetNames: string[];
  normalizedBuffer?: ArrayBuffer;
  error?: string;
}> {
  try {
    const wb = new ExcelJS.Workbook();
    let activeBuffer = rawBuffer;
    await wb.xlsx.load(activeBuffer);
    if (wb.worksheets.length === 0) {
      activeBuffer = await normalizeXlsxBufferForExcelJS(rawBuffer);
      const wbNorm = new ExcelJS.Workbook();
      await wbNorm.xlsx.load(activeBuffer);
      const names = wbNorm.worksheets.map(w => w.name);
      if (names.length === 0) {
        return { valid: false, sheetCount: 0, sheetNames: [], error: 'Keine Arbeitsblätter in der .xlsx-Datei gefunden.' };
      }
      return { valid: true, sheetCount: names.length, sheetNames: names, normalizedBuffer: activeBuffer };
    }
    const names = wb.worksheets.map(w => w.name);
    return { valid: true, sheetCount: names.length, sheetNames: names, normalizedBuffer: activeBuffer };
  } catch (err: any) {
    return { valid: false, sheetCount: 0, sheetNames: [], error: err?.message || 'Ungültige .xlsx-Datei' };
  }
}

export async function generateMonthlyExcelWorkbook(options: {
  results: CalculationResult[];
  year: number;
  month: number;
  includeOverview?: boolean;
  customTemplateBuffer?: ArrayBuffer | null;
  overviewMeta?: Partial<OverviewMeta>;
  dailyRate?: number;
  mode?: FahrtkostenMode;
}): Promise<{
  buffer: ArrayBuffer;
  fileName: string;
  verification: ExcelVerificationReport;
}> {
  const {
    results,
    year,
    month,
    includeOverview = true,
    customTemplateBuffer,
    overviewMeta,
    dailyRate = 5,
    mode = 'standard'
  } = options;

  let wb = new ExcelJS.Workbook();
  const usedNames = new Set<string>();
  const participantEntries: { result: CalculationResult; sheetName: string }[] = [];
  const quittungSheetsByParticipant: Map<string, ExcelJS.Worksheet[]> = new Map();
  let nextQuittungNumber = 1;
  let fallbackNotice: string | null = null;
  let usedCustomTemplate = false;

  if (customTemplateBuffer) {
    try {
      await wb.xlsx.load(customTemplateBuffer);
      if (wb.worksheets.length === 0) {
        const normalized = await normalizeXlsxBufferForExcelJS(customTemplateBuffer);
        wb = new ExcelJS.Workbook();
        await wb.xlsx.load(normalized);
      }

      const templateSheet = wb.getWorksheet('Tabelle1') || wb.worksheets[0];
      if (!templateSheet) {
        fallbackNotice = 'Hochgeladene Vorlage enthielt kein lesbares Arbeitsblatt – integrierte Vorlage wurde verwendet.';
      } else {
        usedCustomTemplate = true;
        wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: false };

        for (const res of results) {
          const sheetName = sanitizeSheetName(res.name, usedNames);
          const cloned = cloneUploadedTemplateSheet(wb, templateSheet, sheetName);
          const qItems = populateClonedParticipantSheet(cloned, res, year, month, dailyRate);
          const added = addQuittungSheetsForParticipant(
            wb,
            sheetName,
            res,
            year,
            month,
            qItems,
            nextQuittungNumber,
            usedNames
          );
          quittungSheetsByParticipant.set(sheetName, added.sheets);
          nextQuittungNumber = added.nextNumber;
          participantEntries.push({ result: res, sheetName });
        }

        // Remove original template sheet Tabelle1
        wb.removeWorksheet(templateSheet.id);

        // Ensure Tabelle2 exists
        if (!wb.getWorksheet('Tabelle2')) {
          buildTabelle2(wb, results);
        }

        // Add overview sheet (optional) and order tabs: [Übersicht ->] Participant -> Quittung 1..N -> Tabelle2
        let order = 0;
        if (includeOverview) {
          const overview = buildOverviewSheet(wb, participantEntries, year, month, {
            overviewMeta,
            linkToParticipantSheets: true
          });
          (overview as any).orderNo = order++;
        }
        for (const entry of participantEntries) {
          const ws = wb.getWorksheet(entry.sheetName);
          if (ws) (ws as any).orderNo = order++;
          for (const qWs of quittungSheetsByParticipant.get(entry.sheetName) || []) {
            (qWs as any).orderNo = order++;
          }
        }
        const t2 = wb.getWorksheet('Tabelle2');
        if (t2) (t2 as any).orderNo = order;
      }
    } catch (err: any) {
      fallbackNotice = `Hochgeladene Vorlage konnte nicht geladen werden (${err?.message || err}) – integrierte Vorlage wurde verwendet.`;
    }
  }

  if (!usedCustomTemplate) {
    wb = new ExcelJS.Workbook();
    wb.creator = 'Digitale Anwesenheitsliste';
    wb.created = new Date();
    wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: false };

    // Assign sheet names upfront so Übersicht can reference them
    for (const res of results) {
      const sheetName = sanitizeSheetName(res.name, usedNames);
      participantEntries.push({ result: res, sheetName });
    }

    if (includeOverview) {
      buildOverviewSheet(wb, participantEntries, year, month, {
        overviewMeta,
        linkToParticipantSheets: true
      });
    }

    for (const { result, sheetName } of participantEntries) {
      const { quittungItems } = buildTemplateSheetForParticipant(wb, sheetName, result, year, month, dailyRate);
      const added = addQuittungSheetsForParticipant(
        wb,
        sheetName,
        result,
        year,
        month,
        quittungItems,
        nextQuittungNumber,
        usedNames
      );
      nextQuittungNumber = added.nextNumber;
    }

    buildTabelle2(wb, results);
  }

  // Ensure zero workbook/worksheet protection flags remain
  delete (wb as any).protection;
  if ((wb as any).model) {
    delete (wb as any).model.workbookProtection;
    delete (wb as any).model.fileSharing;
  }
  for (const ws of wb.worksheets) {
    delete (ws as any).sheetProtection;
    if ((ws as any).model) {
      delete (ws as any).model.sheetProtection;
    }
  }

  const rawBuffer = await wb.xlsx.writeBuffer();
  const arrayBuffer = rawBuffer instanceof ArrayBuffer
    ? rawBuffer
    : (rawBuffer as Uint8Array).buffer.slice(
        (rawBuffer as Uint8Array).byteOffset,
        (rawBuffer as Uint8Array).byteOffset + (rawBuffer as Uint8Array).byteLength
      );

  let verification: ExcelVerificationReport;
  try {
    verification = await verifyGeneratedWorkbook(
      arrayBuffer,
      participantEntries.map(e => e.sheetName),
      includeOverview
    );
  } catch (err: any) {
    verification = {
      verified: false,
      hasTabelle2: false,
      hasOverview: false,
      participantSheetCount: participantEntries.length,
      sheets: [],
      errors: [`Prüfung nach Erstellung fehlgeschlagen: ${err?.message || err}`]
    };
  }

  if (fallbackNotice) {
    verification.errors.unshift(fallbackNotice);
    verification.verified = false;
  }

  const monthStr = MONTH_NAMES_DE[month] || String(month + 1);
  const modePrefix = mode === 'praktikum_vg' ? 'Praktikum_VG_' : '';
  const fileName = `Fahrtkostenabrechnung_${modePrefix}${monthStr}_${year}.xlsx`;

  return { buffer: arrayBuffer, fileName, verification };
}

// Export ONLY the currently viewed sheet (either one participant's Vorlage sheet + Tabelle2, or standalone Übersicht)
export async function generateSingleSheetExcelWorkbook(options: {
  target: 'overview' | CalculationResult;
  allResults: CalculationResult[];
  year: number;
  month: number;
  customTemplateBuffer?: ArrayBuffer | null;
  overviewMeta?: Partial<OverviewMeta>;
  dailyRate?: number;
  mode?: FahrtkostenMode;
}): Promise<{
  buffer: ArrayBuffer;
  fileName: string;
  verification?: ExcelVerificationReport;
}> {
  const {
    target,
    allResults,
    year,
    month,
    customTemplateBuffer,
    overviewMeta,
    dailyRate = 5,
    mode = 'standard'
  } = options;
  const monthStr = MONTH_NAMES_DE[month] || String(month + 1);
  const modePrefix = mode === 'praktikum_vg' ? 'Praktikum_VG_' : '';

  if (target !== 'overview') {
    const out = await generateMonthlyExcelWorkbook({
      results: [target],
      year,
      month,
      includeOverview: false,
      customTemplateBuffer,
      dailyRate,
      mode
    });
    const safeName = target.name
      .replace(/[^a-zA-Z0-9äöüÄÖÜß_-]+/g, '_')
      .replace(/^_+|_+$/g, '') || 'Teilnehmerin';
    return {
      buffer: out.buffer,
      fileName: `Fahrtkostenabrechnung_${modePrefix}${safeName}_${monthStr}_${year}.xlsx`,
      verification: out.verification
    };
  }

  // Standalone Übersicht workbook matching Übersicht_FK-Abrechnung_JC.pdf (no cross-sheet references so opening alone shows zero #REF!)
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Digitale Anwesenheitsliste';
  wb.created = new Date();
  wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: false };

  buildOverviewSheet(
    wb,
    allResults.map(result => ({ result })),
    year,
    month,
    {
      overviewMeta,
      linkToParticipantSheets: false
    }
  );

  const rawBuffer = await wb.xlsx.writeBuffer();
  const arrayBuffer = rawBuffer instanceof ArrayBuffer
    ? rawBuffer
    : (rawBuffer as Uint8Array).buffer.slice(
        (rawBuffer as Uint8Array).byteOffset,
        (rawBuffer as Uint8Array).byteOffset + (rawBuffer as Uint8Array).byteLength
      );

  return {
    buffer: arrayBuffer,
    fileName: `Uebersicht_Fahrtkostenabrechnung_${modePrefix}${monthStr}_${year}.xlsx`
  };
}

// Generate clean Stammdaten_Vorlage.xlsx with Name, Verkehrsmittel, km (Hin+Rück), Maßnahme, Vergabenummer, Maßnahmestandort, Seminarleiter/in, Adresse, Aktenzeichen
export async function generateStammdatenTemplateWorkbook(): Promise<{
  buffer: ArrayBuffer;
  fileName: string;
}> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Digitale Anwesenheitsliste';
  wb.created = new Date();

  const ws = wb.addWorksheet('Stammdaten');
  ws.columns = [
    { width: 26 }, // A: Name
    { width: 22 }, // B: Verkehrsmittel
    { width: 16 }, // C: km (Hin+Rück)
    { width: 32 }, // D: Maßnahme
    { width: 28 }, // E: Vergabenummer
    { width: 26 }, // F: Maßnahmestandort
    { width: 24 }, // G: Seminarleiter/in
    { width: 34 }, // H: Adresse
    { width: 22 }  // I: Aktenzeichen
  ];

  const headers = [
    'Name',
    'Verkehrsmittel',
    'km (Hin+Rück)',
    'Maßnahme',
    'Vergabenummer',
    'Maßnahmestandort',
    'Seminarleiter/in',
    'Adresse',
    'Aktenzeichen'
  ];
  const headerRow = ws.getRow(1);
  headerRow.height = 22;
  headers.forEach((h, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = DARK_HEADER_FILL;
    cell.border = THIN_BORDER;
    cell.alignment = { horizontal: 'left', vertical: 'middle' };
  });

  for (let r = 2; r <= 35; r++) {
    const row = ws.getRow(r);
    row.height = 20;
    for (let c = 1; c <= headers.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10 };
      cell.border = THIN_BORDER;
    }
    row.getCell(2).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"Deutschlandticket,Auto,Einzelticket,Kein Anspruch"']
    };
    row.getCell(4).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: [`"${MASSNAHME_PRESETS.map(p => p.massnahme).join(',')}"`]
    };
  }

  const rawBuffer = await wb.xlsx.writeBuffer();
  const arrayBuffer = rawBuffer instanceof ArrayBuffer
    ? rawBuffer
    : (rawBuffer as Uint8Array).buffer.slice(
        (rawBuffer as Uint8Array).byteOffset,
        (rawBuffer as Uint8Array).byteOffset + (rawBuffer as Uint8Array).byteLength
      );

  return {
    buffer: arrayBuffer,
    fileName: 'Stammdaten_Vorlage.xlsx'
  };
}

