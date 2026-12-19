import ExcelJS from 'exceljs';
import { AttendanceRow, MasterDataRow, TicketReceiptRow } from '../types';
import { normalizeXlsxBufferForExcelJS } from './excelExport';

// Simple CSV/TSV splitter that respects quotes
export function splitCsvLine(line: string): string[] {
  const result: string[] = [];
  let current = '';
  let inQuotes = false;
  
  // Choose delimiter based on content
  let delimiter = ',';
  if (line.includes('\t')) {
    delimiter = '\t';
  } else if (line.includes(';')) {
    delimiter = ';';
  }

  for (let i = 0; i < line.length; i++) {
    const char = line[i];
    if (char === '"') {
      inQuotes = !inQuotes;
    } else if (char === delimiter && !inQuotes) {
      result.push(current.trim());
      current = '';
    } else {
      current += char;
    }
  }
  result.push(current.trim());
  return result.map(val => val.replace(/^"|"$/g, '').trim());
}

// Main parser function that respects quoted newlines and handles various delimiters
export function parseRawText(text: string): string[][] {
  if (!text) return [];
  
  const grid: string[][] = [];
  let currentRow: string[] = [];
  let currentCell = '';
  let inQuotes = false;
  
  // Detect delimiter based on first 1000 characters
  let delimiter = '\t';
  const sample = text.slice(0, 1000);
  if (sample.includes('\t')) {
    delimiter = '\t';
  } else if (sample.includes(';')) {
    delimiter = ';';
  } else if (sample.includes(',')) {
    delimiter = ',';
  }
  
  for (let i = 0; i < text.length; i++) {
    const char = text[i];
    const nextChar = text[i + 1];
    
    if (char === '"') {
      if (inQuotes && nextChar === '"') {
        currentCell += '"';
        i++; // skip next quote
      } else {
        inQuotes = !inQuotes;
      }
    } else if (char === delimiter && !inQuotes) {
      currentRow.push(currentCell.trim());
      currentCell = '';
    } else if ((char === '\r' || char === '\n') && !inQuotes) {
      if (char === '\r' && nextChar === '\n') {
        i++; // skip \n
      }
      currentRow.push(currentCell.trim());
      grid.push(currentRow);
      currentRow = [];
      currentCell = '';
    } else {
      currentCell += char;
    }
  }
  
  if (currentCell !== '' || currentRow.length > 0) {
    currentRow.push(currentCell.trim());
    grid.push(currentRow);
  }
  
  // Filter out completely empty rows
  return grid.filter(row => row.length > 0 && row.some(cell => cell !== ''));
}

// Helper to check if a text indicates a STOP command or the Nachbetreuung section divider
export function isStopSignal(text: string): boolean {
  if (!text) return false;
  const cleaned = text.trim().toLowerCase();

  // Direct matches
  if (cleaned === 'stop' || cleaned === 'stopp' || cleaned === 'stop!' || cleaned === 'stopp!') {
    return true;
  }

  // Section divider "Nachbetreuung:" (stop reading participants below this row)
  const noTrailingPunct = cleaned.replace(/[:\-–—!]+$/g, '').trim();
  if (
    noTrailingPunct === 'nachbetreuung' ||
    cleaned.startsWith('nachbetreuung:') ||
    cleaned.startsWith('nachbetreuung ') ||
    cleaned.startsWith('nachbetreuung-') ||
    /\bnachbetreuung\s*:/i.test(cleaned)
  ) {
    return true;
  }

  // Prefix or suffix matches
  if (
    cleaned.startsWith('stop:') ||
    cleaned.startsWith('stop ') ||
    cleaned.startsWith('stop-') ||
    cleaned.startsWith('stopp:') ||
    cleaned.startsWith('stopp ') ||
    cleaned.startsWith('stopp-') ||
    cleaned.endsWith(' stop') ||
    cleaned.endsWith(' stopp')
  ) {
    return true;
  }

  // Word boundary regex match (handles "STOP", "Stop", "stopp", "[STOP]", etc.)
  if (/\b(stop|stopp)\b/i.test(cleaned)) {
    return true;
  }

  return false;
}

// Helper to convert Arabic digits to Western digits
export function convertArabicDigits(text: string): string {
  const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
  return text.replace(/[٠-٩]/g, (d) => arabicDigits.indexOf(d).toString());
}

// Helper to determine if a value represents a real participant name
export function isParticipantName(name: string): boolean {
  if (!name) return false;
  const trimmed = convertArabicDigits(name.trim());
  if (trimmed.length < 1) return false;
  if (/^[\d\W_]+$/.test(trimmed)) return false;

  const n = trimmed.toLowerCase();

  // If it's a stop signal, it's not a participant name
  if (isStopSignal(n)) {
    return false;
  }

  // Common non-participant header/footer/control keywords
  const nonParticipantWords = [
    'name', 'name tnin', 'name ifk', 'name ib', 'teilnehmerin', 'teilnehmer',
    'الاسم', 'اسم', 'مشارك', 'مشاركة', 'المشارك', 'المشاركة',
    'namebego', 'begleitperson', 'begleit', 'bego', 'revision', 'revis',
    'nachbetreuung', 'warteliste', 'unterschrift', 'datum', 'erstellt am', 'geprüft am',
    'anwesenheit', 'anwesenheitsliste', 'stand:', 'gesamt', 'summe', 'seite', 'page',
    'legende', 'bemerkung', 'anmerkung', 'jobcenter', 'telefon', 'kundennummer',
    'maßnahmenummer', 'projekt', 'beraterin', 'berater', 'betreuer', 'betreuerin',
    'anleiterin', 'dozentin'
  ];

  if (nonParticipantWords.some(w => n === w || (n.length > 5 && n.includes(w)))) {
    return false;
  }

  if (
    n.startsWith('herr ') ||
    n.startsWith('frau ') ||
    n.startsWith('herrn ') ||
    n.startsWith('hr. ') ||
    n.startsWith('hr ') ||
    n.startsWith('fr. ') ||
    n.startsWith('fr ') ||
    n.startsWith('berater') ||
    n.startsWith('betreuer') ||
    n.startsWith('coach') ||
    n.startsWith('ifk ')
  ) {
    return false;
  }

  // Staff/carrier initials or common tags that appear in advisor or carrier rows
  const staff = ['zebe', 'vidi', 'ahmr', 'bego', 'qmb', 'vorstand', 'revis', 'ifk', 'jc', 'ib', 'daa', 'bfz', 'vhs', 'kolping', 'tn', 'tnin', 'k.a.', 'keine'];
  if (staff.includes(n) || n.includes('//') || n.split(/[/\\|\s]+/).some(part => staff.includes(part.trim()))) {
    return false;
  }

  return true;
}

// Extract clean participant name from a single cell that may contain wrapped lines (e.g. "Nurdogan\nSultan\nViDi\nHerr Engalefried")
export function extractCleanParticipantNameFromCell(raw: string): string | null {
  if (!raw) return null;
  const lines = raw
    .split(/\r?\n/)
    .map(l => l.trim())
    .filter(Boolean);
  if (lines.length === 0) return null;
  if (lines.some(l => isStopSignal(l))) return null;
  const validLines = lines.filter(l => isParticipantName(l));
  if (validLines.length === 0) return null;
  return validLines.join(' ').replace(/\s+/g, ' ').trim();
}

// Normalize cell text by combining internal split/newline patterns
export function normalizeCellText(val: string): string {
  if (!val) return '';

  // Replace weird Unicode characters
  let cleaned = val.replace(/\uFFFD/g, '-');

  // Replace internal newlines first to join things like "AU\nB" -> "AU B" -> "AUB"
  cleaned = cleaned.replace(/\r?\n/g, ' ');
  cleaned = cleaned.replace(/\s+/g, ' ').toUpperCase().trim();

  // Reconstruct split codes (handle wrapped cells like "AU\nB", "U\nE", "VG-\nDT")
  cleaned = cleaned.replace(/\bA\s*U\s*B\b/g, 'AUB');
  cleaned = cleaned.replace(/\bO\s*A\s*W\b/g, 'OAW');
  cleaned = cleaned.replace(/\bV\s*G\s*-\s*D\s*T\b/g, 'VG-DT');
  cleaned = cleaned.replace(/\bU\s+E\b/g, 'UE');
  cleaned = cleaned.replace(/\bE\s*-\s*D\b/g, 'E-D');
  cleaned = cleaned.replace(/\bG\s*-\s*D\b/g, 'G-D');
  cleaned = cleaned.replace(/\bA\s*G\s*-\s*D\b/g, 'AG-D');
  cleaned = cleaned.replace(/\bE\s*G\s*-\s*D\b/g, 'EG-D');
  cleaned = cleaned.replace(/\bG\s+D\b/g, 'G-D');
  cleaned = cleaned.replace(/\bE\s+D\b/g, 'E-D');
  cleaned = cleaned.replace(/\bA\s+G\b/g, 'AG');
  cleaned = cleaned.replace(/\bE\s+G\b/g, 'EG');
  cleaned = cleaned.replace(/\bV\s+G\b/g, 'VG');
  cleaned = cleaned.replace(/\bS\s+K\b/g, 'SK');
  cleaned = cleaned.replace(/\bW\s+Ü\b/g, 'WÜ');
  cleaned = cleaned.replace(/\bF\s+K\b/g, 'FK');
  cleaned = cleaned.replace(/\bA\s+S\b/g, 'AS');
  cleaned = cleaned.replace(/\bB\s+R\b/g, 'BR');
  cleaned = cleaned.replace(/\bS\s+M\s+S\b/g, 'SMS');
  cleaned = cleaned.replace(/\bK\s+Q\b/g, 'KQ');
  cleaned = cleaned.replace(/\bJ\s+C\b/g, 'JC');

  return cleaned;
}

// Merge wrapped code fragments split vertically across adjacent rows or PDF lines (e.g. "AU" + "B" -> "AUB")
// without falsely merging separate codes like "A" (row 1) + "G" (row 4)
function mergeVerticalCodeFragments(tokens: string[]): string[] {
  const merged: string[] = [];
  for (let i = 0; i < tokens.length; i++) {
    const curr = tokens[i];
    const next = tokens[i + 1];
    const next2 = tokens[i + 2];

    if (curr === 'A' && next === 'U' && next2 === 'B') {
      merged.push('AUB');
      i += 2;
      continue;
    }
    if ((curr === 'AU' && next === 'B') || (curr === 'A' && next === 'UB')) {
      merged.push('AUB');
      i += 1;
      continue;
    }
    if (curr === 'O' && next === 'A' && next2 === 'W') {
      merged.push('OAW');
      i += 2;
      continue;
    }
    if ((curr === 'OA' && next === 'W') || (curr === 'O' && next === 'AW')) {
      merged.push('OAW');
      i += 1;
      continue;
    }
    if (curr === 'U' && next === 'E') {
      merged.push('UE');
      i += 1;
      continue;
    }
    if ((curr === 'VG-' && next === 'DT') || (curr === 'VG' && next === '-DT')) {
      merged.push('VG-DT');
      i += 1;
      continue;
    }
    if (curr === 'G-' && next === 'D') {
      merged.push('G-D');
      i += 1;
      continue;
    }
    if (curr === 'E-' && next === 'D') {
      merged.push('E-D');
      i += 1;
      continue;
    }
    if (curr === 'AG-' && next === 'D') {
      merged.push('AG-D');
      i += 1;
      continue;
    }
    if (curr === 'EG-' && next === 'D') {
      merged.push('EG-D');
      i += 1;
      continue;
    }
    merged.push(curr);
  }
  return merged;
}

// List of known exact valid attendance codes used in attendance lists
export const KNOWN_ATTENDANCE_CODES = new Set([
  'E', 'G', 'F',
  'AUB', 'OAW', 'AUB-F', 'OAW-F',
  'G-D', 'E-D', 'AG-D', 'EG-D', 'VG-D', 'VG-DT',
  'GD', 'ED', 'AGD', 'EGD', 'VGD', 'VGDT',
  'D', 'UE', 'U/E',
  'EG', 'VA', 'VG', 'P', 'SK', 'A', 'AG', 'WÜ', 'FK', 'AS', 'BR',
  'SMS', '@', 'B', 'KQ', 'JC', 'N',
  'ح', 'غ', 'م', 'د'
]);

// Helper to verify if a word/token is a valid attendance code (like E, G, F, AUB, etc.)
// Strictly filters out dates, year numbers, signature indicators, advisors' initials, and layout placeholders.
export function isValidAttendanceToken(token: string): boolean {
  if (!token) return false;
  let t = token.toUpperCase().trim();

  // Clean token from trailing punctuation that might come from OCR (e.g. "E.", "G,")
  t = t.replace(/[.,;:/\\|]+$/, '');

  // Exclude raw structural layout symbols
  if (t === '' || t === '-' || t === '—' || t === '_' || t === '/' || t === '.' || t === '+' || t === '|') {
    return false;
  }

  // Exact known codes (includes @, VG-DT, SMS, KQ, JC, B, N, etc.)
  if (KNOWN_ATTENDANCE_CODES.has(t)) {
    return true;
  }

  // Support Arabic variations
  if (t === 'حضور' || t === 'غياب' || t === 'مريض' || t === 'م') {
    return true;
  }

  // Filter out any pure numbers, e.g. "08", "24", "2026", "01". Those are dates, years, or day numbers.
  if (/^\d+$/.test(t)) {
    return false;
  }

  // Filter out dates (e.g., "08.09.", "08.09.2026", "24/09", etc.)
  if (/\d+[\.\/]\d+/.test(t)) {
    return false;
  }

  // Attendance codes are short (usually 1 to 5 chars). Anything longer is structural junk or comment.
  if (t.length > 5) {
    return false;
  }

  // Filter out advisor/staff initials or layout labels
  const excludedLabels = ['ZEBE', 'VIDI', 'AHMR', 'BEGO', 'QMB', 'NAME', 'TNIN', 'COACH', 'INFO', 'SIGN', 'TAG', 'TAGE'];
  if (excludedLabels.includes(t)) {
    return false;
  }

  // Only allow very short 1-2 letter codes (e.g. custom initials) if needed, but not long arbitrary words
  if (/^[A-ZÄÖÜ]{1,2}$/i.test(t)) {
    return true;
  }

  return false;
}

// Asynchronous PDF parser that groups text items on PDF pages into a highly accurate 32-column grid.
// Grouping is based on physical y coordinates (rows) and mapped horizontally to corresponding 1-31 day columns.
export async function parsePdfToGrid(arrayBuffer: ArrayBuffer): Promise<string[][]> {
  const pdfjsLib = (window as any).pdfjsLib;
  if (!pdfjsLib) {
    throw new Error("PDF-Parser-Bibliothek (PDF.js) konnte nicht geladen werden.");
  }
  
  const loadingTask = pdfjsLib.getDocument({ data: arrayBuffer });
  const pdf = await loadingTask.promise;
  const numPages = pdf.numPages;
  const combinedGrid: string[][] = [];

  for (let p = 1; p <= numPages; p++) {
    const page = await pdf.getPage(p);
    const textContent = await page.getTextContent();
    const items = textContent.items;

    if (items.length === 0) continue;

    const validItems = items
      .map((item: any) => ({
        str: item.str,
        x: item.transform[4],
        y: item.transform[5],
        width: item.width || 0
      }))
      .filter((item: any) => item.str.trim() !== '');

    if (validItems.length === 0) continue;

    // Group items into rows by y coordinate with a 6-point tolerance threshold
    const thresholdY = 6;
    const rawLines: { y: number; items: typeof validItems }[] = [];
    
    validItems.forEach(item => {
      let foundLine = rawLines.find(line => Math.abs(line.y - item.y) < thresholdY);
      if (foundLine) {
        foundLine.items.push(item);
      } else {
        rawLines.push({ y: item.y, items: [item] });
      }
    });

    // Sort lines from top to bottom (y descending in PDF)
    rawLines.sort((a, b) => b.y - a.y);

    // Identify day-header line "Name 01 02 ... 31"
    let headerLineIndex = -1;
    let dayColumnsX: { [day: number]: number } = {};
    let firstDayX = 9999;
    let lastDayX = -9999;

    for (let l = 0; l < rawLines.length; l++) {
      const lineItems = [...rawLines[l].items].sort((a, b) => a.x - b.x);
      const foundDays: { day: number; x: number }[] = [];
      let hasNameLabel = false;

      lineItems.forEach(item => {
        const text = item.str.trim().toLowerCase();
        if (text === 'name' || text.includes('name tnin') || text === 'tnin' || text === 'teilnehmerin' || text === 'الاسم' || text === 'اسم' || text.includes('المشارك')) {
          hasNameLabel = true;
        }
        
        const num = parseInt(convertArabicDigits(text).replace(/^0+/, ''), 10);
        if (!isNaN(num) && num >= 1 && num <= 31) {
          foundDays.push({ day: num, x: item.x + item.width / 2 });
        }
      });

      if (foundDays.length >= 15) {
        headerLineIndex = l;
        foundDays.forEach(fd => {
          dayColumnsX[fd.day] = fd.x;
          if (fd.x < firstDayX) firstDayX = fd.x;
          if (fd.x > lastDayX) lastDayX = fd.x;
        });
        break;
      }
    }

    // Fallback if no clear header is found
    if (headerLineIndex === -1) {
      const fallbackGrid: string[][] = [];
      rawLines.forEach(line => {
        const sortedItems = [...line.items].sort((a, b) => a.x - b.x);
        const rowCells: string[] = [];
        let currentCell = '';
        let lastX = -9999;
        let lastW = 0;
        
        sortedItems.forEach((item, idx) => {
          if (idx === 0 || (item.x - (lastX + lastW)) < 12) {
            currentCell = currentCell === '' ? item.str : currentCell + ' ' + item.str;
          } else {
            rowCells.push(currentCell);
            currentCell = item.str;
          }
          lastX = item.x;
          lastW = item.width;
        });
        if (currentCell !== '') rowCells.push(currentCell);
        
        if (rowCells.length > 0) {
          fallbackGrid.push(rowCells);
        }
      });
      combinedGrid.push(...fallbackGrid);
      continue;
    }

    const headerLineY = rawLines[headerLineIndex].y;
    
    // Determine average column width from day header spacing
    const daysXValues = Object.values(dayColumnsX).sort((a, b) => a - b);
    let avgColWidth = 18;
    if (daysXValues.length > 1) {
      let sumGaps = 0;
      let countGaps = 0;
      for (let i = 1; i < daysXValues.length; i++) {
        const gap = daysXValues[i] - daysXValues[i - 1];
        if (gap > 5 && gap < 40) {
          sumGaps += gap;
          countGaps++;
        }
      }
      if (countGaps > 0) {
        avgColWidth = sumGaps / countGaps;
      }
    }

    const maxColTolerance = avgColWidth / 2 + 1;

    // Build the grid for the rows below the header line
    const pageDataGrid: string[][] = [];
    let pageStopEncountered = false;

    // Sort lines from top to bottom
    const sortedRawLines = [...rawLines].sort((a, b) => b.y - a.y);

    for (const line of sortedRawLines) {
      if (line.y >= headerLineY - 3) continue;

      const lineItems = line.items;
      const nameParts: typeof validItems = [];
      const dayBins: { [day: number]: typeof validItems } = {};

      lineItems.forEach(item => {
        const itemCenter = item.x + item.width / 2;
        
        if (itemCenter < firstDayX - maxColTolerance) {
          nameParts.push(item);
        } else {
          let closestDay = -1;
          let minDistance = 9999;
          
          for (let d = 1; d <= 31; d++) {
            const colX = dayColumnsX[d];
            if (colX === undefined) continue;
            
            const dist = Math.abs(itemCenter - colX);
            if (dist < minDistance && dist < maxColTolerance) {
              minDistance = dist;
              closestDay = d;
            }
          }

          if (closestDay !== -1) {
            if (!dayBins[closestDay]) dayBins[closestDay] = [];
            dayBins[closestDay].push(item);
          } else {
            const estimatedDay = Math.round((itemCenter - firstDayX) / avgColWidth) + 1;
            if (estimatedDay >= 1 && estimatedDay <= 31) {
              if (!dayBins[estimatedDay]) dayBins[estimatedDay] = [];
              dayBins[estimatedDay].push(item);
            }
          }
        }
      });

      nameParts.sort((a, b) => a.x - b.x);
      const nameText = nameParts.map(p => p.str).join(' ').trim();
      
      // If stop signal is in name or line, halt reading
      if (isStopSignal(nameText) || line.items.some(it => isStopSignal(it.str))) {
        pageStopEncountered = true;
        break;
      }

      const rowCells: string[] = Array(32).fill('');
      rowCells[0] = nameText;

      for (let d = 1; d <= 31; d++) {
        if (dayBins[d]) {
          dayBins[d].sort((a, b) => a.x - b.x);
          rowCells[d] = dayBins[d].map(p => p.str).join(' ').trim();
        }
      }

      if (rowCells.some(cell => cell !== '')) {
        pageDataGrid.push(rowCells);
      }
    }

    combinedGrid.push(...pageDataGrid);

    if (pageStopEncountered) {
      break;
    }
  }

  return combinedGrid;
}

// Slice-based vertical grouping parser. It finds all participants by name first, 
// then segments the vertical space into participant bands. All day codes are assigned to the 
// participant band they fall inside. This is highly resilient to line-by-line misalignments!
export async function parseAttendancePdf(arrayBuffer: ArrayBuffer): Promise<AttendanceRow[]> {
  const pdfjsLib = (window as any).pdfjsLib;
  if (!pdfjsLib) {
    throw new Error("PDF-Parser-Bibliothek (PDF.js) konnte nicht geladen werden.");
  }
  
  const loadingTask = pdfjsLib.getDocument({ data: arrayBuffer });
  const pdf = await loadingTask.promise;
  const numPages = pdf.numPages;
  const allRows: AttendanceRow[] = [];

  for (let p = 1; p <= numPages; p++) {
    const page = await pdf.getPage(p);
    const textContent = await page.getTextContent();
    const items = textContent.items;

    if (items.length === 0) continue;

    const validItems = items
      .map((item: any) => ({
        str: item.str,
        x: item.transform[4],
        y: item.transform[5],
        width: item.width || 0
      }))
      .filter((item: any) => item.str.trim() !== '');

    if (validItems.length === 0) continue;

    // 1. Group items into rough visual lines to find the day-header row
    const thresholdY = 6;
    const rawLines: { y: number; items: typeof validItems }[] = [];
    
    validItems.forEach(item => {
      let foundLine = rawLines.find(line => Math.abs(line.y - item.y) < thresholdY);
      if (foundLine) {
        foundLine.items.push(item);
      } else {
        rawLines.push({ y: item.y, items: [item] });
      }
    });

    // Sort lines descending (top of the page first)
    rawLines.sort((a, b) => b.y - a.y);

    // Identify day-header line "Name 01 02 ... 31"
    let headerLineIndex = -1;
    let dayColumnsX: { [day: number]: number } = {};
    let firstDayX = 9999;
    let lastDayX = -9999;

    for (let l = 0; l < rawLines.length; l++) {
      const lineItems = [...rawLines[l].items].sort((a, b) => a.x - b.x);
      const foundDays: { day: number; x: number }[] = [];
      
      lineItems.forEach(item => {
        const text = item.str.trim().toLowerCase();
        if (text === 'name' || text.includes('name tnin') || text === 'tnin' || text === 'teilnehmerin' || text === 'الاسم' || text === 'اسم' || text.includes('المشارك')) {
          // just a marker for header check
        }
        const num = parseInt(convertArabicDigits(text).replace(/^0+/, ''), 10);
        if (!isNaN(num) && num >= 1 && num <= 31) {
          foundDays.push({ day: num, x: item.x + item.width / 2 });
        }
      });

      if (foundDays.length >= 15) {
        headerLineIndex = l;
        foundDays.forEach(fd => {
          dayColumnsX[fd.day] = fd.x;
          if (fd.x < firstDayX) firstDayX = fd.x;
          if (fd.x > lastDayX) lastDayX = fd.x;
        });
        break;
      }
    }

    // Skip pages where we can't find a valid day-header (e.g. cover page)
    if (headerLineIndex === -1) {
      continue;
    }

    const headerLineY = rawLines[headerLineIndex].y;

    // Determine average column width from day header spacing
    const daysXValues = Object.values(dayColumnsX).sort((a, b) => a - b);
    let avgColWidth = 18;
    if (daysXValues.length > 1) {
      let sumGaps = 0;
      let countGaps = 0;
      for (let i = 1; i < daysXValues.length; i++) {
        const gap = daysXValues[i] - daysXValues[i - 1];
        if (gap > 5 && gap < 40) {
          sumGaps += gap;
          countGaps++;
        }
      }
      if (countGaps > 0) {
        avgColWidth = sumGaps / countGaps;
      }
    }

    const maxColTolerance = avgColWidth / 2 + 1;

    // 2. Extract all visual lines below header and group into participant blocks
    // Handles 4-row blocks (Row1 LastName, Row2 FirstName, Row3 Carrier e.g. ViDi, Row4 Advisor e.g. Herr/Frau),
    // 3-row blocks (FullName + ViDi + Advisor), and 1-row blocks.
    interface PdfLineMeta {
      y: number;
      leftText: string;
      isName: boolean;
    }

    const bodyLines: PdfLineMeta[] = [];
    let pageEncounteredStop = false;
    let stopLineY: number | null = null;

    // First sort rawLines by y descending (top to bottom)
    const sortedRawLines = [...rawLines].sort((a, b) => b.y - a.y);

    for (const line of sortedRawLines) {
      if (line.y >= headerLineY - 3) continue; // must be below header

      // Sort items on this line horizontally to combine split name parts
      const leftItems = line.items
        .filter(item => (item.x + item.width / 2) < firstDayX - maxColTolerance)
        .sort((a, b) => a.x - b.x);

      const combinedText = leftItems.map(item => item.str).join(' ').replace(/\s+/g, ' ').trim();

      // If a STOP / "Nachbetreuung:" signal is encountered anywhere on this row, halt reading further participants
      if (isStopSignal(combinedText) || line.items.some(it => isStopSignal(it.str))) {
        pageEncounteredStop = true;
        stopLineY = line.y;
        break;
      }

      bodyLines.push({
        y: line.y,
        leftText: combinedText,
        isName: combinedText !== '' && isParticipantName(combinedText)
      });
    }

    interface ParticipantBlock {
      name: string;
      topY: number;
      bottomY: number;
    }

    const blocks: ParticipantBlock[] = [];
    for (let i = 0; i < bodyLines.length; i++) {
      if (!bodyLines[i].isName) continue;

      const nameParts: string[] = [bodyLines[i].leftText];
      const topY = bodyLines[i].y;
      let bottomY = bodyLines[i].y;

      // Check if next line is FirstName of a split LastName / FirstName block
      if (i + 1 < bodyLines.length && bodyLines[i + 1].isName) {
        const n0 = bodyLines[i].leftText;
        const n1 = bodyLines[i + 1].leftText;
        const w0 = n0.split(/\s+/).filter(Boolean).length;
        const w1 = n1.split(/\s+/).filter(Boolean).length;
        const hasFollowingMetadata = i + 2 < bodyLines.length && !bodyLines[i + 2].isName;

        if (!n0.includes(',') && !n1.includes(',') && (w0 === 1 || w1 === 1) && hasFollowingMetadata) {
          nameParts.push(n1);
          bottomY = bodyLines[i + 1].y;
          i++;
        }
      }

      // Absorb trailing metadata lines (e.g. ViDi, Herr/Frau ..., blank name lines inside block)
      while (i + 1 < bodyLines.length && !bodyLines[i + 1].isName) {
        i++;
        bottomY = bodyLines[i].y;
      }

      blocks.push({
        name: nameParts.join(' ').replace(/\s+/g, ' ').trim(),
        topY,
        bottomY
      });
    }

    // If there are no participants on this page, check if we should break or skip
    if (blocks.length === 0) {
      if (pageEncounteredStop) {
        break; // stop entire document parsing
      }
      continue;
    }

    // Initialize day code bins for each participant block using exact topY / bottomY slice bounds
    const participantsData = blocks.map((block, idx) => {
      const yMax = idx === 0 ? (headerLineY - 3) : (blocks[idx - 1].bottomY + block.topY) / 2;
      const defaultYMin = idx === blocks.length - 1 ? 0 : (block.bottomY + blocks[idx + 1].topY) / 2;
      const yMin = (idx === blocks.length - 1 && stopLineY !== null)
        ? Math.max(defaultYMin, stopLineY + 2)
        : defaultYMin;

      return {
        name: block.name,
        yMax,
        yMin,
        dayBins: Array.from({ length: 32 }, () => [] as { str: string; x: number; y: number }[])
      };
    });

    // 3. Scan all text items below header and distribute them to corresponding day column of correct participant slice
    validItems.forEach(item => {
      if (item.y >= headerLineY - 3) return; // skip header and above

      const itemCenter = item.x + item.width / 2;

      // Skip items that are in the name column
      if (itemCenter < firstDayX - maxColTolerance) {
        return;
      }

      // Find which participant slice this item falls into vertically
      const targetPart = participantsData.find(p => item.y <= p.yMax && item.y > p.yMin);
      if (!targetPart) return;

      // Find closest day column horizontally
      let closestDay = -1;
      let minDistance = 9999;

      for (let d = 1; d <= 31; d++) {
        const colX = dayColumnsX[d];
        if (colX === undefined) continue;

        const dist = Math.abs(itemCenter - colX);
        if (dist < minDistance && dist < maxColTolerance) {
          minDistance = dist;
          closestDay = d;
        }
      }

      if (closestDay !== -1) {
        targetPart.dayBins[closestDay].push({ str: item.str, x: item.x, y: item.y });
      } else {
        // Fallback estimated day calculation
        const estimatedDay = Math.round((itemCenter - firstDayX) / avgColWidth) + 1;
        if (estimatedDay >= 1 && estimatedDay <= 31) {
          targetPart.dayBins[estimatedDay].push({ str: item.str, x: item.x, y: item.y });
        }
      }
    });

    // 4. Build AttendanceRow items for this page
    participantsData.forEach((part, index) => {
      const days: { [day: number]: string } = {};

      for (let d = 1; d <= 31; d++) {
        const itemsInBin = part.dayBins[d];
        if (itemsInBin && itemsInBin.length > 0) {
          // Sort top-to-bottom (descending y) then left-to-right (ascending x)
          const sortedItems = [...itemsInBin].sort((a, b) => {
            if (Math.abs(b.y - a.y) > 3) return b.y - a.y;
            return a.x - b.x;
          });

          const rawTokens = sortedItems.flatMap(it => {
            const cleaned = normalizeCellText(it.str);
            return cleaned.split(/[\s\/+;,|]+/).map(t => t.trim()).filter(Boolean);
          });

          const mergedTokens = mergeVerticalCodeFragments(rawTokens).filter(t => isValidAttendanceToken(t));
          const uniqueTokens = Array.from(new Set(mergedTokens));

          if (uniqueTokens.length > 0) {
            days[d] = uniqueTokens.join(' / ');
          }
        }
      }

      // Deduplication: If this name already exists on this page or previous pages, merge the days
      const existingRow = allRows.find(r => r.name.trim().toLowerCase() === part.name.trim().toLowerCase());
      if (existingRow) {
        Object.keys(days).forEach(dayKey => {
          const dNum = parseInt(dayKey, 10);
          if (days[dNum]) {
            if (!existingRow.days[dNum]) {
              existingRow.days[dNum] = days[dNum];
            } else if (existingRow.days[dNum] !== days[dNum]) {
              const tokens1 = existingRow.days[dNum].split(/[\s\/+;,|]+/).map(t => t.trim());
              const tokens2 = days[dNum].split(/[\s\/+;,|]+/).map(t => t.trim());
              existingRow.days[dNum] = Array.from(new Set([...tokens1, ...tokens2])).filter(Boolean).join(' / ');
            }
          }
        });
      } else {
        allRows.push({
          id: `att-pdf-${p}-${index}-${Date.now()}`,
          name: part.name,
          days
        });
      }
    });

    if (pageEncounteredStop) {
      break;
    }
  }

  return allRows;
}

// 1. Parse Anwesenheitsliste from a pre-built grid structure
// Supports 4-row layout (LastName, FirstName, Carrier/ViDi, Advisor), 3-row layout, and 1-row layout
export function parseAttendanceFromGrid(grid: string[][]): AttendanceRow[] {
  if (grid.length < 2) return [];

  // Find the day-header row: has "Name" and day numbers 1-31 (or 01-31), scanning past legend blocks (up to 40 rows)
  let headerRowIndex = -1;
  let maxDayCount = 0;

  for (let i = 0; i < Math.min(grid.length, 40); i++) {
    const row = grid[i];
    const hasNameLabel = row.some(cell => {
      const c = cell ? cell.trim().toLowerCase() : '';
      return c === 'name' || c.includes('name tnin') || c === 'tnin' || c === 'teilnehmerin' || c === 'الاسم' || c === 'اسم' || c.includes('المشارك');
    });

    let dayCount = 0;
    row.forEach(cell => {
      if (!cell) return;
      const cleanCell = convertArabicDigits(cell.trim()).replace(/^0+/, '');
      if (!/^\d+$/.test(cleanCell)) return;
      const num = parseInt(cleanCell, 10);
      if (!isNaN(num) && num >= 1 && num <= 31) {
        dayCount++;
      }
    });

    if (dayCount > maxDayCount) {
      maxDayCount = dayCount;
      headerRowIndex = i;
    }

    // If we have both name label and many days, this is definitely the attendance header row
    if (hasNameLabel && dayCount >= 10) {
      headerRowIndex = i;
      break;
    }
  }

  // Fallback to 0 if not found or if dayCount is too low
  if (headerRowIndex === -1 || maxDayCount < 5) {
    headerRowIndex = 0;
  }

  const headerRow = grid[headerRowIndex];

  // Find name column index
  let nameColIndex = 0;
  for (let i = 0; i < headerRow.length; i++) {
    const c = headerRow[i] ? headerRow[i].trim().toLowerCase() : '';
    if (c === 'name' || c.includes('name tnin') || c === 'tnin' || c === 'teilnehmerin' || c === 'الاسم' || c === 'اسم' || c.includes('المشارك')) {
      nameColIndex = i;
      break;
    }
  }

  // Map day columns
  const dayColMapping: { [colIndex: number]: number } = {};
  for (let i = 0; i < headerRow.length; i++) {
    if (i === nameColIndex) continue;
    const cellValue = (headerRow[i] || '').trim();
    const cleanHeader = convertArabicDigits(cellValue).replace(/^0+/, '');
    if (!/^\d+$/.test(cleanHeader)) continue;
    const dayNum = parseInt(cleanHeader, 10);
    if (!isNaN(dayNum) && dayNum >= 1 && dayNum <= 31) {
      dayColMapping[i] = dayNum;
    }
  }

  const rowHasStopSignal = (row: string[] | undefined): boolean =>
    Boolean(row && row.some(cell => cell && isStopSignal(cell)));

  const extractCellTokens = (c: string): string[] => {
    if (!c) return [];
    const cleanedVal = c.trim();
    if (cleanedVal === '.' || cleanedVal === '|' || cleanedVal === '/' || cleanedVal === '-') return [];
    const normalized = normalizeCellText(c);
    return normalized
      .split(/[\s\/+;,|]+/)
      .map(t => t.trim())
      .filter(Boolean);
  };

  const rows: AttendanceRow[] = [];

  // Parse participant rows scanning from below header row
  for (let r = headerRowIndex + 1; r < grid.length; r++) {
    const currentRow = grid[r];

    // Check stop signal ("STOP" or "Nachbetreuung:") across the ENTIRE row BEFORE checking empty nameCell
    if (rowHasStopSignal(currentRow)) {
      break;
    }

    const nameCell = currentRow[nameColIndex];
    if (!nameCell) continue;

    const firstCleanName = extractCleanParticipantNameFromCell(nameCell);
    if (!firstCleanName) {
      continue;
    }

    let name = firstCleanName;
    let blockEndRow = r;

    // Detect 4-row layout where Row 1 = LastName and Row 2 = FirstName, followed by metadata (ViDi, Herr/Frau...)
    if (r + 1 < grid.length && !rowHasStopSignal(grid[r + 1])) {
      const nextCleanName = extractCleanParticipantNameFromCell(grid[r + 1][nameColIndex] || '');
      if (nextCleanName) {
        const w0 = firstCleanName.split(/\s+/).filter(Boolean).length;
        const w1 = nextCleanName.split(/\s+/).filter(Boolean).length;
        const row2IsMetadata =
          r + 2 < grid.length &&
          !rowHasStopSignal(grid[r + 2]) &&
          !extractCleanParticipantNameFromCell(grid[r + 2][nameColIndex] || '');

        if (!firstCleanName.includes(',') && !nextCleanName.includes(',') && (w0 === 1 || w1 === 1) && row2IsMetadata) {
          name = `${firstCleanName} ${nextCleanName}`.replace(/\s+/g, ' ').trim();
          blockEndRow = r + 1;
        }
      }
    }

    // Absorb all immediately following metadata rows (e.g. ViDi, Herr/Frau ..., blank name rows)
    // stopping before any stop signal or next participant row
    while (blockEndRow + 1 < grid.length) {
      const nextRow = grid[blockEndRow + 1];
      if (rowHasStopSignal(nextRow)) {
        break;
      }
      if (extractCleanParticipantNameFromCell(nextRow[nameColIndex] || '')) {
        break;
      }
      blockEndRow++;
    }

    const days: { [day: number]: string } = {};
    for (const colIndexStr of Object.keys(dayColMapping)) {
      const colIndex = parseInt(colIndexStr, 10);
      const dayNum = dayColMapping[colIndex];

      const rawTokensInBlock: string[] = [];
      for (let br = r; br <= blockEndRow; br++) {
        rawTokensInBlock.push(...extractCellTokens(grid[br][colIndex] || ''));
      }

      const mergedTokens = mergeVerticalCodeFragments(rawTokensInBlock).filter(t => isValidAttendanceToken(t));
      const uniqueTokens = Array.from(new Set(mergedTokens));

      if (uniqueTokens.length > 0) {
        days[dayNum] = uniqueTokens.join(' / ');
      }
    }

    // Deduplication: If a row with this name (case-insensitive) already exists, merge the days.
    const existingRow = rows.find(row => row.name.trim().toLowerCase() === name.toLowerCase());
    if (existingRow) {
      Object.keys(days).forEach(dayKey => {
        const dNum = parseInt(dayKey, 10);
        if (days[dNum]) {
          if (!existingRow.days[dNum]) {
            existingRow.days[dNum] = days[dNum];
          } else if (existingRow.days[dNum] !== days[dNum]) {
            const tokens1 = existingRow.days[dNum].split(/[\s\/+;,|]+/).map(t => t.trim());
            const tokens2 = days[dNum].split(/[\s\/+;,|]+/).map(t => t.trim());
            existingRow.days[dNum] = Array.from(new Set([...tokens1, ...tokens2])).filter(Boolean).join(' / ');
          }
        }
      });
    } else {
      rows.push({
        id: `att-${r}-${Date.now()}`,
        name,
        days
      });
    }

    // Advance loop index to the end of this participant's block
    r = blockEndRow;
  }

  return rows;
}

// 1b. Parse Anwesenheitsliste from raw CSV/TSV text
export function parseAttendance(text: string): AttendanceRow[] {
  const grid = parseRawText(text);
  return parseAttendanceFromGrid(grid);
}

// 2. Parse Stammdaten from 2D grid or raw CSV/TSV text
export function parseMasterData(text: string): MasterDataRow[] {
  const grid = parseRawText(text);
  return parseMasterDataFromGrid(grid);
}

export function parseMasterDataFromGrid(grid: string[][]): MasterDataRow[] {
  if (grid.length < 2) return [];

  const headers = grid[0].map(h => h.toLowerCase().trim());

  // Find column indices by keywords
  let nameIdx = headers.findIndex(h => h.includes('name') || h.includes('tnin') || h.includes('teilnehmerin') || h.includes('الاسم') || h.includes('اسم') || h.includes('المشارك'));
  let ibanIdx = headers.findIndex(h => h.includes('iban') || h.includes('ايبان'));
  let holderIdx = headers.findIndex(h => h.includes('kontoinhaber') || h.includes('inhaber') || h.includes('صاحب الحساب') || h.includes('الاسم في البنك'));
  let vehicleIdx = headers.findIndex(h => h.includes('verkehrsmittel') || h.includes('ticket') || h.includes('auto') || h.includes('bahn') || h.includes('وسيلة المواصلات') || h.includes('المواصلات'));
  let kmIdx = headers.findIndex(h => h.includes('km') || h.includes('kilometer') || h.includes('hin') || h.includes('كم') || h.includes('كيلومتر'));
  let priceIdx = headers.findIndex(h => h.includes('preis') || h.includes('ticketpreis') || h.includes('betrag') || h.includes('السعر') || h.includes('المبلغ'));
  let massnahmeIdx = headers.findIndex(h => (h.includes('maßnahme') || h.includes('massnahme')) && !h.includes('standort'));
  let vergabeIdx = headers.findIndex(h => h.includes('vergabe'));
  let standortIdx = headers.findIndex(h => h.includes('standort'));
  let leiterIdx = headers.findIndex(h => h.includes('seminarleiter') || h.includes('leiter'));
  let adresseIdx = headers.findIndex(h => h === 'adresse' || h === 'adresse:' || h.includes('anschrift') || h.includes('adresse'));
  let aktenzeichenIdx = headers.findIndex(h => h.includes('aktenzeichen') || h === 'az' || h === 'az:' || h.startsWith('az ') || h.includes('رقم الملف'));
  let streetIdx = headers.findIndex(h => h.includes('straße') || h.includes('strasse') || h.includes('street') || h.includes('الشارع'));
  let cityIdx = headers.findIndex(h => h.includes('plz') || (h.includes('ort') && !h.includes('standort')) || h.includes('stadt') || h.includes('city') || h.includes('المدينة'));
  let notesIdx = headers.findIndex(h => h.includes('notiz') || h.includes('bemerkung') || h.includes('ملاحظات'));

  const hasRecognizedHeaders =
    nameIdx !== -1 ||
    vehicleIdx !== -1 ||
    kmIdx !== -1 ||
    massnahmeIdx !== -1 ||
    vergabeIdx !== -1 ||
    standortIdx !== -1 ||
    leiterIdx !== -1 ||
    adresseIdx !== -1 ||
    aktenzeichenIdx !== -1;

  if (!hasRecognizedHeaders) {
    // Fallback positional mapping if headers are missing
    nameIdx = 0;
    if (headers.length >= 9) {
      vehicleIdx = 1;
      kmIdx = 2;
      massnahmeIdx = 3;
      vergabeIdx = 4;
      standortIdx = 5;
      leiterIdx = 6;
      adresseIdx = 7;
      aktenzeichenIdx = 8;
    } else if (headers.length >= 8) {
      vehicleIdx = 1;
      kmIdx = 2;
      massnahmeIdx = 3;
      vergabeIdx = 4;
      standortIdx = 5;
      leiterIdx = 6;
      adresseIdx = 7;
    } else if (headers.length <= 5) {
      vehicleIdx = 1;
      kmIdx = 2;
      streetIdx = 3;
      cityIdx = 4;
    } else {
      ibanIdx = 1;
      holderIdx = 2;
      vehicleIdx = 3;
      kmIdx = 4;
      priceIdx = 5;
      notesIdx = 6;
    }
  } else {
    if (nameIdx === -1) nameIdx = 0;
    if (vehicleIdx === -1) vehicleIdx = 1;
  }

  const rows: MasterDataRow[] = [];

  for (let r = 1; r < grid.length; r++) {
    const row = grid[r];
    const name = row[nameIdx];

    // If stop signal is in name or row cells, stop processing further rows
    if ((name && isStopSignal(name)) || row.some(cell => cell && isStopSignal(cell))) {
      break;
    }

    if (!name) continue;

    // Ignore examples
    if (name.toLowerCase().startsWith('beispiel') || name.toLowerCase().includes('example')) {
      continue;
    }

    const kmRaw = kmIdx !== -1 ? row[kmIdx] : '';
    const kmValue = kmRaw ? parseFloat(kmRaw.replace(',', '.')) : 0;
    const priceRaw = priceIdx !== -1 ? row[priceIdx] : '';
    const priceValue = priceRaw ? parseFloat(priceRaw.replace(',', '.')) : undefined;

    const trimmedName = name.trim();
    // Deduplication: Only add if name (case-insensitive) doesn't exist yet
    const isDuplicate = rows.some(existing => existing.name.toLowerCase() === trimmedName.toLowerCase());
    if (isDuplicate) continue;

    const strasseVal = streetIdx !== -1 ? (row[streetIdx] || '').trim() : undefined;
    const plzOrtVal = cityIdx !== -1 ? (row[cityIdx] || '').trim() : undefined;
    const adresseRaw = adresseIdx !== -1 ? (row[adresseIdx] || '').trim() : '';
    const combinedAdresse = adresseRaw || [strasseVal, plzOrtVal].filter(Boolean).join(', ') || undefined;

    rows.push({
      id: `master-${r}-${Date.now()}`,
      name: trimmedName,
      iban: ibanIdx !== -1 ? (row[ibanIdx] || '').trim() : '',
      kontoinhaber: holderIdx !== -1 ? (row[holderIdx] || '').trim() : '',
      verkehrsmittel: vehicleIdx !== -1 && row[vehicleIdx] ? row[vehicleIdx].trim() : 'Deutschlandticket',
      km: isNaN(kmValue) ? 0 : kmValue,
      ticketpreis: priceValue && !isNaN(priceValue) ? priceValue : undefined,
      massnahme: massnahmeIdx !== -1 ? (row[massnahmeIdx] || '').trim() || undefined : undefined,
      vergabenummer: vergabeIdx !== -1 ? (row[vergabeIdx] || '').trim() || undefined : undefined,
      massnahmestandort: standortIdx !== -1 ? (row[standortIdx] || '').trim() || undefined : undefined,
      seminarleiter: leiterIdx !== -1 ? (row[leiterIdx] || '').trim() || undefined : undefined,
      adresse: combinedAdresse,
      aktenzeichen: aktenzeichenIdx !== -1 ? (row[aktenzeichenIdx] || '').trim() || undefined : undefined,
      strasse: strasseVal || undefined,
      plzOrt: plzOrtVal || undefined,
      notizen: notesIdx !== -1 ? (row[notesIdx] || '').trim() : ''
    });
  }

  return rows;
}

// 3. Parse Einzelticket_Nachweise from 2D grid or raw CSV/TSV text
export function parseReceipts(text: string): TicketReceiptRow[] {
  const grid = parseRawText(text);
  return parseReceiptsFromGrid(grid);
}

export function parseReceiptsFromGrid(grid: string[][]): TicketReceiptRow[] {
  if (grid.length < 2) return [];

  const headers = grid[0].map(h => h.toLowerCase());

  let dateIdx = headers.findIndex(h => h.includes('datum') || h.includes('date') || h.includes('تاريخ'));
  let nameIdx = headers.findIndex(h => h.includes('name') || h.includes('tnin') || h.includes('teilnehmerin') || h.includes('الاسم') || h.includes('اسم') || h.includes('المشارك'));
  let amountIdx = headers.findIndex(h => h.includes('betrag') || h.includes('€') || h.includes('euro') || h.includes('preis') || h.includes('المبلغ') || h.includes('السعر'));
  let proofIdx = headers.findIndex(h => h.includes('nachweis') || h.includes('foto') || h.includes('link') || h.includes('beleg') || h.includes('إثبات') || h.includes('صورة'));
  let statusIdx = headers.findIndex(h => h.includes('status') || h.includes('الحالة'));
  let notesIdx = headers.findIndex(h => h.includes('notiz') || h.includes('bemerkung') || h.includes('ملاحظات'));

  if (dateIdx === -1) dateIdx = 0;
  if (nameIdx === -1) nameIdx = 1;
  if (amountIdx === -1) amountIdx = 2;
  if (proofIdx === -1) proofIdx = 3;
  if (statusIdx === -1) statusIdx = 4;
  if (notesIdx === -1) notesIdx = 5;

  const rows: TicketReceiptRow[] = [];

  for (let r = 1; r < grid.length; r++) {
    const row = grid[r];
    const name = row[nameIdx];
    const date = row[dateIdx];

    // If stop signal is found, halt reading receipts
    if ((name && isStopSignal(name)) || (date && isStopSignal(date)) || row.some(cell => cell && isStopSignal(cell))) {
      break;
    }

    if (!name && !date) continue;

    // Ignore examples
    if ((name && name.toLowerCase().startsWith('beispiel')) || (row[dateIdx] && row[dateIdx].toLowerCase().startsWith('beispiel'))) {
      continue;
    }

    const betragStr = (row[amountIdx] || '0').replace(',', '.').replace(/[^\d.]/g, '');
    const betrag = parseFloat(betragStr);

    rows.push({
      id: `receipt-${r}-${Date.now()}`,
      datum: (row[dateIdx] || '').trim(),
      name: (row[nameIdx] || '').trim(),
      betrag: isNaN(betrag) ? 0 : betrag,
      nachweis: (row[proofIdx] || '').trim(),
      status: (row[statusIdx] || 'Vollständig').trim(),
      notizen: (row[notesIdx] || '').trim()
    });
  }

  return rows;
}

// Convert any ExcelJS cell value to a clean string
function excelCellToString(cell: ExcelJS.Cell): string {
  const val = cell.value;
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    const d = String(val.getUTCDate()).padStart(2, '0');
    const m = String(val.getUTCMonth() + 1).padStart(2, '0');
    const y = val.getUTCFullYear();
    return `${d}.${m}.${y}`;
  }
  if (typeof val === 'object') {
    if ('result' in val) {
      const res = (val as ExcelJS.CellFormulaValue).result;
      if (res instanceof Date) {
        const d = String(res.getUTCDate()).padStart(2, '0');
        const m = String(res.getUTCMonth() + 1).padStart(2, '0');
        const y = res.getUTCFullYear();
        return `${d}.${m}.${y}`;
      }
      return res !== undefined && res !== null ? String(res).trim() : '';
    }
    if ('richText' in val && Array.isArray((val as ExcelJS.CellRichTextValue).richText)) {
      return (val as ExcelJS.CellRichTextValue).richText.map(rt => rt.text).join('').trim();
    }
    if ('text' in val) {
      return String((val as ExcelJS.CellHyperlinkValue).text || '').trim();
    }
    return String(val).trim();
  }
  return String(val).trim();
}

// 4. Parse .xlsx file into a 2D string grid (picks the worksheet with the most populated rows/columns)
export async function parseExcelToGrid(arrayBuffer: ArrayBuffer): Promise<string[][]> {
  let wb = new ExcelJS.Workbook();
  await wb.xlsx.load(arrayBuffer);
  if (wb.worksheets.length === 0) {
    const normalized = await normalizeXlsxBufferForExcelJS(arrayBuffer);
    wb = new ExcelJS.Workbook();
    await wb.xlsx.load(normalized);
  }

  let bestGrid: string[][] = [];
  let bestScore = -1;

  for (const ws of wb.worksheets) {
    const maxCols = Math.max(ws.columnCount || 0, 1);
    const grid: string[][] = [];
    let nonEmptyCells = 0;

    ws.eachRow({ includeEmpty: false }, (row) => {
      const rowArr: string[] = [];
      const rowMax = Math.max(maxCols, row.cellCount || 0);
      for (let c = 1; c <= rowMax; c++) {
        const str = excelCellToString(row.getCell(c));
        if (str) nonEmptyCells++;
        rowArr.push(str);
      }
      if (rowArr.some(v => v !== '')) {
        grid.push(rowArr);
      }
    });

    if (nonEmptyCells > bestScore) {
      bestScore = nonEmptyCells;
      bestGrid = grid;
    }
  }

  return bestGrid;
}

export async function parseAttendanceExcel(arrayBuffer: ArrayBuffer): Promise<AttendanceRow[]> {
  const grid = await parseExcelToGrid(arrayBuffer);
  return parseAttendanceFromGrid(grid);
}

export async function parseMasterDataExcel(arrayBuffer: ArrayBuffer): Promise<MasterDataRow[]> {
  const grid = await parseExcelToGrid(arrayBuffer);
  return parseMasterDataFromGrid(grid);
}

export async function parseReceiptsExcel(arrayBuffer: ArrayBuffer): Promise<TicketReceiptRow[]> {
  const grid = await parseExcelToGrid(arrayBuffer);
  return parseReceiptsFromGrid(grid);
}

