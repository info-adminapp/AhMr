import JSZip from 'jszip';
import { CalculationResult } from '../types';
import { amountToGermanWords, getParticipantQuittungEntries, QuittungEntryData } from './excelExport';

export interface EditableQuittungEntry extends QuittungEntryData {
  mwstPercent?: number;
}

const QUITTUNG_BLUE = '#4A639C';
const QUITTUNG_LAVENDER = '#DCE1F2';
const QUITTUNG_WHITE = '#FFFFFF';
const TEXT_BLACK = '#0F172A';

function formatEurDe(amount: number): string {
  return `${amount.toFixed(2).replace('.', ',')} €`;
}

/**
 * Draws a high-resolution Quittung receipt directly onto an HTML5 Canvas
 * matching the official layout (blue borders, lavender shaded totals,
 * German words, von/für, Fahrtkosten date/month, Ort/Datum, footer labels).
 */
export function renderQuittungToCanvas(entry: EditableQuittungEntry): HTMLCanvasElement {
  const netto = Math.max(0, Number(entry.amount) || 0);
  const mwstPct = Math.max(0, Number(entry.mwstPercent) || 0);
  const mwstEur = Math.round(netto * (mwstPct / 100) * 100) / 100;
  const total = Math.round((netto + mwstEur) * 100) / 100;
  const totalWords = amountToGermanWords(total);
  const mwstPctText = Number.isInteger(mwstPct) ? String(mwstPct) : String(mwstPct).replace('.', ',');

  const width = 1400;
  const height = 820;
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;

  const ctx = canvas.getContext('2d');
  if (!ctx) return canvas;

  // Background white + subtle pale geometric diamond tint (matching classic Quittung paper)
  ctx.fillStyle = '#FAFCFF';
  ctx.fillRect(0, 0, width, height);

  ctx.save();
  ctx.strokeStyle = 'rgba(74, 99, 156, 0.055)';
  ctx.lineWidth = 1;
  const step = 28;
  for (let x = -height; x < width + height; x += step) {
    ctx.beginPath();
    ctx.moveTo(x, 0);
    ctx.lineTo(x + height, height);
    ctx.stroke();

    ctx.beginPath();
    ctx.moveTo(x, height);
    ctx.lineTo(x + height, 0);
    ctx.stroke();
  }
  ctx.restore();

  // Outer card frame padding
  const left = 64;
  const right = width - 64;
  const totalW = right - left;
  const splitX = left + Math.round(totalW * 0.50);
  const labelW = 160;

  // Vertical Y positions
  const yTitleBottom = 112;
  const yNetto = 128;
  const hNetto = 74;
  const yMwst = yNetto + hNetto;
  const hMwst = 74;
  const yTotal = yMwst + hMwst;
  const hTotal = 78;
  const yWords = yTotal + hTotal;
  const hWords = 84;
  const yVon = yWords + hWords;
  const hVon = 82;
  const yFuer = yVon + hVon;
  const hFuer = 82;
  const yReason = yFuer + hFuer;
  const hReason = 82;
  const yOrt = yReason + hReason;
  const hOrt = 82;
  const yBottom = yOrt + hOrt;

  // Helper to fit text cleanly inside a maxWidth
  const fitFont = (
    text: string,
    maxWidth: number,
    baseSize: number,
    weight: string,
    family = 'Calibri, Arial, sans-serif'
  ): string => {
    let size = baseSize;
    ctx.font = `${weight} ${size}px ${family}`;
    while (size > 16 && ctx.measureText(text).width > maxWidth) {
      size -= 1;
      ctx.font = `${weight} ${size}px ${family}`;
    }
    return ctx.font;
  };

  // Heading: "Quittung"
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = 'bold 58px Calibri, Arial, sans-serif';
  ctx.textAlign = 'right';
  ctx.textBaseline = 'alphabetic';
  ctx.fillText('Quittung', right, yTitleBottom - 10);

  // Shaded fills
  ctx.fillStyle = QUITTUNG_LAVENDER;
  ctx.fillRect(splitX, yNetto, right - splitX, hNetto); // Netto EUR
  ctx.fillRect(splitX, yMwst, right - splitX, hMwst);   // MwSt
  ctx.fillRect(splitX, yTotal, right - splitX, hTotal); // Gesamt EUR
  ctx.fillRect(left, yWords, totalW, hWords);           // EUR in Worten

  // White fills
  ctx.fillStyle = QUITTUNG_WHITE;
  ctx.fillRect(left, yTotal, splitX - left, hTotal); // Nr.
  ctx.fillRect(left, yVon, totalW, hVon);            // von
  ctx.fillRect(left, yFuer, totalW, hFuer);          // für
  ctx.fillRect(left, yReason, totalW, hReason);      // Fahrtkosten
  ctx.fillRect(left, yOrt, totalW, hOrt);            // Ort/Datum

  // Thin horizontal internal lines
  ctx.strokeStyle = QUITTUNG_BLUE;
  ctx.lineWidth = 1.6;
  const drawHLine = (x1: number, x2: number, y: number) => {
    ctx.beginPath();
    ctx.moveTo(x1, y);
    ctx.lineTo(x2, y);
    ctx.stroke();
  };
  drawHLine(splitX, right, yMwst);
  drawHLine(left, right, yWords);
  drawHLine(left, right, yVon);
  drawHLine(left, right, yFuer);
  drawHLine(left, right, yReason);
  drawHLine(left, right, yOrt);

  // Medium outer borders matching the screenshot structure
  ctx.strokeStyle = QUITTUNG_BLUE;
  ctx.lineWidth = 3.2;

  // Top-right box (Netto + MwSt)
  ctx.strokeRect(splitX, yNetto, right - splitX, hNetto + hMwst);
  // Main box (Nr./Gesamt down to Ort/Datum)
  ctx.strokeRect(left, yTotal, totalW, yBottom - yTotal);

  // Vertical divider between Nr. and Gesamt EUR
  ctx.beginPath();
  ctx.moveTo(splitX, yTotal);
  ctx.lineTo(splitX, yWords);
  ctx.stroke();

  // --- TEXT CONTENT ---
  ctx.textBaseline = 'middle';

  // Row 1: Netto EUR
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = '24px Calibri, Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText('Netto EUR', splitX + 22, yNetto + hNetto / 2);

  ctx.fillStyle = TEXT_BLACK;
  ctx.font = 'bold 30px Calibri, Arial, sans-serif';
  ctx.textAlign = 'right';
  ctx.fillText(formatEurDe(netto), right - 24, yNetto + hNetto / 2);

  // Row 2: + X %MwSt./EUR
  ctx.textAlign = 'left';
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = '24px Calibri, Arial, sans-serif';
  ctx.fillText('+', splitX + 22, yMwst + hMwst / 2);
  ctx.fillStyle = TEXT_BLACK;
  ctx.font = 'bold 28px Calibri, Arial, sans-serif';
  const pctX = splitX + 62;
  ctx.fillText(mwstPctText, pctX, yMwst + hMwst / 2);
  const pctW = ctx.measureText(mwstPctText).width;
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = '24px Calibri, Arial, sans-serif';
  ctx.fillText('%MwSt./EUR', pctX + pctW + 10, yMwst + hMwst / 2);

  ctx.fillStyle = TEXT_BLACK;
  ctx.font = '26px Calibri, Arial, sans-serif';
  ctx.textAlign = 'right';
  ctx.fillText(formatEurDe(mwstEur), right - 24, yMwst + hMwst / 2);

  // Row 3 Left: Nr.
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = '24px Calibri, Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText('Nr.', left + 20, yTotal + hTotal / 2);

  ctx.fillStyle = TEXT_BLACK;
  ctx.font = fitFont(entry.receiptNo, splitX - left - labelW - 20, 26, 'bold');
  ctx.fillText(entry.receiptNo, left + labelW, yTotal + hTotal / 2);

  // Row 3 Right: Gesamt EUR
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = 'bold 24px Calibri, Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText('Gesamt EUR', splitX + 22, yTotal + hTotal / 2);

  ctx.fillStyle = TEXT_BLACK;
  ctx.font = 'bold 34px Calibri, Arial, sans-serif';
  ctx.textAlign = 'right';
  ctx.fillText(formatEurDe(total), right - 24, yTotal + hTotal / 2);

  // Row 4: EUR in Worten
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = '20px Calibri, Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText('EUR', left + 20, yWords + hWords / 2 - 13);
  ctx.fillText('in Worten', left + 20, yWords + hWords / 2 + 13);

  ctx.fillStyle = TEXT_BLACK;
  ctx.font = fitFont(totalWords, totalW - labelW - 28, 28, 'bold');
  ctx.fillText(totalWords, left + labelW, yWords + hWords / 2);

  // Row 5: von
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = '20px Calibri, Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.textBaseline = 'top';
  ctx.fillText('von', left + 20, yVon + 12);

  ctx.fillStyle = TEXT_BLACK;
  ctx.textBaseline = 'middle';
  ctx.font = fitFont(entry.vonText, totalW - labelW - 28, 28, 'normal');
  ctx.fillText(entry.vonText, left + labelW, yVon + hVon / 2 + 4);

  // Row 6: für
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = '20px Calibri, Arial, sans-serif';
  ctx.textBaseline = 'top';
  ctx.fillText('für', left + 20, yFuer + 12);

  ctx.fillStyle = TEXT_BLACK;
  ctx.textBaseline = 'middle';
  ctx.font = fitFont(entry.fuerText, totalW - labelW - 28, 28, 'normal');
  ctx.fillText(entry.fuerText, left + labelW, yFuer + hFuer / 2 + 4);

  // Row 7: Fahrtkosten (Monat Jahr – DD.MM.YYYY) ... dankend erhalten.
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = '24px Calibri, Arial, sans-serif';
  ctx.textAlign = 'right';
  const thanksText = 'dankend erhalten.';
  const thanksW = ctx.measureText(thanksText).width;
  ctx.fillText(thanksText, right - 24, yReason + hReason / 2);

  ctx.fillStyle = TEXT_BLACK;
  ctx.textAlign = 'left';
  ctx.font = fitFont(entry.reasonText, totalW - labelW - thanksW - 56, 28, 'normal');
  ctx.fillText(entry.reasonText, left + labelW, yReason + hReason / 2);

  // Row 8: Ort/Datum
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = '20px Calibri, Arial, sans-serif';
  ctx.textBaseline = 'top';
  ctx.fillText('Ort/Datum', left + 20, yOrt + 12);

  ctx.fillStyle = TEXT_BLACK;
  ctx.textBaseline = 'middle';
  ctx.font = fitFont(entry.ortDatumText, totalW - labelW - 28, 28, 'normal');
  ctx.fillText(entry.ortDatumText, left + labelW, yOrt + hOrt / 2 + 4);

  // Footer outside bottom border
  ctx.fillStyle = QUITTUNG_BLUE;
  ctx.font = '21px Calibri, Arial, sans-serif';
  ctx.textBaseline = 'top';
  ctx.textAlign = 'left';
  ctx.fillText('Buchungsvermerke', left + 4, yBottom + 14);
  ctx.fillText('Stempel/Unterschrift des Empfängers', splitX, yBottom + 14);

  return canvas;
}

export function renderQuittungDataUrl(entry: EditableQuittungEntry): string {
  return renderQuittungToCanvas(entry).toDataURL('image/png');
}

export function canvasToPngBlob(canvas: HTMLCanvasElement): Promise<Blob> {
  return new Promise((resolve, reject) => {
    canvas.toBlob((blob) => {
      if (blob) resolve(blob);
      else reject(new Error('PNG-Export fehlgeschlagen.'));
    }, 'image/png');
  });
}

function triggerBlobDownload(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.setAttribute('download', fileName);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

export async function downloadSingleQuittungPng(entry: EditableQuittungEntry): Promise<void> {
  const canvas = renderQuittungToCanvas(entry);
  const blob = await canvasToPngBlob(canvas);
  triggerBlobDownload(blob, entry.fileName);
}

export async function downloadQuittungEntriesZip(
  entries: EditableQuittungEntry[],
  participantName: string,
  year: number,
  month: number
): Promise<number> {
  if (entries.length === 0) return 0;

  if (entries.length === 1) {
    await downloadSingleQuittungPng(entries[0]);
    return 1;
  }

  const zip = new JSZip();
  for (const entry of entries) {
    const canvas = renderQuittungToCanvas(entry);
    const blob = await canvasToPngBlob(canvas);
    zip.file(entry.fileName, blob);
  }

  const safeSlug = participantName
    .replace(/[^\p{L}\p{N}]+/gu, '_')
    .replace(/^_+|_+$/g, '') || 'Teilnehmer';
  const mm = String(month + 1).padStart(2, '0');
  const zipBlob = await zip.generateAsync({ type: 'blob' });
  triggerBlobDownload(zipBlob, `Quittungen_${safeSlug}_${mm}_${year}.zip`);
  return entries.length;
}

export async function downloadAllQuittungenZip(
  res: CalculationResult,
  year: number,
  month: number,
  dailyRate: number
): Promise<number> {
  const entries = getParticipantQuittungEntries(res, year, month, dailyRate);
  return downloadQuittungEntriesZip(entries, res.name, year, month);
}
