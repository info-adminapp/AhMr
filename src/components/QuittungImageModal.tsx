import React, { useEffect, useMemo, useState } from 'react';
import { CalculationResult } from '../types';
import { amountToGermanWords, extractCityFromStandort, getParticipantQuittungEntries } from '../utils/excelExport';
import {
  EditableQuittungEntry,
  renderQuittungDataUrl,
  downloadSingleQuittungPng,
  downloadQuittungEntriesZip
} from '../utils/quittungImage';
import { X, Download, Image as ImageIcon, FileArchive, RefreshCw, RotateCcw } from 'lucide-react';

interface QuittungImageModalProps {
  participant: CalculationResult;
  year: number;
  month: number;
  dailyRate: number;
  onClose: () => void;
  onNotify?: (text: string, type: 'success' | 'error') => void;
}

interface EntryOverride {
  amountText?: string;
  mwstText?: string;
  receiptNo?: string;
  dateStr?: string;
}

function parseGermanDecimal(raw: string, fallback: number): number {
  const cleaned = raw.trim().replace(',', '.');
  if (!cleaned) return 0;
  const num = Number(cleaned);
  return Number.isFinite(num) && num >= 0 ? num : fallback;
}

export const QuittungImageModal: React.FC<QuittungImageModalProps> = ({
  participant,
  year,
  month,
  dailyRate,
  onClose,
  onNotify
}) => {
  const [busyKey, setBusyKey] = useState<string | null>(null);
  const [overrides, setOverrides] = useState<Record<number, EntryOverride>>({});

  const baseEntries = useMemo(
    () => getParticipantQuittungEntries(participant, year, month, dailyRate),
    [participant, year, month, dailyRate]
  );

  // Reset overrides when switching participant/month/year
  useEffect(() => {
    setOverrides({});
  }, [participant.name, year, month, dailyRate]);

  const ortCity = useMemo(
    () => extractCityFromStandort(participant.massnahmestandort),
    [participant.massnahmestandort]
  );

  const editedEntries = useMemo<EditableQuittungEntry[]>(() => {
    return baseEntries.map((base, idx) => {
      const ov = overrides[idx];
      if (!ov) return { ...base, mwstPercent: 0 };

      const amount = ov.amountText !== undefined
        ? parseGermanDecimal(ov.amountText, base.amount)
        : base.amount;
      const mwstPercent = ov.mwstText !== undefined
        ? parseGermanDecimal(ov.mwstText, 0)
        : 0;
      const receiptNo = ov.receiptNo !== undefined ? ov.receiptNo : base.receiptNo;
      const dateStr = ov.dateStr !== undefined ? ov.dateStr : base.dateStr;

      const mwstEur = Math.round(amount * (mwstPercent / 100) * 100) / 100;
      const total = Math.round((amount + mwstEur) * 100) / 100;

      const safeDateForFile = dateStr.replace(/[^\d.]+/g, '_') || base.dateStr;
      const safeFileName = base.fileName.replace(/_\d{2}\.\d{2}\.\d{4}\.png$/, `_${safeDateForFile}.png`);

      const baseCity = base.ortDatumText.includes(', ')
        ? base.ortDatumText.slice(0, base.ortDatumText.lastIndexOf(', '))
        : ortCity;

      return {
        ...base,
        amount,
        mwstPercent,
        receiptNo,
        dateStr,
        amountInWords: amountToGermanWords(total),
        reasonText: `Fahrtkosten (${base.monthName} ${base.year} – ${dateStr})`,
        ortDatumText: baseCity ? `${baseCity}, ${dateStr}` : dateStr,
        fileName: safeFileName
      };
    });
  }, [baseEntries, overrides, ortCity]);

  const items = useMemo(() => {
    return editedEntries.map((entry, idx) => {
      const mwstPct = Math.max(0, Number(entry.mwstPercent) || 0);
      const mwstEur = Math.round(entry.amount * (mwstPct / 100) * 100) / 100;
      const total = Math.round((entry.amount + mwstEur) * 100) / 100;
      return {
        idx,
        base: baseEntries[idx],
        entry,
        total,
        dataUrl: renderQuittungDataUrl(entry),
        isModified: Boolean(overrides[idx])
      };
    });
  }, [editedEntries, baseEntries, overrides]);

  const updateOverride = (idx: number, patch: Partial<EntryOverride>) => {
    setOverrides((prev) => ({
      ...prev,
      [idx]: { ...(prev[idx] || {}), ...patch }
    }));
  };

  const resetOne = (idx: number) => {
    setOverrides((prev) => {
      const next = { ...prev };
      delete next[idx];
      return next;
    });
  };

  const handleDownloadOne = async (entry: EditableQuittungEntry, key: string) => {
    try {
      setBusyKey(key);
      await downloadSingleQuittungPng(entry);
      onNotify?.(`Quittung (${entry.dateStr}) als Bild heruntergeladen.`, 'success');
    } catch (err: any) {
      onNotify?.(`Fehler beim Bild-Download: ${err?.message || err}`, 'error');
    } finally {
      setBusyKey(null);
    }
  };

  const handleDownloadAll = async () => {
    try {
      setBusyKey('__all__');
      const count = await downloadQuittungEntriesZip(editedEntries, participant.name, year, month);
      if (count === 1) {
        onNotify?.('Quittung als Bild (.png) heruntergeladen.', 'success');
      } else if (count > 1) {
        onNotify?.(`${count} Quittungen als ZIP-Archiv (.png) heruntergeladen.`, 'success');
      }
    } catch (err: any) {
      onNotify?.(`Fehler beim Download aller Quittungen: ${err?.message || err}`, 'error');
    } finally {
      setBusyKey(null);
    }
  };

  const hasAnyOverride = Object.keys(overrides).length > 0;

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-4xl max-h-[90vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="bg-red-50/50 border-b border-red-100 px-5 py-3.5 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-red-100 text-red-700 flex items-center justify-center">
              <ImageIcon className="w-4 h-4" />
            </div>
            <div>
              <h3 className="text-sm font-bold text-slate-900">
                Quittungen – {participant.name}
              </h3>
              <p className="text-[11px] text-slate-500">
                {items.length} fertige Quittung{items.length === 1 ? '' : 'en'} – Betrag, MwSt. (%), Nr. und Datum sind direkt bearbeitbar
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            {hasAnyOverride && (
              <button
                type="button"
                onClick={() => setOverrides({})}
                className="inline-flex items-center gap-1.5 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 font-bold px-3 py-2 rounded-lg text-xs transition-colors cursor-pointer"
                title="Alle Änderungen zurücksetzen"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Alle zurücksetzen
              </button>
            )}
            {items.length > 0 && (
              <button
                type="button"
                onClick={handleDownloadAll}
                disabled={busyKey !== null}
                className="inline-flex items-center gap-1.5 bg-red-700 hover:bg-red-800 disabled:bg-slate-300 text-white font-bold px-3.5 py-2 rounded-lg text-xs transition-colors shadow-xs cursor-pointer disabled:cursor-not-allowed"
              >
                {busyKey === '__all__' ? (
                  <RefreshCw className="w-3.5 h-3.5 animate-spin" />
                ) : items.length > 1 ? (
                  <FileArchive className="w-3.5 h-3.5" />
                ) : (
                  <Download className="w-3.5 h-3.5" />
                )}
                {items.length > 1 ? `Alle ${items.length} als ZIP (.png)` : 'Als Bild (.png) herunterladen'}
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 rounded-lg hover:bg-slate-200/70 text-slate-500 hover:text-slate-800 transition-colors cursor-pointer"
              aria-label="Schließen"
            >
              <X className="w-5 h-5" />
            </button>
          </div>
        </div>

        {/* Body */}
        <div className="p-5 overflow-y-auto flex-1 bg-slate-100/70 space-y-5">
          {items.length === 0 ? (
            <div className="bg-white border border-dashed border-slate-300 rounded-lg p-10 text-center text-xs text-slate-500">
              Für diese Teilnehmerin liegen keine abrechenbaren Tage vor.
            </div>
          ) : (
            items.map(({ idx, base, entry, total, dataUrl, isModified }) => {
              const ov = overrides[idx] || {};
              const rowKey = `q-${idx}`;
              const amountInputValue = ov.amountText !== undefined
                ? ov.amountText
                : base.amount.toFixed(2).replace('.', ',');
              const mwstInputValue = ov.mwstText !== undefined ? ov.mwstText : '0';
              const receiptInputValue = ov.receiptNo !== undefined ? ov.receiptNo : base.receiptNo;
              const dateInputValue = ov.dateStr !== undefined ? ov.dateStr : base.dateStr;

              return (
                <div
                  key={rowKey}
                  className="bg-white border border-slate-200 rounded-xl shadow-xs overflow-hidden"
                >
                  {/* Card Top Bar */}
                  <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2 text-xs">
                      <span className="font-bold text-red-700">
                        Quittung {idx + 1}
                      </span>
                      <span className="text-slate-400">·</span>
                      <span className="font-semibold text-slate-800">
                        {entry.dateStr}
                      </span>
                      <span className="text-slate-400">·</span>
                      <span className="font-bold text-red-800 tabular-nums">
                        {total.toFixed(2).replace('.', ',')} €
                      </span>
                      <span className="text-[11px] text-slate-500 font-mono">
                        (Nr. {entry.receiptNo})
                      </span>
                    </div>

                    <div className="flex items-center gap-2">
                      {isModified && (
                        <button
                          type="button"
                          onClick={() => resetOne(idx)}
                          className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-600 hover:text-slate-900 bg-white border border-slate-300 px-2.5 py-1.5 rounded-md cursor-pointer"
                        >
                          <RotateCcw className="w-3 h-3" />
                          Zurücksetzen
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => handleDownloadOne(entry, rowKey)}
                        disabled={busyKey !== null}
                        className="inline-flex items-center gap-1.5 bg-white hover:bg-red-50 text-red-700 border border-red-200 font-bold px-3 py-1.5 rounded-md text-[11px] transition-colors cursor-pointer disabled:opacity-50"
                      >
                        {busyKey === rowKey ? (
                          <RefreshCw className="w-3 h-3 animate-spin" />
                        ) : (
                          <Download className="w-3 h-3" />
                        )}
                        PNG herunterladen
                      </button>
                    </div>
                  </div>

                  {/* Inline Editable Numbers Bar */}
                  <div className="px-4 py-3 bg-red-50/40 border-b border-red-100 grid grid-cols-2 md:grid-cols-4 gap-3 text-xs">
                    <label className="flex flex-col gap-1">
                      <span className="text-[10px] font-bold uppercase tracking-wider text-red-800">
                        Netto EUR
                      </span>
                      <input
                        type="text"
                        inputMode="decimal"
                        value={amountInputValue}
                        onChange={(e) => updateOverride(idx, { amountText: e.target.value })}
                        placeholder="0,00"
                        className="bg-white border border-slate-300 focus:border-red-600 rounded-md px-2.5 py-1.5 text-xs font-bold text-slate-900 tabular-nums outline-none transition-colors"
                      />
                    </label>

                    <label className="flex flex-col gap-1">
                      <span className="text-[10px] font-bold uppercase tracking-wider text-red-800">
                        MwSt. (%)
                      </span>
                      <input
                        type="text"
                        inputMode="decimal"
                        value={mwstInputValue}
                        onChange={(e) => updateOverride(idx, { mwstText: e.target.value })}
                        placeholder="0"
                        className="bg-white border border-slate-300 focus:border-red-600 rounded-md px-2.5 py-1.5 text-xs font-bold text-slate-900 tabular-nums outline-none transition-colors"
                      />
                    </label>

                    <label className="flex flex-col gap-1">
                      <span className="text-[10px] font-bold uppercase tracking-wider text-red-800">
                        Nr.
                      </span>
                      <input
                        type="text"
                        value={receiptInputValue}
                        onChange={(e) => updateOverride(idx, { receiptNo: e.target.value })}
                        placeholder="09/2026-01"
                        className="bg-white border border-slate-300 focus:border-red-600 rounded-md px-2.5 py-1.5 text-xs font-mono font-bold text-slate-900 outline-none transition-colors"
                      />
                    </label>

                    <label className="flex flex-col gap-1">
                      <span className="text-[10px] font-bold uppercase tracking-wider text-red-800">
                        Datum
                      </span>
                      <input
                        type="text"
                        value={dateInputValue}
                        onChange={(e) => updateOverride(idx, { dateStr: e.target.value })}
                        placeholder="01.09.2026"
                        className="bg-white border border-slate-300 focus:border-red-600 rounded-md px-2.5 py-1.5 text-xs font-bold text-slate-900 tabular-nums outline-none transition-colors"
                      />
                    </label>
                  </div>

                  {/* Live Preview Image */}
                  <div className="p-3 bg-white">
                    <img
                      src={dataUrl}
                      alt={`Quittung ${idx + 1} – ${entry.fuerText} – ${entry.dateStr}`}
                      className="w-full h-auto rounded border border-slate-200 block"
                    />
                  </div>
                </div>
              );
            })
          )}
        </div>
      </div>
    </div>
  );
};
