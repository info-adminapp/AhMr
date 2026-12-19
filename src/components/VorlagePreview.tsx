import React, { useState, useEffect, useMemo } from 'react';
import { CalculationResult, MasterDataRow } from '../types';
import { formatNameLastFirst, splitLastAndFirstName } from '../utils/calculation';
import {
  VorlageMeta,
  OverviewMeta,
  MASSNAHME_PRESETS
} from '../utils/excelExport';
import { FileSpreadsheet, User, Download, RefreshCw, Image as ImageIcon } from 'lucide-react';

interface VorlagePreviewProps {
  results: CalculationResult[];
  year: number;
  month: number;
  includeOverview: boolean;
  onDownloadSingleSheet?: (target: 'overview' | CalculationResult) => void;
  isDownloadingSingle?: boolean;
  vorlageMeta?: VorlageMeta;
  onChangeVorlageMeta?: (patch: Partial<VorlageMeta>) => void;
  overviewMeta?: Partial<OverviewMeta>;
  onChangeOverviewMeta?: (patch: Partial<OverviewMeta>) => void;
  onUpdateParticipantAddress?: (participantName: string, patch: { strasse?: string; plzOrt?: string }) => void;
  onUpdateParticipantMaster?: (result: CalculationResult, patch: Partial<MasterDataRow>) => void;
  onOpenQuittungen?: (result: CalculationResult) => void;
  dailyRate?: number;
}

const MONTH_SHORT_DE = [
  'Jan', 'Feb', 'Mrz', 'Apr', 'Mai', 'Jun',
  'Jul', 'Aug', 'Sep', 'Okt', 'Nov', 'Dez'
];

function formatEur(val: number): string {
  return `${val.toFixed(2).replace('.', ',')} €`;
}

export const VorlagePreview: React.FC<VorlagePreviewProps> = ({
  results,
  year,
  month,
  includeOverview,
  onDownloadSingleSheet,
  isDownloadingSingle = false,
  vorlageMeta,
  onChangeVorlageMeta,
  overviewMeta,
  onChangeOverviewMeta,
  onUpdateParticipantAddress,
  onUpdateParticipantMaster,
  onOpenQuittungen,
  dailyRate = 5
}) => {
  const [selectedTab, setSelectedTab] = useState<string>(
    results.length > 0 ? results[0].name : '__overview__'
  );

  useEffect(() => {
    if (results.length === 0) {
      setSelectedTab('__overview__');
      return;
    }
    if (selectedTab !== '__overview__' && !results.some(r => r.name === selectedTab)) {
      setSelectedTab(results[0].name);
    }
  }, [results, selectedTab]);

  // Unique selectable options derived from loaded Stammdaten + presets
  const overviewOptions = useMemo(() => {
    const unique = (items: (string | undefined)[]) => {
      const seen = new Set<string>();
      const out: string[] = [];
      for (const item of items) {
        const v = item?.trim();
        if (!v) continue;
        const key = v.toLowerCase();
        if (!seen.has(key)) {
          seen.add(key);
          out.push(v);
        }
      }
      return out;
    };

    return {
      massnahme: unique([
        ...MASSNAHME_PRESETS.map(p => p.massnahme),
        ...results.map(r => r.massnahme)
      ]),
      vergabenummer: unique([
        ...MASSNAHME_PRESETS.map(p => p.vergabenummer),
        ...results.map(r => r.vergabenummer)
      ]),
      massnahmestandort: unique([
        ...MASSNAHME_PRESETS.map(p => p.massnahmestandort),
        ...results.map(r => r.massnahmestandort)
      ])
    };
  }, [results]);

  if (results.length === 0) {
    return (
      <div className="px-4 py-10 text-center text-slate-400 border border-dashed border-slate-200 rounded-lg text-xs bg-white">
        Keine Teilnehmerinnen mit Fahrtkostenanspruch (&gt; 0,00 €) gefunden.
      </div>
    );
  }

  const activeResult = results.find(r => r.name === selectedTab);
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const monthShortLabel = `${MONTH_SHORT_DE[month]} ${String(year).slice(-2)}`;
  const monthYearLabel = `${MONTH_SHORT_DE[month]} ${year}`;

  const firstNonEmpty = (getter: (r: CalculationResult) => string | undefined): string => {
    for (const r of results) {
      const v = getter(r)?.trim();
      if (v) return v;
    }
    return '';
  };

  const resolvedOverviewMeta: OverviewMeta = {
    rgnr: overviewMeta?.rgnr ?? '',
    massnahme: overviewMeta?.massnahme !== undefined ? overviewMeta.massnahme : firstNonEmpty(r => r.massnahme),
    vergabenummer: overviewMeta?.vergabenummer !== undefined ? overviewMeta.vergabenummer : firstNonEmpty(r => r.vergabenummer),
    massnahmestandort: overviewMeta?.massnahmestandort !== undefined ? overviewMeta.massnahmestandort : firstNonEmpty(r => r.massnahmestandort),
    seminarleiter: overviewMeta?.seminarleiter !== undefined ? overviewMeta.seminarleiter : firstNonEmpty(r => r.seminarleiter)
  };

  const handleSelectMassnahmeForOverview = (val: string) => {
    const trimmed = val.trim().toLowerCase();
    const matchedPreset = MASSNAHME_PRESETS.find(
      p => p.massnahme.toLowerCase() === trimmed
    );
    const matchedParticipant = results.find(
      r => (r.massnahme || '').trim().toLowerCase() === trimmed
    );

    const patch: Partial<OverviewMeta> = { massnahme: val };
    if (matchedPreset) {
      patch.massnahme = matchedPreset.massnahme;
      patch.vergabenummer = matchedPreset.vergabenummer;
      patch.massnahmestandort = matchedPreset.massnahmestandort;
    } else if (matchedParticipant) {
      if (matchedParticipant.vergabenummer?.trim()) patch.vergabenummer = matchedParticipant.vergabenummer.trim();
      if (matchedParticipant.massnahmestandort?.trim()) patch.massnahmestandort = matchedParticipant.massnahmestandort.trim();
    }
    onChangeOverviewMeta?.(patch);
  };

  const totalOverviewGridRows = Math.max(33, results.length);
  const totalOverviewSum = results.reduce((s, r) => s + r.betragAusgezahlt, 0);

  return (
    <div className="flex flex-col gap-3">
      {/* Worksheet Tabs Bar (Excel-style) */}
      <div className="flex items-center gap-1.5 overflow-x-auto pb-1 border-b border-slate-200">
        {includeOverview && (
          <button
            type="button"
            onClick={() => setSelectedTab('__overview__')}
            className={`flex items-center gap-1.5 px-3 py-1.5 rounded-t-md text-[11px] font-bold border transition-all whitespace-nowrap cursor-pointer ${
              selectedTab === '__overview__'
                ? 'bg-red-700 text-white border-red-700 shadow-xs'
                : 'bg-red-50/40 text-slate-700 border-red-100 hover:bg-red-50 hover:text-red-800'
            }`}
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            Übersicht (Alle)
          </button>
        )}

        {results.map((r) => (
          <button
            key={r.name}
            type="button"
            onClick={() => setSelectedTab(r.name)}
            className={`flex items-center gap-1.5 px-3 py-1.5 rounded-t-md text-[11px] font-bold border transition-all whitespace-nowrap cursor-pointer ${
              selectedTab === r.name
                ? 'bg-white text-red-800 border-red-500 border-b-white shadow-xs'
                : 'bg-red-50/40 text-slate-700 border-red-100 hover:bg-red-50 hover:text-red-800'
            }`}
          >
            <User className="w-3 h-3 opacity-70" />
            {r.name}
            <span className="text-[10px] font-semibold px-1.5 py-0.2 rounded bg-red-50 text-red-700 border border-red-200">
              {r.zahlungstage}x
            </span>
          </button>
        ))}
      </div>

      {/* Overview Sheet Preview (Exact Visual Match to 3_Übersicht FK-Abrechnung_JC.pdf) */}
      {selectedTab === '__overview__' || !activeResult ? (
        <div className="bg-white border border-slate-300 rounded-lg p-4 md:p-6 overflow-x-auto shadow-xs text-[11px] font-sans text-black">
          {onDownloadSingleSheet && (
            <div className="flex flex-wrap items-center justify-between gap-2 pb-3 mb-4 border-b border-slate-200">
              <div className="text-[11px] text-slate-600">
                Kopfangaben (RgNr., Maßnahme, Vergabenummer, Standort, Seminarleiter/in) vor dem Speichern auswählen oder anpassen – Download direkt als <strong>.xlsx</strong>.
              </div>
              <button
                type="button"
                onClick={() => onDownloadSingleSheet('overview')}
                disabled={isDownloadingSingle}
                className="inline-flex items-center gap-1.5 bg-red-700 hover:bg-red-800 disabled:bg-slate-300 text-white font-bold px-3.5 py-1.5 rounded-md text-[11px] transition-all shadow-xs cursor-pointer disabled:cursor-not-allowed"
              >
                {isDownloadingSingle ? (
                  <RefreshCw className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Download className="w-3.5 h-3.5" />
                )}
                Übersicht als Excel (.xlsx) speichern &amp; herunterladen
              </button>
            </div>
          )}

          <div className="max-w-[780px] mx-auto">
            {/* Title Row */}
            <div className="flex flex-wrap items-center justify-center gap-1.5 mb-4 text-[12px] font-bold text-black">
              <span>Übersicht Fahrtkostenabrechnung zu RgNr.</span>
              <input
                type="text"
                value={resolvedOverviewMeta.rgnr ?? ''}
                onChange={(e) => onChangeOverviewMeta?.({ rgnr: e.target.value })}
                placeholder="optional"
                aria-label="RgNr."
                className="w-28 bg-slate-50/90 hover:bg-red-50/40 focus:bg-white border border-slate-300 focus:border-red-600 rounded px-1.5 py-0.5 text-[11px] font-semibold text-black outline-none transition-colors"
              />
            </div>

            {/* 4-Row Left-Aligned Header Metadata with Selectable Dropdown + Free Input */}
            <div className="grid grid-cols-[155px_1fr] gap-x-4 gap-y-1 mb-4 items-center">
              <span className="text-[11px] text-black">Maßnahme:</span>
              <div className="flex items-center gap-1.5">
                <select
                  aria-label="Maßnahme auswählen"
                  value={
                    overviewOptions.massnahme.some(
                      m => m.toLowerCase() === resolvedOverviewMeta.massnahme.trim().toLowerCase()
                    )
                      ? overviewOptions.massnahme.find(
                          m => m.toLowerCase() === resolvedOverviewMeta.massnahme.trim().toLowerCase()
                        )
                      : ''
                  }
                  onChange={(e) => {
                    if (e.target.value) handleSelectMassnahmeForOverview(e.target.value);
                  }}
                  className="bg-slate-50 border border-slate-300 rounded px-1.5 py-0.5 text-[11px] text-slate-700 outline-none focus:border-red-600 cursor-pointer max-w-[180px]"
                >
                  <option value="">Auswählen...</option>
                  {overviewOptions.massnahme.map((opt) => (
                    <option key={opt} value={opt}>{opt}</option>
                  ))}
                </select>
                <input
                  type="text"
                  value={resolvedOverviewMeta.massnahme}
                  onChange={(e) => handleSelectMassnahmeForOverview(e.target.value)}
                  placeholder="Maßnahme eingeben oder wählen"
                  className="flex-1 bg-transparent hover:bg-slate-50 focus:bg-white border border-transparent hover:border-slate-300 focus:border-red-600 rounded px-1.5 py-0.5 text-[11px] text-black outline-none transition-colors"
                />
              </div>

              <span className="text-[11px] text-black">Vergabenummer:</span>
              <div className="flex items-center gap-1.5">
                <select
                  aria-label="Vergabenummer auswählen"
                  value={
                    overviewOptions.vergabenummer.some(
                      v => v.toLowerCase() === resolvedOverviewMeta.vergabenummer.trim().toLowerCase()
                    )
                      ? overviewOptions.vergabenummer.find(
                          v => v.toLowerCase() === resolvedOverviewMeta.vergabenummer.trim().toLowerCase()
                        )
                      : ''
                  }
                  onChange={(e) => {
                    if (e.target.value) onChangeOverviewMeta?.({ vergabenummer: e.target.value });
                  }}
                  className="bg-slate-50 border border-slate-300 rounded px-1.5 py-0.5 text-[11px] text-slate-700 outline-none focus:border-red-600 cursor-pointer max-w-[180px]"
                >
                  <option value="">Auswählen...</option>
                  {overviewOptions.vergabenummer.map((opt) => (
                    <option key={opt} value={opt}>{opt}</option>
                  ))}
                </select>
                <input
                  type="text"
                  value={resolvedOverviewMeta.vergabenummer}
                  onChange={(e) => onChangeOverviewMeta?.({ vergabenummer: e.target.value })}
                  placeholder="Vergabenummer eingeben oder wählen"
                  className="flex-1 bg-transparent hover:bg-slate-50 focus:bg-white border border-transparent hover:border-slate-300 focus:border-red-600 rounded px-1.5 py-0.5 text-[11px] text-black outline-none transition-colors"
                />
              </div>

              <span className="text-[11px] text-black">Maßnahmestandort:</span>
              <div className="flex items-center gap-1.5">
                <select
                  aria-label="Maßnahmestandort auswählen"
                  value={
                    overviewOptions.massnahmestandort.some(
                      s => s.toLowerCase() === resolvedOverviewMeta.massnahmestandort.trim().toLowerCase()
                    )
                      ? overviewOptions.massnahmestandort.find(
                          s => s.toLowerCase() === resolvedOverviewMeta.massnahmestandort.trim().toLowerCase()
                        )
                      : ''
                  }
                  onChange={(e) => {
                    if (e.target.value) onChangeOverviewMeta?.({ massnahmestandort: e.target.value });
                  }}
                  className="bg-slate-50 border border-slate-300 rounded px-1.5 py-0.5 text-[11px] text-slate-700 outline-none focus:border-red-600 cursor-pointer max-w-[180px]"
                >
                  <option value="">Auswählen...</option>
                  {overviewOptions.massnahmestandort.map((opt) => (
                    <option key={opt} value={opt}>{opt}</option>
                  ))}
                </select>
                <input
                  type="text"
                  value={resolvedOverviewMeta.massnahmestandort}
                  onChange={(e) => onChangeOverviewMeta?.({ massnahmestandort: e.target.value })}
                  placeholder="Standort eingeben oder wählen"
                  className="flex-1 bg-transparent hover:bg-slate-50 focus:bg-white border border-transparent hover:border-slate-300 focus:border-red-600 rounded px-1.5 py-0.5 text-[11px] text-black outline-none transition-colors"
                />
              </div>

              <span className="text-[11px] text-black">Seminarleiter/in:</span>
              <div className="flex items-center gap-1.5">
                <input
                  type="text"
                  value={resolvedOverviewMeta.seminarleiter}
                  onChange={(e) => onChangeOverviewMeta?.({ seminarleiter: e.target.value })}
                  placeholder="Seminarleiter/in frei eingeben"
                  className="flex-1 bg-transparent hover:bg-slate-50 focus:bg-white border border-transparent hover:border-slate-300 focus:border-red-600 rounded px-1.5 py-0.5 text-[11px] text-black outline-none transition-colors"
                />
              </div>
            </div>

            {/* 5-Column PDF-Matching Bordered Table */}
            <table className="w-full border-collapse text-[11px] border border-black table-fixed">
              <colgroup>
                <col className="w-[62px]" />
                <col className="w-[26%]" />
                <col className="w-[26%]" />
                <col className="w-[20%]" />
                <col className="w-[18%]" />
              </colgroup>
              <thead>
                <tr className="bg-[#BFBFBF] text-black font-bold">
                  <th className="border border-black px-1.5 py-1 text-left">lfd. Nr.</th>
                  <th className="border border-black px-1.5 py-1 text-left">Name</th>
                  <th className="border border-black px-1.5 py-1 text-left">Vorname</th>
                  <th className="border border-black px-1.5 py-1 text-left">Monat/Jahr</th>
                  <th className="border border-black px-1.5 py-1 text-left">Betrag</th>
                </tr>
              </thead>
              <tbody>
                {Array.from({ length: totalOverviewGridRows }, (_, idx) => {
                  const res = results[idx];
                  const split = res ? splitLastAndFirstName(res.name) : null;
                  const rowNumLabel = res ? `${idx + 1}.` : '';

                  return (
                    <tr key={idx} className={res ? 'hover:bg-red-50/40' : ''}>
                      <td className="border border-black px-1.5 py-[2px] h-[20px] text-left">
                        {rowNumLabel}
                      </td>
                      <td className="border border-black px-1.5 py-[2px] h-[20px] text-left truncate">
                        {res && split ? (
                          <button
                            type="button"
                            onClick={() => setSelectedTab(res.name)}
                            title="Einzelblatt öffnen"
                            className="text-left text-black hover:text-red-800 hover:underline cursor-pointer w-full truncate"
                          >
                            {split.lastName}
                          </button>
                        ) : null}
                      </td>
                      <td className="border border-black px-1.5 py-[2px] h-[20px] text-left truncate">
                        {split ? split.firstName : ''}
                      </td>
                      <td className="border border-black px-1.5 py-[2px] h-[20px] text-left">
                        {res ? monthYearLabel : ''}
                      </td>
                      <td className="border border-black px-1.5 py-[2px] h-[20px] text-right tabular-nums">
                        {res ? formatEur(res.betragAusgezahlt) : ''}
                      </td>
                    </tr>
                  );
                })}
                {/* Total Row */}
                <tr className="font-bold">
                  <td className="border border-black border-t-2 border-b-2 px-1.5 py-1 text-left">
                    Gesamt:
                  </td>
                  <td className="border border-black border-t-2 border-b-2 px-1.5 py-1" />
                  <td className="border border-black border-t-2 border-b-2 px-1.5 py-1" />
                  <td className="border border-black border-t-2 border-b-2 px-1.5 py-1" />
                  <td className="border border-black border-t-2 border-b-2 px-1.5 py-1 text-right tabular-nums">
                    {formatEur(totalOverviewSum)}
                  </td>
                </tr>
              </tbody>
            </table>

            {/* Footer Matching PDF */}
            <div className="mt-6 text-[11px] text-black flex flex-col gap-6">
              <div>Beträge wurden korrekt übertragen.</div>
              <div className="flex items-end gap-4">
                <span>Datum/Unterschrift:</span>
                <span className="inline-block w-52 border-b border-black h-4" />
              </div>
            </div>
          </div>
        </div>
      ) : (
        /* Exact Visual Replica of Vorlage_Fahrtkostenabrechnung_D-Ticket */
        <VorlageSingleSheet
          result={activeResult}
          monthShortLabel={monthShortLabel}
          daysInMonth={daysInMonth}
          onDownloadSingleSheet={onDownloadSingleSheet}
          isDownloadingSingle={isDownloadingSingle}
          vorlageMeta={vorlageMeta}
          onChangeVorlageMeta={onChangeVorlageMeta}
          onUpdateParticipantAddress={onUpdateParticipantAddress}
          onUpdateParticipantMaster={onUpdateParticipantMaster}
          onOpenQuittungen={onOpenQuittungen}
          dailyRate={dailyRate}
        />
      )}
    </div>
  );
};

interface VorlageSingleSheetProps {
  result: CalculationResult;
  monthShortLabel: string;
  daysInMonth: number;
  onDownloadSingleSheet?: (target: 'overview' | CalculationResult) => void;
  isDownloadingSingle?: boolean;
  vorlageMeta?: VorlageMeta;
  onChangeVorlageMeta?: (patch: Partial<VorlageMeta>) => void;
  onUpdateParticipantAddress?: (participantName: string, patch: { strasse?: string; plzOrt?: string }) => void;
  onUpdateParticipantMaster?: (result: CalculationResult, patch: Partial<MasterDataRow>) => void;
  onOpenQuittungen?: (result: CalculationResult) => void;
  dailyRate?: number;
}

const VorlageSingleSheet: React.FC<VorlageSingleSheetProps> = ({
  result,
  monthShortLabel,
  daysInMonth,
  onDownloadSingleSheet,
  isDownloadingSingle = false,
  vorlageMeta,
  onChangeVorlageMeta,
  onUpdateParticipantAddress,
  onUpdateParticipantMaster,
  onOpenQuittungen,
  dailyRate = 5
}) => {
  const aktenzeichen = result.aktenzeichen ?? '';
  const meta: VorlageMeta = {
    massnahme: result.massnahme ?? vorlageMeta?.massnahme ?? '',
    vergabenummer: result.vergabenummer ?? vorlageMeta?.vergabenummer ?? '',
    massnahmestandort: result.massnahmestandort ?? vorlageMeta?.massnahmestandort ?? '',
    seminarleiter: result.seminarleiter ?? vorlageMeta?.seminarleiter ?? ''
  };

  const updateMasterField = (patch: Partial<MasterDataRow>) => {
    if (onUpdateParticipantMaster) {
      onUpdateParticipantMaster(result, patch);
    }
  };

  const handleMassnahmeInput = (val: string) => {
    const preset = MASSNAHME_PRESETS.find(
      p => p.massnahme.toLowerCase() === val.trim().toLowerCase()
    );
    if (preset) {
      updateMasterField({
        massnahme: preset.massnahme,
        vergabenummer: preset.vergabenummer,
        massnahmestandort: preset.massnahmestandort
      });
      onChangeVorlageMeta?.({
        massnahme: preset.massnahme,
        vergabenummer: preset.vergabenummer,
        massnahmestandort: preset.massnahmestandort
      });
    } else {
      updateMasterField({ massnahme: val });
      onChangeVorlageMeta?.({ massnahme: val });
    }
  };

  const isAuto = /auto/i.test(result.verkehrsmittel) || /pkw/i.test(result.verkehrsmittel);
  const isEinzelticket = /einzel/i.test(result.verkehrsmittel);
  const isNoEntitlement =
    /kein/i.test(result.verkehrsmittel) ||
    /ohne/i.test(result.verkehrsmittel) ||
    /nein/i.test(result.verkehrsmittel) ||
    /nicht berechtigt/i.test(result.verkehrsmittel);
  const isDeutschlandticket = !isAuto && !isEinzelticket && !isNoEntitlement;

  const c11Val = isDeutschlandticket ? dailyRate : 0;
  const oneWayKm = isAuto ? (result.kmEinfacheStrecke || 0) : 0;
  const g11Val = isAuto && oneWayKm > 0 ? oneWayKm * 2 * 0.2 : 0;

  const payableSet = new Set(result.payableDaysList || []);

  const dayRows = Array.from({ length: 31 }, (_, i) => {
    const day = i + 1;
    const isPayable = day <= daysInMonth && payableSet.has(day);
    let mark = '';
    let cost = 0;

    if (isEinzelticket && isPayable && (result.dayAmountOverrides[day] || 0) > 0) {
      mark = 'x';
      cost = result.dayAmountOverrides[day];
    } else if (!isEinzelticket && isPayable) {
      mark = 'x';
      cost = c11Val + g11Val;
    }

    return { day, mark, cost };
  });

  const rawSum = dayRows.reduce((s, row) => s + row.cost, 0);
  const cappedTotal = Math.min(63, rawSum);

  const signatureRows = new Set([7, 13, 19, 25, 31]); // Rows 20, 26, 32, 38, 44 in Excel (day 7,13,19,25,31)

  const metaInputClass =
    'w-full bg-slate-50/80 hover:bg-red-50/40 focus:bg-white border border-slate-300 focus:border-red-600 rounded px-1.5 py-0.5 text-[11px] text-black outline-none transition-colors';

  return (
    <div className="bg-white border border-slate-300 rounded-lg p-4 md:p-5 overflow-x-auto shadow-xs text-[11px] font-sans text-black">
      {(onDownloadSingleSheet || onOpenQuittungen) && (
        <div className="flex flex-wrap items-center justify-between gap-2 pb-3 mb-3 border-b border-slate-200">
          <span className="text-[11px] font-semibold text-slate-600">
            Einzelblatt-Vorschau: <strong className="text-slate-900">{result.name}</strong> ({result.zahlungstage}× markiert)
          </span>
          <div className="flex flex-wrap items-center gap-2">
            {onOpenQuittungen && result.betragAusgezahlt > 0 && (
              <button
                type="button"
                onClick={() => onOpenQuittungen(result)}
                className="inline-flex items-center gap-1.5 bg-slate-900 hover:bg-slate-800 text-white font-bold px-3 py-1.5 rounded-md text-[11px] transition-all shadow-xs cursor-pointer"
              >
                <ImageIcon className="w-3.5 h-3.5" />
                Quittung{result.payableDaysList.length > 1 ? `en (${result.payableDaysList.length})` : ''} als Bild (.png)
              </button>
            )}
            {onDownloadSingleSheet && (
              <button
                type="button"
                onClick={() => onDownloadSingleSheet(result)}
                disabled={isDownloadingSingle}
                className="inline-flex items-center gap-1.5 bg-red-700 hover:bg-red-800 disabled:bg-slate-300 text-white font-bold px-3 py-1.5 rounded-md text-[11px] transition-all shadow-xs cursor-pointer disabled:cursor-not-allowed"
              >
                {isDownloadingSingle ? (
                  <RefreshCw className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Download className="w-3.5 h-3.5" />
                )}
                Diese Seite als Excel (.xlsx) herunterladen
              </button>
            )}
          </div>
        </div>
      )}
      <div className="min-w-[820px]">
        {/* Row 1 Title */}
        <div className="flex items-center justify-between mb-3">
          <div className="flex-1 text-center font-bold text-sm flex items-center justify-center gap-1.5">
            <span>Fahrtkostenabrechnung AZ:</span>
            <input
              type="text"
              value={aktenzeichen}
              onChange={(e) => updateMasterField({ aktenzeichen: e.target.value })}
              placeholder="(Aktenzeichen)"
              className="w-44 bg-slate-50/80 hover:bg-red-50/40 focus:bg-white border border-slate-300 focus:border-red-600 rounded px-1.5 py-0.5 text-xs font-bold text-black outline-none transition-colors text-center"
            />
          </div>
          <div className="font-bold text-xs w-44 text-left">
            Nachweise/Belege:
          </div>
        </div>

        {/* Rows 3-6 Metadata (Populated per participant from Stammdaten) */}
        <div className="grid grid-cols-12 gap-y-1 items-center mb-4 text-[11px]">
          <div className="col-span-2 font-normal">Maßnahme:</div>
          <div className="col-span-4 pr-3">
            <input
              type="text"
              autoComplete="off"
              value={meta.massnahme}
              onChange={(e) => handleMassnahmeInput(e.target.value)}
              placeholder="Aus Stammdaten..."
              className={metaInputClass}
            />
          </div>
          <div className="col-span-1 font-normal">Monat:</div>
          <div className="col-span-5 font-normal">{monthShortLabel}</div>

          <div className="col-span-2 font-normal">Vergabenummer:</div>
          <div className="col-span-4 pr-3">
            <input
              type="text"
              autoComplete="off"
              value={meta.vergabenummer}
              onChange={(e) => {
                updateMasterField({ vergabenummer: e.target.value });
                onChangeVorlageMeta?.({ vergabenummer: e.target.value });
              }}
              placeholder="Aus Stammdaten..."
              className={metaInputClass}
            />
          </div>
          <div className="col-span-1 font-normal">Name:</div>
          <div className="col-span-5 font-semibold">{formatNameLastFirst(result.name)}</div>

          <div className="col-span-2 font-normal">Maßnahmestandort:</div>
          <div className="col-span-4 pr-3">
            <input
              type="text"
              autoComplete="off"
              value={meta.massnahmestandort}
              onChange={(e) => {
                updateMasterField({ massnahmestandort: e.target.value });
                onChangeVorlageMeta?.({ massnahmestandort: e.target.value });
              }}
              placeholder="Aus Stammdaten..."
              className={metaInputClass}
            />
          </div>
          <div className="col-span-1 font-normal">Adresse:</div>
          <div className="col-span-5 pr-2">
            <input
              type="text"
              autoComplete="off"
              value={result.strasse || ''}
              onChange={(e) => {
                const newStrasse = e.target.value;
                updateMasterField({
                  adresse: [newStrasse, result.plzOrt || ''].filter(Boolean).join(', '),
                  strasse: newStrasse
                });
                onUpdateParticipantAddress?.(result.name, { strasse: newStrasse });
              }}
              placeholder="Straße & Hausnummer (Stammdaten)..."
              className={metaInputClass}
            />
          </div>

          <div className="col-span-2 font-normal">Seminarleiter/in:</div>
          <div className="col-span-4 pr-3">
            <input
              type="text"
              autoComplete="off"
              value={meta.seminarleiter}
              onChange={(e) => {
                updateMasterField({ seminarleiter: e.target.value });
                onChangeVorlageMeta?.({ seminarleiter: e.target.value });
              }}
              placeholder="Aus Stammdaten..."
              className={metaInputClass}
            />
          </div>
          <div className="col-span-1 font-normal" />
          <div className="col-span-5 pr-2">
            <input
              type="text"
              autoComplete="off"
              value={result.plzOrt || ''}
              onChange={(e) => {
                const newPlzOrt = e.target.value;
                updateMasterField({
                  adresse: [result.strasse || '', newPlzOrt].filter(Boolean).join(', '),
                  plzOrt: newPlzOrt
                });
                onUpdateParticipantAddress?.(result.name, { plzOrt: newPlzOrt });
              }}
              placeholder="PLZ & Ort (Stammdaten)..."
              className={metaInputClass}
            />
          </div>
        </div>

        {/* Rows 9-11 Transport Mode Blocks */}
        <div className="grid grid-cols-12 gap-4 mb-4">
          <div className="col-span-5 border border-black">
            <div className="bg-[#BFBFBF] font-bold px-1.5 py-0.5 border-b border-black">
              Öffentliche Verkehrsmittel (Berechnung):
            </div>
            <div className="grid grid-cols-3 border-b border-black">
              <div className="col-span-2 px-1.5 py-0.5 border-r border-black">
                Kosten Deutschlandticket
              </div>
              <div className="px-1.5 py-0.5 text-right" />
            </div>
            <div className="grid grid-cols-3">
              <div className="col-span-2 px-1.5 py-0.5 border-r border-black">
                Gesamt:
              </div>
              <div className="px-1.5 py-0.5 text-right font-bold bg-[#9BC2E6]">
                {formatEur(c11Val)}
              </div>
            </div>
          </div>

          <div className="col-span-1" />

          <div className="col-span-5 border border-black">
            <div className="bg-[#BFBFBF] font-bold px-1.5 py-0.5 border-b border-black">
              Privat - Pkw (Berechnung):
            </div>
            <div className="grid grid-cols-4 border-b border-black">
              <div className="col-span-2 px-1.5 py-0.5 border-r border-black">
                Einfache Strecke:
              </div>
              <div className="px-1.5 py-0.5 text-right border-r border-black">
                {isAuto && oneWayKm > 0 ? oneWayKm : ''}
              </div>
              <div className="px-1.5 py-0.5">km</div>
            </div>
            <div className="grid grid-cols-4">
              <div className="col-span-2 px-1.5 py-0.5 border-r border-black">
                Gesamt:
              </div>
              <div className="px-1.5 py-0.5 text-right font-bold bg-[#9BC2E6] border-r border-black">
                {formatEur(g11Val)}
              </div>
              <div className="px-1.5 py-0.5" />
            </div>
          </div>
        </div>

        {/* Rows 13-48 Table + Right Side Signature Blocks */}
        <div className="grid grid-cols-12 gap-0">
          {/* Left Table (Cols A-D) */}
          <div className="col-span-6">
            <table className="w-full border-collapse text-[10px]">
              <thead>
                <tr className="bg-[#1F2937] text-white font-bold">
                  <th className="border border-black px-1.5 py-1 text-left w-10">Tag</th>
                  <th className="border border-black px-1.5 py-1 text-center w-28">
                    Anspruch FK* <span className="text-red-500 font-black">x</span>
                  </th>
                  <th className="border border-black px-1.5 py-1 text-left w-20">Kosten</th>
                  <th className="border border-black px-1.5 py-1 text-left">
                    Betrag erhalten (Unterschrift):
                  </th>
                </tr>
              </thead>
              <tbody>
                {dayRows.map((row) => (
                  <tr key={row.day} className="h-[19px]">
                    <td className="border border-black px-1.5 py-0 font-normal">
                      {String(row.day).padStart(2, '0')}
                    </td>
                    <td className="border border-black px-1.5 py-0 text-center font-bold bg-[#9BC2E6] text-black">
                      {row.mark}
                    </td>
                    <td className="border border-black px-1.5 py-0 text-right bg-white">
                      {formatEur(row.cost)}
                    </td>
                    <td className="border border-black px-1.5 py-0 bg-white" />
                  </tr>
                ))}

                {/* Row 45: Auszahlungsbetrag */}
                <tr className="h-[20px]">
                  <td colSpan={2} className="border border-black px-1.5 py-0.5">
                    Auszahlungsbetrag:
                  </td>
                  <td className="border border-black px-1.5 py-0.5 text-right">
                    {formatEur(cappedTotal)}
                  </td>
                  <td className="border border-black px-1.5 py-0.5" />
                </tr>

                {/* Row 46: 1. Ä. */}
                <tr className="h-[20px]">
                  <td colSpan={2} className="border border-black px-1.5 py-0.5 bg-[#92D050]">
                    1. Ä. - noch auszuzahlen:
                  </td>
                  <td className="border border-black px-1.5 py-0.5" />
                  <td className="border border-black px-1.5 py-0.5" />
                </tr>

                {/* Row 47: 2. Ä. */}
                <tr className="h-[20px]">
                  <td colSpan={2} className="border border-black px-1.5 py-0.5 bg-[#FFC000]">
                    2. Ä. - noch auszuzahlen:
                  </td>
                  <td className="border border-black px-1.5 py-0.5" />
                  <td className="border border-black px-1.5 py-0.5" />
                </tr>

                {/* Row 48: Gesamt */}
                <tr className="h-[22px] font-bold">
                  <td colSpan={2} className="border border-black border-b-2 px-1.5 py-0.5">
                    Gesamt:
                  </td>
                  <td className="border border-black border-b-2 px-1.5 py-0.5 text-right text-red-600">
                    {formatEur(cappedTotal)}
                  </td>
                  <td className="border border-black border-b-2 px-1.5 py-0.5" />
                </tr>
              </tbody>
            </table>
          </div>

          {/* Right Side Signature Lines (aligned to rows 20, 26, 32, 38, 44 & 47-48) */}
          <div className="col-span-6 pl-5 flex flex-col justify-between text-[10px]">
            <div>
              <div className="h-[25px]" />
              {dayRows.map((row) => (
                <div key={row.day} className="h-[19px] flex items-end">
                  {signatureRows.has(row.day) && (
                    <div className="w-full flex items-end gap-2">
                      <span className="whitespace-nowrap">Betrag in Höhe von :</span>
                      <span className="w-16 border-b-2 border-black inline-block" />
                      <span>ausgezahlt</span>
                      <span className="whitespace-nowrap ml-2">Datum/Unterschrift:</span>
                      <span className="flex-1 border-b-2 border-black inline-block" />
                    </div>
                  )}
                </div>
              ))}
            </div>

            <div className="mt-2">
              <div className="h-[20px]" />
              <div className="h-[20px] flex items-end">
                <span className="w-24" />
                <span className="font-bold text-center w-20">Betrag</span>
              </div>
              <div className="h-[22px] flex items-end gap-2">
                <span className="font-bold">Gesamt:</span>
                <span className="font-bold text-red-600 w-16 text-right">
                  {formatEur(cappedTotal)}
                </span>
                <span className="font-bold ml-1">kontrolliert</span>
                <span className="whitespace-nowrap ml-2">Datum/Unterschrift:</span>
                <span className="flex-1 border-b-2 border-black inline-block" />
              </div>
            </div>
          </div>
        </div>

        {/* Footer *Erklärung */}
        <div className="mt-4 text-[9px] leading-snug">
          <div className="font-bold underline mb-0.5">*Erklärung:</div>
          <div>
            Wenn TN entschuldigt sind, erhalten Sie 5,00 € für das Deutschlandticket (x eintragen), Einzelfahrscheine und km-Pauschale dürfen nicht abgerechnet werden. TN die unentschuldigt fehlen, erhalten keine Fahrtkosten.
          </div>
          <div className="text-right mt-1">1. Änderung: grün - 2. Änderung: orange</div>
        </div>
      </div>
    </div>
  );
};
