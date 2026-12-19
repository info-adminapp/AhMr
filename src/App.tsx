import React, { useState, useEffect, useMemo } from 'react';
import { jsPDF } from 'jspdf';
import { 
  AttendanceRow, 
  MasterDataRow, 
  TicketReceiptRow, 
  CalculationResult, 
  ValidationAnomaly, 
  AppSettings,
  ExcelVerificationReport,
  FahrtkostenMode
} from './types';
import { 
  runCalculation, 
  normalizeName,
  isWeekend,
  classifyAttendanceCell,
  DEFAULT_APP_SETTINGS
} from './utils/calculation';
import {
  generateMonthlyExcelWorkbook,
  generateSingleSheetExcelWorkbook,
  generateStammdatenTemplateWorkbook,
  validateUploadedTemplate,
  MASSNAHME_PRESETS,
  OverviewMeta
} from './utils/excelExport';
import { VorlagePreview } from './components/VorlagePreview';
import { QuittungImageModal } from './components/QuittungImageModal';
import { 
  parseAttendance, 
  parseMasterData, 
  parseReceipts,
  parsePdfToGrid,
  parseAttendanceFromGrid,
  parseAttendancePdf,
  parseAttendanceExcel,
  parseMasterDataExcel,
  parseReceiptsExcel
} from './utils/parser';
import { 
  DEMO_ATTENDANCE_RAW, 
  DEMO_MASTER_DATA_RAW, 
  DEMO_RECEIPTS_RAW 
} from './utils/demoData';
import { 
  Upload, 
  FileSpreadsheet, 
  CheckCircle2, 
  AlertTriangle, 
  FileCode, 
  Copy, 
  Download, 
  Trash2, 
  Plus, 
  Sparkles, 
  HelpCircle, 
  Calendar, 
  FileText, 
  UserCheck, 
  Info, 
  Edit2,
  RefreshCw,
  X,
  FileCheck,
  Database,
  Save,
  FolderOpen,
  Printer,
  Sliders,
  RotateCcw,
  ShieldCheck,
  Check,
  Lock,
  Unlock,
  KeyRound,
  Image as ImageIcon
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { db } from './lib/firebase';
import { collection, getDocs, addDoc, doc, updateDoc, deleteDoc } from 'firebase/firestore';

const WORKER_URL = "https://YOUR-WORKER.workers.dev";

interface CallAIParams {
  prompt: string;
  systemInstruction?: string;
  generationConfig?: Record<string, unknown>;
}

export async function callAI({
  prompt,
  systemInstruction,
  generationConfig
}: CallAIParams): Promise<string> {
  const response = await fetch(WORKER_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      prompt,
      systemInstruction,
      generationConfig
    })
  });

  let data: { text?: string; error?: string } = {};
  try {
    data = await response.json();
  } catch {
    throw new Error('Die Antwort vom KI-Server konnte nicht gelesen werden.');
  }

  if (!response.ok || data.error) {
    throw new Error(data.error || 'Die KI-Anfrage ist fehlgeschlagen. Bitte versuchen Sie es später erneut.');
  }

  return data.text ?? '';
}

const monthNamesDe = [
  'Januar', 'Februar', 'März', 'April', 'Mai', 'Juni',
  'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'
];

const dayNamesShortDe = ['So', 'Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa'];

export default function App() {
  // Calendar States
  const [selectedYear, setSelectedYear] = useState<number>(2026);
  const [selectedMonth, setSelectedMonth] = useState<number>(8); // September (8)

  // Primary Input Data States
  const [attendance, setAttendance] = useState<AttendanceRow[]>([]);
  const [masterData, setMasterData] = useState<MasterDataRow[]>([]);
  const [receipts, setReceipts] = useState<TicketReceiptRow[]>([]);

  // Raw Input Text Areas (for pasting)
  const [rawAttendanceText, setRawAttendanceText] = useState<string>('');
  const [rawMasterDataText, setRawMasterDataText] = useState<string>('');
  const [rawReceiptsText, setRawReceiptsText] = useState<string>('');

  // Global Application Control & Rate Settings
  const [appSettings, setAppSettings] = useState<AppSettings>(() => {
    try {
      const stored = localStorage.getItem('fahrtkosten_app_settings');
      if (stored) {
        const parsed = JSON.parse(stored);
        // Ensure AG and EG are included if the old 3-code default ['E', 'F', 'G'] was stored
        let codes: string[] = parsed.allowedPresenceCodes || DEFAULT_APP_SETTINGS.allowedPresenceCodes || ['E', 'AG', 'EG', 'F', 'G'];
        if (codes.length === 3 && codes.includes('E') && codes.includes('F') && codes.includes('G')) {
          codes = ['E', 'AG', 'EG', 'F', 'G'];
        }
        return { ...DEFAULT_APP_SETTINGS, ...parsed, allowedPresenceCodes: codes };
      }
    } catch (e) {
      console.error("Fehler beim Laden der Einstellungen aus LocalStorage:", e);
    }
    return DEFAULT_APP_SETTINGS;
  });

  // Save settings changes to LocalStorage
  useEffect(() => {
    try {
      localStorage.setItem('fahrtkosten_app_settings', JSON.stringify(appSettings));
    } catch (e) {
      console.error("Fehler beim Speichern der Einstellungen:", e);
    }
  }, [appSettings]);

  // Excel Export & Verification States
  const [includeOverviewSheet, setIncludeOverviewSheet] = useState<boolean>(true);
  const [customTemplateBuffer, setCustomTemplateBuffer] = useState<ArrayBuffer | null>(null);
  const [customTemplateName, setCustomTemplateName] = useState<string>('');
  const [isGeneratingExcel, setIsGeneratingExcel] = useState<boolean>(false);
  const [lastVerificationReport, setLastVerificationReport] = useState<ExcelVerificationReport | null>(null);
  const [overviewMeta, setOverviewMeta] = useState<Partial<OverviewMeta>>({});
  const [fahrtkostenMode, setFahrtkostenMode] = useState<FahrtkostenMode>('standard');

  const handleChangeOverviewMeta = (patch: Partial<OverviewMeta>) => {
    setOverviewMeta(prev => ({ ...prev, ...patch }));
  };

  // Active view tab for input panels (including 'saved' and 'settings')
  const [inputTab, setInputTab] = useState<'attendance' | 'master' | 'receipts' | 'saved' | 'settings'>('attendance');
  // Active view tab for results panel
  const [resultTab, setResultTab] = useState<'table' | 'excel' | 'details' | 'anomalies'>('excel');

  // Firestore Saved Calculations States
  const [savedRecords, setSavedRecords] = useState<any[]>([]);
  const [isLoadingRecords, setIsLoadingRecords] = useState<boolean>(false);
  const [newRecordTitle, setNewRecordTitle] = useState<string>('');
  const [selectedRecordId, setSelectedRecordId] = useState<string | null>(null);

  // Selected participant for detailed step audit
  const [selectedAuditParticipant, setSelectedAuditParticipant] = useState<string>('');

  // Help Modal State
  const [showHelp, setShowHelp] = useState<boolean>(false);

  // Ready-filled Quittung Image Modal State
  const [quittungModalParticipant, setQuittungModalParticipant] = useState<CalculationResult | null>(null);

  // Settings Password Protection (Password: 12345)
  const [isSettingsUnlocked, setIsSettingsUnlocked] = useState<boolean>(false);
  const [showPasswordModal, setShowPasswordModal] = useState<boolean>(false);
  const [passwordInput, setPasswordInput] = useState<string>('');
  const [passwordError, setPasswordError] = useState<string>('');

  const handleOpenSettings = () => {
    if (isSettingsUnlocked) {
      setInputTab('settings');
    } else {
      setPasswordInput('');
      setPasswordError('');
      setShowPasswordModal(true);
    }
  };

  const handleVerifyPassword = (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    if (passwordInput === '12345') {
      setIsSettingsUnlocked(true);
      setShowPasswordModal(false);
      setInputTab('settings');
      triggerFeedback('Zugriff gewährt! Steuerung & Tarife freigeschaltet.', 'success');
    } else {
      setPasswordError('Falsches Passwort! Bitte versuchen Sie es erneut.');
    }
  };

  // Success message feedback
  const [feedbackMessage, setFeedbackMessage] = useState<{ text: string; type: 'success' | 'error' } | null>(null);


  // Handle Loading Demo Data
  const handleLoadDemoData = () => {
    const parsedAtt = parseAttendance(DEMO_ATTENDANCE_RAW);
    const parsedMast = parseMasterData(DEMO_MASTER_DATA_RAW);
    const parsedRec = parseReceipts(DEMO_RECEIPTS_RAW);

    setAttendance(parsedAtt);
    setMasterData(parsedMast);
    setReceipts(parsedRec);

    setRawAttendanceText(DEMO_ATTENDANCE_RAW);
    setRawMasterDataText(DEMO_MASTER_DATA_RAW);
    setRawReceiptsText(DEMO_RECEIPTS_RAW);

    setSelectedMonth(8); // Sept
    setSelectedYear(2026);

    if (parsedMast.length > 0) {
      setSelectedAuditParticipant(parsedMast[0].name);
    }

    triggerFeedback('Demodaten erfolgreich geladen! Prüfen Sie die Berechnungen und die Excel-Ausgabe unten.', 'success');
  };

  // Trigger brief alert feedback
  const triggerFeedback = (text: string, type: 'success' | 'error') => {
    setFeedbackMessage({ text, type });
    setTimeout(() => {
      setFeedbackMessage(null);
    }, 4000);
  };

  // Clear all databases
  const handleClearAll = () => {
    if (window.confirm('Möchten Sie wirklich alle aktuellen Tabellendaten löschen?')) {
      setAttendance([]);
      setMasterData([]);
      setReceipts([]);
      setRawAttendanceText('');
      setRawMasterDataText('');
      setRawReceiptsText('');
      setSelectedAuditParticipant('');
      setSelectedRecordId(null);
      setOverviewMeta({});
      triggerFeedback('Alle Daten wurden zurückgesetzt.', 'success');
    }
  };

  // Fetch Saved Records from Firestore
  const fetchSavedRecords = async () => {
    setIsLoadingRecords(true);
    try {
      const querySnapshot = await getDocs(collection(db, 'abrechnungen'));
      const records: any[] = [];
      querySnapshot.forEach((doc) => {
        records.push({ id: doc.id, ...doc.data() });
      });
      records.sort((a, b) => {
        const t1 = a.updatedAt?.seconds || a.createdAt?.seconds || 0;
        const t2 = b.updatedAt?.seconds || b.createdAt?.seconds || 0;
        return t2 - t1; // newest first
      });
      setSavedRecords(records);
    } catch (err) {
      console.error("Fehler beim Laden der Abrechnungen aus Firestore:", err);
    } finally {
      setIsLoadingRecords(false);
    }
  };

  // Load records list on mount
  useEffect(() => {
    fetchSavedRecords();
  }, []);

  // Set default save title based on selected month & year
  useEffect(() => {
    if (!selectedRecordId) {
      setNewRecordTitle(`Abrechnung ${monthNamesDe[selectedMonth]} ${selectedYear}`);
    }
  }, [selectedMonth, selectedYear, selectedRecordId]);

  // Save or Update current session state in Firestore
  const handleSaveToFirestore = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    const title = newRecordTitle.trim() || `Abrechnung ${monthNamesDe[selectedMonth]} ${selectedYear}`;
    
    const payload = {
      title,
      selectedMonth,
      selectedYear,
      attendance,
      masterData,
      receipts,
      rawAttendanceText,
      rawMasterDataText,
      rawReceiptsText,
      appSettings,
      totalPayoutSum,
      activePayoutsCount: activePayouts.length,
    };

    try {
      setIsLoadingRecords(true);
      if (selectedRecordId) {
        // Update existing document
        const docRef = doc(db, 'abrechnungen', selectedRecordId);
        await updateDoc(docRef, {
          ...payload,
          updatedAt: new Date()
        });
        triggerFeedback(`"${title}" erfolgreich aktualisiert!`, 'success');
      } else {
        // Create new document
        const docRef = await addDoc(collection(db, 'abrechnungen'), {
          ...payload,
          createdAt: new Date(),
          updatedAt: new Date()
        });
        setSelectedRecordId(docRef.id);
        triggerFeedback(`"${title}" erfolgreich gespeichert!`, 'success');
      }
      await fetchSavedRecords();
    } catch (err) {
      console.error("Fehler beim Speichern in Firestore:", err);
      triggerFeedback('Fehler beim Speichern in der Cloud-Datenbank.', 'error');
    } finally {
      setIsLoadingRecords(false);
    }
  };

  // Load session from Firestore into local workspace
  const handleLoadRecord = (record: any) => {
    if (window.confirm(`Möchten Sie "${record.title}" laden? Aktuelle ungespeicherte Daten in der Ansicht werden überschrieben.`)) {
      setAttendance(record.attendance || []);
      setMasterData(record.masterData || []);
      setReceipts(record.receipts || []);
      setRawAttendanceText(record.rawAttendanceText || '');
      setRawMasterDataText(record.rawMasterDataText || '');
      setRawReceiptsText(record.rawReceiptsText || '');
      setSelectedMonth(record.selectedMonth !== undefined ? record.selectedMonth : 8);
      setSelectedYear(record.selectedYear || 2026);
      if (record.appSettings) {
        setAppSettings({ ...DEFAULT_APP_SETTINGS, ...record.appSettings });
      }
      setSelectedRecordId(record.id);
      setNewRecordTitle(record.title);
      triggerFeedback(`"${record.title}" erfolgreich geladen!`, 'success');
    }
  };

  // Delete session from Firestore
  const handleDeleteRecord = async (id: string, title: string) => {
    if (window.confirm(`Möchten Sie "${title}" wirklich unwiderruflich aus der Cloud löschen?`)) {
      try {
        setIsLoadingRecords(true);
        await deleteDoc(doc(db, 'abrechnungen', id));
        triggerFeedback(`"${title}" erfolgreich gelöscht.`, 'success');
        if (selectedRecordId === id) {
          setSelectedRecordId(null);
          setNewRecordTitle(`Abrechnung ${monthNamesDe[selectedMonth]} ${selectedYear}`);
        }
        await fetchSavedRecords();
      } catch (err) {
        console.error("Fehler beim Löschen:", err);
        triggerFeedback('Fehler beim Löschen des Datensatzes.', 'error');
      } finally {
        setIsLoadingRecords(false);
      }
    }
  };

  const activeDailyRate = fahrtkostenMode === 'praktikum_vg'
    ? 2.10
    : (Number(appSettings.deutschlandTicketDailyRate) || 5.0);

  const effectiveCalcSettings = useMemo<Partial<AppSettings>>(() => {
    if (fahrtkostenMode === 'praktikum_vg') {
      return {
        ...appSettings,
        allowedPresenceCodes: ['P', 'VG'],
        deutschlandTicketDailyRate: 2.10,
        enableAubOawRule: false
      };
    }
    return appSettings;
  }, [appSettings, fahrtkostenMode]);

  // Run the core calculation with configurable settings
  // Memoized for extreme responsiveness and performance during grid typing
  const { results, anomalies, rowBreakdown } = useMemo(() => runCalculation(
    attendance,
    masterData,
    receipts,
    selectedYear,
    selectedMonth,
    effectiveCalcSettings
  ), [attendance, masterData, receipts, selectedYear, selectedMonth, effectiveCalcSettings]);

  // Active participants with payouts > 0 €
  const activePayouts = results.filter(r => r.betragAusgezahlt > 0);
  const totalPayoutSum = results.reduce((sum, r) => sum + r.betragAusgezahlt, 0);

  // Optional custom .xlsx template upload handler
  const handleTemplateUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (ev) => {
      const buf = ev.target?.result as ArrayBuffer;
      if (!buf) return;
      const check = await validateUploadedTemplate(buf);
      if (check.valid && check.normalizedBuffer) {
        setCustomTemplateBuffer(check.normalizedBuffer);
        setCustomTemplateName(file.name);
        triggerFeedback(
          `Vorlage "${file.name}" geladen (${check.sheetCount} Blatt/Blätter: ${check.sheetNames.join(', ')})!`,
          'success'
        );
      } else {
        setCustomTemplateBuffer(null);
        setCustomTemplateName('');
        triggerFeedback(
          `Vorlage "${file.name}" konnte nicht gelesen werden (${check.error || 'ungültig'}). Standardvorlage bleibt aktiv.`,
          'error'
        );
      }
    };
    reader.readAsArrayBuffer(file);
  };

  // Generate & verify ONE Excel (.xlsx) workbook with one worksheet per participant receiving Fahrtkosten
  const handleDownloadExcelWorkbook = async () => {
    if (activePayouts.length === 0) {
      triggerFeedback('Keine Teilnehmerinnen mit Fahrtkostenanspruch (> 0,00 €) vorhanden.', 'error');
      return;
    }
    try {
      setIsGeneratingExcel(true);
      const { buffer, fileName, verification } = await generateMonthlyExcelWorkbook({
        results: activePayouts,
        year: selectedYear,
        month: selectedMonth,
        includeOverview: includeOverviewSheet,
        customTemplateBuffer,
        overviewMeta,
        dailyRate: activeDailyRate,
        mode: fahrtkostenMode
      });

      setLastVerificationReport(verification);

      const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.setAttribute('download', fileName);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(url), 5000);

      if (verification.verified) {
        triggerFeedback(
          `Excel-Datei "${fileName}" erstellt & geprüft (${verification.participantSheetCount} Blätter, alle Formeln & Dropdowns intakt)!`,
          'success'
        );
      } else {
        triggerFeedback(
          `Excel-Datei erstellt, aber Prüfhinweise gefunden (${verification.errors.length}).`,
          'error'
        );
      }
    } catch (err: any) {
      console.error('Fehler bei Excel-Erstellung:', err);
      triggerFeedback(`Fehler bei Excel-Erstellung: ${err.message || err}`, 'error');
    } finally {
      setIsGeneratingExcel(false);
    }
  };

  // Export ONLY the currently displayed sheet (single participant Vorlage or standalone Übersicht)
  const handleDownloadSingleSheetExcel = async (target: 'overview' | CalculationResult) => {
    if (activePayouts.length === 0) {
      triggerFeedback('Keine Teilnehmerinnen mit Fahrtkostenanspruch (> 0,00 €) vorhanden.', 'error');
      return;
    }
    try {
      setIsGeneratingExcel(true);
      const { buffer, fileName, verification } = await generateSingleSheetExcelWorkbook({
        target,
        allResults: activePayouts,
        year: selectedYear,
        month: selectedMonth,
        customTemplateBuffer,
        overviewMeta,
        dailyRate: activeDailyRate,
        mode: fahrtkostenMode
      });

      if (verification) {
        setLastVerificationReport(verification);
      }

      const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.setAttribute('download', fileName);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(url), 5000);

      triggerFeedback(`Seite als Excel-Datei "${fileName}" heruntergeladen!`, 'success');
    } catch (err: any) {
      console.error('Fehler beim Einzelblatt-Export:', err);
      triggerFeedback(`Fehler beim Einzelblatt-Export: ${err.message || err}`, 'error');
    } finally {
      setIsGeneratingExcel(false);
    }
  };

  // Download clean Stammdaten_Vorlage.xlsx (without IBAN, Kontoinhaber, Ticketpreis, Notizen)
  const handleDownloadStammdatenTemplate = async () => {
    try {
      const { buffer, fileName } = await generateStammdatenTemplateWorkbook();
      const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.setAttribute('download', fileName);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(url), 5000);
      triggerFeedback(`"${fileName}" erfolgreich heruntergeladen!`, 'success');
    } catch (err: any) {
      console.error('Fehler beim Download der Stammdaten-Vorlage:', err);
      triggerFeedback(`Fehler beim Download: ${err.message || err}`, 'error');
    }
  };

  // Copy Markdown Table to clipboard
  const handleCopyMarkdown = () => {
    const header = `| Name | Verkehrsmittel | Zahlungstage | Berechnungsgrundlage | Betrag berechnet | Betrag ausgezahlt | Deckel angewendet |`;
    const divider = `|---|---|---|---|---|---|---|`;
    const rows = results.map(r => {
      const bBerechnet = r.betragBerechnet.toFixed(2).replace('.', ',') + ' €';
      const bAusgezahlt = r.betragAusgezahlt.toFixed(2).replace('.', ',') + ' €';
      const deckel = r.deckelAngewendet ? 'ja' : 'nein';
      return `| ${r.name} | ${r.verkehrsmittel} | ${r.zahlungstage} | ${r.berechnungsgrundlage} | ${bBerechnet} | ${bAusgezahlt} | ${deckel} |`;
    }).join('\n');

    const markdownText = `${header}\n${divider}\n${rows}`;
    navigator.clipboard.writeText(markdownText);
    triggerFeedback('Markdown-Berechnungstabelle kopiert!', 'success');
  };

  // Download Calculation results as high-quality PDF
  const handleDownloadCalculationsPdf = () => {
    if (activePayouts.length === 0) {
      triggerFeedback('Keine Daten vorhanden.', 'error');
      return;
    }
    const doc = new jsPDF();
    
    // Header
    doc.setFont("helvetica", "bold");
    doc.setFontSize(18);
    doc.setTextColor(30, 78, 121); // #1e4e79
    doc.text("Fahrtkosten-Abrechnungstabelle", 14, 20);
    
    doc.setFontSize(10);
    doc.setFont("helvetica", "normal");
    doc.setTextColor(100, 116, 139);
    doc.text("Frauenprojekt e.V.", 14, 26);
    
    doc.text(`Monat: ${monthNamesDe[selectedMonth]} ${selectedYear}`, 14, 32);
    doc.text(`Druckdatum: ${new Date().toLocaleDateString('de-DE')}`, 14, 38);
    
    doc.setDrawColor(200, 200, 200);
    doc.line(14, 42, 196, 42);
    
    // Headers
    doc.setFillColor(30, 78, 121);
    doc.rect(14, 48, 182, 8, "F");
    
    doc.setFont("helvetica", "bold");
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(9);
    doc.text("Name", 16, 53);
    doc.text("Verkehrsmittel", 60, 53);
    doc.text("Tage", 100, 53);
    doc.text("Betrag", 130, 53);
    doc.text("Deutschlandticket Deckel", 155, 53);
    
    let y = 62;
    doc.setFont("helvetica", "normal");
    doc.setTextColor(50, 50, 50);
    
    activePayouts.forEach((res, idx) => {
      if (idx % 2 === 1) {
        doc.setFillColor(245, 247, 250);
        doc.rect(14, y - 5, 182, 7, "F");
      }
      doc.text(res.name, 16, y);
      doc.text(res.verkehrsmittel, 60, y);
      doc.text(res.zahlungstage.toString(), 100, y);
      doc.text(`${res.betragAusgezahlt.toFixed(2).replace('.', ',')} EUR`, 130, y);
      doc.text(res.deckelAngewendet ? "Ja (Gedeckelt)" : "Nein", 155, y);
      
      doc.setDrawColor(230, 230, 230);
      doc.line(14, y + 2, 196, y + 2);
      
      y += 8;
      if (y > 265 && idx < activePayouts.length - 1) {
        doc.addPage();
        y = 20;
      }
    });
    
    if (y > 230) {
      doc.addPage();
      y = 30;
    }
    y += 15;
    doc.setFont("helvetica", "bold");
    doc.setTextColor(50, 50, 50);
    doc.text("Erstellt durch:", 14, y);
    doc.text("Sachlich & rechnerisch richtig gezeichnet:", 110, y);
    
    y += 15;
    doc.setDrawColor(150, 150, 150);
    doc.line(14, y, 74, y);
    doc.line(110, y, 170, y);
    
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8);
    doc.setTextColor(150, 150, 150);
    doc.text("Datum, Unterschrift", 14, y + 4);
    doc.text("Datum, Unterschrift", 110, y + 4);
    
    doc.save(`Calculations_Fahrtkosten_${monthNamesDe[selectedMonth]}_${selectedYear}.pdf`);
    triggerFeedback('Berechnungstabelle erfolgreich als PDF heruntergeladen!', 'success');
  };

  // Export calculated summary table as CSV (German decimal format)
  const handleExportExcelCalculations = () => {
    if (results.length === 0) {
      triggerFeedback('Keine Daten zum Exportieren vorhanden.', 'error');
      return;
    }
    const headers = ['Name', 'Verkehrsmittel', 'Zahlungstage', 'Betrag (EUR)', 'Deutschlandticket Deckel angewendet'];
    const rows = results.map(res => [
      res.name,
      res.verkehrsmittel,
      res.zahlungstage.toString(),
      res.betragAusgezahlt.toFixed(2).replace('.', ','),
      res.deckelAngewendet ? 'Ja' : 'Nein'
    ]);
    const csvContent = [headers, ...rows]
      .map(row => row.map(cell => `"${cell.replace(/"/g, '""')}"`).join(';'))
      .join('\n');
    const blob = new Blob(['\uFEFF' + csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.setAttribute('download', `Calculations_Fahrtkosten_${monthNamesDe[selectedMonth]}_${selectedYear}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    triggerFeedback('Berechnungstabelle erfolgreich als CSV exportiert!', 'success');
  };

  // Handle direct file uploads & parse them
  const handleFileUpload = (type: 'attendance' | 'master' | 'receipts', fileContent: string) => {
    if (type === 'attendance') {
      const parsed = parseAttendance(fileContent);
      setAttendance(parsed);
      setRawAttendanceText(fileContent);
      triggerFeedback(`Anwesenheitsliste erfolgreich hochgeladen (${parsed.length} TNinnen)!`, 'success');
    } else if (type === 'master') {
      const parsed = parseMasterData(fileContent);
      setMasterData(parsed);
      setRawMasterDataText(fileContent);
      if (parsed.length > 0 && !selectedAuditParticipant) {
        setSelectedAuditParticipant(parsed[0].name);
      }
      triggerFeedback(`Stammdaten erfolgreich hochgeladen (${parsed.length} Einträge)!`, 'success');
    } else if (type === 'receipts') {
      const parsed = parseReceipts(fileContent);
      setReceipts(parsed);
      setRawReceiptsText(fileContent);
      triggerFeedback(`Einzelticket-Nachweise erfolgreich hochgeladen (${parsed.length} Belege)!`, 'success');
    }
  };

  // Unified file upload processor supporting Excel (.xlsx/.xlsm), PDF, and CSV/TSV
  const processUploadedFile = (file: File, type: 'attendance' | 'master' | 'receipts') => {
    const lowerName = file.name.toLowerCase();
    const isPdf = file.type === 'application/pdf' || lowerName.endsWith('.pdf');
    const isExcel =
      lowerName.endsWith('.xlsx') ||
      lowerName.endsWith('.xlsm') ||
      file.type === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

    if (isPdf) {
      const reader = new FileReader();
      reader.onload = async (event) => {
        try {
          const arrayBuffer = event.target?.result as ArrayBuffer;
          if (type === 'attendance') {
            const parsed = await parseAttendancePdf(arrayBuffer);
            setAttendance(parsed);
            triggerFeedback(`Anwesenheitsliste erfolgreich aus PDF geladen (${parsed.length} Teilnehmerinnen)!`, 'success');
          } else {
            triggerFeedback('PDF-Upload wird derzeit nur für die Anwesenheitsliste unterstützt.', 'error');
          }
        } catch (err: any) {
          console.error(err);
          triggerFeedback(`Fehler beim PDF-Parsing: ${err.message || err}`, 'error');
        }
      };
      reader.readAsArrayBuffer(file);
      return;
    }

    if (isExcel) {
      const reader = new FileReader();
      reader.onload = async (event) => {
        try {
          const arrayBuffer = event.target?.result as ArrayBuffer;
          if (type === 'attendance') {
            const parsed = await parseAttendanceExcel(arrayBuffer);
            setAttendance(parsed);
            triggerFeedback(`Anwesenheitsliste aus Excel geladen (${parsed.length} Teilnehmerinnen bis Nachbetreuung)!`, 'success');
          } else if (type === 'master') {
            const parsed = await parseMasterDataExcel(arrayBuffer);
            setMasterData(parsed);
            if (parsed.length > 0 && !selectedAuditParticipant) {
              setSelectedAuditParticipant(parsed[0].name);
            }
            triggerFeedback(`Stammdaten aus Excel geladen (${parsed.length} Einträge)!`, 'success');
          } else if (type === 'receipts') {
            const parsed = await parseReceiptsExcel(arrayBuffer);
            setReceipts(parsed);
            triggerFeedback(`Einzelticket-Nachweise aus Excel geladen (${parsed.length} Belege)!`, 'success');
          }
        } catch (err: any) {
          console.error(err);
          triggerFeedback(`Fehler beim Excel-Parsing: ${err.message || err}`, 'error');
        }
      };
      reader.readAsArrayBuffer(file);
      return;
    }

    const reader = new FileReader();
    reader.onload = (event) => {
      const text = event.target?.result as string;
      handleFileUpload(type, text);
    };
    reader.readAsText(file, 'UTF-8');
  };

  // Excel/PDF/CSV/TSV Drag-and-drop wrapper
  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
  };

  const handleDrop = (e: React.DragEvent, type: 'attendance' | 'master' | 'receipts') => {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) {
      processUploadedFile(file, type);
    }
  };

  const handleFileSelect = (e: React.ChangeEvent<HTMLInputElement>, type: 'attendance' | 'master' | 'receipts') => {
    const file = e.target.files?.[0];
    if (file) {
      processUploadedFile(file, type);
    }
    e.target.value = '';
  };

  // Inline editing handler for Attendance cell values
  const handleAttendanceCellChange = (rowId: string, dayNum: number, value: string) => {
    // Allow any input, but normalize to uppercase for consistent processing
    const upper = value.toUpperCase();
    
    setAttendance(prev => prev.map(row => {
      if (row.id === rowId) {
        return {
          ...row,
          days: { ...row.days, [dayNum]: upper }
        };
      }
      return row;
    }));
  };

  // Add new blank row to Attendance
  const handleAddAttendanceRow = () => {
    const newRow: AttendanceRow = {
      id: `att-new-${Date.now()}`,
      name: '', // Start with empty name as requested
      days: {}
    };
    setAttendance(prev => [...prev, newRow]);
    triggerFeedback('Leere Zeile hinzugefügt. Namen direkt in die Tabelle eintragen.', 'success');
  };

  // Delete row from Attendance
  const handleDeleteAttendanceRow = (rowId: string) => {
    setAttendance(prev => prev.filter(row => row.id !== rowId));
  };

  // Inline editing handler for Master Data fields
  const handleMasterCellChange = (rowId: string, field: keyof MasterDataRow, value: any) => {
    setMasterData(prev => prev.map(row => {
      if (row.id !== rowId) return row;
      if (field === 'massnahme' && typeof value === 'string') {
        const preset = MASSNAHME_PRESETS.find(p => p.massnahme.toLowerCase() === value.trim().toLowerCase());
        if (preset) {
          return {
            ...row,
            massnahme: preset.massnahme,
            vergabenummer: preset.vergabenummer,
            massnahmestandort: preset.massnahmestandort
          };
        }
      }
      return { ...row, [field]: value };
    }));
  };

  // Sync changes from VorlagePreview directly back into that participant's Stammdaten row
  const handleUpdateParticipantMasterFromPreview = (result: CalculationResult, patch: Partial<MasterDataRow>) => {
    const targetNorm = normalizeName(result.name);
    setMasterData(prev => prev.map(row => {
      const isMatch = result.masterRowId
        ? row.id === result.masterRowId
        : normalizeName(row.name) === targetNorm || row.name === result.name;
      if (!isMatch) return row;
      return { ...row, ...patch };
    }));
  };

  // Add new blank row to Master Data
  const handleAddMasterRow = () => {
    const newRow: MasterDataRow = {
      id: `master-new-${Date.now()}`,
      name: '',
      iban: '',
      kontoinhaber: '',
      verkehrsmittel: 'Deutschlandticket',
      km: 0,
      massnahme: '',
      vergabenummer: '',
      massnahmestandort: '',
      seminarleiter: '',
      adresse: '',
      aktenzeichen: '',
      notizen: ''
    };
    setMasterData(prev => [...prev, newRow]);
    triggerFeedback('Leere Stammdaten-Zeile hinzugefügt.', 'success');
  };

  // Delete row from Master Data
  const handleDeleteMasterRow = (rowId: string) => {
    setMasterData(prev => prev.filter(row => row.id !== rowId));
  };

  // Inline editing handler for Receipts fields
  const handleReceiptCellChange = (rowId: string, field: keyof TicketReceiptRow, value: any) => {
    setReceipts(prev => prev.map(row => {
      if (row.id === rowId) {
        return { ...row, [field]: value };
      }
      return row;
    }));
  };

  // Add new row to Receipts
  const handleAddReceiptRow = () => {
    const name = prompt('Name der Teilnehmerin:');
    if (name) {
      const newRow: TicketReceiptRow = {
        id: `receipt-new-${Date.now()}`,
        datum: `${String(selectedYear)}-${String(selectedMonth + 1).padStart(2, '0')}-01`,
        name: name.trim(),
        betrag: 4.20,
        nachweis: 'beleg.jpg',
        status: 'Vollständig',
        notizen: ''
      };
      setReceipts(prev => [...prev, newRow]);
      triggerFeedback('Neuen Beleg hinzugefügt.', 'success');
    }
  };

  // Delete row from Receipts
  const handleDeleteReceiptRow = (rowId: string) => {
    setReceipts(prev => prev.filter(row => row.id !== rowId));
  };

  // Helper to get number of days in selected month
  const getDaysArray = () => {
    const totalDays = new Date(selectedYear, selectedMonth + 1, 0).getDate();
    return Array.from({ length: totalDays }, (_, i) => i + 1);
  };

  return (
    <div className="min-h-screen bg-[#FAF6F6] text-slate-900 font-sans antialiased pb-24">
      {/* Top Unified Header & Navigation Bar (Single Seamless Container) */}
      <header className="bg-white border-t-[3px] border-t-red-700 border-b border-red-100 sticky top-0 z-40 shadow-xs">
        <div className="max-w-full mx-auto px-4 md:px-8 xl:px-12 py-3.5 flex flex-col gap-3">
          {/* Upper Row: Brand & Quick Settings */}
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-3">
            <div className="flex items-center gap-2.5">
              <h1 className="text-base font-bold tracking-tight text-slate-900">
                Digitale Anwesenheitsliste
              </h1>
            </div>

            {/* Quick Date and Global Tools */}
            <div className="flex flex-wrap items-center gap-2.5">
              {/* Month Dropdown */}
              <div className="flex items-center gap-1.5 bg-slate-50 border border-slate-200 rounded px-2.5 py-1.5 shadow-xs text-xs font-semibold text-slate-600">
                <Calendar className="w-3.5 h-3.5 text-slate-400" />
                <select
                  value={selectedMonth}
                  onChange={(e) => setSelectedMonth(parseInt(e.target.value, 10))}
                  className="bg-transparent border-none outline-none font-bold text-slate-700 cursor-pointer focus:ring-0"
                >
                  {monthNamesDe.map((m, idx) => (
                    <option key={idx} value={idx}>{m}</option>
                  ))}
                </select>
                <select
                  value={selectedYear}
                  onChange={(e) => setSelectedYear(parseInt(e.target.value, 10))}
                  className="bg-transparent border-none outline-none font-bold text-slate-700 cursor-pointer ml-1 pl-1 border-l border-slate-200 focus:ring-0"
                >
                  {Array.from({ length: 6 }, (_, i) => 2025 + i).map(y => (
                    <option key={y} value={y}>{y}</option>
                  ))}
                </select>
              </div>

              <button
                onClick={() => setShowHelp(true)}
                className="flex items-center gap-1 bg-slate-100 hover:bg-slate-200 text-slate-600 border border-slate-200 rounded p-1.5 transition-colors focus:outline-none cursor-pointer"
                title="Berechnungsvorgaben & Hilfe"
              >
                <HelpCircle className="w-4 h-4" />
              </button>
            </div>
          </div>

          {/* Lower Row: Integrated Tab Navigation Bar & Direct Actions (No Separator) */}
          <div className="flex flex-wrap items-center justify-between gap-2.5 pt-1">
            {/* Navigation Tabs */}
            <div className="flex flex-wrap items-center gap-1 bg-red-50/50 p-1 rounded-xl border border-red-100">
              <button
                onClick={() => setInputTab('attendance')}
                className={`flex items-center gap-2 px-4 py-1.5 rounded-lg text-xs font-bold tracking-wide transition-all uppercase cursor-pointer ${
                  inputTab === 'attendance'
                    ? 'bg-white text-red-800 shadow-xs border border-red-200'
                    : 'text-slate-600 hover:text-red-800 hover:bg-red-100/50'
                }`}
              >
                Anwesenheitsliste
                {attendance.length > 0 && (
                  <span className="ml-1 bg-red-50 text-red-700 font-bold px-2 py-0.5 rounded-full text-[10px] border border-red-100">
                    {attendance.length}
                  </span>
                )}
              </button>

              <button
                onClick={() => setInputTab('master')}
                className={`flex items-center gap-2 px-4 py-1.5 rounded-lg text-xs font-bold tracking-wide transition-all uppercase cursor-pointer ${
                  inputTab === 'master'
                    ? 'bg-white text-red-800 shadow-xs border border-red-200'
                    : 'text-slate-600 hover:text-red-800 hover:bg-red-100/50'
                }`}
              >
                Stammdaten
                {masterData.length > 0 && (
                  <span className="ml-1 bg-red-50 text-red-700 font-bold px-2 py-0.5 rounded-full text-[10px] border border-red-100">
                    {masterData.length}
                  </span>
                )}
              </button>

              <button
                onClick={() => setInputTab('receipts')}
                className={`flex items-center gap-2 px-4 py-1.5 rounded-lg text-xs font-bold tracking-wide transition-all uppercase cursor-pointer ${
                  inputTab === 'receipts'
                    ? 'bg-white text-red-800 shadow-xs border border-red-200'
                    : 'text-slate-600 hover:text-red-800 hover:bg-red-100/50'
                }`}
              >
                Einzelticket-Nachweise
                {receipts.length > 0 && (
                  <span className="ml-1 bg-rose-50 text-rose-700 font-bold px-2 py-0.5 rounded-full text-[10px] border border-rose-100">
                    {receipts.length}
                  </span>
                )}
              </button>

              <button
                onClick={handleOpenSettings}
                className={`flex items-center gap-2 px-3.5 py-1.5 rounded-lg text-xs font-bold tracking-wide transition-all uppercase cursor-pointer ${
                  inputTab === 'settings'
                    ? 'bg-white text-rose-800 shadow-xs border border-red-300 ring-2 ring-red-600/20'
                    : 'text-slate-600 hover:text-rose-800 hover:bg-rose-50/50'
                }`}
              >
                {isSettingsUnlocked ? (
                  <Sliders className="w-3.5 h-3.5 text-red-600" />
                ) : (
                  <Lock className="w-3.5 h-3.5 text-red-700" />
                )}
                Steuerung &amp; Tarife
              </button>
            </div>

            {/* Actions aligned with tabs */}
            <div className="flex items-center gap-2">
              {inputTab === 'settings' ? (
                <div className="flex items-center gap-2">
                  <button
                    onClick={() => {
                      setIsSettingsUnlocked(false);
                      setInputTab('attendance');
                      triggerFeedback('Einstellungen gesperrt.', 'success');
                    }}
                    className="flex items-center gap-1.5 bg-rose-50 hover:bg-rose-100 text-rose-800 font-bold px-3 py-1.5 rounded-lg text-xs transition-colors uppercase tracking-wider border border-rose-200 shadow-xs cursor-pointer"
                    title="Einstellungen wieder mit Passwort sperren"
                  >
                    <Lock className="w-3.5 h-3.5" />
                    Sperren
                  </button>
                  <button
                    onClick={() => {
                      if (window.confirm('Möchten Sie alle Tarif- und Steuerungseinstellungen auf die Standardwerte zurücksetzen?')) {
                        setAppSettings(DEFAULT_APP_SETTINGS);
                        triggerFeedback('Einstellungen auf Standardwerte zurückgesetzt.', 'success');
                      }
                    }}
                    className="flex items-center gap-1.5 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold px-3 py-1.5 rounded-lg text-xs transition-colors uppercase tracking-wider border border-slate-200 cursor-pointer"
                    title="Auf Standardvorgaben zurücksetzen"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    Standardwerte
                  </button>
                </div>
              ) : inputTab !== 'saved' ? (
                <button
                  onClick={() => {
                    if (inputTab === 'attendance') handleAddAttendanceRow();
                    if (inputTab === 'master') handleAddMasterRow();
                    if (inputTab === 'receipts') handleAddReceiptRow();
                  }}
                  className="flex items-center gap-1.5 bg-slate-900 hover:bg-slate-800 text-white font-bold px-3.5 py-1.5 rounded-lg text-xs transition-colors uppercase tracking-wider shadow-xs cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Zeile hinzufügen
                </button>
              ) : (
                <button
                  onClick={() => handleSaveToFirestore()}
                  className="flex items-center gap-1.5 bg-red-700 hover:bg-red-800 text-white font-bold px-3.5 py-1.5 rounded-lg text-xs transition-colors uppercase tracking-wider shadow-sm cursor-pointer"
                >
                  <Save className="w-3.5 h-3.5" />
                  Abrechnung speichern
                </button>
              )}
            </div>
          </div>
        </div>
      </header>

      {/* Main Content Area */}
      <main className="max-w-full mx-auto px-4 md:px-8 xl:px-12 mt-6 grid grid-cols-1 lg:grid-cols-12 gap-8">
        
        {/* Left Column: Data Inputs (12/12 cols) */}
        <section className="lg:col-span-12 flex flex-col gap-6">
          <div className="bg-white border border-red-100 rounded-xl shadow-sm overflow-hidden flex flex-col">
            {/* Inner Header Title */}
            <div className="bg-red-50/40 border-b border-red-100 px-5 py-3 flex items-center justify-between">
              <div className="flex items-center gap-2">
                <span className="font-bold text-xs uppercase tracking-wider text-slate-800 flex items-center gap-2">
                  {inputTab === 'attendance' && (
                    <>
                      <span>Anwesenheitsliste & Fehlzeiten</span>
                      <span className="text-[10px] text-slate-400 font-normal normal-case">(Berechnungsbasis für Fahrtkosten)</span>
                    </>
                  )}
                  {inputTab === 'master' && 'Teilnehmerinnen-Stammdaten'}
                  {inputTab === 'receipts' && 'Einzelticket-Nachweise & Belege'}
                  {inputTab === 'saved' && 'Cloud-Datenbank & Gespeicherte Monatsstände'}
                  {inputTab === 'settings' && 'Tarif- & Berechnungssteuerung'}
                </span>
              </div>
              <span className="text-[11px] font-semibold text-slate-500">
                {inputTab === 'attendance' && `${attendance.length} Teilnehmerinnen`}
                {inputTab === 'master' && `${masterData.length} Datensätze`}
                {inputTab === 'receipts' && `${receipts.length} Belege`}
                {inputTab === 'saved' && `${savedRecords.length} Gespeichert`}
                {inputTab === 'settings' && 'Admin-Modus'}
              </span>
            </div>

            {/* Dynamic File Drag-and-Drop Area */}
            {inputTab !== 'saved' && (
              <div className="p-4 border-b border-slate-100 bg-slate-50/20">
                <div
                  onDragOver={handleDragOver}
                  onDrop={(e) => handleDrop(e, inputTab)}
                  className="border-2 border-dashed border-slate-200 hover:border-red-400 rounded-lg p-5 text-center cursor-pointer bg-white transition-all group flex flex-col items-center justify-center relative overflow-hidden"
                >
                  <input
                    type="file"
                    accept=".xlsx,.xlsm,.pdf,.csv,.tsv,.txt"
                    onChange={(e) => handleFileSelect(e, inputTab)}
                    className="absolute inset-0 opacity-0 cursor-pointer"
                  />
                  <Upload className="w-8 h-8 text-slate-400 group-hover:text-red-600 group-hover:scale-110 transition-transform duration-200 mb-2" />
                  <span className="text-xs font-semibold text-slate-700">
                    Excel (.xlsx), PDF oder CSV/TSV-Datei ablegen oder zum Auswählen klicken
                  </span>
                  <span className="text-[10px] text-slate-400 mt-1">
                    Erkennt 4-Zeilen-Blöcke (Nachname/Vorname/Träger/Berater), AU/B-Umbrüche und stoppt vor „Nachbetreuung:“
                  </span>
                </div>
              </div>
            )}



            {/* Large Interactive Spreadsheet Display */}
            <div className="overflow-x-auto max-h-[500px]">
              {/* TAB 1: ATTENDANCE LIST GRID */}
              {inputTab === 'attendance' && (
                <table className="w-full text-xs text-left border-collapse min-w-[850px]">
                  <thead className="bg-slate-50 border-b border-slate-200 font-bold text-slate-400 uppercase text-[10px] tracking-widest sticky top-0">
                    <tr>
                      <th className="px-4 py-2.5 border-r border-slate-200 sticky left-0 bg-slate-50 z-20 min-w-[220px] w-64 shadow-[1px_0_0_0_#e2e8f0]">
                        Name TNin
                      </th>
                      {getDaysArray().map(day => {
                        const date = new Date(selectedYear, selectedMonth, day);
                        const dayOfWeek = dayNamesShortDe[date.getDay()];
                        const isWeekEndDay = isWeekend(day, selectedYear, selectedMonth);
                        return (
                          <th
                            key={day}
                            className={`px-1 py-2 text-center border-r border-slate-200 min-w-[38px] ${
                              isWeekEndDay
                                ? 'bg-stone-100/90 text-stone-400 font-normal'
                                : 'text-slate-600'
                            }`}
                          >
                            <div className="text-[10.5px] font-bold leading-tight">{String(day).padStart(2, '0')}</div>
                            <div className={`text-[8px] uppercase font-bold tracking-tight mt-0.5 ${isWeekEndDay ? 'text-stone-400' : 'text-slate-400'}`}>
                              {dayOfWeek}
                            </div>
                          </th>
                        );
                      })}
                      <th className="px-3 py-2 text-center border-l border-slate-200 min-w-[50px] text-red-700 bg-red-50/30">
                        <div className="flex flex-col items-center">
                          <span className="leading-none">Tage</span>
                          <span className="text-[7px] uppercase font-black text-red-400 mt-0.5 tracking-tighter">Live</span>
                        </div>
                      </th>
                      <th className="px-3 py-2 text-center border-l border-slate-200 min-w-[70px] text-red-700 bg-red-50/30">
                        <div className="flex flex-col items-center">
                          <span className="leading-none">Betrag</span>
                          <span className="text-[7px] uppercase font-black text-red-400 mt-0.5 tracking-tighter">Live</span>
                        </div>
                      </th>
                      <th className="px-3 py-2 text-center w-12">Aktion</th>
                    </tr>
                  </thead>
                  <tbody>
                    {attendance.length === 0 ? (
                      <tr>
                        <td colSpan={getDaysArray().length + 2} className="px-6 py-16 text-center">
                          <div className="flex flex-col items-center justify-center gap-4">
                            <FileSpreadsheet className="w-16 h-16 text-slate-200" />
                            <div className="flex flex-col gap-1">
                              <p className="text-sm font-bold text-slate-600">Keine Anwesenheitsdaten vorhanden</p>
                              <p className="text-xs text-slate-400 max-w-xs mx-auto">
                                Laden Sie eine Datei hoch, nutzen Sie die Demodaten oder legen Sie die erste Teilnehmerin manuell an.
                              </p>
                            </div>
                            <div className="flex gap-2 mt-2">
                              <button
                                onClick={handleAddAttendanceRow}
                                className="flex items-center gap-2 bg-red-700 hover:bg-red-800 text-white font-bold px-4 py-2 rounded-lg text-xs transition-all shadow-sm cursor-pointer"
                              >
                                <Plus className="w-4 h-4" />
                                Tabelle öffnen (Leere Zeile)
                              </button>
                            </div>
                          </div>
                        </td>
                      </tr>
                    ) : (
                      attendance.map((row, idx) => (
                        <tr key={`${row.id || 'att'}-${idx}`} className="border-b border-slate-100 hover:bg-slate-50/50 transition-colors">
                          <td className="px-3 py-2 border-r border-slate-200 sticky left-0 bg-white font-semibold z-10 min-w-[220px] w-64 shadow-[1px_0_0_0_#e2e8f0]">
                            <input
                              type="text"
                              value={row.name}
                              title={row.name}
                              onChange={(e) => {
                                const newName = e.target.value;
                                setAttendance(prev => prev.map(r => r.id === row.id ? { ...r, name: newName } : r));
                              }}
                              className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 font-semibold text-slate-800 px-2 rounded py-1 text-xs"
                            />
                          </td>
                          {getDaysArray().map(day => {
                            const isWeekEndDay = isWeekend(day, selectedYear, selectedMonth);
                            return (
                              <td
                                key={day}
                                className={`p-0.5 border-r border-slate-100 text-center ${
                                  isWeekEndDay ? 'bg-slate-50/50' : ''
                                }`}
                              >
                                  <input
                                    type="text"
                                    value={row.days[day] || ''}
                                    placeholder={isWeekEndDay ? 'WE' : ''}
                                    disabled={isWeekEndDay}
                                    onChange={(e) => handleAttendanceCellChange(row.id, day, e.target.value)}
                                    title={(() => {
                                      if (isWeekEndDay) return 'Wochenende: Keine Fahrtkosten-Berechnung';
                                      const cls = classifyAttendanceCell(row.days[day], effectiveCalcSettings.allowedPresenceCodes);
                                      return cls.tooltip;
                                    })()}
                                    className={`w-full text-center py-1.5 focus:outline-none focus:ring-2 focus:ring-red-600/30 text-[11px] font-bold uppercase rounded transition-all cursor-text hover:bg-slate-50/80 ${
                                      isWeekEndDay
                                        ? 'bg-transparent text-slate-300 cursor-not-allowed placeholder-slate-300'
                                        : (() => {
                                            const cls = classifyAttendanceCell(row.days[day], effectiveCalcSettings.allowedPresenceCodes);
                                            if (cls.type === 'presence') return 'bg-emerald-100 text-emerald-900 border-emerald-200 ring-1 ring-emerald-500/20';
                                            if (cls.type === 'aub_oaw') return 'bg-amber-100 text-amber-900 border-amber-200 ring-1 ring-amber-500/20';
                                            if (cls.type === 'digital') return 'bg-blue-100 text-blue-900 border-blue-200 ring-1 ring-blue-500/20';
                                            if (cls.type === 'unrecognized' && row.days[day]) return 'bg-red-50 text-red-400 border-red-100 italic';
                                            return 'bg-transparent text-slate-700 hover:bg-slate-100 focus:bg-white focus:text-red-900 shadow-xs border border-transparent focus:border-red-200';
                                          })()
                                    }`}
                                  />
                              </td>
                            );
                          })}
                          <td className="px-2 py-1 text-center border-l border-slate-100 font-black text-red-700 bg-red-50/10" title="Gesamtsumme der berechenbaren Tage (Präsenz + Krankheitswochen)">
                            {rowBreakdown[row.id]?.paymentDays || 0}
                          </td>
                          <td className="px-2 py-1 text-center border-l border-slate-100 font-black text-red-700 bg-red-50/10" title={`Berechneter Betrag basierend auf ${rowBreakdown[row.id]?.paymentDays || 0} Tagen`}>
                            {(rowBreakdown[row.id]?.betragBerechnet || 0).toFixed(2).replace('.', ',')} €
                          </td>
                          <td className="px-3 py-2 text-center border-l border-slate-100">
                            <button
                              onClick={() => handleDeleteAttendanceRow(row.id)}
                              className="p-1 hover:bg-red-50 rounded text-red-500 hover:text-red-700 transition-colors"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              )}

              {/* TAB 2: MASTER DATA GRID */}
              {inputTab === 'master' && (
                <div className="flex flex-col">
                  <div className="px-4 py-2.5 bg-slate-50/60 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                    <button
                      type="button"
                      onClick={handleAddMasterRow}
                      className="inline-flex items-center gap-1.5 bg-slate-900 hover:bg-slate-800 text-white font-bold px-3 py-1.5 rounded-lg text-[11px] transition-colors shadow-xs cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      Name hinzufügen
                    </button>
                    <button
                      type="button"
                      onClick={handleDownloadStammdatenTemplate}
                      className="inline-flex items-center gap-1.5 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 font-bold px-3 py-1.5 rounded-lg text-[11px] transition-colors shadow-xs cursor-pointer"
                    >
                      <Download className="w-3.5 h-3.5 text-red-700" />
                      Stammdaten_Vorlage.xlsx herunterladen
                    </button>
                  </div>
                  <table className="w-full text-xs text-left border-collapse min-w-[1300px]">
                    <thead className="bg-slate-50 border-b border-slate-200 font-bold text-slate-400 uppercase text-[10px] tracking-widest sticky top-0">
                      <tr>
                        <th className="px-4 py-3 border-r border-slate-200 min-w-[180px]">Name</th>
                        <th className="px-4 py-3 border-r border-slate-200 min-w-[170px]">Verkehrsmittel</th>
                        <th className="px-4 py-3 border-r border-slate-200 min-w-[110px]">km (Hin+Rück)</th>
                        <th className="px-4 py-3 border-r border-slate-200 min-w-[200px]">Maßnahme</th>
                        <th className="px-4 py-3 border-r border-slate-200 min-w-[180px]">Vergabenummer</th>
                        <th className="px-4 py-3 border-r border-slate-200 min-w-[170px]">Maßnahmestandort</th>
                        <th className="px-4 py-3 border-r border-slate-200 min-w-[160px]">Seminarleiter/in</th>
                        <th className="px-4 py-3 border-r border-slate-200 min-w-[220px]">Adresse</th>
                        <th className="px-4 py-3 border-r border-slate-200 min-w-[150px]">Aktenzeichen</th>
                        <th className="px-4 py-3 text-center">Aktionen</th>
                      </tr>
                    </thead>
                    <tbody>
                      {masterData.length === 0 ? (
                        <tr>
                          <td colSpan={10} className="px-6 py-16 text-center">
                            <div className="flex flex-col items-center justify-center gap-4">
                              <UserCheck className="w-16 h-16 text-slate-200" />
                              <div className="flex flex-col gap-1">
                                <p className="text-sm font-bold text-slate-600">Keine Stammdaten vorhanden</p>
                                <p className="text-xs text-slate-400 max-w-md mx-auto">
                                  Stammdaten legen Name, Verkehrsmittel, Entfernung (km), Maßnahme, Vergabenummer, Standort, Seminarleiter/in, Adresse und Aktenzeichen fest.
                                </p>
                              </div>
                              <button
                                onClick={handleAddMasterRow}
                                className="flex items-center gap-2 bg-red-700 hover:bg-red-800 text-white font-bold px-5 py-2.5 rounded-lg text-xs transition-all shadow-sm mt-2 cursor-pointer"
                              >
                                <Plus className="w-4 h-4" />
                                Tabelle öffnen &amp; Name anlegen
                              </button>
                            </div>
                          </td>
                        </tr>
                      ) : (
                        masterData.map((row, idx) => (
                            <tr key={`${row.id || 'master'}-${idx}`} className="border-b border-slate-100 hover:bg-slate-50/50 transition-colors">
                              <td className="px-3 py-2 border-r border-slate-100 font-semibold text-slate-800">
                                <input
                                  type="text"
                                  value={row.name}
                                  placeholder="Name eingeben..."
                                  onChange={(e) => handleMasterCellChange(row.id, 'name', e.target.value)}
                                  className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 font-semibold text-slate-800 px-1 rounded py-1"
                                />
                              </td>
                              <td className="px-3 py-2 border-r border-slate-100">
                                <select
                                  value={row.verkehrsmittel}
                                  onChange={(e) => handleMasterCellChange(row.id, 'verkehrsmittel', e.target.value)}
                                  className="bg-transparent border-none outline-none font-bold text-slate-700 py-1 px-1 rounded focus:bg-slate-100"
                                >
                                  <option value="Deutschlandticket">Deutschlandticket (5€/Tag)</option>
                                  <option value="Auto">Auto / Pkw (0,20€/km)</option>
                                  <option value="Einzelticket">Einzelticket (Belege)</option>
                                  <option value="Kein Anspruch">Kein Anspruch (0€)</option>
                                </select>
                              </td>
                              <td className="px-3 py-2 border-r border-slate-100 text-right">
                                <input
                                  type="number"
                                  value={row.km || ''}
                                  disabled={!/auto|pkw/i.test(row.verkehrsmittel)}
                                  onChange={(e) => handleMasterCellChange(row.id, 'km', parseFloat(e.target.value) || 0)}
                                  className={`w-16 text-right bg-transparent border-none focus:outline-none focus:bg-slate-100 font-semibold px-1 rounded py-1 ${
                                    !/auto|pkw/i.test(row.verkehrsmittel) ? 'opacity-30 cursor-not-allowed' : 'text-slate-800'
                                  }`}
                                />
                              </td>
                              <td className="px-3 py-2 border-r border-slate-100">
                                <input
                                  type="text"
                                  value={row.massnahme || ''}
                                  onChange={(e) => handleMasterCellChange(row.id, 'massnahme', e.target.value)}
                                  className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 text-slate-700 px-1 rounded py-1"
                                  placeholder="Frauenprojekt Schwäbisch Gmünd"
                                />
                              </td>
                              <td className="px-3 py-2 border-r border-slate-100">
                                <input
                                  type="text"
                                  value={row.vergabenummer || ''}
                                  onChange={(e) => handleMasterCellChange(row.id, 'vergabenummer', e.target.value)}
                                  className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 text-slate-700 px-1 rounded py-1"
                                  placeholder="Vergabenummer..."
                                />
                              </td>
                              <td className="px-3 py-2 border-r border-slate-100">
                                <input
                                  type="text"
                                  value={row.massnahmestandort || ''}
                                  onChange={(e) => handleMasterCellChange(row.id, 'massnahmestandort', e.target.value)}
                                  className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 text-slate-700 px-1 rounded py-1"
                                  placeholder="Standort..."
                                />
                              </td>
                              <td className="px-3 py-2 border-r border-slate-100">
                                <input
                                  type="text"
                                  value={row.seminarleiter || ''}
                                  onChange={(e) => handleMasterCellChange(row.id, 'seminarleiter', e.target.value)}
                                  className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 text-slate-700 px-1 rounded py-1"
                                  placeholder="Mrashaha Ahmad"
                                />
                              </td>
                              <td className="px-3 py-2 border-r border-slate-100">
                                <input
                                  type="text"
                                  value={row.adresse || [row.strasse, row.plzOrt].filter(Boolean).join(', ')}
                                  onChange={(e) => handleMasterCellChange(row.id, 'adresse', e.target.value)}
                                  className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 text-slate-700 px-1 rounded py-1"
                                  placeholder="Straße Nr., PLZ Ort"
                                />
                              </td>
                              <td className="px-3 py-2 border-r border-slate-100">
                                <input
                                  type="text"
                                  value={row.aktenzeichen || ''}
                                  onChange={(e) => handleMasterCellChange(row.id, 'aktenzeichen', e.target.value)}
                                  className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 text-slate-700 px-1 rounded py-1"
                                  placeholder="Aktenzeichen..."
                                />
                              </td>
                              <td className="px-3 py-2 text-center">
                                <button
                                  onClick={() => handleDeleteMasterRow(row.id)}
                                  className="p-1 hover:bg-red-50 rounded text-red-500 hover:text-red-700 transition-colors"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </td>
                            </tr>
                          ))
                      )}
                    </tbody>
                  </table>
                </div>
              )}

              {/* TAB 3: RECEIPTS GRID */}
              {inputTab === 'receipts' && (
                <table className="w-full text-xs text-left border-collapse min-w-[600px]">
                  <thead className="bg-slate-50 border-b border-slate-200 font-bold text-slate-400 uppercase text-[10px] tracking-widest sticky top-0">
                    <tr>
                      <th className="px-4 py-3 border-r border-slate-200">Datum</th>
                      <th className="px-4 py-3 border-r border-slate-200">Name TNin</th>
                      <th className="px-4 py-3 border-r border-slate-200">Betrag (€)</th>
                      <th className="px-4 py-3 border-r border-slate-200">Nachweis-Link / Name</th>
                      <th className="px-4 py-3 border-r border-slate-200">Status</th>
                      <th className="px-4 py-3 border-r border-slate-200">Notizen</th>
                      <th className="px-4 py-3 text-center">Aktionen</th>
                    </tr>
                  </thead>
                  <tbody>
                    {receipts.length === 0 ? (
                      <tr>
                        <td colSpan={7} className="px-6 py-12 text-center text-slate-400">
                          <FileText className="w-12 h-12 mx-auto text-slate-300 mb-2" />
                          Keine Einzelticket-Nachweise geladen.
                        </td>
                      </tr>
                    ) : (
                      receipts.map((row, idx) => (
                        <tr key={`${row.id || 'receipt'}-${idx}`} className="border-b border-slate-100 hover:bg-slate-50/50 transition-colors">
                          <td className="px-4 py-2 border-r border-slate-100 font-semibold text-slate-800">
                            <input
                              type="text"
                              value={row.datum}
                              onChange={(e) => handleReceiptCellChange(row.id, 'datum', e.target.value)}
                              className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 text-slate-800 px-1 rounded py-1"
                            />
                          </td>
                          <td className="px-4 py-2 border-r border-slate-100 font-semibold text-slate-800">
                            <input
                              type="text"
                              value={row.name}
                              onChange={(e) => handleReceiptCellChange(row.id, 'name', e.target.value)}
                              className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 px-1 rounded py-1 font-semibold"
                            />
                          </td>
                          <td className="px-4 py-2 border-r border-slate-100 text-right font-semibold">
                            <input
                              type="number"
                              step="0.01"
                              value={row.betrag}
                              onChange={(e) => handleReceiptCellChange(row.id, 'betrag', parseFloat(e.target.value) || 0)}
                              className="w-20 text-right bg-transparent border-none focus:outline-none focus:bg-slate-100 text-slate-900 px-1 rounded py-1 font-bold"
                            />
                          </td>
                          <td className="px-4 py-2 border-r border-slate-100 text-slate-500 font-mono">
                            <input
                              type="text"
                              value={row.nachweis}
                              onChange={(e) => handleReceiptCellChange(row.id, 'nachweis', e.target.value)}
                              className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 text-slate-500 font-mono px-1 rounded py-1"
                            />
                          </td>
                          <td className="px-4 py-2 border-r border-slate-100">
                            <select
                              value={row.status}
                              onChange={(e) => handleReceiptCellChange(row.id, 'status', e.target.value)}
                              className={`bg-transparent border-none outline-none font-bold rounded py-1 px-1 focus:bg-slate-100 ${
                                row.status === 'Vollständig'
                                  ? 'text-emerald-700 bg-emerald-50/50'
                                  : 'text-amber-700 bg-amber-50/50'
                              }`}
                            >
                              <option value="Vollständig" className="text-emerald-700">Vollständig</option>
                              <option value="Nachweis fehlt" className="text-amber-700">Nachweis fehlt</option>
                            </select>
                          </td>
                          <td className="px-4 py-2 border-r border-slate-100">
                            <input
                              type="text"
                              value={row.notizen}
                              onChange={(e) => handleReceiptCellChange(row.id, 'notizen', e.target.value)}
                              className="w-full bg-transparent border-none focus:outline-none focus:bg-slate-100 text-slate-500 px-1 rounded py-1"
                              placeholder="..."
                            />
                          </td>
                          <td className="px-4 py-2 text-center">
                            <button
                              onClick={() => handleDeleteReceiptRow(row.id)}
                              className="p-1 hover:bg-red-50 rounded text-red-500 hover:text-red-700 transition-colors"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              )}

              {/* TAB 4: CLOUD STORAGE PANEL */}
              {inputTab === 'saved' && (
                <div className="p-5 flex flex-col gap-6 bg-slate-50/20 min-h-[400px]">
                  
                  {/* Part 1: Save current workspace */}
                  <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-sm flex flex-col gap-3">
                    <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wider flex items-center gap-1.5">
                      <Save className="w-3.5 h-3.5 text-red-700" />
                      Aktuellen Stand in der Cloud speichern
                    </h3>
                    
                    {selectedRecordId ? (
                      <div className="bg-red-50/50 border border-red-100 rounded p-2.5 text-xs text-red-800 flex items-center justify-between">
                        <div>
                          <strong>Aktiver Datensatz:</strong> {savedRecords.find(r => r.id === selectedRecordId)?.title || newRecordTitle}
                        </div>
                        <button
                          onClick={() => {
                            setSelectedRecordId(null);
                            setNewRecordTitle(`Abrechnung ${monthNamesDe[selectedMonth]} ${selectedYear}`);
                            triggerFeedback('Datensatz-Auswahl aufgehoben. Bereit zum Speichern als neu.', 'success');
                          }}
                          className="text-[10px] uppercase font-extrabold tracking-wider underline hover:text-red-950"
                        >
                          Als neu speichern
                        </button>
                      </div>
                    ) : null}

                    <div className="flex flex-col md:flex-row gap-3">
                      <div className="flex-1 flex flex-col gap-1">
                        <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">
                          Name / Bezeichnung der Abrechnung
                        </label>
                        <input
                          type="text"
                          value={newRecordTitle}
                          onChange={(e) => setNewRecordTitle(e.target.value)}
                          placeholder="z.B. Abrechnung September 2026"
                          className="bg-white border border-slate-200 rounded p-2 text-xs font-semibold outline-none focus:border-red-600 w-full"
                        />
                      </div>
                      
                      <div className="flex items-end">
                        <button
                          onClick={() => handleSaveToFirestore()}
                          disabled={isLoadingRecords}
                          className="w-full md:w-auto flex items-center justify-center gap-1.5 bg-red-700 hover:bg-red-800 disabled:bg-red-400 text-white font-bold px-4 py-2.5 rounded text-xs transition-colors uppercase tracking-wider h-[38px] whitespace-nowrap cursor-pointer shadow-sm"
                        >
                          {isLoadingRecords ? (
                            <RefreshCw className="w-3.5 h-3.5 animate-spin" />
                          ) : (
                            <Save className="w-3.5 h-3.5" />
                          )}
                          {selectedRecordId ? 'Aktualisieren' : 'In Cloud sichern'}
                        </button>
                      </div>
                    </div>
                    <p className="text-[10px] text-slate-400">
                      Dies speichert alle aktuellen Tabelleneinträge (Anwesenheit, Stammdaten, Belege) sowie die Tarifeinstellungen verschlüsselt in der Cloud-Datenbank.
                    </p>
                  </div>

                  {/* Part 2: Saved snapshot list */}
                  <div className="flex flex-col gap-2.5">
                    <div className="flex justify-between items-center">
                      <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest flex items-center gap-1.5">
                        <Database className="w-3.5 h-3.5 text-slate-400" />
                        Gespeicherte Abrechnungen ({savedRecords.length})
                      </h3>
                      <button
                        onClick={fetchSavedRecords}
                        disabled={isLoadingRecords}
                        className="p-1.5 hover:bg-slate-100 rounded text-slate-400 hover:text-slate-700 transition-colors"
                        title="Liste aktualisieren"
                      >
                        <RefreshCw className={`w-3.5 h-3.5 ${isLoadingRecords ? 'animate-spin' : ''}`} />
                      </button>
                    </div>

                    {isLoadingRecords && savedRecords.length === 0 ? (
                      <div className="flex flex-col items-center justify-center py-12 text-slate-400 border border-dashed border-slate-200 rounded bg-white">
                        <RefreshCw className="w-8 h-8 text-slate-300 animate-spin mb-2" />
                        Lade Abrechnungen aus der Cloud...
                      </div>
                    ) : savedRecords.length === 0 ? (
                      <div className="flex flex-col items-center justify-center py-12 text-slate-400 border border-dashed border-slate-200 rounded bg-white">
                        <Database className="w-10 h-10 text-slate-300 mb-2" />
                        <p className="text-xs font-semibold text-slate-500">Keine gespeicherten Abrechnungen gefunden</p>
                        <p className="text-[10px] text-slate-400 mt-1">Speichern Sie Ihren ersten Stand oben, um ihn hier zu verwalten.</p>
                      </div>
                    ) : (
                      <div className="grid grid-cols-1 gap-3">
                        {savedRecords.map((record) => {
                          const isCurrent = record.id === selectedRecordId;
                          let formattedDate = "";
                          try {
                            const dateObj = record.updatedAt?.seconds 
                              ? new Date(record.updatedAt.seconds * 1000) 
                              : record.createdAt?.seconds 
                              ? new Date(record.createdAt.seconds * 1000) 
                              : record.createdAt 
                              ? new Date(record.createdAt) 
                              : new Date();
                            formattedDate = dateObj.toLocaleDateString('de-DE', {
                              day: '2-digit',
                              month: '2-digit',
                              year: 'numeric',
                              hour: '2-digit',
                              minute: '2-digit'
                            });
                          } catch (e) {
                            formattedDate = "Unbekanntes Datum";
                          }

                          return (
                            <div 
                              key={record.id} 
                              className={`bg-white border rounded-lg p-4 shadow-sm flex flex-col md:flex-row md:items-center justify-between gap-4 transition-all ${
                                isCurrent 
                                  ? 'border-red-600 ring-1 ring-red-600/20 bg-red-50/5' 
                                  : 'border-slate-200 hover:border-slate-300'
                              }`}
                            >
                              <div className="flex-1 min-w-0">
                                <div className="flex items-center gap-2">
                                  <h4 className="font-bold text-xs text-slate-800 truncate">
                                    {record.title}
                                  </h4>
                                  {isCurrent && (
                                    <span className="text-[8px] bg-red-100 text-red-700 font-bold px-1.5 py-0.5 rounded uppercase tracking-wider">
                                      Geladen
                                    </span>
                                  )}
                                </div>
                                <div className="flex flex-wrap items-center gap-x-3 gap-y-1 mt-1.5 text-[10px] text-slate-500 font-medium">
                                  <span className="flex items-center gap-1">
                                    <Calendar className="w-3 h-3 text-slate-400" />
                                    {monthNamesDe[record.selectedMonth] || 'Unbekannt'} {record.selectedYear || ''}
                                  </span>
                                  <span className="text-slate-300">|</span>
                                  <span className="font-semibold text-slate-700">
                                    {record.activePayoutsCount || 0} Empfängerinnen
                                  </span>
                                  <span className="text-slate-300">|</span>
                                  <span className="font-bold text-red-700">
                                    {(record.totalPayoutSum || 0).toFixed(2).replace('.', ',')} €
                                  </span>
                                </div>
                                <div className="text-[9px] text-slate-400 mt-1 font-mono">
                                  Gespeichert: {formattedDate}
                                </div>
                              </div>

                              <div className="flex items-center gap-2 self-end md:self-center">
                                <button
                                  onClick={() => handleLoadRecord(record)}
                                  className="flex items-center gap-1 text-[10px] font-bold text-red-700 hover:text-white bg-red-50 hover:bg-red-700 px-3 py-1.5 rounded transition-all uppercase tracking-wider border border-red-200/50 cursor-pointer"
                                >
                                  <FolderOpen className="w-3 h-3" />
                                  Öffnen
                                </button>
                                <button
                                  onClick={() => handleDeleteRecord(record.id, record.title)}
                                  className="flex items-center gap-1 text-[10px] font-bold text-red-600 hover:text-white bg-red-50 hover:bg-red-600 px-2.5 py-1.5 rounded transition-all uppercase tracking-wider border border-red-200/50 cursor-pointer"
                                  title="Löschen"
                                >
                                  <Trash2 className="w-3 h-3" />
                                </button>
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>

                </div>
              )}

              {/* TAB 5: CONTROL PANEL & RATES (Steuerung & Tarife) */}
              {inputTab === 'settings' && (
                <div className="p-5 flex flex-col gap-6 bg-slate-50/30 min-h-[420px]">
                  
                  {/* Top Notification / Banner */}
                  <div className="bg-rose-50/80 border border-rose-200 rounded-lg p-3.5 flex items-start gap-3">
                    <div className="p-1 bg-rose-100 rounded text-rose-700 mt-0.5">
                      <Sliders className="w-4 h-4" />
                    </div>
                    <div className="flex-1 text-xs">
                      <h4 className="font-bold text-rose-900 mb-0.5">Zentrale Tarif- und Berechnungssteuerung</h4>
                      <p className="text-rose-800 text-[11px] leading-relaxed">
                        Alle hier eingestellten Beträge, Tagessätze und Abrechnungsregeln werden <strong>in Echtzeit</strong> auf die Berechnungen aller Teilnehmerinnen, die Auszahlungstabellen und den Excel-Export (.xlsx) angewendet.
                      </p>
                    </div>
                  </div>

                  <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                    
                    {/* CARD 1: Deutschlandticket & Deckelung */}
                    <div className="bg-white border border-slate-200 rounded-xl p-4 shadow-sm flex flex-col gap-4">
                      <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
                        <div className="flex items-center gap-2">
                          <div className="w-7 h-7 rounded-lg bg-red-50 text-red-700 flex items-center justify-center font-bold text-xs">
                            €
                          </div>
                          <div>
                            <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wider">Deutschlandticket & Deckel</h3>
                            <p className="text-[10px] text-slate-400">Höchstbetrag & Tagespauschale für ÖPNV</p>
                          </div>
                        </div>
                      </div>

                      {/* Ticket Price Cap Input */}
                      <div className="flex flex-col gap-2">
                        <label className="text-[11px] font-bold text-slate-700 flex items-center justify-between">
                          <span>Maximaler Ticketpreis / Deckel</span>
                          <span className="text-[10px] text-slate-400 font-normal">Monatliche Höchstgrenze</span>
                        </label>
                        <div className="relative flex items-center">
                          <input
                            type="number"
                            step="0.50"
                            min="0"
                            value={appSettings.deutschlandTicketCap}
                            onChange={(e) => {
                              const val = parseFloat(e.target.value);
                              setAppSettings(prev => ({
                                ...prev,
                                deutschlandTicketCap: isNaN(val) ? 0 : Math.max(0, val)
                              }));
                            }}
                            className="w-full bg-slate-50 border border-slate-200 rounded-lg py-2 pl-3 pr-10 text-sm font-bold text-slate-800 outline-none focus:bg-white focus:border-red-600 focus:ring-1 focus:ring-red-600/20"
                          />
                          <span className="absolute right-3 font-bold text-xs text-slate-400 pointer-events-none">€</span>
                        </div>

                        {/* Quick Preset Buttons for Cap */}
                        <div className="flex flex-wrap gap-1.5 mt-1">
                          <span className="text-[10px] text-slate-400 self-center mr-1">Schnellwahl:</span>
                          {[
                            { label: '63,00 € (Standard)', value: 63.00 },
                            { label: '58,00 € (D-Ticket 2025)', value: 58.00 },
                            { label: '49,00 € (Klassisch)', value: 49.00 },
                            { label: '29,00 € (Sozialticket)', value: 29.00 }
                          ].map(preset => (
                            <button
                              key={preset.value}
                              type="button"
                              onClick={() => setAppSettings(prev => ({ ...prev, deutschlandTicketCap: preset.value }))}
                              className={`text-[10px] px-2 py-0.5 rounded font-semibold transition-all border ${
                                appSettings.deutschlandTicketCap === preset.value
                                  ? 'bg-red-700 text-white border-red-700 shadow-sm'
                                  : 'bg-slate-100 hover:bg-slate-200 text-slate-600 border-slate-200'
                              }`}
                            >
                              {preset.label}
                            </button>
                          ))}
                        </div>
                      </div>

                      {/* Toggle Cap Feature */}
                      <div className="pt-2 border-t border-slate-100 flex items-start gap-2.5">
                        <input
                          type="checkbox"
                          id="setting-enable-cap"
                          checked={appSettings.enableCap}
                          onChange={(e) => setAppSettings(prev => ({ ...prev, enableCap: e.target.checked }))}
                          className="w-4 h-4 rounded text-red-700 focus:ring-red-600 mt-0.5 cursor-pointer"
                        />
                        <label htmlFor="setting-enable-cap" className="text-[11px] text-slate-700 leading-tight cursor-pointer">
                          <strong className="block font-bold">Deckelung aktiv anwenden</strong>
                          <span className="text-[10px] text-slate-400 block mt-0.5">
                            {appSettings.enableCap 
                              ? `Fahrtkosten über ${appSettings.deutschlandTicketCap.toFixed(2).replace('.', ',')} € werden auf den Deckelbetrag begrenzt.`
                              : 'Keine Deckelung: Tatsächlich errechneter Gesamtbetrag wird ohne Höchstgrenze ausgezahlt.'}
                          </span>
                        </label>
                      </div>

                      {/* Daily Rate Input */}
                      <div className="pt-2 border-t border-slate-100 flex flex-col gap-2">
                        <label className="text-[11px] font-bold text-slate-700 flex items-center justify-between">
                          <span>Tagessatz Deutschlandticket</span>
                          <span className="text-[10px] text-slate-400 font-normal">Pro Präsenztag</span>
                        </label>
                        <div className="relative flex items-center">
                          <input
                            type="number"
                            step="0.50"
                            min="0"
                            value={appSettings.deutschlandTicketDailyRate}
                            onChange={(e) => {
                              const val = parseFloat(e.target.value);
                              setAppSettings(prev => ({
                                ...prev,
                                deutschlandTicketDailyRate: isNaN(val) ? 0 : Math.max(0, val)
                              }));
                            }}
                            className="w-full bg-slate-50 border border-slate-200 rounded-lg py-2 pl-3 pr-14 text-sm font-bold text-slate-800 outline-none focus:bg-white focus:border-red-600 focus:ring-1 focus:ring-red-600/20"
                          />
                          <span className="absolute right-3 font-bold text-xs text-slate-400 pointer-events-none">€ / Tag</span>
                        </div>
                        <div className="flex flex-wrap gap-1.5 mt-0.5">
                          <span className="text-[10px] text-slate-400 self-center mr-1">Schnellwahl:</span>
                          {[
                            { label: '5,00 € (Standard)', value: 5.00 },
                            { label: '6,00 €', value: 6.00 },
                            { label: '4,00 €', value: 4.00 },
                            { label: '3,00 €', value: 3.00 }
                          ].map(preset => (
                            <button
                              key={preset.value}
                              type="button"
                              onClick={() => setAppSettings(prev => ({ ...prev, deutschlandTicketDailyRate: preset.value }))}
                              className={`text-[10px] px-2 py-0.5 rounded font-semibold transition-all border ${
                                appSettings.deutschlandTicketDailyRate === preset.value
                                  ? 'bg-red-700 text-white border-red-700 shadow-sm'
                                  : 'bg-slate-100 hover:bg-slate-200 text-slate-600 border-slate-200'
                              }`}
                            >
                              {preset.label}
                            </button>
                          ))}
                        </div>
                        <p className="text-[10px] text-slate-400 mt-0.5">
                          Berechnung: <code>Zahlungstage × {appSettings.deutschlandTicketDailyRate.toFixed(2).replace('.', ',')} €</code> (maximal {appSettings.deutschlandTicketCap.toFixed(2).replace('.', ',')} € bei aktiver Deckelung).
                        </p>
                      </div>
                    </div>

                    {/* CARD 2: PKW / Auto Kilometerpauschale */}
                    <div className="bg-white border border-slate-200 rounded-xl p-4 shadow-sm flex flex-col gap-4">
                      <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
                        <div className="flex items-center gap-2">
                          <div className="w-7 h-7 rounded-lg bg-rose-50 text-rose-700 flex items-center justify-center font-bold text-xs">
                            KM
                          </div>
                          <div>
                            <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wider">PKW / Auto Pauschale</h3>
                            <p className="text-[10px] text-slate-400">Kilometersatz für Auto-Fahrten</p>
                          </div>
                        </div>
                      </div>

                      {/* KM Rate Input */}
                      <div className="flex flex-col gap-2">
                        <label className="text-[11px] font-bold text-slate-700 flex items-center justify-between">
                          <span>Kilometersatz (Hin- & Rückfahrt)</span>
                          <span className="text-[10px] text-slate-400 font-normal">Pauschale je km</span>
                        </label>
                        <div className="relative flex items-center">
                          <input
                            type="number"
                            step="0.01"
                            min="0"
                            value={appSettings.carKmRate}
                            onChange={(e) => {
                              const val = parseFloat(e.target.value);
                              setAppSettings(prev => ({
                                ...prev,
                                carKmRate: isNaN(val) ? 0 : Math.max(0, val)
                              }));
                            }}
                            className="w-full bg-slate-50 border border-slate-200 rounded-lg py-2 pl-3 pr-14 text-sm font-bold text-slate-800 outline-none focus:bg-white focus:border-red-600 focus:ring-1 focus:ring-red-600/20"
                          />
                          <span className="absolute right-3 font-bold text-xs text-slate-400 pointer-events-none">€ / km</span>
                        </div>

                        {/* Quick Preset Buttons for KM */}
                        <div className="flex flex-wrap gap-1.5 mt-1">
                          <span className="text-[10px] text-slate-400 self-center mr-1">Schnellwahl:</span>
                          {[
                            { label: '0,20 € / km (Standard)', value: 0.20 },
                            { label: '0,30 € / km (BRKG)', value: 0.30 },
                            { label: '0,35 € / km', value: 0.35 },
                            { label: '0,38 € / km (Erhöht)', value: 0.38 }
                          ].map(preset => (
                            <button
                              key={preset.value}
                              type="button"
                              onClick={() => setAppSettings(prev => ({ ...prev, carKmRate: preset.value }))}
                              className={`text-[10px] px-2 py-0.5 rounded font-semibold transition-all border ${
                                appSettings.carKmRate === preset.value
                                  ? 'bg-red-700 text-white border-red-700 shadow-sm'
                                  : 'bg-slate-100 hover:bg-slate-200 text-slate-600 border-slate-200'
                              }`}
                            >
                              {preset.label}
                            </button>
                          ))}
                        </div>
                      </div>

                      <div className="bg-slate-50 rounded-lg p-3 border border-slate-100 text-[11px] text-slate-600 flex flex-col gap-1">
                        <strong className="text-slate-800 font-semibold">Berechnungsformel für PKW:</strong>
                        <div className="font-mono text-slate-700 bg-white p-1.5 rounded border border-slate-200 text-[10px]">
                          Erstattung = Zahlungstage × km × {appSettings.carKmRate.toFixed(2).replace('.', ',')} €
                        </div>
                        <span className="text-[10px] text-slate-400">
                          (Kilometerangabe wird aus den Stammdaten für Hin- & Rückweg übernommen)
                        </span>
                      </div>

                      {/* Organization & Transfer defaults */}
                      <div className="pt-2 border-t border-slate-100 flex flex-col gap-2">
                        <label className="text-[11px] font-bold text-slate-700">
                          Maßnahme / Organisation (C3)
                        </label>
                        <input
                          type="text"
                          value={appSettings.organizationName}
                          onChange={(e) => {
                            const name = e.target.value;
                            setAppSettings(prev => ({ ...prev, organizationName: name }));
                          }}
                          className="w-full bg-slate-50 border border-slate-200 rounded-lg py-1.5 px-3 text-xs font-semibold text-slate-800 outline-none focus:bg-white focus:border-red-600"
                        />
                      </div>
                    </div>

                    {/* CARD 3: Präsenzcodes & Buchstaben für Anwesenheit */}
                    <div className="bg-white border border-slate-200 rounded-xl p-4 shadow-sm flex flex-col gap-4 md:col-span-2">
                      <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
                        <div className="flex items-center gap-2">
                          <div className="w-7 h-7 rounded-lg bg-red-50 text-red-700 flex items-center justify-center font-bold text-xs">
                            E/AG/F
                          </div>
                          <div>
                            <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wider">Abrechenbare Präsenzcodes (E, AG, EG, F, G)</h3>
                            <p className="text-[10px] text-slate-400">Nur diese Codes in der Anwesenheitsliste erzeugen einen abrechenbaren Tag</p>
                          </div>
                        </div>
                        <div className="flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => {
                              setAppSettings(prev => ({
                                ...prev,
                                allowedPresenceCodes: ['E', 'AG', 'EG', 'F', 'G']
                              }));
                              triggerFeedback('Präsenzcodes auf E, AG, EG, F, G zurückgesetzt.', 'success');
                            }}
                            className="text-[10px] font-semibold text-slate-500 hover:text-red-700 bg-slate-100 hover:bg-red-50 px-2 py-1 rounded transition-colors"
                          >
                            Standard (E, AG, EG, F, G)
                          </button>
                        </div>
                      </div>

                      <div className="flex flex-col gap-3">
                        <label className="text-[11px] font-bold text-slate-700 flex items-center justify-between">
                          <span>Aktive Präsenz-Buchstaben (durch Komma oder Leerzeichen getrennt):</span>
                          <span className="text-[10px] text-red-700 font-semibold">
                            {(appSettings.allowedPresenceCodes || ['E', 'AG', 'EG', 'F', 'G']).length} Code(s) aktiv
                          </span>
                        </label>

                        <div className="flex items-center gap-2">
                          <input
                            type="text"
                            value={(appSettings.allowedPresenceCodes || ['E', 'AG', 'EG', 'F', 'G']).join(', ')}
                            onChange={(e) => {
                              const raw = e.target.value;
                              const parsedCodes = raw
                                .split(/[,;\s]+/)
                                .map(c => c.trim().toUpperCase())
                                .filter(c => c.length > 0);
                              setAppSettings(prev => ({
                                ...prev,
                                allowedPresenceCodes: parsedCodes
                              }));
                            }}
                            placeholder="E, AG, EG, F, G"
                            className="w-full bg-slate-50 border border-slate-200 rounded-lg py-2 px-3 text-sm font-bold text-red-900 tracking-wider outline-none focus:bg-white focus:border-red-600 font-mono"
                          />
                        </div>

                        {/* Quick Selection Chips */}
                        <div className="flex flex-wrap items-center gap-2 pt-1">
                          <span className="text-[10px] text-slate-400 font-medium">Häufige Codes an-/abwählen:</span>
                          {['E', 'AG', 'EG', 'F', 'G', 'A', 'P', 'VG'].map((code) => {
                            const current = (appSettings.allowedPresenceCodes || ['E', 'AG', 'EG', 'F', 'G']).map(c => c.toUpperCase());
                            const isActive = current.includes(code);
                            return (
                              <button
                                key={code}
                                type="button"
                                onClick={() => {
                                  let nextCodes: string[];
                                  if (isActive) {
                                    nextCodes = current.filter(c => c !== code);
                                  } else {
                                    nextCodes = [...current, code];
                                  }
                                  setAppSettings(prev => ({
                                    ...prev,
                                    allowedPresenceCodes: nextCodes
                                  }));
                                }}
                                className={`text-xs px-2.5 py-1 rounded font-bold transition-all border ${
                                  isActive
                                    ? 'bg-red-700 text-white border-red-700 shadow-sm'
                                    : 'bg-white text-slate-600 border-slate-200 hover:border-slate-300 hover:bg-slate-50'
                                }`}
                              >
                                {isActive ? `✓ ${code}` : `+ ${code}`}
                              </button>
                            );
                          })}
                        </div>

                        <p className="text-[11px] text-slate-500 bg-slate-50 p-2.5 rounded-lg border border-slate-100 leading-relaxed">
                          <strong>Hinweis:</strong> Es werden ausschließlich Tage mit diesen ganzen Codes (<code>{(appSettings.allowedPresenceCodes || ['E', 'AG', 'EG', 'F', 'G']).join(', ')}</code>) als physische Anwesenheit berechnet. Digitale Termine (z.B. <code>G-D</code>, <code>E-D</code>, <code>AG-D</code>) und unentschuldigte Fehltage (<code>UE</code>) bleiben stets ausgeschlossen.
                        </p>
                      </div>
                    </div>

                    {/* CARD 4: Fehlzeiten- & Krankheitsregeln */}
                    <div className="bg-white border border-slate-200 rounded-xl p-4 shadow-sm flex flex-col gap-4 md:col-span-2">
                      <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
                        <div className="flex items-center gap-2">
                          <div className="w-7 h-7 rounded-lg bg-rose-50 text-rose-700 flex items-center justify-center font-bold text-xs">
                            <ShieldCheck className="w-4 h-4" />
                          </div>
                          <div>
                            <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wider">Fehlzeiten- & Krankheitsregeln (AUB / OAW)</h3>
                            <p className="text-[10px] text-slate-400">Vergütung für entschuldigte Krankheitswochen</p>
                          </div>
                        </div>
                      </div>

                      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                        {/* Rule 1: Sick week activation */}
                        <div className="border border-slate-200/80 rounded-lg p-3 flex items-start gap-3 bg-slate-50/40">
                          <input
                            type="checkbox"
                            id="setting-aub-rule"
                            checked={appSettings.enableAubOawRule}
                            onChange={(e) => setAppSettings(prev => ({ ...prev, enableAubOawRule: e.target.checked }))}
                            className="w-4 h-4 rounded text-red-700 focus:ring-red-600 mt-0.5 cursor-pointer"
                          />
                          <label htmlFor="setting-aub-rule" className="text-xs text-slate-700 leading-snug cursor-pointer">
                            <strong className="block font-bold text-slate-800 mb-0.5">Volle Krankheitswoche (Mo–Fr) = 1 Zahlungstag</strong>
                            <span className="text-[11px] text-slate-500 block leading-relaxed">
                              Wenn eine Teilnehmerin an <strong>allen 5 Werktagen (Mo–Fr)</strong> einer Kalenderwoche <code>AUB</code> oder <code>OAW</code> hat, zählt diese Woche als <strong>1 Zahlungstag</strong> (x am 1. Tag der Woche im Monat).
                            </span>
                          </label>
                        </div>

                        {/* Rule 2: Ignore digital during AUB */}
                        <div className="border border-slate-200/80 rounded-lg p-3 flex items-start gap-3 bg-slate-50/40">
                          <input
                            type="checkbox"
                            id="setting-digital-aub"
                            checked={appSettings.ignoreDigitalOnAub}
                            onChange={(e) => setAppSettings(prev => ({ ...prev, ignoreDigitalOnAub: e.target.checked }))}
                            className="w-4 h-4 rounded text-red-700 focus:ring-red-600 mt-0.5 cursor-pointer"
                          />
                          <label htmlFor="setting-digital-aub" className="text-xs text-slate-700 leading-snug cursor-pointer">
                            <strong className="block font-bold text-slate-800 mb-0.5">Digitale Teilnahme (G-D) bei AUB ignorieren</strong>
                            <span className="text-[11px] text-slate-500 block leading-relaxed">
                              Tage mit <code>G-D</code> zusammen mit <code>AUB</code>/<code>OAW</code> werden nicht vergütet. Ein Präsenzcode in derselben Zelle (z.B. <code>AUB/F</code>) wird vergütet.
                            </span>
                          </label>
                        </div>
                      </div>

                      {/* Summary indicator */}
                      <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-100 text-xs">
                        <div className="flex items-center gap-2 text-slate-600 text-[11px]">
                          <Check className="w-4 h-4 text-emerald-600" />
                          <span>Aktuelle Einstellungen aktiv: Deckel <strong>{appSettings.deutschlandTicketCap.toFixed(2).replace('.', ',')} €</strong> | Tagessatz <strong>{appSettings.deutschlandTicketDailyRate.toFixed(2).replace('.', ',')} €</strong> | Codes: <strong>{(appSettings.allowedPresenceCodes || ['E', 'F', 'G']).join(', ')}</strong></span>
                        </div>
                        <button
                          type="button"
                          onClick={() => {
                            if (window.confirm('Möchten Sie alle Einstellungen auf die Standardwerte zurücksetzen?')) {
                              setAppSettings(DEFAULT_APP_SETTINGS);
                              triggerFeedback('Einstellungen wurden auf Standardvorgaben zurückgesetzt.', 'success');
                            }
                          }}
                          className="flex items-center gap-1.5 text-xs text-slate-500 hover:text-slate-800 font-semibold px-2.5 py-1 rounded bg-slate-100 hover:bg-slate-200 transition-colors"
                        >
                          <RotateCcw className="w-3.5 h-3.5" />
                          Auf Standardwerte zurücksetzen
                        </button>
                      </div>

                    </div>

                  </div>

                </div>
              )}
            </div>
          </div>
        </section>

        {/* Right Column: Calculated Results & Excel Workbook Output (12/12 cols) */}
        <section className="lg:col-span-12 flex flex-col gap-6">
          <div className="bg-white border border-red-100 rounded-xl shadow-sm overflow-hidden flex flex-col h-full min-h-[500px]">
            
            {/* Result Panel Headers */}
            <div className="bg-red-50/40 border-b border-red-100 p-3 flex flex-wrap gap-2 items-center justify-between">
              <div className="flex flex-wrap gap-1 bg-red-50/80 p-1 rounded-lg border border-red-100">
                <button
                  onClick={() => setResultTab('excel')}
                  className={`flex items-center gap-1.5 px-3 py-1.5 rounded-md text-[10px] font-bold uppercase tracking-widest transition-all cursor-pointer ${
                    resultTab === 'excel'
                      ? 'bg-white text-red-800 shadow-sm border border-red-200'
                      : 'text-slate-600 hover:text-red-700'
                  }`}
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  Vorlage &amp; Excel (.xlsx)
                </button>

                <button
                  onClick={() => setResultTab('details')}
                  className={`flex items-center gap-1.5 px-3 py-1.5 rounded-md text-[10px] font-bold uppercase tracking-widest transition-all cursor-pointer ${
                    resultTab === 'details'
                      ? 'bg-white text-red-800 shadow-sm border border-red-200'
                      : 'text-slate-600 hover:text-red-700'
                  }`}
                >
                  <Info className="w-3.5 h-3.5" />
                  Prüfpfade
                </button>

                <button
                  onClick={() => setResultTab('anomalies')}
                  className={`flex items-center gap-1.5 px-3 py-1.5 rounded-md text-[10px] font-bold uppercase tracking-widest transition-all cursor-pointer ${
                    resultTab === 'anomalies'
                      ? 'bg-white text-red-800 shadow-sm border border-red-200'
                      : 'text-slate-600 hover:text-red-700'
                  }`}
                >
                  <AlertTriangle className="w-3.5 h-3.5" />
                  Warnungen ({anomalies.length})
                </button>
              </div>

              <button
                onClick={handleDownloadExcelWorkbook}
                disabled={activePayouts.length === 0 || isGeneratingExcel}
                className="flex items-center gap-2 bg-red-700 hover:bg-red-800 disabled:bg-slate-300 text-white font-bold px-4 py-2 rounded-lg text-xs transition-all uppercase tracking-wider shadow-sm cursor-pointer disabled:cursor-not-allowed"
              >
                {isGeneratingExcel ? (
                  <RefreshCw className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Download className="w-3.5 h-3.5" />
                )}
                Excel (.xlsx) herunterladen
              </button>
            </div>

            {/* Live Financial Metrics Banner */}
            <div className="bg-gradient-to-r from-red-50 via-rose-50/50 to-white border-b border-red-100 p-4 flex justify-between items-center">
              <div>
                <span className="text-[10px] uppercase font-bold text-red-800 tracking-widest">Auszahlungssumme ({monthNamesDe[selectedMonth]} {selectedYear})</span>
                <p className="text-2xl font-black text-red-700 mt-0.5">{totalPayoutSum.toFixed(2).replace('.', ',')} €</p>
              </div>
              <div className="text-right">
                <span className="text-[10px] uppercase font-bold text-slate-400 tracking-widest">Teilnehmerinnen (Blätter)</span>
                <p className="text-lg font-bold text-slate-800 mt-0.5">{results.length} ({activePayouts.length} mit Betrag &gt; 0 €)</p>
              </div>
            </div>

            {/* TAB VIEWPORT */}
            <div className="p-4 flex-1 overflow-y-auto">
              {/* TAB 1: OUTPUT BERECHNUNGSTABELLE */}
              {resultTab === 'table' && (
                <div className="flex flex-col gap-4">
                  <div className="flex flex-wrap justify-between items-center gap-2">
                    <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">A. Berechnungstabelle</span>
                    <div className="flex flex-wrap gap-1.5 no-print">
                      <button
                        onClick={handleCopyMarkdown}
                        disabled={results.length === 0}
                        className="flex items-center gap-1 text-[10px] font-bold text-slate-700 hover:text-slate-800 bg-slate-100 hover:bg-slate-200 px-2.5 py-1.5 border border-slate-200 rounded transition-colors disabled:opacity-50 disabled:cursor-not-allowed uppercase tracking-wider cursor-pointer"
                      >
                        <Copy className="w-3 h-3" />
                        Markdown
                      </button>
                      <button
                        onClick={handleExportExcelCalculations}
                        disabled={results.length === 0}
                        className="flex items-center gap-1 text-[10px] font-bold text-red-700 hover:text-white bg-red-50 hover:bg-red-700 px-2.5 py-1.5 border border-red-200 rounded transition-all disabled:opacity-50 disabled:cursor-not-allowed uppercase tracking-wider cursor-pointer"
                        title="Zusammenfassung als CSV herunterladen"
                      >
                        <FileSpreadsheet className="w-3 h-3" />
                        CSV
                      </button>
                      <button
                        onClick={handleDownloadCalculationsPdf}
                        disabled={activePayouts.length === 0}
                        className="flex items-center gap-1 text-[10px] font-bold text-red-700 hover:text-white bg-red-50 hover:bg-red-700 px-2.5 py-1.5 border border-red-200 rounded transition-all disabled:opacity-50 disabled:cursor-not-allowed uppercase tracking-wider cursor-pointer"
                        title="Als PDF herunterladen"
                      >
                        <Printer className="w-3 h-3" />
                        PDF herunterladen
                      </button>
                    </div>
                  </div>

                  {/* Print-only Header */}
                  <div className="print-only print-header hidden">
                    <div className="flex justify-between items-start">
                      <div>
                        <h1 className="text-lg font-black text-slate-900 uppercase tracking-wide">Fahrtkosten-Abrechnungstabelle</h1>
                        <p className="text-[11px] text-slate-500 font-bold uppercase mt-0.5">Frauenprojekt Schwäbisch Gmünd</p>
                      </div>
                      <div className="text-right text-[10px] text-slate-500 font-medium font-mono">
                        <div>Monat: {monthNamesDe[selectedMonth]} {selectedYear}</div>
                        <div>Druckdatum: {new Date().toLocaleDateString('de-DE')}</div>
                      </div>
                    </div>
                  </div>

                  <div className="border border-slate-200 rounded overflow-hidden bg-white shadow-sm overflow-x-auto">
                    <table className="w-full text-[11px] text-left border-collapse min-w-[450px]">
                      <thead className="bg-slate-50 border-b border-slate-200 text-slate-400 font-bold uppercase text-[9px] tracking-widest">
                        <tr>
                          <th className="px-3 py-2.5">Name</th>
                          <th className="px-3 py-2.5">Verkehrsmittel</th>
                          <th className="px-3 py-2.5 text-center">Tage</th>
                          <th className="px-3 py-2.5 text-right font-bold">Betrag</th>
                          <th className="px-3 py-2.5 text-center">Deckel</th>
                        </tr>
                      </thead>
                      <tbody>
                        {results.length === 0 ? (
                          <tr>
                            <td colSpan={5} className="px-4 py-8 text-center text-slate-400">
                              Keine berechneten Teilnehmerinnen gefunden.
                            </td>
                          </tr>
                        ) : (
                          results.map((res, idx) => (
                            <tr key={idx} className="border-b border-slate-100 hover:bg-slate-50/50 transition-colors">
                              <td className="px-3 py-2 font-bold text-slate-800">
                                <div className="flex flex-col">
                                  <div className="flex items-center gap-1.5">
                                    {res.name}
                                    {res.attendanceNames && res.attendanceNames.length > 1 && (
                                      <AlertTriangle className="w-3 h-3 text-amber-500" title={`Zusammengeführt aus: ${res.attendanceNames.join(', ')}`} />
                                    )}
                                  </div>
                                  {res.attendanceNames && res.attendanceNames.length > 1 && (
                                    <span className="text-[9px] text-slate-400 font-normal mt-0.5 leading-tight">
                                      {res.attendanceNames.join(', ')}
                                    </span>
                                  )}
                                </div>
                              </td>
                              <td className="px-3 py-2 text-slate-600">{res.verkehrsmittel}</td>
                              <td className="px-3 py-2 text-center text-slate-700 font-semibold">{res.zahlungstage}</td>
                              <td className="px-3 py-2 text-right font-bold text-slate-900">{res.betragAusgezahlt.toFixed(2).replace('.', ',')} €</td>
                              <td className="px-3 py-2 text-center">
                                {res.deckelAngewendet ? (
                                  <span className="bg-red-50 text-red-700 border border-red-100 font-bold px-1.5 py-0.5 rounded text-[9px] uppercase tracking-wider">
                                    Ja
                                  </span>
                                ) : (
                                  <span className="text-slate-400">-</span>
                                )}
                              </td>
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>

                  <div className="bg-slate-50 border border-slate-200 rounded p-3 text-xs text-slate-500 leading-relaxed no-print">
                    <Info className="w-3.5 h-3.5 inline text-slate-400 mr-1 -mt-0.5" />
                    <strong>Deckelung:</strong> {appSettings.enableCap ? (
                      <>Auszahlungsbeträge sind auf maximal <strong>{appSettings.deutschlandTicketCap.toFixed(2).replace('.', ',')} €</strong> gedeckelt (<code>=MIN(63,SUM(C14:C44))</code> in C45).</>
                    ) : (
                      <>Die Deckelung ist derzeit deaktiviert.</>
                    )}
                  </div>
                </div>
              )}

              {/* TAB 2: EXCEL (.XLSX) VORLAGEN-EXPORT, TEILNEHMER-PROTOKOLL & PRÜFUNG */}
              {resultTab === 'excel' && (
                <div className="flex flex-col gap-5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">
                      Excel-Export nach Vorlage (Vorlage_Fahrtkostenabrechnung_D-Ticket.xlsx)
                    </span>
                  </div>

                  {/* Export Controls & Template Options */}
                  <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 flex flex-col gap-4">
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4 items-center">
                      <div className="flex items-start gap-2.5">
                        <input
                          type="checkbox"
                          id="excel-include-overview"
                          checked={includeOverviewSheet}
                          onChange={(e) => setIncludeOverviewSheet(e.target.checked)}
                          className="w-4 h-4 rounded text-red-700 focus:ring-red-600 mt-0.5 cursor-pointer"
                        />
                        <label htmlFor="excel-include-overview" className="text-xs text-slate-700 cursor-pointer">
                          <strong className="block font-bold text-slate-900">Erstes Blatt „Übersicht“ hinzufügen</strong>
                          <span className="text-[11px] text-slate-500">
                            Enthält Name, Verkehrsmittel, Zahlungstage, Gesamtbetrag pro Teilnehmerin sowie Gesamtsumme unten.
                          </span>
                        </label>
                      </div>

                      <div className="flex flex-col gap-1.5">
                        <label className="text-[11px] font-bold text-slate-700">
                          Excel-Vorlage (.xlsx) – optional eigene Datei wählen:
                        </label>
                        <div className="flex items-center gap-2 flex-wrap">
                          <label className="inline-flex items-center gap-1.5 bg-white hover:bg-slate-100 border border-slate-200 rounded-lg px-3 py-1.5 text-[11px] font-semibold text-slate-700 cursor-pointer shadow-xs">
                            <Upload className="w-3.5 h-3.5 text-red-700" />
                            {customTemplateName ? customTemplateName : 'Vorlage .xlsx hochladen (optional)'}
                            <input
                              type="file"
                              accept=".xlsx"
                              onChange={handleTemplateUpload}
                              className="hidden"
                            />
                          </label>
                          {customTemplateBuffer && (
                            <button
                              type="button"
                              onClick={() => {
                                setCustomTemplateBuffer(null);
                                setCustomTemplateName('');
                                triggerFeedback('Standardvorlage wiederhergestellt.', 'success');
                              }}
                              className="text-[10px] font-bold text-red-600 hover:underline cursor-pointer"
                            >
                              Zurücksetzen
                            </button>
                          )}
                        </div>
                        <span className="text-[10px] text-slate-400">
                          {customTemplateBuffer
                            ? 'Ihre hochgeladene Vorlage wird geklont (inkl. Tabelle2, Formeln, Dropdowns & Design).'
                            : 'Integrierte Vorlage aktiv (exakte Zellstruktur, feste Stammdaten in C3–C6, Dropdowns C3 & B14:B44, MIN(63,SUM(C14:C44)) in C45).'}
                        </span>
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center justify-between gap-3 pt-3 border-t border-slate-200/80">
                      <div className="text-[11px] text-slate-600">
                        Erzeugt <strong>1 Excel-Datei (.xlsx)</strong> mit <strong>{activePayouts.length}</strong> Teilnehmerblättern (nur mit Fahrtkosten &gt; 0 €), <strong>Tabelle2</strong> unverändert{includeOverviewSheet ? ' und Übersicht als 1. Blatt' : ''}.
                      </div>
                      <button
                        onClick={handleDownloadExcelWorkbook}
                        disabled={activePayouts.length === 0 || isGeneratingExcel}
                        className="flex items-center gap-2 bg-red-700 hover:bg-red-800 disabled:bg-slate-300 text-white font-bold px-5 py-2.5 rounded-lg text-xs transition-all uppercase tracking-wider shadow-sm cursor-pointer disabled:cursor-not-allowed"
                      >
                        {isGeneratingExcel ? (
                          <RefreshCw className="w-4 h-4 animate-spin" />
                        ) : (
                          <FileSpreadsheet className="w-4 h-4" />
                        )}
                        Fahrtkostenabrechnung (.xlsx) erstellen &amp; prüfen
                      </button>
                    </div>
                  </div>

                  {/* Live Visual Replica of the Attached Excel Template per Participant + Übersicht */}
                  <div className="flex flex-col gap-2">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <h4 className="text-[11px] font-bold text-slate-500 uppercase tracking-wider">
                        {fahrtkostenMode === 'praktikum_vg'
                          ? 'Live-Vorschau: Fahrtkosten Praktikum & Vorstellungsgespräch (P, VG · 2,10 €)'
                          : 'Live-Vorschau der Excel-Vorlage (jedes anwesende/abrechenbare Datum mit „x“ markiert)'}
                      </h4>
                      <div className="inline-flex items-center gap-1 bg-red-50/60 p-1 rounded-lg border border-red-100">
                        <button
                          type="button"
                          onClick={() => setFahrtkostenMode('standard')}
                          className={`px-2.5 py-1 rounded-md text-[11px] font-bold transition-all cursor-pointer ${
                            fahrtkostenMode === 'standard'
                              ? 'bg-emerald-600 text-white shadow-xs border border-emerald-600'
                              : 'text-emerald-700 hover:bg-emerald-50 hover:text-emerald-800'
                          }`}
                        >
                          Regulär (Jobcenter)
                        </button>
                        <button
                          type="button"
                          onClick={() => setFahrtkostenMode('praktikum_vg')}
                          className={`px-2.5 py-1 rounded-md text-[11px] font-bold transition-all cursor-pointer ${
                            fahrtkostenMode === 'praktikum_vg'
                              ? 'bg-red-700 text-white shadow-xs border border-red-700'
                              : 'text-slate-600 hover:text-red-700'
                          }`}
                        >
                          Praktikum &amp; Vorstellungsgespräch (AJO e.V)
                        </button>
                      </div>
                    </div>
                    <VorlagePreview
                      results={activePayouts}
                      year={selectedYear}
                      month={selectedMonth}
                      includeOverview={includeOverviewSheet}
                      onDownloadSingleSheet={handleDownloadSingleSheetExcel}
                      isDownloadingSingle={isGeneratingExcel}
                      overviewMeta={overviewMeta}
                      onChangeOverviewMeta={handleChangeOverviewMeta}
                      onUpdateParticipantMaster={handleUpdateParticipantMasterFromPreview}
                      onOpenQuittungen={(res) => setQuittungModalParticipant(res)}
                      dailyRate={activeDailyRate}
                    />
                  </div>

                  {/* Verification Report after generating & reopening .xlsx */}
                  {lastVerificationReport && (
                    <div className={`border rounded-xl p-4 text-xs ${
                      lastVerificationReport.verified
                        ? 'bg-red-50/70 border-red-200 text-red-900'
                        : 'bg-rose-50/70 border-rose-200 text-rose-900'
                    }`}>
                      <div className="flex items-center gap-2 font-bold uppercase tracking-wider text-[11px] mb-2">
                        <ShieldCheck className="w-4 h-4 text-emerald-600" />
                        Automatische Prüfung nach Wiederöffnen der erzeugten .xlsx-Datei
                      </div>
                      <div className="flex flex-wrap gap-3 text-[11px] mb-3">
                        <span className="font-semibold">Blätter geprüft: {lastVerificationReport.participantSheetCount}</span>
                        <span>|</span>
                        <span className="font-semibold">Tabelle2: {lastVerificationReport.hasTabelle2 ? '✓ Vorhanden' : '✗ Fehlt'}</span>
                        <span>|</span>
                        <span className="font-semibold">Übersicht: {lastVerificationReport.hasOverview ? '✓ Vorhanden' : '–'}</span>
                      </div>
                      {lastVerificationReport.errors.length > 0 && (
                        <ul className="list-disc list-inside text-red-700 mb-3 space-y-1">
                          {lastVerificationReport.errors.map((err, i) => (
                            <li key={i}>{err}</li>
                          ))}
                        </ul>
                      )}
                      <div className="overflow-x-auto bg-white border border-red-200/70 rounded-lg">
                        <table className="w-full text-[10px] text-left border-collapse">
                          <thead className="bg-red-50/60 border-b border-red-100 text-slate-600 font-bold uppercase">
                            <tr>
                              <th className="px-2.5 py-1.5">Blatt</th>
                              <th className="px-2.5 py-1.5">C4 / C5 (Festwert)</th>
                              <th className="px-2.5 py-1.5">G11</th>
                              <th className="px-2.5 py-1.5">C45</th>
                              <th className="px-2.5 py-1.5">C48</th>
                              <th className="px-2.5 py-1.5 text-center">Dropdowns</th>
                              <th className="px-2.5 py-1.5 text-center">Merges</th>
                            </tr>
                          </thead>
                          <tbody>
                            {lastVerificationReport.sheets.map((s, idx) => (
                              <tr key={idx} className="border-b border-slate-100">
                                <td className="px-2.5 py-1.5 font-bold text-slate-800">{s.sheetName}</td>
                                <td className="px-2.5 py-1.5 font-mono text-red-700">{!s.c4Formula ? '✓' : '✗'} / {!s.c5Formula ? '✓' : '✗'}</td>
                                <td className="px-2.5 py-1.5 font-mono">{s.g11Formula}</td>
                                <td className="px-2.5 py-1.5 font-mono">{s.c45Formula}</td>
                                <td className="px-2.5 py-1.5 font-mono">{s.c48Formula}</td>
                                <td className="px-2.5 py-1.5 text-center font-bold">{s.dropdownCount}</td>
                                <td className="px-2.5 py-1.5 text-center font-bold">{s.mergedCellCount}</td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}

                  {/* Per-Participant Verification Log (Payable days, triggered rules, total amount) */}
                  <div className="flex flex-col gap-2">
                    <h4 className="text-[11px] font-bold text-slate-500 uppercase tracking-wider">
                      Prüfprotokoll pro Teilnehmerin ({results.length})
                    </h4>
                    {results.length === 0 ? (
                      <div className="px-4 py-8 text-center text-slate-400 border border-dashed border-slate-200 rounded-lg text-xs">
                        Keine Teilnehmerinnen mit Stammdaten gefunden.
                      </div>
                    ) : (
                      <div className="grid grid-cols-1 gap-2.5">
                        {results.map((res, idx) => (
                          <div key={idx} className="bg-white border border-slate-200 rounded-lg p-3.5 text-xs shadow-xs flex flex-col gap-1.5">
                            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-2">
                              <div className="flex items-center gap-2">
                                <span className="font-bold text-slate-900">{res.name}</span>
                                <span className="text-[10px] font-bold px-2 py-0.5 rounded bg-slate-100 text-slate-600 border border-slate-200">
                                  {res.verkehrsmittel}
                                </span>
                                {res.deckelAngewendet && (
                                  <span className="text-[10px] font-bold px-2 py-0.5 rounded bg-red-50 text-red-700 border border-red-200">
                                    Deckel 63,00 €
                                  </span>
                                )}
                              </div>
                              <div className="font-black text-red-700 text-sm">
                                {res.betragAusgezahlt.toFixed(2).replace('.', ',')} €
                              </div>
                            </div>
                            <div className="text-[11px] text-slate-700">
                              <strong>Zahlungstage (x in B14:B44):</strong>{' '}
                              {res.payableDaysList.length > 0
                                ? `${res.payableDaysList.length} Tag(e) → Tag ${res.payableDaysList.map(d => String(d).padStart(2, '0')).join(', ')}`
                                : 'Keine (0 Tage)'}
                            </div>
                            <div className="flex flex-wrap items-center justify-between gap-2 pt-1.5 border-t border-slate-100">
                              <div className="text-[11px] text-slate-500 flex flex-wrap gap-1.5 items-center">
                                <strong className="text-slate-600">Ausgelöste Regeln:</strong>
                                {res.triggeredRules.length > 0
                                  ? res.triggeredRules.map((rule, rIdx) => (
                                      <span key={rIdx} className="bg-red-50/70 text-red-800 border border-red-100 px-2 py-0.5 rounded text-[10px]">
                                        {rule}
                                      </span>
                                    ))
                                  : <span>Keine Zahlungstage ausgelöst</span>}
                              </div>

                              {res.betragAusgezahlt > 0 && (
                                <div className="flex flex-wrap items-center gap-2 ml-auto">
                                  <button
                                    type="button"
                                    onClick={() => handleDownloadSingleSheetExcel(res)}
                                    disabled={isGeneratingExcel}
                                    className="inline-flex items-center gap-1.5 bg-red-700 hover:bg-red-800 disabled:bg-slate-300 text-white font-bold px-3 py-1.5 rounded-md text-[11px] transition-all shadow-xs cursor-pointer disabled:cursor-not-allowed"
                                  >
                                    {isGeneratingExcel ? (
                                      <RefreshCw className="w-3.5 h-3.5 animate-spin" />
                                    ) : (
                                      <FileSpreadsheet className="w-3.5 h-3.5" />
                                    )}
                                    Excel-Tabelle (.xlsx)
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => setQuittungModalParticipant(res)}
                                    className="inline-flex items-center gap-1.5 bg-slate-900 hover:bg-slate-800 text-white font-bold px-3 py-1.5 rounded-md text-[11px] transition-all shadow-xs cursor-pointer"
                                  >
                                    <ImageIcon className="w-3.5 h-3.5" />
                                    Quittung{res.payableDaysList.length > 1 ? `en (${res.payableDaysList.length})` : ''} als Bild
                                  </button>
                                </div>
                              )}
                            </div>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              )}

              {/* TAB 3: DETAILED STEP AUDIT */}
              {resultTab === 'details' && (
                <div className="flex flex-col gap-4">
                  <div className="flex flex-col gap-1">
                    <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">Audit &amp; Zwischenschritte</span>
                    <label className="text-xs text-slate-500 font-medium">Wählen Sie eine Teilnehmerin, um ihren genauen Berechnungspfad nachzuvollziehen:</label>
                  </div>

                  {results.length === 0 ? (
                    <div className="px-4 py-8 text-center text-slate-400 border border-dashed border-slate-200 rounded-lg">
                      Keine Daten zum Prüfen vorhanden.
                    </div>
                  ) : (
                    <div className="flex flex-col gap-3">
                      <select
                        value={selectedAuditParticipant}
                        onChange={(e) => setSelectedAuditParticipant(e.target.value)}
                        className="w-full bg-white border border-slate-200 rounded p-2.5 text-xs font-bold focus:border-red-600 focus:outline-none"
                      >
                        <option value="">-- Bitte wählen --</option>
                        {results.map((r, idx) => (
                          <option key={idx} value={r.name}>{r.name} ({r.verkehrsmittel})</option>
                        ))}
                      </select>

                      {selectedAuditParticipant && (
                        <div className="bg-slate-50 border border-slate-200 rounded p-4 text-xs text-slate-700 leading-relaxed font-sans shadow-inner">
                          <h4 className="text-xs font-bold text-slate-900 uppercase tracking-wider border-b border-slate-200 pb-2 mb-3">
                            Berechnungsnachweis für {selectedAuditParticipant}
                          </h4>
                          <div className="whitespace-pre-wrap leading-relaxed space-y-2 font-mono text-[11px] text-slate-600">
                            {results.find(r => r.name === selectedAuditParticipant)?.steps.details}
                          </div>
                        </div>
                      )}
                    </div>
                  )}
                </div>
              )}

              {/* TAB 4: ANOMALIES & VALIDATIONS */}
              {resultTab === 'anomalies' && (
                <div className="flex flex-col gap-4">
                  <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">B. Fehlerprüfung / Warnungen</span>

                  {anomalies.length === 0 ? (
                    <div className="flex items-center gap-3 bg-green-50 border border-green-200 rounded p-4 text-green-800 text-xs">
                      <CheckCircle2 className="w-5 h-5 text-green-600 flex-shrink-0" />
                      <div>
                        <strong className="font-bold block">Keine Auffälligkeiten.</strong> Alle Codes stehen in der Legende und alle Teilnehmerinnen sind in den Stammdaten vorhanden.
                      </div>
                    </div>
                  ) : (
                    <div className="flex flex-col gap-2.5">
                      {anomalies.map((an, idx) => (
                        <div
                          key={`${an.id || 'anomaly'}-${idx}`}
                          className={`border rounded p-3 text-xs leading-relaxed flex gap-3 ${
                            an.severity === 'error'
                              ? 'bg-red-50/50 border-red-200 text-red-900'
                              : 'bg-amber-50/40 border-amber-200 text-amber-900'
                          }`}
                        >
                          {an.severity === 'error' ? (
                            <X className="w-5 h-5 text-red-500 flex-shrink-0" />
                          ) : (
                            <AlertTriangle className="w-5 h-5 text-amber-500 flex-shrink-0" />
                          )}
                          <div className="flex-1">
                            <strong className="font-bold block text-slate-900 uppercase tracking-wide text-[10px]">{an.title}</strong>
                            <p className="mt-1 text-slate-600 leading-normal">{an.description}</p>
                            {an.actionLabel && (
                              <button
                                onClick={() => {
                                  if (an.type === 'missing_master_data') {
                                    const newRow: MasterDataRow = {
                                      id: `master-autofix-${Date.now()}`,
                                      name: an.affectedName,
                                      iban: '',
                                      kontoinhaber: '',
                                      verkehrsmittel: 'Deutschlandticket',
                                      km: 0,
                                      massnahme: '',
                                      vergabenummer: '',
                                      massnahmestandort: '',
                                      seminarleiter: '',
                                      adresse: '',
                                      aktenzeichen: '',
                                      notizen: ''
                                    };
                                    setMasterData(prev => [...prev, newRow]);
                                    setInputTab('master');
                                    triggerFeedback(`Stammdaten für "${an.affectedName}" angelegt! Bitte Verkehrsmittel/Adresse prüfen.`, 'success');
                                  }
                                }}
                                className="mt-2 text-[10px] font-bold underline cursor-pointer hover:text-red-700 block text-red-800 uppercase tracking-wider"
                              >
                                {an.actionLabel}
                              </button>
                            )}
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </div>
          </div>
        </section>
      </main>

      {/* Ready-filled Quittung PNG Preview & Download Modal */}
      {quittungModalParticipant && (
        <QuittungImageModal
          participant={quittungModalParticipant}
          year={selectedYear}
          month={selectedMonth}
          dailyRate={activeDailyRate}
          onClose={() => setQuittungModalParticipant(null)}
          onNotify={triggerFeedback}
        />
      )}

      {/* Floating feedback alert */}
      <AnimatePresence>
        {feedbackMessage && (
          <motion.div
            initial={{ opacity: 0, y: 50 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: 20 }}
            className={`fixed bottom-6 right-6 z-50 flex items-center gap-2.5 px-4 py-3 rounded-lg shadow-xl border text-xs font-bold uppercase tracking-wider ${
              feedbackMessage.type === 'success'
                ? 'bg-slate-950 border-slate-900 text-white'
                : 'bg-red-950 border-red-900 text-white'
            }`}
          >
            {feedbackMessage.type === 'success' ? (
              <CheckCircle2 className="w-4 h-4 text-emerald-400" />
            ) : (
              <AlertTriangle className="w-4 h-4 text-red-400" />
            )}
            {feedbackMessage.text}
          </motion.div>
        )}
      </AnimatePresence>

      {/* Help Instructions Modal */}
      {showHelp && (
        <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className="bg-white border border-slate-200 rounded-lg max-w-2xl w-full max-h-[85vh] flex flex-col shadow-2xl overflow-hidden animate-in fade-in zoom-in-95 duration-200">
            {/* Modal Header */}
            <div className="bg-slate-50 border-b border-slate-200 p-4 flex justify-between items-center">
              <div className="flex items-center gap-2">
                <Info className="w-4 h-4 text-red-700" />
                <h3 className="text-xs font-bold text-slate-900 uppercase tracking-widest">Berechnungsgrundlagen &amp; Excel-Ausgabe</h3>
              </div>
              <button
                onClick={() => setShowHelp(false)}
                className="p-1 hover:bg-slate-100 rounded text-slate-400 hover:text-slate-700 transition-colors"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {/* Modal Scroll Content */}
            <div className="p-6 overflow-y-auto text-xs leading-relaxed text-slate-600 flex flex-col gap-4">
              <div>
                <h4 className="font-bold text-slate-900 mb-1 text-[11px] uppercase tracking-wider border-b border-slate-100 pb-1">1. Berechnete Zahlungstage</h4>
                <p>
                  Das Tool scannt jeden Werktag (Montag bis Freitag) in der Anwesenheitsliste. Wochenenden werden grundsätzlich ignoriert.
                </p>
                <ul className="list-disc list-inside mt-2 pl-2 space-y-1">
                  <li><strong>E, AG, EG, F, G:</strong> Zählen als abrechenbare Präsenztage (ganzer Codevergleich nach Trennung bei /, , oder Leerzeichen).</li>
                  <li><strong>G-D, E-D, AG-D:</strong> Digitale Termine – niemals abrechenbar.</li>
                  <li><strong>AUB / OAW allein:</strong> Nur erstattungsfähig (1 Zahlungstag, x am 1. Tag der Woche im Monat), wenn alle 5 Werktage (Mo–Fr) der Kalenderwoche AUB/OAW haben.</li>
                  <li><strong>AUB/F bzw. AUB + G-D:</strong> AUB/F (mit Präsenzcode) wird bezahlt; G-D zusammen mit AUB/OAW ergibt 0 €.</li>
                </ul>
              </div>

              <div>
                <h4 className="font-bold text-slate-900 mb-1 text-[11px] uppercase tracking-wider border-b border-slate-100 pb-1">2. Excel-Ausgabe (.xlsx) nach Vorlage</h4>
                <ul className="list-disc list-inside mt-2 pl-2 space-y-1">
                  <li><strong>Deutschlandticket:</strong> C11 = 5 €, G10 leer, x in B14:B44 an jedem Zahlungstag.</li>
                  <li><strong>Pkw / Auto:</strong> C11 = 0, G10 = einfache Strecke in km (Formel G11 verdoppelt × 0,20 €).</li>
                  <li><strong>Einzelticket:</strong> C11 = 0, G10 leer, Ticketpreis direkt in Spalte C des Zahlungstags (nur mit vollständigem Beleg).</li>
                  <li><strong>Deckel:</strong> C45 = <code>=MIN(63,SUM(C14:C44))</code>. Alle Formeln, Dropdowns, Verbundzellen und Tabelle2 bleiben erhalten.</li>
                </ul>
              </div>

              <div>
                <h4 className="font-bold text-slate-900 mb-1 text-[11px] uppercase tracking-wider border-b border-slate-100 pb-1">3. Integrierte Warnungen</h4>
                <ul className="list-disc list-inside mt-2 pl-2 space-y-1">
                  <li>Codes, die nicht in der Legende stehen.</li>
                  <li>Teilnehmerinnen, die in den Stammdaten fehlen.</li>
                  <li>Einzelticket-Präsenztage ohne vollständigen Beleg.</li>
                </ul>
              </div>
            </div>

            {/* Modal Footer */}
            <div className="bg-slate-50 border-t border-slate-200 p-4 flex justify-end">
              <button
                onClick={() => setShowHelp(false)}
                className="bg-slate-900 hover:bg-slate-800 text-white font-bold px-4 py-2 rounded text-xs uppercase tracking-wider transition-colors focus:outline-none cursor-pointer"
              >
                Verstanden
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Password Protection Modal for Settings (Password: 12345) */}
      {showPasswordModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-white border border-slate-200 rounded-xl max-w-md w-full shadow-2xl overflow-hidden animate-in fade-in zoom-in-95 duration-150">
            {/* Header */}
            <div className="bg-rose-50/80 border-b border-rose-200/80 p-4 flex items-center justify-between">
              <div className="flex items-center gap-2.5">
                <div className="w-8 h-8 rounded-lg bg-red-600 text-white flex items-center justify-center shadow-sm">
                  <KeyRound className="w-4 h-4" />
                </div>
                <div>
                  <h3 className="text-xs font-bold text-slate-900 uppercase tracking-wider">Geschützter Bereich</h3>
                  <p className="text-[10px] text-rose-800 font-medium">Steuerung &amp; Tarife entsperren</p>
                </div>
              </div>
              <button
                onClick={() => {
                  setShowPasswordModal(false);
                  setPasswordError('');
                }}
                className="p-1 hover:bg-rose-100 rounded text-slate-400 hover:text-slate-700 transition-colors cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {/* Form Body */}
            <form onSubmit={handleVerifyPassword} className="p-6 flex flex-col gap-4">
              <div className="text-xs text-slate-600 leading-relaxed">
                Um Ticketpreise, Deckelungsbeträge und Berechnungsformeln zu bearbeiten, geben Sie bitte das Administrator-Passwort ein:
              </div>

              <div className="flex flex-col gap-1.5">
                <label className="text-[11px] font-bold text-slate-700 uppercase tracking-wider flex items-center justify-between">
                  <span>Passwort / PIN</span>
                  <span className="text-[10px] text-slate-400 font-normal">Sicherheitsschlüssel</span>
                </label>
                <div className="relative flex items-center">
                  <input
                    type="password"
                    autoFocus
                    placeholder="Passwort eingeben..."
                    value={passwordInput}
                    onChange={(e) => {
                      setPasswordInput(e.target.value);
                      if (passwordError) setPasswordError('');
                    }}
                    className={`w-full bg-slate-50 border rounded-lg py-2.5 pl-3.5 pr-10 text-sm font-semibold text-slate-900 outline-none transition-all ${
                      passwordError
                        ? 'border-red-500 bg-red-50/30 ring-2 ring-red-500/20'
                        : 'border-slate-200 focus:bg-white focus:border-red-600 focus:ring-2 focus:ring-red-600/20'
                    }`}
                  />
                  <Lock className="w-4 h-4 text-slate-400 absolute right-3 pointer-events-none" />
                </div>
                {passwordError && (
                  <p className="text-[11px] font-bold text-red-600 mt-1 flex items-center gap-1">
                    <AlertTriangle className="w-3.5 h-3.5" />
                    {passwordError}
                  </p>
                )}
              </div>

              {/* Action Buttons */}
              <div className="pt-3 border-t border-slate-100 flex items-center justify-end gap-2">
                <button
                  type="button"
                  onClick={() => {
                    setShowPasswordModal(false);
                    setPasswordError('');
                  }}
                  className="px-4 py-2 rounded-lg text-xs font-bold text-slate-600 hover:bg-slate-100 uppercase tracking-wider transition-colors cursor-pointer"
                >
                  Abbrechen
                </button>
                <button
                  type="submit"
                  className="px-5 py-2 rounded-lg text-xs font-bold text-white bg-red-700 hover:bg-rose-700 shadow-sm uppercase tracking-wider transition-all cursor-pointer flex items-center gap-1.5"
                >
                  <Unlock className="w-3.5 h-3.5" />
                  Entsperren
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Credits Footer */}
      <footer className="mt-8 border-t border-slate-200 pt-6 pb-6 text-center w-full max-w-7xl mx-auto">
        <p className="text-xs text-slate-400 font-medium flex items-center justify-center gap-1.5 flex-wrap">
          <span>&copy; {new Date().getFullYear()}</span>
          <span>Entwickelt von <span className="font-bold text-slate-500">Ahmad Mrashaha</span>.</span>
          <span>Alle Rechte vorbehalten.</span>
        </p>
      </footer>
    </div>
  );
}
