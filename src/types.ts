export type FahrtkostenMode = 'standard' | 'praktikum_vg';

export interface AttendanceRow {
  id: string;
  name: string;
  days: { [day: number]: string }; // 1 to 31, e.g., { 1: "E", 2: "G", 3: "G-D", ... }
}

export interface MasterDataRow {
  id: string;
  name: string;
  iban: string;
  kontoinhaber: string; // falls abweichend
  verkehrsmittel: 'Deutschlandticket' | 'Auto' | 'Einzelticket' | string;
  km: number; // Hin & Rück
  ticketpreis?: number; // falls angegeben
  massnahme?: string;
  vergabenummer?: string;
  massnahmestandort?: string;
  seminarleiter?: string;
  adresse?: string;
  aktenzeichen?: string;
  strasse?: string; // Straße & Hausnummer (legacy/fallback)
  plzOrt?: string; // PLZ & Ort (legacy/fallback)
  notizen: string;
}

export interface TicketReceiptRow {
  id: string;
  datum: string; // JJJJ-MM-TT or DD.MM.JJJJ
  name: string;
  betrag: number; // €
  nachweis: string; // Foto/Link
  status: 'Vollständig' | 'Nachweis fehlt' | string;
  notizen: string;
}

export interface CalculationResult {
  attendanceRowId?: string; // legacy support if needed
  attendanceRowIds?: string[]; // all rows belonging to this person
  attendanceNames?: string[]; // original names from attendance list that were merged
  masterRowId?: string; // linked Stammdaten row id
  name: string;
  verkehrsmittel: string;
  zahlungstage: number;
  berechnungsgrundlage: string;
  betragBerechnet: number;
  betragAusgezahlt: number;
  deckelAngewendet: boolean;
  payableDaysList: number[]; // exact day numbers (1..31) marked with "x" in B14:B44
  dayAmountOverrides: { [day: number]: number }; // for Einzelticket: actual ticket price per day
  triggeredRules: string[]; // short per-participant rule log
  massnahme?: string;
  vergabenummer?: string;
  massnahmestandort?: string;
  seminarleiter?: string;
  adresse?: string;
  aktenzeichen?: string;
  strasse?: string;
  plzOrt?: string;
  kmHinUndRueck?: number;
  kmEinfacheStrecke?: number;

  // Intermediate calculation steps for auditing
  steps: {
    countedDays: number[]; // days that counted as E/AG/EG/F/G
    activatedWeeks: string[]; // week Mondays that were activated by AUB/OAW
    aubMarkedDays: number[]; // first day in month of each activated AUB/OAW week
    details: string; // German description of steps
  };
}

export interface ValidationAnomaly {
  id: string;
  type: 'missing_master_data' | 'missing_receipts' | 'spelling_mismatch' | 'unrecognized_attendance_code';
  severity: 'error' | 'warning';
  title: string;
  description: string;
  affectedName: string;
  actionLabel?: string;
}

export interface AppSettings {
  // Rates and Caps
  deutschlandTicketCap: number; // e.g. 63.00
  enableCap: boolean; // default true
  deutschlandTicketDailyRate: number; // e.g. 5.00
  carKmRate: number; // e.g. 0.20

  // Presence codes to count
  allowedPresenceCodes?: string[]; // default ['E', 'AG', 'EG', 'F', 'G']

  // Absence & Presence rules
  enableAubOawRule: boolean; // default true (activates 1 payment day for a full 5-day Mon-Fri week of AUB/OAW)
  ignoreDigitalOnAub: boolean; // default true (if G-D exists with AUB/OAW, nothing is paid)

  // Organization & General
  organizationName: string; // Maßnahme (C3), default "Frauenprojekt Schwäbisch Gmünd"
  vergabenummer?: string; // Vergabenummer (C4), default "Frauenprojekt Schwäbisch Gmünd"
  massnahmestandort?: string; // Maßnahmestandort (C5), default "Schwäbisch Gmünd"
  seminarleiter?: string; // Seminarleiter/in (C6), default "Mrashaha Ahmad"
  defaultPurposePrefix: string; // default "Fahrtkosten"
}

export interface ExcelVerificationSheetResult {
  sheetName: string;
  formulasIntact: boolean;
  c4Formula: string;
  c5Formula: string;
  g11Formula: string;
  c45Formula: string;
  c48Formula: string;
  c14FormulaOrValue: string;
  dropdownCount: number;
  mergedCellCount: number;
}

export interface ExcelVerificationReport {
  verified: boolean;
  hasTabelle2: boolean;
  hasOverview: boolean;
  participantSheetCount: number;
  sheets: ExcelVerificationSheetResult[];
  errors: string[];
}
