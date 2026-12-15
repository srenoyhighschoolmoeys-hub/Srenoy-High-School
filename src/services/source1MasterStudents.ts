import {
  Source1ColumnDef,
  Source1MasterSummary,
  SpreadsheetSummary,
  StudentRecord,
  StudentStatus,
} from '../types/governance';
import {
  extractSpreadsheetId,
  getSpreadsheetMetadata,
  readSheetRange,
} from './googleSheets';
import { detect4DigitIdColumnIndex, pickBestStudentTab } from './studentPlanGenerator';

export interface DualSourceSavedConfig {
  studentSheetId?: string;
  studentTab?: string;
  studentRange?: string;
  studentFirstRowHeader?: boolean;
  studentColMap?: Record<string, string>;
  studentDefaultGrade?: string;
  scoreSheetId?: string;
  scoreTab?: string;
  scoreRange?: string;
  scoreFirstRowHeader?: boolean;
  source3SheetId?: string;
  source3Tab?: string;
  source3Range?: string;
  source3FirstRowHeader?: boolean;
}

export const DEFAULT_SOURCE3_SHEET_ID = '1-bpvMyMzUbE8-ikXRJ5UeO0t_YJNsJDHml9zsH5AYeU';

export const DUAL_CONFIG_KEY = 'sg_dual_source_config_v1';

export function loadDualSourceConfig(): DualSourceSavedConfig {
  try {
    const raw = localStorage.getItem(DUAL_CONFIG_KEY);
    if (!raw) return {};
    return JSON.parse(raw) as DualSourceSavedConfig;
  } catch {
    return {};
  }
}

export function saveDualSourceConfig(patch: Partial<DualSourceSavedConfig>): DualSourceSavedConfig {
  const next = { ...loadDualSourceConfig(), ...patch };
  try {
    localStorage.setItem(DUAL_CONFIG_KEY, JSON.stringify(next));
  } catch {
    // ignore storage quota errors
  }
  return next;
}

function colLettersToIndex(letters: string): number {
  let num = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    num = num * 26 + (upper.charCodeAt(i) - 64);
  }
  return Math.max(0, num - 1);
}

function indexToColLetters(index: number): string {
  let n = index + 1;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function parseRangeOrigin(rangeStr: string): { startColIndex: number; startRowNum: number } {
  const cleaned = rangeStr.includes('!') ? rangeStr.split('!').slice(1).join('!') : rangeStr;
  const match = cleaned.trim().match(/^([A-Za-z]+)(\d*)/);
  if (!match) return { startColIndex: 0, startRowNum: 1 };
  return {
    startColIndex: colLettersToIndex(match[1]),
    startRowNum: match[2] ? Math.max(1, Number(match[2])) : 1,
  };
}

export const MASTER_STUDENT_FIELD_HINTS: Array<{
  key: keyof Omit<StudentRecord, 'rowNumber' | 'extraFields'>;
  hints: string[];
}> = [
  { key: 'studentId', hints: ['អត្តលេខ', 'លេខកូដ', 'លេខសម្គាល់', 'id', 'code', 'ល.រ'] },
  { key: 'fullName', hints: ['គោត្តនាម', 'ឈ្មោះសិស្ស', 'ឈ្មោះ', 'name', 'student'] },
  { key: 'gender', hints: ['ភេទ', 'sex', 'gender'] },
  { key: 'dob', hints: ['កំណើត', 'ថ្ងៃខែ', 'dob', 'birth'] },
  { key: 'gradeClass', hints: ['ថ្នាក់', 'កម្រិត', 'class', 'grade'] },
  { key: 'guardianName', hints: ['អាណាព្យាបាល', 'ឪពុក', 'ម្តាយ', 'guardian', 'parent'] },
  { key: 'guardianPhone', hints: ['ទូរស័ព្ទ', 'phone', 'tel', 'contact'] },
  { key: 'status', hints: ['ស្ថានភាព', 'status'] },
  { key: 'note', hints: ['ផ្សេង', 'សម្គាល់', 'note', 'អាសយដ្ឋាន'] },
];

function autoMatchIndex(headers: string[], hints: string[]): string {
  // Priority-ordered hint matching so higher-priority hints (e.g. អត្តលេខ) always beat fallback hints (e.g. ល.រ)
  for (const hint of hints) {
    const lowerHint = hint.toLowerCase();
    for (let i = 0; i < headers.length; i++) {
      const h = (headers[i] || '').trim().toLowerCase();
      if (!h) continue;
      if (h.includes(lowerHint)) {
        return String(i);
      }
    }
  }
  return '';
}

function normalizeGender(val: string): 'ប្រុស' | 'ស្រី' {
  const s = val.trim().toLowerCase();
  if (s === 'ស្រី' || s === 'f' || s === 'female' || s === 'ស' || s.includes('ស្រី')) {
    return 'ស្រី';
  }
  return 'ប្រុស';
}

function normalizeStatus(val: string): StudentStatus {
  const s = val.trim();
  if (s.includes('ផ្អាក') || s.includes('បោះបង់')) return 'ផ្អាកការសិក្សា';
  if (s.includes('ផ្លាស់')) return 'ផ្លាស់ចេញ';
  return 'កំពុងសិក្សា';
}

/**
 * Parses raw Source 1 sheet rows into authoritative StudentRecords while preserving
 * 100% of EVERY column from Source 1 inside `extraFields`.
 */
export function parseSource1RawToMasterStudents(params: {
  rawRows: string[][];
  firstRowIsHeader: boolean;
  rangeStr: string;
  tabTitle: string;
  colMapOverride?: Record<string, string>;
  defaultGrade?: string;
}): {
  columns: Source1ColumnDef[];
  students: StudentRecord[];
  colMap: Record<string, string>;
} {
  const { rawRows, firstRowIsHeader, rangeStr, tabTitle, colMapOverride, defaultGrade = '' } = params;
  if (rawRows.length === 0) {
    return { columns: [], students: [], colMap: {} };
  }

  const origin = parseRangeOrigin(rangeStr || 'A1');
  const maxCols = rawRows.reduce((max, r) => Math.max(max, r.length), 1);
  const headerRow = firstRowIsHeader ? rawRows[0] || [] : [];

  // Deduplicate identical header labels cleanly so extraFields never collide
  const usedLabels = new Map<string, number>();
  const columns: Source1ColumnDef[] = Array.from({ length: maxCols }, (_, idx) => {
    const colLetter = indexToColLetters(origin.startColIndex + idx);
    const baseText = (headerRow[idx] || '').trim() || `ជួរឈរ ${colLetter}`;
    const seenCount = usedLabels.get(baseText) || 0;
    usedLabels.set(baseText, seenCount + 1);
    const label = seenCount === 0 ? baseText : `${baseText} (${colLetter})`;
    return { index: idx, colLetter, label };
  });

  const labels = columns.map((c) => c.label);
  const sampleSlice = (firstRowIsHeader ? rawRows.slice(1) : rawRows).map((cells) => ({ cells }));
  const detected4DigitIdx = detect4DigitIdColumnIndex(columns, sampleSlice);
  const autoMap: Record<string, string> = {};
  MASTER_STUDENT_FIELD_HINTS.forEach((f) => {
    autoMap[f.key] = autoMatchIndex(labels, f.hints);
  });
  if (detected4DigitIdx >= 0) {
    autoMap.studentId = String(detected4DigitIdx);
  }

  // Check if Source 1 separates surname ("គោត្តនាម") and given name ("នាម")
  const surnameColIdx = labels.findIndex((l) => l.includes('គោត្តនាម') && !l.includes('នាម'));
  const givenNameColIdx = labels.findIndex(
    (l) => (l === 'នាម' || l.startsWith('នាម ')) && !l.includes('គោត្តនាម')
  );

  // Merge auto-detected columns with valid saved override indices
  const colMap: Record<string, string> = { ...autoMap };
  if (colMapOverride) {
    Object.entries(colMapOverride).forEach(([k, v]) => {
      if (v !== undefined && v !== '' && Number(v) < columns.length) {
        colMap[k] = v;
      }
    });
  }

  const slice = firstRowIsHeader ? rawRows.slice(1) : rawRows;
  const students: StudentRecord[] = [];

  const getCell = (cells: string[], key: string) => {
    const idx = colMap[key];
    if (idx === '' || idx === undefined) return '';
    return (cells[Number(idx)] || '').trim();
  };

  slice.forEach((cells, i) => {
    if (!cells.some((c) => (c || '').trim() !== '')) return;
    const sheetRowNum = origin.startRowNum + (firstRowIsHeader ? 1 : 0) + i;

    let fullName = getCell(cells, 'fullName');
    if (surnameColIdx >= 0 && givenNameColIdx >= 0) {
      const sn = (cells[surnameColIdx] || '').trim();
      const gn = (cells[givenNameColIdx] || '').trim();
      if (sn || gn) {
        fullName = `${sn} ${gn}`.trim();
      }
    }

    // Preserve EVERY single column verbatim in extraFields
    const extraFields: Record<string, string> = {};
    columns.forEach((col) => {
      extraFields[col.label] = (cells[col.index] || '').trim();
    });

    // If fullName wasn't matched by header, pick the first non-numeric text cell so no student row is silently lost
    if (!fullName) {
      const fallbackCell = cells.find((c) => {
        const t = (c || '').trim();
        return t.length >= 2 && !/^\d+$/.test(t);
      });
      fullName = (fallbackCell || '').trim();
    }
    if (!fullName) return;

    const rawId = getCell(cells, 'studentId');
    const studentId = rawId || `S1-${String(students.length + 1).padStart(4, '0')}`;
    const gradeClass = getCell(cells, 'gradeClass') || defaultGrade.trim() || tabTitle || 'មិនទាន់បញ្ជាក់';

    // Combine father + mother names if guardianName is empty but separate parent columns exist
    let guardianName = getCell(cells, 'guardianName');
    if (!guardianName) {
      const fatherCol = columns.find((c) => c.label.includes('ឪពុក'));
      const motherCol = columns.find((c) => c.label.includes('ម្តាយ') || c.label.includes('ម្ដាយ'));
      const parts = [
        fatherCol ? (cells[fatherCol.index] || '').trim() : '',
        motherCol ? (cells[motherCol.index] || '').trim() : '',
      ].filter(Boolean);
      if (parts.length > 0) guardianName = parts.join(' / ');
    }

    students.push({
      rowNumber: sheetRowNum,
      studentId,
      fullName,
      gender: normalizeGender(getCell(cells, 'gender')),
      dob: getCell(cells, 'dob'),
      gradeClass,
      guardianName,
      guardianPhone: getCell(cells, 'guardianPhone'),
      status: normalizeStatus(getCell(cells, 'status') || 'កំពុងសិក្សា'),
      note: getCell(cells, 'note'),
      extraFields,
    });
  });

  return { columns, students, colMap };
}

/**
 * Builds a normalized StudentRecord from a dynamic N-column form entry matching Source 1 columns 1:1.
 */
export function buildStudentFromDynamicFields(
  fieldValues: Record<string, string>,
  columns: Source1ColumnDef[],
  fallbackIndex: number
): Omit<StudentRecord, 'rowNumber'> {
  const labels = columns.map((c) => c.label);
  const cells = columns.map((c) => (fieldValues[c.label] || '').trim());

  const autoMap: Record<string, string> = {};
  MASTER_STUDENT_FIELD_HINTS.forEach((f) => {
    autoMap[f.key] = autoMatchIndex(labels, f.hints);
  });

  const getVal = (key: string) => {
    const idx = autoMap[key];
    if (idx === '' || idx === undefined) return '';
    return (cells[Number(idx)] || '').trim();
  };

  const surnameColIdx = labels.findIndex((l) => l.includes('គោត្តនាម') && !l.includes('នាម'));
  const givenNameColIdx = labels.findIndex(
    (l) => (l === 'នាម' || l.startsWith('នាម ')) && !l.includes('គោត្តនាម')
  );

  let fullName = getVal('fullName');
  if (surnameColIdx >= 0 && givenNameColIdx >= 0) {
    const sn = (cells[surnameColIdx] || '').trim();
    const gn = (cells[givenNameColIdx] || '').trim();
    if (sn || gn) fullName = `${sn} ${gn}`.trim();
  }
  if (!fullName) {
    fullName = cells.find((c) => c.length >= 2 && !/^\d+$/.test(c)) || cells.find(Boolean) || '';
  }

  let guardianName = getVal('guardianName');
  if (!guardianName) {
    const fatherCol = columns.find((c) => c.label.includes('ឪពុក'));
    const motherCol = columns.find((c) => c.label.includes('ម្តាយ') || c.label.includes('ម្ដាយ'));
    const parts = [
      fatherCol ? (cells[fatherCol.index] || '').trim() : '',
      motherCol ? (cells[motherCol.index] || '').trim() : '',
    ].filter(Boolean);
    if (parts.length > 0) guardianName = parts.join(' / ');
  }

  const extraFields: Record<string, string> = {};
  columns.forEach((col, i) => {
    extraFields[col.label] = cells[i] || '';
  });

  return {
    studentId: getVal('studentId') || `ST-${String(fallbackIndex + 1).padStart(4, '0')}`,
    fullName,
    gender: normalizeGender(getVal('gender')),
    dob: getVal('dob'),
    gradeClass: getVal('gradeClass') || 'មិនទាន់បញ្ជាក់',
    guardianName,
    guardianPhone: getVal('guardianPhone'),
    status: normalizeStatus(getVal('status') || 'កំពុងសិក្សា'),
    note: getVal('note'),
    extraFields,
  };
}

/**
 * Automatically loads Authoritative Source 1 Student Information if configured in Dual-Source config.
 * Returns null if Source 1 is not configured (or points to the default Students tab already read).
 */
export async function fetchAuthoritativeSource1Students(
  accessToken: string,
  currentSpreadsheet: SpreadsheetSummary
): Promise<{
  students: StudentRecord[];
  summary: Source1MasterSummary;
} | null> {
  const saved = loadDualSourceConfig();
  const s1Id = extractSpreadsheetId(saved.studentSheetId || '');
  if (!s1Id) return null;

  // If Source 1 points to the exact same workbook AND same default 'Students' tab with default range,
  // still read it so ALL extra columns are preserved!
  const meta =
    s1Id === currentSpreadsheet.spreadsheetId
      ? currentSpreadsheet
      : await getSpreadsheetMetadata(accessToken, s1Id);

  const tabToUse = pickBestStudentTab(meta.tabs, saved.studentTab);
  if (!tabToUse) return null;

  // Default to full sheet (undefined range) so ALL columns (even beyond column Z) are read without clipping
  const rawSavedRange = (saved.studentRange || '').trim();
  const rangeToUse =
    !rawSavedRange || rawSavedRange.toUpperCase() === 'A1:J500' || rawSavedRange.toUpperCase() === 'A1:Z2000'
      ? ''
      : rawSavedRange;
  const res = await readSheetRange(accessToken, s1Id, tabToUse, rangeToUse || undefined);
  if (res.values.length === 0) return null;

  const firstRowIsHeader = saved.studentFirstRowHeader ?? true;
  const parsed = parseSource1RawToMasterStudents({
    rawRows: res.values,
    firstRowIsHeader,
    rangeStr: res.resolvedRange || rangeToUse,
    tabTitle: tabToUse,
    colMapOverride: saved.studentColMap,
    defaultGrade: saved.studentDefaultGrade,
  });

  if (parsed.students.length === 0) return null;

  return {
    students: parsed.students,
    summary: {
      active: true,
      spreadsheetId: meta.spreadsheetId,
      spreadsheetTitle: meta.title,
      spreadsheetUrl: meta.spreadsheetUrl,
      tabTitle: tabToUse,
      range: res.resolvedRange || rangeToUse,
      columns: parsed.columns,
      syncedAt: new Date().toLocaleTimeString('km-KH', {
        hour: '2-digit',
        minute: '2-digit',
        second: '2-digit',
      }),
    },
  };
}
