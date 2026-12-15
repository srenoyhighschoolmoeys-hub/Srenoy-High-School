import * as XLSX from 'xlsx';
import { SchoolProfile } from '../types/governance';
import {
  MoeysGradeLetter,
  StudentPlanDraft,
  SubjectScoreItem,
  normalizeKhmerDigitsStr,
  pctToMoeysGrade,
} from './studentPlanGenerator';
import {
  extractFullNameFromCells,
  extractGradeClassFromCells,
  extractParentsWithOccupationFromCells,
  formatGradeRoomClass,
} from './source1MasterStudents';

export type StudentPlanTemplateType = 'grade7' | 'grade8_12';

export interface OfficialSubjectDef {
  id: string;
  orderKm: string;
  labelKm: string;
  defaultMaxScore: number;
  matchHints: string[];
}

export interface StudentPlanMonthlyCell {
  plan: string;
  actual: string;
}

export interface StudentPlanSubjectRowState {
  subjectId: string;
  labelKm: string;
  maxScore: number;
  baseline: string;
  baselineGrade: MoeysGradeLetter;
  months: Record<string, StudentPlanMonthlyCell>;
  endPlan: string;
  endActual: string;
}

export interface Grade7KhmerDiagRow {
  levelKm: string;
  letters: string;
  phonics: string;
  vocab: string;
  fluency: string;
  comprehension: string;
  baselineScore: string;
  q1: StudentPlanMonthlyCell;
  q2: StudentPlanMonthlyCell;
  q3: StudentPlanMonthlyCell;
  q4: StudentPlanMonthlyCell;
  endYear: StudentPlanMonthlyCell;
}

export interface Grade7MathDiagRow {
  levelKm: string;
  gradeA: string;
  gradeB: string;
  gradeC: string;
  gradeD: string;
  gradeE: string;
  gradeF: string;
  q1: StudentPlanMonthlyCell;
  q2: StudentPlanMonthlyCell;
  q3: StudentPlanMonthlyCell;
  q4: StudentPlanMonthlyCell;
  endYear: StudentPlanMonthlyCell;
}

export interface StudentPlanFormState {
  templateType: StudentPlanTemplateType;
  studentName: string;
  studentId4: string;
  gender: string;
  gradeClass: string;
  familyStatus: string;
  previousPrimarySchool: string;
  schoolName: string;
  province: string;
  parentName: string;
  parentPhone: string;
  homeroomTeacherName: string;
  homeroomTeacherPhone: string;
  academicYear: string;
  grade7KhmerDiag: Grade7KhmerDiagRow[];
  grade7MathDiag: Grade7MathDiagRow[];
  rows: StudentPlanSubjectRowState[];
}

export const GRADE_7_DIAGNOSTIC_LEVELS = ['ទី៧', 'ទី៦', 'ទី៥', 'ទី៤', 'ទី៣'] as const;

export const GRADE_7_KHMER_COMPETENCIES: Array<{
  key: 'letters' | 'phonics' | 'vocab' | 'fluency' | 'comprehension' | 'baselineScore';
  labelKm: string;
}> = [
  { key: 'letters', labelKm: '១. ស្គាល់តួអក្សរ' },
  { key: 'phonics', labelKm: '២. ស្គាល់សូរ' },
  { key: 'vocab', labelKm: '៣. វាក្យស័ព្ទ' },
  { key: 'fluency', labelKm: '៤. អានស្ទាត់' },
  { key: 'comprehension', labelKm: '៥. អានយល់ន័យ' },
  { key: 'baselineScore', labelKm: 'កម្រិតពិន្ទុនៅដើមឆ្នាំ' },
];

export const GRADE_7_MATH_GRADE_COLS: Array<{
  key: 'gradeA' | 'gradeB' | 'gradeC' | 'gradeD' | 'gradeE' | 'gradeF';
  label: MoeysGradeLetter;
}> = [
  { key: 'gradeA', label: 'A' },
  { key: 'gradeB', label: 'B' },
  { key: 'gradeC', label: 'C' },
  { key: 'gradeD', label: 'D' },
  { key: 'gradeE', label: 'E' },
  { key: 'gradeF', label: 'F' },
];

export const GRADE_7_QUARTERS: Array<{
  key: 'q1' | 'q2' | 'q3' | 'q4';
  labelKm: string;
}> = [
  { key: 'q1', labelKm: 'ត្រីមាសទី១' },
  { key: 'q2', labelKm: 'ត្រីមាសទី២' },
  { key: 'q3', labelKm: 'ត្រីមាសទី៣' },
  { key: 'q4', labelKm: 'ត្រីមាសទី៤' },
];

export const GRADE_8_12_MONTHS: Array<{ key: string; labelKm: string; shortKm: string }> = [
  { key: 'jan', labelKm: 'ខែមករា', shortKm: 'មករា' },
  { key: 'feb', labelKm: 'ខែកុម្ភៈ', shortKm: 'កុម្ភៈ' },
  { key: 'mar', labelKm: 'ខែមីនា', shortKm: 'មីនា' },
  { key: 'apr', labelKm: 'ខែមេសា', shortKm: 'មេសា' },
  { key: 'may', labelKm: 'ខែឧសភា', shortKm: 'ឧសភា' },
  { key: 'jun', labelKm: 'ខែមិថុនា', shortKm: 'មិថុនា' },
  { key: 'jul', labelKm: 'ខែកក្កដា', shortKm: 'កក្កដា' },
  { key: 'aug', labelKm: 'ខែសីហា', shortKm: 'សីហា' },
  { key: 'sep', labelKm: 'ខែកញ្ញា', shortKm: 'កញ្ញា' },
  { key: 'oct', labelKm: 'ខែតុលា', shortKm: 'តុលា' },
];

// Official Page 27 (Grade 7) & Page 29 (Grades 8–12) both track ខែមករា ដល់ ខែតុលា
export const GRADE_7_MONTHS: Array<{ key: string; labelKm: string; shortKm: string }> =
  GRADE_8_12_MONTHS;

export const OFFICIAL_10_SUBJECTS: OfficialSubjectDef[] = [
  {
    id: 'khmer',
    orderKm: '១',
    labelKm: '១. ខ្មែរ',
    defaultMaxScore: 100,
    matchHints: ['ភាសាខ្មែរ', 'ខ្មែរ', 'អក្សរសាស្ត្រ', 'khmer', 'khm', 'km'],
  },
  {
    id: 'math',
    orderKm: '២',
    labelKm: '២. គណិត',
    defaultMaxScore: 100,
    matchHints: ['គណិតវិទ្យា', 'គណិត', 'math', 'mat'],
  },
  {
    id: 'english',
    orderKm: '៣',
    labelKm: '៣. អង់គ្លេស',
    defaultMaxScore: 50,
    matchHints: ['អង់គ្លេស', 'ភាសាបរទេស', 'english', 'eng', 'foreign'],
  },
  {
    id: 'physics',
    orderKm: '៤',
    labelKm: '៤. រូបវិទ្យា',
    defaultMaxScore: 50,
    matchHints: ['រូបវិទ្យា', 'រូប', 'physics', 'phy'],
  },
  {
    id: 'chemistry',
    orderKm: '៥',
    labelKm: '៥. គីមីវិទ្យា',
    defaultMaxScore: 50,
    matchHints: ['គីមីវិទ្យា', 'គីមី', 'chemistry', 'chem'],
  },
  {
    id: 'biology',
    orderKm: '៦',
    labelKm: '៦. ជីវវិទ្យា',
    defaultMaxScore: 50,
    matchHints: ['ជីវវិទ្យា', 'ជីវ', 'biology', 'bio'],
  },
  {
    id: 'earth',
    orderKm: '៧',
    labelKm: '៧. ផែនដីវិទ្យា',
    defaultMaxScore: 50,
    matchHints: ['ផែនដីវិទ្យា', 'ផែនដី', 'ផែនដី-បរិស្ថាន', 'earth', 'geology'],
  },
  {
    id: 'civics',
    orderKm: '៨',
    labelKm: '៨. ពលរដ្ឋវិជ្ជា',
    defaultMaxScore: 50,
    matchHints: ['សីល-ពលរដ្ឋ', 'ពលរដ្ឋវិជ្ជា', 'ពលរដ្ឋ', 'សីលធម៌', 'សីល', 'civic', 'moral'],
  },
  {
    id: 'history',
    orderKm: '៩',
    labelKm: '៩. ប្រវត្តិវិទ្យា',
    defaultMaxScore: 50,
    matchHints: ['ប្រវត្តិវិទ្យា', 'ប្រវត្តិ', 'history', 'hist'],
  },
  {
    id: 'geography',
    orderKm: '១០',
    labelKm: '១០. ភូមិវិទ្យា',
    defaultMaxScore: 50,
    matchHints: ['ភូមិវិទ្យា', 'ភូមិ', 'geography', 'geo'],
  },
];

export const OFFICIAL_SCALE_100_TEXT =
  'កម្រិតពិន្ទុ (១០០)៖  F ក្រោម 50 ពិន្ទុ   |   E ពី 51–60 ពិន្ទុ   |   D ពី 61–70 ពិន្ទុ   |   C ពី 71–79 ពិន្ទុ   |   B ពី 80–89 ពិន្ទុ   |   A ពី 90–100 ពិន្ទុ';

export const OFFICIAL_SCALE_50_TEXT =
  'កម្រិតពិន្ទុ (៥០)៖   F ក្រោម 25 ពិន្ទុ   |   E ពី 25–29 ពិន្ទុ   |   D ពី 30–34 ពិន្ទុ   |   C ពី 35–39 ពិន្ទុ   |   B ពី 40–44 ពិន្ទុ   |   A ពី 45–50 ពិន្ទុ';

export function getMonthsForTemplate(templateType: StudentPlanTemplateType) {
  return templateType === 'grade7' ? GRADE_7_MONTHS : GRADE_8_12_MONTHS;
}

export function getTemplateTitleKm(templateType: StudentPlanTemplateType): string {
  return templateType === 'grade7'
    ? 'ទម្រង់សម្រាប់សិស្សថ្នាក់ទី ៧'
    : 'ទម្រង់សម្រាប់សិស្សថ្នាក់ទី ៨ ដល់ ១២';
}

/**
 * Automatically detects whether a student belongs to Grade 7 or Grades 8–12
 * from their gradeClass string (handles Khmer & Latin digits: "7A", "៧ក", "ថ្នាក់ទី ៧", "10B", "១២គ").
 */
export function detectStudentPlanTemplateType(gradeClass: string): StudentPlanTemplateType {
  const normalized = normalizeKhmerDigitsStr(gradeClass || '')
    .replace(/\b20\d{2}\b/g, ' ')
    .trim();
  const match = normalized.match(/\d+/);
  if (match) {
    const gradeNum = Number(match[0]);
    if (gradeNum === 7) return 'grade7';
    if (gradeNum >= 8 && gradeNum <= 12) return 'grade8_12';
  }
  if (normalized.includes('ប្រាំពីរ')) return 'grade7';
  return 'grade8_12';
}

function findMatchingSubjectScore(
  subjectDef: OfficialSubjectDef,
  subjectScores: SubjectScoreItem[]
): SubjectScoreItem | undefined {
  for (const hint of subjectDef.matchHints) {
    const h = hint.toLowerCase();
    const hit = subjectScores.find((s) => s.subject.toLowerCase().includes(h));
    if (hit) return hit;
  }
  return undefined;
}

function pickFieldFromCells(
  cells: Record<string, string> | undefined,
  hints: string[]
): string {
  if (!cells) return '';
  for (const hint of hints) {
    const lowerHint = hint.toLowerCase();
    for (const [k, v] of Object.entries(cells)) {
      if (v && k.toLowerCase().includes(lowerHint)) {
        return v.trim();
      }
    }
  }
  return '';
}

const PLAN_STORAGE_PREFIX = 'sg_student_plan_form_v12_';

/**
 * Maps Source 1 [AA] បណ្ណក្រីក្រ into official MoEYS គ្រួសារ field:
 * - «មិនមាន» -> «ធម្មតា»
 * - «ក្រ១», «ក្រ២», «ហានិភ័យ» -> «មានបណ្ណសមធម៌»
 */
function mapFamilyStatusFromSource1(cells: Record<string, string> | undefined): string {
  if (!cells) return '';

  const rawPoorCard = pickFieldFromCells(cells, [
    'បណ្ណក្រីក្រ',
    'ប័ណ្ណក្រីក្រ',
    'បណ្ណសមធម៌',
    'ប័ណ្ណសមធម៌',
    'ក្រីក្រ',
    'idpoor',
    'poor',
  ]);

  const raw =
    rawPoorCard ||
    pickFieldFromCells(cells, ['ស្ថានភាពគ្រួសារ', 'គ្រួសារ', 'family']);

  if (!raw) return '';

  const norm = normalizeKhmerDigitsStr(raw).trim().toLowerCase();
  const compact = norm.replace(/\s+/g, '');

  // Check "មិនមាន" / none FIRST because "មិនមាន" contains "មាន"
  if (
    compact.includes('មិនមាន') ||
    compact.includes('គ្មាន') ||
    compact.includes('អត់មាន') ||
    compact === 'អត់' ||
    compact === 'ធម្មតា' ||
    compact === 'no' ||
    compact === 'none' ||
    compact === 'normal' ||
    compact === '-' ||
    compact === '0'
  ) {
    return 'ធម្មតា';
  }

  if (
    compact.includes('ក្រ1') ||
    compact.includes('ក្រ2') ||
    compact.includes('ហានិភ័យ') ||
    compact.includes('ហានីភ័យ') ||
    compact.includes('ក្រីក្រ') ||
    compact.includes('សមធម៌') ||
    compact.includes('idpoor') ||
    compact.includes('poor') ||
    compact.includes('មាន')
  ) {
    return 'មានបណ្ណសមធម៌';
  }

  return raw.trim();
}

export function loadSavedStudentPlanForm(storageKey: string): Partial<StudentPlanFormState> | null {
  try {
    const raw = localStorage.getItem(`${PLAN_STORAGE_PREFIX}${storageKey}`);
    if (!raw) return null;
    return JSON.parse(raw) as Partial<StudentPlanFormState>;
  } catch {
    return null;
  }
}

export function saveStudentPlanForm(storageKey: string, state: StudentPlanFormState): void {
  try {
    localStorage.setItem(`${PLAN_STORAGE_PREFIX}${storageKey}`, JSON.stringify(state));
  } catch {
    // ignore storage quota errors
  }
}

export function clearSavedStudentPlanForm(storageKey: string): void {
  try {
    localStorage.removeItem(`${PLAN_STORAGE_PREFIX}${storageKey}`);
  } catch {
    // ignore storage errors
  }
}

type Grade7DiagLevel = (typeof GRADE_7_DIAGNOSTIC_LEVELS)[number];

function detectDiagnosticLevelFromText(raw: string): Grade7DiagLevel | null {
  const norm = normalizeKhmerDigitsStr(raw || '').toLowerCase().trim();
  if (!norm) return null;
  if (/(?:ទី\s*7|ថ្នាក់\s*7|grade\s*7|\bg7\b|^7$)/.test(norm)) return 'ទី៧';
  if (/(?:ទី\s*6|ថ្នាក់\s*6|grade\s*6|\bg6\b|^6$)/.test(norm)) return 'ទី៦';
  if (/(?:ទី\s*5|ថ្នាក់\s*5|grade\s*5|\bg5\b|^5$)/.test(norm)) return 'ទី៥';
  if (/(?:ទី\s*4|ថ្នាក់\s*4|grade\s*4|\bg4\b|^4$)/.test(norm)) return 'ទី៤';
  if (/(?:ទី\s*3|ថ្នាក់\s*3|grade\s*3|\bg3\b|^3$)/.test(norm)) return 'ទី៣';
  return null;
}

function inferGradeSmartFromSource3(raw: string, colHeader = ''): MoeysGradeLetter {
  const trimmed = (raw || '').trim().toUpperCase();
  if (!trimmed) return '';
  const letterMatch = trimmed.match(/(?:^|[\s(:/-])([A-F])[+-]?(?:$|[\s):/-])/);
  if (letterMatch) return letterMatch[1] as MoeysGradeLetter;

  const numStr = normalizeKhmerDigitsStr(trimmed).replace(/[^\d.]/g, '');
  if (!numStr) return '';
  const num = Number(numStr);
  if (!Number.isFinite(num) || num < 0) return '';

  const headerNorm = normalizeKhmerDigitsStr(colHeader || '').toLowerCase();
  const maxScale = /50/.test(headerNorm) && !/100/.test(headerNorm) ? 50 : 100;
  const pct = maxScale > 0 ? (num / maxScale) * 100 : num;
  return pctToMoeysGrade(pct);
}

export interface Grade7KhmerLevelSkills {
  letters?: string;
  phonics?: string;
  vocab?: string;
  fluency?: string;
  comprehension?: string;
  baselineScore?: string;
}

export interface Grade7Source3ExtractedData {
  matched: boolean;
  khmerLevel: Grade7DiagLevel;
  khmerLetters: string;
  khmerPhonics: string;
  khmerVocab: string;
  khmerFluency: string;
  khmerComprehension: string;
  khmerBaseline: string;
  khmerGrade: MoeysGradeLetter;
  khmerByLevel: Partial<Record<Grade7DiagLevel, string>>;
  khmerCompByLevel: Partial<Record<Grade7DiagLevel, Grade7KhmerLevelSkills>>;
  mathLevel: Grade7DiagLevel;
  mathRaw: string;
  mathGrade: MoeysGradeLetter;
  mathByLevel: Partial<Record<Grade7DiagLevel, { raw: string; grade: MoeysGradeLetter }>>;
  mathExplicitGrades: Partial<Record<MoeysGradeLetter, string>>;
  mathExplicitByLevel: Partial<Record<Grade7DiagLevel, Partial<Record<MoeysGradeLetter, string>>>>;
  matchedColumnsPreview: Array<{ label: string; value: string; subject: 'khmer' | 'math' }>;
}

/**
 * Extracts Grade 7 Foundational Khmer & Mathematics diagnostic test data
 * strictly from Source 3 (matched by Student ID / អត្តលេខ).
 * Supports single-tab wide format, multi-tab (separate Khmer & Math tabs),
 * merged multi-row headers, standalone A–F grade columns, and multi-row per-level (ទី៧–ទី៣) tables.
 */
export function extractGrade7DiagnosticFromSource3(
  source3Cells?: Record<string, string>,
  source3Rows?: Array<Record<string, string>>
): Grade7Source3ExtractedData {
  const rowsList =
    source3Rows && source3Rows.length > 0
      ? source3Rows
      : source3Cells && Object.keys(source3Cells).length > 0
      ? [source3Cells]
      : [];

  const result: Grade7Source3ExtractedData = {
    matched: rowsList.length > 0,
    khmerLevel: 'ទី៧',
    khmerLetters: '',
    khmerPhonics: '',
    khmerVocab: '',
    khmerFluency: '',
    khmerComprehension: '',
    khmerBaseline: '',
    khmerGrade: '',
    khmerByLevel: {},
    khmerCompByLevel: {},
    mathLevel: 'ទី៧',
    mathRaw: '',
    mathGrade: '',
    mathByLevel: {},
    mathExplicitGrades: {},
    mathExplicitByLevel: {},
    matchedColumnsPreview: [],
  };

  if (rowsList.length === 0) return result;

  const seenPreview = new Set<string>();
  const addPreview = (label: string, value: string, subject: 'khmer' | 'math') => {
    const key = `${subject}:${label}`;
    if (value && !seenPreview.has(key)) {
      seenPreview.add(key);
      result.matchedColumnsPreview.push({ label, value, subject });
    }
  };

  const isKhmerKey = (k: string) =>
    /ខ្មែរ|ភាសាខ្មែរ|អក្សរសាស្ត្រ|khmer|\bkhm\b|\bkm\b/i.test(k);
  const isMathKey = (k: string) => /គណិត|គណិតវិទ្យា|math|\bmat\b/i.test(k);
  const isLevelKey = (k: string) => /កម្រិតថ្នាក់|កម្រិតសិក្សា|កម្រិត|level/i.test(k);
  const isIgnoreIdOrMetaKey = (k: string) =>
    k === '__tabTitle' ||
    k.startsWith('__col:') ||
    k.startsWith('__hdr:') ||
    /អត្តលេខ|ឈ្មោះ|គោត្តនាម|នាមត្រកូល|នាមខ្លួន|ភេទ|ទូរស័ព្ទ|phone|tel|dob|កំណើត|ល\.រ|លេខរៀង|^\s*no\s*$|ត្រីមាស|ចុងឆ្នាំ|ផែន|សម្រេច/i.test(
      k
    );

  const isLettersKey = (k: string) => /ស្គាល់តួអក្សរ|តួអក្សរ|letter/i.test(k);
  const isPhonicsKey = (k: string) => /ស្គាល់សូរ|\bសូរ\b|សូរ|phonic|sound/i.test(k);
  const isVocabKey = (k: string) => /វាក្យស័ព្ទ|វាក្យ|ពាក្យ|vocab/i.test(k);
  const isFluencyKey = (k: string) => /អានស្ទាត់|ស្ទាត់|fluency/i.test(k);
  const isCompKey = (k: string) => /អានយល់ន័យ|យល់ន័យ|comprehension/i.test(k);

  const extractStandaloneGradeColLetter = (rawKey: string): MoeysGradeLetter => {
    // Strip deduplication suffix like " (K)" or merged parent like "គណិតវិទ្យា | A"
    const withoutColSuffix = rawKey.replace(/\s*\([A-Z]{1,3}\)\s*$/, '').trim();
    const lastSegment = withoutColSuffix.split('|').pop()?.trim() || withoutColSuffix;
    const exactMatch = lastSegment.match(/^([A-F])$/i);
    if (exactMatch) return exactMatch[1].toUpperCase() as MoeysGradeLetter;
    const prefixedMatch = withoutColSuffix.match(/(?:គណិត|math|និទ្ទេស|កម្រិត)[\s\-_:|()]*([A-F])$/i);
    if (prefixedMatch) return prefixedMatch[1].toUpperCase() as MoeysGradeLetter;
    return '';
  };

  rowsList.forEach((rowCells) => {
    const tabTitle = (rowCells.__tabTitle || '').trim();
    const tabIsKhmer = tabTitle ? isKhmerKey(tabTitle) && !isMathKey(tabTitle) : false;
    const tabIsMath = tabTitle ? isMathKey(tabTitle) && !isKhmerKey(tabTitle) : false;

    const subjectCellVal = pickFieldFromCells(rowCells, ['មុខវិជ្ជា', 'subject']).toLowerCase();
    const rowIsKhmer = subjectCellVal ? isKhmerKey(subjectCellVal) : tabIsKhmer;
    const rowIsMath = subjectCellVal ? isMathKey(subjectCellVal) : tabIsMath;

    const entries = Object.entries(rowCells);

    // Count how many standalone A–F columns exist in this row's schema (detects Math A–F matrix even on wide tabs!)
    const standaloneAFCount = entries.filter(([k]) => Boolean(extractStandaloneGradeColLetter(k))).length;
    const hasMathAFMatrix = standaloneAFCount >= 3;

    // Detect row-level diagnostic level (ទី៧–ទី៣) if present
    let rowKhmerLevel: Grade7DiagLevel | null = null;
    let rowMathLevel: Grade7DiagLevel | null = null;
    let rowGenericLevel: Grade7DiagLevel | null = null;

    for (const [rawKey, rawVal] of entries) {
      const val = (rawVal || '').trim();
      if (!val || isIgnoreIdOrMetaKey(rawKey)) continue;
      const keyLower = rawKey.toLowerCase();
      if (!isLevelKey(keyLower)) continue;
      const lvl = detectDiagnosticLevelFromText(val);
      if (!lvl) continue;
      if (isKhmerKey(keyLower) || rowIsKhmer) {
        rowKhmerLevel = lvl;
        result.khmerLevel = lvl;
      } else if (isMathKey(keyLower) || rowIsMath) {
        rowMathLevel = lvl;
        result.mathLevel = lvl;
      } else {
        rowGenericLevel = lvl;
      }
    }

    if (rowGenericLevel) {
      if (!rowKhmerLevel && !rowIsMath) {
        rowKhmerLevel = rowGenericLevel;
        result.khmerLevel = rowGenericLevel;
      }
      if (!rowMathLevel && !rowIsKhmer) {
        rowMathLevel = rowGenericLevel;
        result.mathLevel = rowGenericLevel;
      }
    }

    const activeKhmerLvl: Grade7DiagLevel = rowKhmerLevel || result.khmerLevel || 'ទី៧';
    const activeMathLvl: Grade7DiagLevel = rowMathLevel || result.mathLevel || 'ទី៧';

    const ensureKhmerLvlBucket = (lvl: Grade7DiagLevel) => {
      if (!result.khmerCompByLevel[lvl]) result.khmerCompByLevel[lvl] = {};
      return result.khmerCompByLevel[lvl]!;
    };
    const ensureMathLvlBucket = (lvl: Grade7DiagLevel) => {
      if (!result.mathExplicitByLevel[lvl]) result.mathExplicitByLevel[lvl] = {};
      return result.mathExplicitByLevel[lvl]!;
    };

    // Exact Source 3 Khmer diagnostic mapping (alternating ពិន្ទុ / និទ្ទេស — take ONLY និទ្ទេស!):
    // ១. ស្គាល់តួអក្សរ (letters)      នៅថ្នាក់ទី៣ ← [J] និទ្ទេស (skip [I])
    // ២. ស្គាល់សូរ (phonics)         នៅថ្នាក់ទី៤ ← [L] និទ្ទេស (skip [K])
    // ៣. វាក្យស័ព្ទ (vocab)          នៅថ្នាក់ទី៥ ← [N] និទ្ទេស (skip [M])
    // ៤. អានស្ទាត់ (fluency)         នៅថ្នាក់ទី៦ ← [P] និទ្ទេស (skip [O])
    // ៥. អានយល់ន័យ (comprehension)   នៅថ្នាក់ទី៧ ← [R] និទ្ទេស (when [R] is និទ្ទេស; skip [Q])
    const consumedExplicitKeys = new Set<string>();
    const markColConsumed = (colLetter: string) => {
      const hdr = (rowCells[`__hdr:${colLetter}`] || '').trim();
      if (hdr) consumedExplicitKeys.add(hdr);
    };

    const explicitKhmerGradeSlots: Array<{
      gradeCol: string;
      skipScoreCol: string;
      level: Grade7DiagLevel;
      field: keyof Grade7KhmerLevelSkills;
      labelKm: string;
      requireGradeHeader?: boolean;
    }> = [
      { gradeCol: 'J', skipScoreCol: 'I', level: 'ទី៣', field: 'letters', labelKm: '១. ស្គាល់តួអក្សរ · ទី៣' },
      { gradeCol: 'L', skipScoreCol: 'K', level: 'ទី៤', field: 'phonics', labelKm: '២. ស្គាល់សូរ · ទី៤' },
      { gradeCol: 'N', skipScoreCol: 'M', level: 'ទី៥', field: 'vocab', labelKm: '៣. វាក្យស័ព្ទ · ទី៥' },
      { gradeCol: 'P', skipScoreCol: 'O', level: 'ទី៦', field: 'fluency', labelKm: '៤. អានស្ទាត់ · ទី៦' },
      {
        gradeCol: 'R',
        skipScoreCol: 'Q',
        level: 'ទី៧',
        field: 'comprehension',
        labelKm: '៥. អានយល់ន័យ · ទី៧',
        requireGradeHeader: true,
      },
    ];

    if (!tabIsMath) {
      explicitKhmerGradeSlots.forEach((slot) => {
        const hdr = (rowCells[`__hdr:${slot.gradeCol}`] || '').trim();
        const val = (rowCells[`__col:${slot.gradeCol}`] || '').trim();
        const isMathCol = isMathKey(hdr) && !isKhmerKey(hdr);
        if (isMathCol) return;

        const isGradeHeader = /និទ្ទេស/i.test(hdr);
        if (slot.requireGradeHeader && (!isGradeHeader || /រួម|សរុប|ដើមឆ្នាំ/i.test(hdr))) {
          return;
        }

        // Consume both the grade column and its preceding score column so raw scores never leak into other rows
        markColConsumed(slot.gradeCol);
        markColConsumed(slot.skipScoreCol);

        if (val && val !== '-' && val !== '—') {
          const existingVal = result.khmerCompByLevel[slot.level]?.[slot.field];
          if (isGradeHeader || !existingVal) {
            ensureKhmerLvlBucket(slot.level)[slot.field] = val;
            addPreview(`[${slot.gradeCol}] និទ្ទេស (${slot.labelKm})`, val, 'khmer');
          }
        }
      });

      // Exact Source 3 Khmer baseline overall grade:
      // កម្រិតពិន្ទុនៅដើមឆ្នាំ ← [AG] និទ្ទេស (skip [AF] score column)
      const colAGHdr = (rowCells['__hdr:AG'] || '').trim();
      const colAGVal = (rowCells['__col:AG'] || '').trim();
      if (colAGHdr || colAGVal) {
        markColConsumed('AG');
        markColConsumed('AF');
        if (colAGVal && colAGVal !== '-' && colAGVal !== '—') {
          const agGrade = inferGradeSmartFromSource3(colAGVal, colAGHdr);
          ensureKhmerLvlBucket('ទី៧').baselineScore = colAGVal;
          result.khmerBaseline = colAGVal;
          result.khmerLevel = 'ទី៧';
          if (agGrade) result.khmerGrade = agGrade;
          addPreview('[AG] និទ្ទេស (កម្រិតពិន្ទុនៅដើមឆ្នាំ)', colAGVal, 'khmer');
        }
      }
    }

    // Exact Source 3 Mathematics start-of-year grade:
    // មុខវិជ្ជាគណិតវិទ្យា ← [AI] និទ្ទេស (skip [AH] score column)
    // បើ [AI] និទ្ទេសណា (A–F) គឺថ្នាក់ «ទី៧» tick ✅ ក្នុងជួរឈរនិទ្ទេសហ្នឹង!
    let hasExplicitMathAI = false;
    const colAIHdr = (rowCells['__hdr:AI'] || '').trim();
    const colAIVal = (rowCells['__col:AI'] || '').trim();
    if (colAIHdr || colAIVal) {
      markColConsumed('AI');
      markColConsumed('AH');
      if (colAIVal && colAIVal !== '-' && colAIVal !== '—') {
        const aiGrade = inferGradeSmartFromSource3(colAIVal, colAIHdr);
        if (aiGrade) {
          hasExplicitMathAI = true;
          result.mathLevel = 'ទី៧';
          result.mathGrade = aiGrade;
          result.mathRaw = '✅';
          result.mathExplicitGrades = { [aiGrade]: '✅' };
          result.mathExplicitByLevel['ទី៧'] = { [aiGrade]: '✅' };
          result.mathByLevel['ទី៧'] = { raw: '✅', grade: aiGrade };
          addPreview(`[AI] និទ្ទេស (គណិតវិទ្យា ទី៧ → ${aiGrade} ✅)`, colAIVal, 'math');
        }
      }
    }

    const hasExplicitKhmerBaselineAG = Boolean(
      !tabIsMath &&
        rowCells['__col:AG'] &&
        rowCells['__col:AG'].trim() &&
        rowCells['__col:AG'].trim() !== '-' &&
        rowCells['__col:AG'].trim() !== '—'
    );

    for (const [rawKey, rawVal] of entries) {
      const val = (rawVal || '').trim();
      if (!val || val === '-' || val === '—' || isIgnoreIdOrMetaKey(rawKey)) continue;
      if (consumedExplicitKeys.has(rawKey)) continue;
      const keyLower = rawKey.toLowerCase();

      // Skip level-only cells already processed above
      if (isLevelKey(keyLower) && detectDiagnosticLevelFromText(val) && !/ពិន្ទុ/.test(keyLower)) {
        continue;
      }

      // 1. Khmer 5 foundational competencies (ស្គាល់តួអក្សរ .. អានយល់ន័យ)
      const headerLvl = detectDiagnosticLevelFromText(rawKey);
      const khLvlTarget = headerLvl || activeKhmerLvl;
      if (isLettersKey(keyLower)) {
        if (!result.khmerLetters) result.khmerLetters = val;
        ensureKhmerLvlBucket(khLvlTarget).letters = val;
        addPreview(rawKey, val, 'khmer');
        continue;
      }
      if (isPhonicsKey(keyLower)) {
        if (!result.khmerPhonics) result.khmerPhonics = val;
        ensureKhmerLvlBucket(khLvlTarget).phonics = val;
        addPreview(rawKey, val, 'khmer');
        continue;
      }
      if (isVocabKey(keyLower)) {
        if (!result.khmerVocab) result.khmerVocab = val;
        ensureKhmerLvlBucket(khLvlTarget).vocab = val;
        addPreview(rawKey, val, 'khmer');
        continue;
      }
      if (isFluencyKey(keyLower)) {
        if (!result.khmerFluency) result.khmerFluency = val;
        ensureKhmerLvlBucket(khLvlTarget).fluency = val;
        addPreview(rawKey, val, 'khmer');
        continue;
      }
      if (isCompKey(keyLower)) {
        if (!result.khmerComprehension) result.khmerComprehension = val;
        ensureKhmerLvlBucket(khLvlTarget).comprehension = val;
        addPreview(rawKey, val, 'khmer');
        continue;
      }

      // 2. Explicit Math A–F columns (works on Math tab, tall row, OR wide table with A–F columns!)
      const afLetter = extractStandaloneGradeColLetter(rawKey);
      if (
        !hasExplicitMathAI &&
        afLetter &&
        (isMathKey(keyLower) || rowIsMath || hasMathAFMatrix) &&
        !isKhmerKey(keyLower)
      ) {
        const mathLvlTarget = headerLvl || activeMathLvl;
        result.mathExplicitGrades[afLetter] = val;
        ensureMathLvlBucket(mathLvlTarget)[afLetter] = val;
        if (!result.mathGrade) result.mathGrade = afLetter;
        addPreview(rawKey, val, 'math');
        continue;
      }

      // 3. Explicit per-level Khmer / Math columns (e.g. "ខ្មែរ ទី៧", "គណិត ទី៦")
      if (headerLvl && (isKhmerKey(keyLower) || rowIsKhmer) && !isMathKey(keyLower)) {
        if (!(hasExplicitKhmerBaselineAG && headerLvl === 'ទី៧')) {
          result.khmerByLevel[headerLvl] = val;
          ensureKhmerLvlBucket(headerLvl).baselineScore = val;
          addPreview(rawKey, val, 'khmer');
        }
        continue;
      }
      if (headerLvl && (isMathKey(keyLower) || rowIsMath) && !isKhmerKey(keyLower)) {
        if (!(hasExplicitMathAI && headerLvl === 'ទី៧')) {
          result.mathByLevel[headerLvl] = {
            raw: val,
            grade: inferGradeSmartFromSource3(val, rawKey),
          };
          addPreview(rawKey, val, 'math');
        }
        continue;
      }

      // 4. Overall Khmer baseline score/grade column in Source 3
      const isBaselineMetricHeader =
        /កម្រិតពិន្ទុ|ពិន្ទុនៅដើមឆ្នាំ|ដើមឆ្នាំ|ពិន្ទុ|និទ្ទេស|លទ្ធផល|score|grade/i.test(keyLower);
      if ((isKhmerKey(keyLower) && !isMathKey(keyLower)) || (rowIsKhmer && isBaselineMetricHeader)) {
        if (hasExplicitKhmerBaselineAG) continue;
        const lvlInVal = detectDiagnosticLevelFromText(val);
        const inferredG = inferGradeSmartFromSource3(val, rawKey);
        if (lvlInVal && !inferredG && !/\d{2,}/.test(normalizeKhmerDigitsStr(val))) {
          result.khmerLevel = lvlInVal;
        } else {
          if (!result.khmerBaseline) {
            result.khmerBaseline = val;
          } else if (inferredG && !result.khmerBaseline.toUpperCase().includes(inferredG)) {
            result.khmerBaseline = `${result.khmerBaseline} (${inferredG})`;
          }
          ensureKhmerLvlBucket(activeKhmerLvl).baselineScore = val;
          if (inferredG && !result.khmerGrade) result.khmerGrade = inferredG;
        }
        addPreview(rawKey, val, 'khmer');
        continue;
      }

      // 5. Overall Math baseline score/grade column in Source 3
      if ((isMathKey(keyLower) && !isKhmerKey(keyLower)) || (rowIsMath && isBaselineMetricHeader)) {
        if (hasExplicitMathAI) continue;
        const lvlInVal = detectDiagnosticLevelFromText(val);
        const inferredG = inferGradeSmartFromSource3(val, rawKey);
        if (lvlInVal && !inferredG && !/\d{2,}/.test(normalizeKhmerDigitsStr(val))) {
          result.mathLevel = lvlInVal;
        } else {
          if (!result.mathRaw) {
            result.mathRaw = val;
          } else if (inferredG && !result.mathRaw.toUpperCase().includes(inferredG)) {
            result.mathRaw = `${result.mathRaw} (${inferredG})`;
          }
          if (inferredG && !result.mathGrade) result.mathGrade = inferredG;
          result.mathByLevel[activeMathLvl] = {
            raw: val,
            grade: inferredG || result.mathGrade,
          };
        }
        addPreview(rawKey, val, 'math');
      }
    }
  });

  if (!result.khmerGrade && result.khmerBaseline) {
    result.khmerGrade = inferGradeSmartFromSource3(result.khmerBaseline);
  }
  if (!result.mathGrade && result.mathRaw) {
    result.mathGrade = inferGradeSmartFromSource3(result.mathRaw);
  }

  return result;
}

function buildDefaultGrade7KhmerDiag(
  savedRows?: Grade7KhmerDiagRow[],
  s3Diag?: Grade7Source3ExtractedData
): Grade7KhmerDiagRow[] {
  return GRADE_7_DIAGNOSTIC_LEVELS.map((levelKm) => {
    const saved = savedRows?.find((r) => r.levelKm === levelKm);
    const isTargetLevel = Boolean(s3Diag?.matched && s3Diag.khmerLevel === levelKm);
    const perLevelSkills = s3Diag?.khmerCompByLevel[levelKm];
    const perLevelVal = perLevelSkills?.baselineScore || s3Diag?.khmerByLevel[levelKm] || '';

    const baseScoreText = perLevelVal
      ? perLevelVal
      : isTargetLevel && s3Diag
      ? s3Diag.khmerBaseline
      : '';

    return {
      levelKm,
      letters:
        saved?.letters ??
        (perLevelSkills?.letters ?? (isTargetLevel && s3Diag ? s3Diag.khmerLetters : '')),
      phonics:
        saved?.phonics ??
        (perLevelSkills?.phonics ?? (isTargetLevel && s3Diag ? s3Diag.khmerPhonics : '')),
      vocab:
        saved?.vocab ??
        (perLevelSkills?.vocab ?? (isTargetLevel && s3Diag ? s3Diag.khmerVocab : '')),
      fluency:
        saved?.fluency ??
        (perLevelSkills?.fluency ?? (isTargetLevel && s3Diag ? s3Diag.khmerFluency : '')),
      comprehension:
        saved?.comprehension ??
        (perLevelSkills?.comprehension ??
          (isTargetLevel && s3Diag ? s3Diag.khmerComprehension : '')),
      baselineScore: saved?.baselineScore ?? baseScoreText,
      // Quarterly & End-of-Year cells left blank by default for students to fill by hand
      q1: { plan: saved?.q1?.plan ?? '', actual: saved?.q1?.actual ?? '' },
      q2: { plan: saved?.q2?.plan ?? '', actual: saved?.q2?.actual ?? '' },
      q3: { plan: saved?.q3?.plan ?? '', actual: saved?.q3?.actual ?? '' },
      q4: { plan: saved?.q4?.plan ?? '', actual: saved?.q4?.actual ?? '' },
      endYear: { plan: saved?.endYear?.plan ?? '', actual: saved?.endYear?.actual ?? '' },
    };
  });
}

function buildDefaultGrade7MathDiag(
  savedRows?: Grade7MathDiagRow[],
  s3Diag?: Grade7Source3ExtractedData
): Grade7MathDiagRow[] {
  return GRADE_7_DIAGNOSTIC_LEVELS.map((levelKm) => {
    const saved = savedRows?.find((r) => r.levelKm === levelKm);
    const isTargetLevel = Boolean(s3Diag?.matched && s3Diag.mathLevel === levelKm);
    const perLevelHit = s3Diag?.mathByLevel[levelKm];
    const perLevelExplicit = s3Diag?.mathExplicitByLevel[levelKm];

    const baseGrade: MoeysGradeLetter = perLevelHit
      ? perLevelHit.grade
      : isTargetLevel && s3Diag
      ? s3Diag.mathGrade
      : '';
    const rawVal = perLevelHit
      ? perLevelHit.raw
      : isTargetLevel && s3Diag
      ? s3Diag.mathRaw
      : '';

    const markFor = (letter: MoeysGradeLetter) => {
      if (perLevelExplicit?.[letter]) {
        return perLevelExplicit[letter] || '';
      }
      if (isTargetLevel && s3Diag?.mathExplicitGrades[letter]) {
        return s3Diag.mathExplicitGrades[letter] || '';
      }
      if (baseGrade === letter) {
        return rawVal || '✓';
      }
      return '';
    };

    return {
      levelKm,
      gradeA: saved?.gradeA ?? markFor('A'),
      gradeB: saved?.gradeB ?? markFor('B'),
      gradeC: saved?.gradeC ?? markFor('C'),
      gradeD: saved?.gradeD ?? markFor('D'),
      gradeE: saved?.gradeE ?? markFor('E'),
      gradeF: saved?.gradeF ?? markFor('F'),
      // Quarterly & End-of-Year cells left blank by default for students to fill by hand
      q1: { plan: saved?.q1?.plan ?? '', actual: saved?.q1?.actual ?? '' },
      q2: { plan: saved?.q2?.plan ?? '', actual: saved?.q2?.actual ?? '' },
      q3: { plan: saved?.q3?.plan ?? '', actual: saved?.q3?.actual ?? '' },
      q4: { plan: saved?.q4?.plan ?? '', actual: saved?.q4?.actual ?? '' },
      endYear: { plan: saved?.endYear?.plan ?? '', actual: saved?.endYear?.actual ?? '' },
    };
  });
}

export function buildBlankStudentPlanFormState(params: {
  templateType: StudentPlanTemplateType;
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
}): StudentPlanFormState {
  const { templateType, schoolTitle, schoolProfile } = params;
  const months = getMonthsForTemplate(templateType);
  const storageKey = `blank_sample_${templateType}`;
  const saved = loadSavedStudentPlanForm(storageKey);

  const rows: StudentPlanSubjectRowState[] = OFFICIAL_10_SUBJECTS.map((subj) => {
    const savedRow = saved?.rows?.find((r) => r.subjectId === subj.id);
    const monthCells: Record<string, StudentPlanMonthlyCell> = {};
    months.forEach((m) => {
      const savedCell = savedRow?.months?.[m.key];
      monthCells[m.key] = {
        plan: savedCell?.plan ?? '',
        actual: savedCell?.actual ?? '',
      };
    });
    return {
      subjectId: subj.id,
      labelKm: subj.labelKm,
      maxScore: subj.defaultMaxScore,
      baseline: savedRow?.baseline ?? '',
      baselineGrade: '',
      months: monthCells,
      endPlan: savedRow?.endPlan ?? '',
      endActual: savedRow?.endActual ?? '',
    };
  });

  return {
    templateType,
    studentName: saved?.studentName ?? '',
    studentId4: saved?.studentId4 ?? '',
    gender: saved?.gender ?? '',
    gradeClass: saved?.gradeClass ?? (templateType === 'grade7' ? '៧' : ''),
    familyStatus: saved?.familyStatus ?? '',
    previousPrimarySchool: saved?.previousPrimarySchool ?? '',
    schoolName: saved?.schoolName ?? (schoolProfile?.schoolName || schoolTitle || ''),
    province: saved?.province ?? (schoolProfile?.province || ''),
    parentName: saved?.parentName ?? '',
    parentPhone: saved?.parentPhone ?? '',
    homeroomTeacherName: saved?.homeroomTeacherName ?? '',
    homeroomTeacherPhone: saved?.homeroomTeacherPhone ?? '',
    academicYear: saved?.academicYear ?? (schoolProfile?.academicYear || '២០២៥–២០២៦'),
    grade7KhmerDiag: buildDefaultGrade7KhmerDiag(saved?.grade7KhmerDiag),
    grade7MathDiag: buildDefaultGrade7MathDiag(saved?.grade7MathDiag),
    rows,
  };
}

export function buildStudentPlanFormState(params: {
  plan: StudentPlanDraft;
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
}): StudentPlanFormState {
  const { plan, schoolTitle, schoolProfile } = params;
  // Resolve concise grade+room from Source 1 [O] ថ្នាក់ទី + [P] បន្ទប់ (e.g. "12A", "7B")
  const source1GradeClass =
    extractGradeClassFromCells(plan.source1Cells) ||
    formatGradeRoomClass(plan.gradeClass) ||
    plan.gradeClass;
  // Strictly enforce: Grade 7 uses Grade 7 template ONLY; Grades 8–12 use Grades 8–12 template ONLY
  const templateType = detectStudentPlanTemplateType(source1GradeClass);
  const months = getMonthsForTemplate(templateType);
  const storageKey = `${plan.studentId4 || plan.key}_${templateType}`;
  const saved = loadSavedStudentPlanForm(storageKey);

  // 1. SOURCE 1 (ប្រភពទី ១): Authoritative Student Profile Information
  const familyStatusAuto = mapFamilyStatusFromSource1(plan.source1Cells);
  const primarySchoolAuto =
    pickFieldFromCells(plan.source1Cells, ['បឋម', 'សាលាដើម', 'primary']) || '';
  const parentNameAuto =
    extractParentsWithOccupationFromCells(plan.source1Cells) ||
    plan.guardianName ||
    pickFieldFromCells(plan.source1Cells, ['ឈ្មោះមាតាបិតា', 'មាតាបិតា', 'អាណាព្យាបាល', 'ឪពុក', 'ម្តាយ', 'parent', 'guardian']) ||
    '';
  const parentPhoneAuto =
    plan.guardianPhone ||
    pickFieldFromCells(plan.source1Cells, ['ទូរស័ព្ទអាណាព្យាបាល', 'ទូរស័ព្ទមាតាបិតា', 'លេខទូរស័ព្ទ', 'ទូរស័ព្ទ', 'phone', 'tel']) ||
    '';
  const teacherNameAuto =
    plan.homeroomTeacherName ||
    pickFieldFromCells(plan.source1Cells, ['គ្រូបន្ទុក', 'គ្រូទទួលបន្ទុក', 'teacher']) ||
    '';
  const teacherPhoneAuto =
    plan.homeroomTeacherPhone ||
    pickFieldFromCells(plan.source1Cells, ['ទូរស័ព្ទគ្រូ', 'teacher phone']) ||
    '';

  // 2. SOURCE 2 (ប្រភពទី ២ — matched by [B] អត្តលេខ): Baseline Scores for All 10 Official Subjects
  // Direct column mapping: [I] ភាសាខ្មែរ, [J] គណិតវិទ្យា, [Y] ភាសាបរទេស, [K] រូបវិទ្យា, [L] គីមីវិទ្យា,
  // [M] ជីវវិទ្យា, [Q] ផែនដីវិទ្យា, [P] សីល-ពលរដ្ឋ, [N] ប្រវត្តិវិទ្យា, [R] ភូមិវិទ្យា
  // Monthly & End-of-Year plan/actual columns are left BLANK by default so students write them by hand!
  const rows: StudentPlanSubjectRowState[] = OFFICIAL_10_SUBJECTS.map((subj) => {
    const rawFromSource2Cell = pickFieldFromCells(plan.source2Cells, subj.matchHints);
    const hit = findMatchingSubjectScore(subj, plan.subjectScores);
    const maxScore = hit?.maxScore || subj.defaultMaxScore;

    const rawCandidate =
      rawFromSource2Cell && rawFromSource2Cell !== '-' && rawFromSource2Cell !== '—'
        ? rawFromSource2Cell
        : hit?.rawScore || '';

    const trimmedCandidate = rawCandidate.trim();
    const upperLetter = trimmedCandidate.toUpperCase().replace(/[+\-]/g, '');
    const isPureLetter =
      upperLetter === 'A' ||
      upperLetter === 'B' ||
      upperLetter === 'C' ||
      upperLetter === 'D' ||
      upperLetter === 'E' ||
      upperLetter === 'F';

    let baselineGrade: MoeysGradeLetter = '';
    let baselineVal = '';

    if (trimmedCandidate) {
      if (isPureLetter) {
        baselineGrade = upperLetter as MoeysGradeLetter;
        baselineVal = upperLetter;
      } else {
        baselineGrade = inferGradeFromCellText(trimmedCandidate, maxScore) || hit?.grade || '';
        const alreadyHasParenGrade = /\([A-F]\)/i.test(trimmedCandidate);
        baselineVal =
          baselineGrade && !alreadyHasParenGrade
            ? `${trimmedCandidate} (${baselineGrade})`
            : trimmedCandidate;
      }
    }

    const savedRow = saved?.rows?.find((r) => r.subjectId === subj.id);
    const monthCells: Record<string, StudentPlanMonthlyCell> = {};
    months.forEach((m) => {
      const savedCell = savedRow?.months?.[m.key];
      monthCells[m.key] = {
        plan: savedCell?.plan ?? '',
        actual: savedCell?.actual ?? '',
      };
    });

    return {
      subjectId: subj.id,
      labelKm: subj.labelKm,
      maxScore,
      baseline: savedRow?.baseline ?? baselineVal,
      baselineGrade,
      months: monthCells,
      endPlan: savedRow?.endPlan ?? '',
      endActual: savedRow?.endActual ?? '',
    };
  });

  // 3. SOURCE 3 (ប្រភពទី ៣ — matched by អត្តលេខ): Grade 7 Foundational Khmer & Mathematics Diagnostic Data
  const s3Grade7Diag = extractGrade7DiagnosticFromSource3(plan.source3Cells, plan.source3Rows);

  // Authoritative Source 1 full name ([E] នាមត្រកូល + [F] នាមខ្លួន) & exact [D] អត្តលេខ (e.g. "02247")
  const source1FullName = extractFullNameFromCells(plan.source1Cells) || plan.studentName;
  const source1ExactId =
    pickFieldFromCells(plan.source1Cells, ['អត្តលេខ', 'student id', 'student_id', 'លេខសម្គាល់']) ||
    (plan.studentId && !plan.studentId.startsWith('S1-') ? plan.studentId : '') ||
    plan.studentId4 ||
    plan.studentId ||
    '';

  return {
    templateType,
    studentName: saved?.studentName ?? source1FullName,
    studentId4: saved?.studentId4 ?? source1ExactId,
    gender: saved?.gender ?? plan.gender,
    gradeClass: saved?.gradeClass ?? source1GradeClass,
    familyStatus: saved?.familyStatus ?? familyStatusAuto,
    previousPrimarySchool: saved?.previousPrimarySchool ?? primarySchoolAuto,
    schoolName: saved?.schoolName ?? (schoolProfile?.schoolName || schoolTitle || ''),
    province: saved?.province ?? (schoolProfile?.province || ''),
    parentName: saved?.parentName ?? parentNameAuto,
    parentPhone: saved?.parentPhone ?? parentPhoneAuto,
    homeroomTeacherName: saved?.homeroomTeacherName ?? teacherNameAuto,
    homeroomTeacherPhone: saved?.homeroomTeacherPhone ?? teacherPhoneAuto,
    academicYear: saved?.academicYear ?? (schoolProfile?.academicYear || '២០២៥–២០២៦'),
    grade7KhmerDiag: buildDefaultGrade7KhmerDiag(saved?.grade7KhmerDiag, s3Grade7Diag),
    grade7MathDiag: buildDefaultGrade7MathDiag(saved?.grade7MathDiag, s3Grade7Diag),
    rows,
  };
}

export function inferGradeFromCellText(val: string, maxScore: number): MoeysGradeLetter {
  const trimmed = val.trim().toUpperCase();
  if (!trimmed) return '';
  const letterMatch = trimmed.match(/\b([A-F])\b|\(([A-F])\)/);
  if (letterMatch) {
    return (letterMatch[1] || letterMatch[2]) as MoeysGradeLetter;
  }
  const numStr = normalizeKhmerDigitsStr(trimmed).replace(/[^\d.]/g, '');
  if (!numStr) return '';
  const num = Number(numStr);
  if (!Number.isFinite(num)) return '';
  const pct = maxScore > 0 ? (num / maxScore) * 100 : num;
  return pctToMoeysGrade(pct);
}

// =========================================================================
// Official MoEYS A4 Landscape PDF Exporter (Exact Pages 28–29 Layout!)
// Supports single student OR batch printing (1 student per A4 landscape page)
// =========================================================================

function escapeHtml(val: string | number | undefined | null): string {
  return String(val ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function buildGrade7DiagnosticTablesHtml(form: StudentPlanFormState): string {
  const khmerRowsHtml = form.grade7KhmerDiag
    .map(
      (r) => `<tr>
        <td class="subj-col" style="text-align:center">${escapeHtml(r.levelKm)}</td>
        <td>${escapeHtml(r.letters)}</td>
        <td>${escapeHtml(r.phonics)}</td>
        <td>${escapeHtml(r.vocab)}</td>
        <td>${escapeHtml(r.fluency)}</td>
        <td>${escapeHtml(r.comprehension)}</td>
        <td class="base-col">${escapeHtml(r.baselineScore)}</td>
        <td class="cell-plan">${escapeHtml(r.q1.plan)}</td><td>${escapeHtml(r.q1.actual)}</td>
        <td class="cell-plan">${escapeHtml(r.q2.plan)}</td><td>${escapeHtml(r.q2.actual)}</td>
        <td class="cell-plan">${escapeHtml(r.q3.plan)}</td><td>${escapeHtml(r.q3.actual)}</td>
        <td class="cell-plan">${escapeHtml(r.q4.plan)}</td><td>${escapeHtml(r.q4.actual)}</td>
        <td class="end-plan">${escapeHtml(r.endYear.plan)}</td><td>${escapeHtml(r.endYear.actual)}</td>
      </tr>`
    )
    .join('');

  const mathRowsHtml = form.grade7MathDiag
    .map(
      (r) => `<tr>
        <td class="subj-col" style="text-align:center">${escapeHtml(r.levelKm)}</td>
        <td>${escapeHtml(r.gradeA)}</td>
        <td>${escapeHtml(r.gradeB)}</td>
        <td>${escapeHtml(r.gradeC)}</td>
        <td>${escapeHtml(r.gradeD)}</td>
        <td>${escapeHtml(r.gradeE)}</td>
        <td>${escapeHtml(r.gradeF)}</td>
        <td class="cell-plan">${escapeHtml(r.q1.plan)}</td><td>${escapeHtml(r.q1.actual)}</td>
        <td class="cell-plan">${escapeHtml(r.q2.plan)}</td><td>${escapeHtml(r.q2.actual)}</td>
        <td class="cell-plan">${escapeHtml(r.q3.plan)}</td><td>${escapeHtml(r.q3.actual)}</td>
        <td class="cell-plan">${escapeHtml(r.q4.plan)}</td><td>${escapeHtml(r.q4.actual)}</td>
        <td class="end-plan">${escapeHtml(r.endYear.plan)}</td><td>${escapeHtml(r.endYear.actual)}</td>
      </tr>`
    )
    .join('');

  return `<div class="sub-section-title">មុខវិជ្ជាគោល ភាសាខ្មែរ និងគណិតវិទ្យា (ទំព័រ ២៦)</div>
    <table class="plan-table">
      <thead>
        <tr>
          <th rowspan="3" style="width:7%">កម្រិតថ្នាក់</th>
          <th colspan="6">មុខវិជ្ជាភាសាខ្មែរ — កម្រិតលទ្ធផលសិក្សានៅដើមឆ្នាំ</th>
          <th colspan="8">លទ្ធផលតាមត្រីមាស</th>
          <th colspan="2" rowspan="2">កម្រិតពិន្ទុនៅចុងឆ្នាំ</th>
        </tr>
        <tr>
          <th rowspan="2">១. ស្គាល់តួអក្សរ</th>
          <th rowspan="2">២. ស្គាល់សូរ</th>
          <th rowspan="2">៣. វាក្យស័ព្ទ</th>
          <th rowspan="2">៤. អានស្ទាត់</th>
          <th rowspan="2">៥. អានយល់ន័យ</th>
          <th rowspan="2">កម្រិតពិន្ទុនៅដើមឆ្នាំ</th>
          <th colspan="2">ត្រីមាសទី១</th>
          <th colspan="2">ត្រីមាសទី២</th>
          <th colspan="2">ត្រីមាសទី៣</th>
          <th colspan="2">ត្រីមាសទី៤</th>
        </tr>
        <tr>
          <th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>
          <th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>
          <th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>
          <th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>
          <th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>
        </tr>
      </thead>
      <tbody>${khmerRowsHtml}</tbody>
    </table>

    <table class="plan-table">
      <thead>
        <tr>
          <th rowspan="3" style="width:7%">កម្រិតថ្នាក់</th>
          <th colspan="6">មុខវិជ្ជាគណិតវិទ្យា — កម្រិតលទ្ធផលសិក្សានៅដើមឆ្នាំ</th>
          <th colspan="8">លទ្ធផលតាមត្រីមាស</th>
          <th colspan="2" rowspan="2">កម្រិតពិន្ទុនៅចុងឆ្នាំ</th>
        </tr>
        <tr>
          <th rowspan="2">A</th>
          <th rowspan="2">B</th>
          <th rowspan="2">C</th>
          <th rowspan="2">D</th>
          <th rowspan="2">E</th>
          <th rowspan="2">F</th>
          <th colspan="2">ត្រីមាសទី១</th>
          <th colspan="2">ត្រីមាសទី២</th>
          <th colspan="2">ត្រីមាសទី៣</th>
          <th colspan="2">ត្រីមាសទី៤</th>
        </tr>
        <tr>
          <th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>
          <th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>
          <th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>
          <th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>
          <th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>
        </tr>
      </thead>
      <tbody>${mathRowsHtml}</tbody>
    </table>`;
}

function buildSingleStudentPageHtml(form: StudentPlanFormState): string {
  const months = getMonthsForTemplate(form.templateType);
  const titleKm = getTemplateTitleKm(form.templateType);

  const monthHeaderRow = months
    .map((m) => `<th colspan="2" class="m-head">${escapeHtml(m.labelKm)}</th>`)
    .join('');

  const subHeaderRow = months
    .map(() => `<th class="sub-head">ផែន</th><th class="sub-head">សម្រេច</th>`)
    .join('');

  const bodyRows = form.rows
    .map((row) => {
      const monthTds = months
        .map((m) => {
          const cell = row.months[m.key] || { plan: '', actual: '' };
          return `<td class="cell-plan">${escapeHtml(cell.plan)}</td><td class="cell-actual">${escapeHtml(cell.actual)}</td>`;
        })
        .join('');

      return `<tr>
        <td class="subj-col">${escapeHtml(row.labelKm)}</td>
        <td class="base-col">${escapeHtml(row.baseline)}</td>
        ${monthTds}
        <td class="end-plan">${escapeHtml(row.endPlan)}</td>
        <td class="end-actual">${escapeHtml(row.endActual)}</td>
      </tr>`;
    })
    .join('');

  const headerAndMetaHtml = `
    <div class="top-header">
      <div class="left-org">
        <div class="appendix-tag">ឧបសម្ព័ន្ធ ១.១</div>
        <div>សាលារៀន៖ <strong>${escapeHtml(form.schoolName || '........................................')}</strong></div>
        <div>ខេត្ត/រាជធានី៖ <strong>${escapeHtml(form.province || '............................')}</strong> &nbsp;|&nbsp; ឆ្នាំសិក្សា៖ <strong>${escapeHtml(form.academicYear || '២០២៥–២០២៦')}</strong></div>
      </div>
      <div class="kingdom">
        <div class="k1">ព្រះរាជាណាចក្រកម្ពុជា</div>
        <div class="k2">ជាតិ សាសនា ព្រះមហាក្សត្រ</div>
        <div class="k-line"></div>
      </div>
      <div class="right-id">
        <div>អត្តលេខ (៤ខ្ទង់)៖ <span class="id-box">${escapeHtml(form.studentId4 || '........')}</span></div>
        <div>ថ្នាក់ទី៖ <strong>${escapeHtml(form.gradeClass || '........')}</strong> &nbsp;|&nbsp; ភេទ៖ <strong>${escapeHtml(form.gender || '......')}</strong></div>
      </div>
    </div>

    <div class="doc-title">ផែនការសិក្សារបស់សិស្ស — ${escapeHtml(titleKm)}</div>

    <div class="meta-grid">
      <div class="meta-item"><span class="lbl">ឈ្មោះសិស្ស៖</span> <span class="val strong">${escapeHtml(form.studentName || '......................................')}</span></div>
      <div class="meta-item"><span class="lbl">ស្ថានភាពគ្រួសារ៖</span> <span class="val">${escapeHtml(form.familyStatus || '......................................')}</span></div>
      <div class="meta-item"><span class="lbl">ឈ្មោះមាតាបិតា/អាណាព្យាបាល៖</span> <span class="val">${escapeHtml(form.parentName || '................................')}</span> &nbsp;<span class="lbl">ទូរស័ព្ទ៖</span> <span class="val">${escapeHtml(form.parentPhone || '........................')}</span></div>
      <div class="meta-item"><span class="lbl">ឈ្មោះគ្រូបន្ទុកថ្នាក់៖</span> <span class="val">${escapeHtml(form.homeroomTeacherName || '................................')}</span> &nbsp;<span class="lbl">ទូរស័ព្ទ៖</span> <span class="val">${escapeHtml(form.homeroomTeacherPhone || '........................')}</span></div>
    </div>

    <div class="scale-box">
      <div>${escapeHtml(OFFICIAL_SCALE_100_TEXT)}</div>
      <div>${escapeHtml(OFFICIAL_SCALE_50_TEXT)}</div>
    </div>`;

  const tenSubjectsAndFooterHtml = `
    <table class="plan-table">
      <thead>
        <tr>
          <th rowspan="3" class="subj-head">មុខវិជ្ជា</th>
          <th rowspan="3" class="base-head">កម្រិតពិន្ទុ នៅដើមឆ្នាំ</th>
          <th colspan="${months.length * 2}">លទ្ធផលពិន្ទុសម្រេចបានតាមខែ ផ្អែកលើផែនការរៀនសូត្រប្រចាំខែ</th>
          <th colspan="2" rowspan="2">កម្រិតពិន្ទុ នៅចុងឆ្នាំ</th>
        </tr>
        <tr>
          ${monthHeaderRow}
        </tr>
        <tr>
          ${subHeaderRow}
          <th class="sub-head">ផែន</th>
          <th class="sub-head">សម្រេច</th>
        </tr>
      </thead>
      <tbody>
        ${bodyRows}
      </tbody>
    </table>

    <div class="admin-footer">
      <div class="buddhist-date-row">
        <div></div>
        <div></div>
        <div></div>
        <div class="date-line">ថ្ងៃ<span class="sp-lg"></span>ខែ<span class="sp-md"></span>ឆ្នាំ<span class="sp-lg"></span>ព.ស ២៥...</div>
      </div>

      <div class="sig-grid">
        <div class="sig-box">
          <div>បានឃើញ និងឯកភាព</div>
          <div>គ្រូទទួលបន្ទុកថ្នាក់</div>
          <div class="sig-space"></div>
        </div>
        <div class="sig-box">
          <div>ហត្ថលេខាឬ</div>
          <div>ស្នាមមេដៃមាតាបិតា</div>
          <div>ឬអ្នកអាណាព្យាបាលសិស្ស</div>
          <div>ដើមឆ្នាំ</div>
          <div class="sig-space-sm"></div>
        </div>
        <div class="sig-box">
          <div>ហត្ថលេខាឬ</div>
          <div>ស្នាមមេដៃមាតាបិតា</div>
          <div>ឬអ្នកអាណាព្យាបាលសិស្ស</div>
          <div>ចុងឆ្នាំ</div>
          <div class="sig-space-sm"></div>
        </div>
        <div class="sig-box">
          <div class="date-line">................... ថ្ងៃទី<span class="sp-sm"></span>ខែ<span class="sp-sm"></span>ឆ្នាំ២០...</div>
          <div>ហត្ថលេខា / ឈ្មោះសិស្ស</div>
          <div class="sig-space"></div>
        </div>
      </div>

      <div class="chair-sig">
        <div>បានឃើញ និងឯកភាព</div>
        <div>ប្រធានគគថ</div>
      </div>
    </div>`;

  // Grade 7 official form spans Pages 25–26 (Profile + Khmer/Math Diagnostic Tables) + Page 27 (10 Subjects + Signatures)
  if (form.templateType === 'grade7') {
    return `<section class="plan-page">
      ${headerAndMetaHtml}
      ${buildGrade7DiagnosticTablesHtml(form)}
    </section>
    <section class="plan-page">
      <div class="doc-title" style="margin-top:0">មុខវិជ្ជាទាំង ១០ — ${escapeHtml(form.studentName || '....................')} (ថ្នាក់ ${escapeHtml(form.gradeClass || '៧')}${form.studentId4 ? ` · អត្តលេខ ${escapeHtml(form.studentId4)}` : ''})</div>
      ${tenSubjectsAndFooterHtml}
    </section>`;
  }

  // Grades 8–12 official form fits cleanly on 1 A4 Landscape page (Pages 28–29)
  return `<section class="plan-page">
    ${headerAndMetaHtml}
    ${tenSubjectsAndFooterHtml}
  </section>`;
}

export function exportOfficialStudentPlanPdf(forms: StudentPlanFormState[]): void {
  if (forms.length === 0) return;

  const pagesHtml = forms.map(buildSingleStudentPageHtml).join('\n');
  const docTitle =
    forms.length === 1
      ? `ផែនការសិស្ស_${forms[0].studentName}_${forms[0].studentId4 || ''}`
      : `ផែនការសិស្ស_ឧបសម្ព័ន្ធ_១.១_${forms.length}_នាក់`;

  const html = `<!DOCTYPE html>
<html lang="km">
<head>
  <meta charset="UTF-8" />
  <title>${escapeHtml(docTitle)}</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Battambang:wght@400;700&family=Noto+Sans+Khmer:wght@400;600;700&display=swap" rel="stylesheet">
  <style>
    @page { size: A4 landscape; margin: 9mm 10mm; }
    * { box-sizing: border-box; }
    body {
      font-family: 'Noto Sans Khmer', 'Battambang', sans-serif;
      color: #0f172a;
      font-size: 9.5px;
      line-height: 1.45;
      margin: 0;
      padding: 0;
      background: #ffffff;
    }
    .plan-page {
      page-break-after: always;
      break-after: page;
    }
    .plan-page:last-child {
      page-break-after: auto;
      break-after: auto;
    }
    .top-header {
      display: grid;
      grid-template-columns: 1.2fr 1fr 1fr;
      align-items: start;
      gap: 8px;
      margin-bottom: 6px;
    }
    .appendix-tag {
      display: inline-block;
      font-weight: 700;
      color: #1e3a8a;
      font-size: 10px;
      margin-bottom: 2px;
    }
    .kingdom {
      text-align: center;
    }
    .kingdom .k1 { font-size: 11.5px; font-weight: 700; }
    .kingdom .k2 { font-size: 10.5px; font-weight: 700; }
    .kingdom .k-line { width: 90px; height: 1.5px; background: #1e3a8a; margin: 3px auto 0; }
    .right-id { text-align: right; }
    .id-box {
      display: inline-block;
      font-family: monospace;
      font-weight: 700;
      padding: 1px 6px;
      border: 1px solid #1e3a8a;
      border-radius: 3px;
      color: #1e3a8a;
    }
    .doc-title {
      text-align: center;
      font-size: 12.5px;
      font-weight: 700;
      color: #1e3a8a;
      margin: 4px 0 6px;
    }
    .sub-section-title {
      text-align: center;
      font-size: 10.5px;
      font-weight: 700;
      color: #1e3a8a;
      margin: 4px 0 4px;
    }
    .meta-grid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 3px 16px;
      padding: 5px 8px;
      border: 1px solid #cbd5e1;
      border-radius: 4px;
      margin-bottom: 5px;
      background: #f8fafc;
    }
    .meta-item .lbl { color: #475569; }
    .meta-item .val { color: #0f172a; }
    .meta-item .val.strong { font-weight: 700; }
    .scale-box {
      font-size: 8.5px;
      color: #334155;
      background: #f1f5f9;
      border: 1px solid #cbd5e1;
      border-radius: 4px;
      padding: 3px 8px;
      margin-bottom: 6px;
      display: flex;
      flex-direction: column;
      gap: 1px;
    }
    .plan-table {
      width: 100%;
      border-collapse: collapse;
      table-layout: fixed;
      margin-bottom: 6px;
    }
    .plan-table th, .plan-table td {
      border: 1px solid #334155;
      padding: 3px 2px;
      text-align: center;
      font-size: 8.5px;
      word-break: break-word;
    }
    .plan-table tbody td {
      height: 22px;
    }
    .plan-table th {
      background: #e2e8f0;
      font-weight: 700;
      color: #0f172a;
    }
    .plan-table th.sub-head {
      background: #f8fafc;
      font-size: 7.5px;
      font-weight: 600;
    }
    .plan-table th.subj-head { width: 11.5%; }
    .plan-table th.base-head { width: 8.5%; }
    .plan-table td.subj-col {
      text-align: left;
      padding-left: 5px;
      font-weight: 600;
    }
    .plan-table td.base-col {
      font-weight: 700;
      background: #f8fafc;
    }
    .plan-table td.cell-plan {
      background: #ffffff;
    }
    .plan-table td.end-plan {
      background: #ffffff;
    }
    .admin-footer {
      margin-top: 6px;
      font-size: 9.5px;
      line-height: 1.55;
      color: #0f172a;
    }
    .buddhist-date-row,
    .sig-grid {
      display: grid;
      grid-template-columns: 1fr 1fr 1fr 1.35fr;
      gap: 8px;
      text-align: center;
    }
    .date-line { white-space: nowrap; }
    .sp-lg { display: inline-block; width: 34px; }
    .sp-md { display: inline-block; width: 22px; }
    .sp-sm { display: inline-block; width: 16px; }
    .sig-space { height: 34px; }
    .sig-space-sm { height: 22px; }
    .chair-sig {
      text-align: center;
      margin-top: 4px;
    }
  </style>
</head>
<body>
  ${pagesHtml}
</body>
</html>`;

  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  document.body.appendChild(iframe);

  const doc = iframe.contentWindow?.document;
  if (!doc) {
    document.body.removeChild(iframe);
    return;
  }
  doc.open();
  doc.write(html);
  doc.close();

  const triggerPrint = () => {
    try {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
    } finally {
      setTimeout(() => {
        if (iframe.parentNode) iframe.parentNode.removeChild(iframe);
      }, 2000);
    }
  };

  if (doc.fonts && doc.fonts.ready) {
    doc.fonts.ready.then(() => setTimeout(triggerPrint, 250)).catch(() => setTimeout(triggerPrint, 500));
  } else {
    setTimeout(triggerPrint, 600);
  }
}

// =========================================================================
// Official MoEYS Excel (.xlsx) Exporter (Exact Pages 28–29 Structure!)
// =========================================================================

export function exportOfficialStudentPlanExcel(forms: StudentPlanFormState[]): void {
  if (forms.length === 0) return;
  const wb = XLSX.utils.book_new();
  const usedSheetNames = new Set<string>();

  const makeUniqueSheetName = (raw: string) => {
    const clean = raw.replace(/[\\/?*[\]:]/g, '').trim() || 'StudentPlan';
    let candidate = clean.slice(0, 31);
    let idx = 2;
    while (usedSheetNames.has(candidate)) {
      const suffix = `_${idx}`;
      candidate = `${clean.slice(0, 31 - suffix.length)}${suffix}`;
      idx += 1;
    }
    usedSheetNames.add(candidate);
    return candidate;
  };

  // Export up to 35 individual official sheets (each matching Pages 28–29 verbatim)
  forms.slice(0, 35).forEach((form) => {
    const months = getMonthsForTemplate(form.templateType);
    const totalCols = 2 + months.length * 2 + 2; // 24 cols
    const aoa: Array<Array<string | number>> = [];
    const merges: XLSX.Range[] = [];

    const pushFullRow = (text: string) => {
      const r = aoa.length;
      aoa.push([text]);
      merges.push({ s: { r, c: 0 }, e: { r, c: totalCols - 1 } });
    };

    pushFullRow('ព្រះរាជាណាចក្រកម្ពុជា — ជាតិ សាសនា ព្រះមហាក្សត្រ');
    pushFullRow(`ឧបសម្ព័ន្ធ ១.១ · ផែនការរៀនសូត្រប្រចាំឆ្នាំរបស់សិស្ស (${getTemplateTitleKm(form.templateType)})`);
    pushFullRow(
      `ឈ្មោះសិស្ស៖ ${form.studentName} | អត្តលេខ(៤ខ្ទង់)៖ ${form.studentId4 || '—'} | ភេទ៖ ${form.gender} | ថ្នាក់ទី៖ ${form.gradeClass} | ស្ថានភាពគ្រួសារ៖ ${form.familyStatus || '—'}`
    );
    pushFullRow(
      `សាលារៀន៖ ${form.schoolName} | ខេត្ត៖ ${form.province || '—'} | មាតាបិតា៖ ${form.parentName || '—'} (${form.parentPhone || '—'}) | គ្រូបន្ទុកថ្នាក់៖ ${form.homeroomTeacherName || '—'} (${form.homeroomTeacherPhone || '—'})`
    );
    pushFullRow(OFFICIAL_SCALE_100_TEXT);
    pushFullRow(OFFICIAL_SCALE_50_TEXT);
    aoa.push([]);

    // For Grade 7: include exact Page 26 Khmer & Math diagnostic tables (levels ទី៧–ទី៣)
    if (form.templateType === 'grade7') {
      pushFullRow('មុខវិជ្ជាគោល ភាសាខ្មែរ (កម្រិតលទ្ធផលសិក្សានៅដើមឆ្នាំ · ទំព័រ ២៦)');
      const kH1 = aoa.length;
      aoa.push([
        'កម្រិតថ្នាក់',
        '១. ស្គាល់តួអក្សរ',
        '២. ស្គាល់សូរ',
        '៣. វាក្យស័ព្ទ',
        '៤. អានស្ទាត់',
        '៥. អានយល់ន័យ',
        'កម្រិតពិន្ទុនៅដើមឆ្នាំ',
        'ត្រីមាសទី១ (ផែន)',
        'ត្រីមាសទី១ (សម្រេច)',
        'ត្រីមាសទី២ (ផែន)',
        'ត្រីមាសទី២ (សម្រេច)',
        'ត្រីមាសទី៣ (ផែន)',
        'ត្រីមាសទី៣ (សម្រេច)',
        'ត្រីមាសទី៤ (ផែន)',
        'ត្រីមាសទី៤ (សម្រេច)',
        'ចុងឆ្នាំ (ផែន)',
        'ចុងឆ្នាំ (សម្រេច)',
      ]);
      void kH1;
      form.grade7KhmerDiag.forEach((r) => {
        aoa.push([
          r.levelKm,
          r.letters,
          r.phonics,
          r.vocab,
          r.fluency,
          r.comprehension,
          r.baselineScore,
          r.q1.plan,
          r.q1.actual,
          r.q2.plan,
          r.q2.actual,
          r.q3.plan,
          r.q3.actual,
          r.q4.plan,
          r.q4.actual,
          r.endYear.plan,
          r.endYear.actual,
        ]);
      });
      aoa.push([]);

      pushFullRow('មុខវិជ្ជាគណិតវិទ្យា (កម្រិតលទ្ធផលសិក្សានៅដើមឆ្នាំ · ទំព័រ ២៦)');
      aoa.push([
        'កម្រិតថ្នាក់',
        'A',
        'B',
        'C',
        'D',
        'E',
        'F',
        'ត្រីមាសទី១ (ផែន)',
        'ត្រីមាសទី១ (សម្រេច)',
        'ត្រីមាសទី២ (ផែន)',
        'ត្រីមាសទី២ (សម្រេច)',
        'ត្រីមាសទី៣ (ផែន)',
        'ត្រីមាសទី៣ (សម្រេច)',
        'ត្រីមាសទី៤ (ផែន)',
        'ត្រីមាសទី៤ (សម្រេច)',
        'ចុងឆ្នាំ (ផែន)',
        'ចុងឆ្នាំ (សម្រេច)',
      ]);
      form.grade7MathDiag.forEach((r) => {
        aoa.push([
          r.levelKm,
          r.gradeA,
          r.gradeB,
          r.gradeC,
          r.gradeD,
          r.gradeE,
          r.gradeF,
          r.q1.plan,
          r.q1.actual,
          r.q2.plan,
          r.q2.actual,
          r.q3.plan,
          r.q3.actual,
          r.q4.plan,
          r.q4.actual,
          r.endYear.plan,
          r.endYear.actual,
        ]);
      });
      aoa.push([]);
      pushFullRow('មុខវិជ្ជាទាំង ១០ (ទំព័រ ២៧)');
    }

    // 3-Row Official Merged Header (Exact match to Pages 27 & 29!)
    const hRow1Idx = aoa.length;
    const hRow1: string[] = Array(totalCols).fill('');
    hRow1[0] = 'មុខវិជ្ជា';
    hRow1[1] = 'កម្រិតពិន្ទុ នៅដើមឆ្នាំ';
    hRow1[2] = 'លទ្ធផលពិន្ទុសម្រេចបានតាមខែ ផ្អែកលើផែនការរៀនសូត្រប្រចាំខែ';
    hRow1[totalCols - 2] = 'កម្រិតពិន្ទុ នៅចុងឆ្នាំ';
    aoa.push(hRow1);

    const hRow2Idx = aoa.length;
    const hRow2: string[] = Array(totalCols).fill('');
    months.forEach((m, idx) => {
      hRow2[2 + idx * 2] = m.labelKm;
    });
    aoa.push(hRow2);

    const hRow3Idx = aoa.length;
    const hRow3: string[] = Array(totalCols).fill('');
    months.forEach((_, idx) => {
      hRow3[2 + idx * 2] = 'ផែនការ';
      hRow3[2 + idx * 2 + 1] = 'សម្រេច';
    });
    hRow3[totalCols - 2] = 'ផែនការ';
    hRow3[totalCols - 1] = 'សម្រេច';
    aoa.push(hRow3);

    // Header merges
    merges.push({ s: { r: hRow1Idx, c: 0 }, e: { r: hRow3Idx, c: 0 } });
    merges.push({ s: { r: hRow1Idx, c: 1 }, e: { r: hRow3Idx, c: 1 } });
    merges.push({ s: { r: hRow1Idx, c: 2 }, e: { r: hRow1Idx, c: totalCols - 3 } });
    merges.push({ s: { r: hRow1Idx, c: totalCols - 2 }, e: { r: hRow2Idx, c: totalCols - 1 } });
    months.forEach((_, idx) => {
      merges.push({ s: { r: hRow2Idx, c: 2 + idx * 2 }, e: { r: hRow2Idx, c: 2 + idx * 2 + 1 } });
    });

    // Data rows (all 10 official subjects + any extra)
    form.rows.forEach((row) => {
      const cells: string[] = [row.labelKm, row.baseline];
      months.forEach((m) => {
        const c = row.months[m.key] || { plan: '', actual: '' };
        cells.push(c.plan, c.actual);
      });
      cells.push(row.endPlan, row.endActual);
      aoa.push(cells);
    });

    aoa.push([]);
    const dateRowIdx = aoa.length;
    const dateRow: string[] = Array(totalCols).fill('');
    dateRow[16] = 'ថ្ងៃ            ខែ         ឆ្នាំ            ព.ស ២៥...';
    aoa.push(dateRow);
    merges.push({ s: { r: dateRowIdx, c: 16 }, e: { r: dateRowIdx, c: totalCols - 1 } });

    const sigRow1Idx = aoa.length;
    const sigRow1: string[] = Array(totalCols).fill('');
    sigRow1[0] = 'បានឃើញ និងឯកភាព';
    sigRow1[5] = 'ហត្ថលេខាឬ';
    sigRow1[11] = 'ហត្ថលេខាឬ';
    sigRow1[16] = '................... ថ្ងៃទី      ខែ      ឆ្នាំ២០...';
    aoa.push(sigRow1);
    merges.push({ s: { r: sigRow1Idx, c: 0 }, e: { r: sigRow1Idx, c: 4 } });
    merges.push({ s: { r: sigRow1Idx, c: 5 }, e: { r: sigRow1Idx, c: 10 } });
    merges.push({ s: { r: sigRow1Idx, c: 11 }, e: { r: sigRow1Idx, c: 15 } });
    merges.push({ s: { r: sigRow1Idx, c: 16 }, e: { r: sigRow1Idx, c: totalCols - 1 } });

    const sigRow2Idx = aoa.length;
    const sigRow2: string[] = Array(totalCols).fill('');
    sigRow2[0] = 'គ្រូទទួលបន្ទុកថ្នាក់';
    sigRow2[5] = 'ស្នាមមេដៃមាតាបិតា';
    sigRow2[11] = 'ស្នាមមេដៃមាតាបិតា';
    sigRow2[16] = 'ហត្ថលេខា / ឈ្មោះសិស្ស';
    aoa.push(sigRow2);
    merges.push({ s: { r: sigRow2Idx, c: 0 }, e: { r: sigRow2Idx, c: 4 } });
    merges.push({ s: { r: sigRow2Idx, c: 5 }, e: { r: sigRow2Idx, c: 10 } });
    merges.push({ s: { r: sigRow2Idx, c: 11 }, e: { r: sigRow2Idx, c: 15 } });
    merges.push({ s: { r: sigRow2Idx, c: 16 }, e: { r: sigRow2Idx, c: totalCols - 1 } });

    const sigRow3Idx = aoa.length;
    const sigRow3: string[] = Array(totalCols).fill('');
    sigRow3[5] = 'ឬអ្នកអាណាព្យាបាលសិស្ស';
    sigRow3[11] = 'ឬអ្នកអាណាព្យាបាលសិស្ស';
    aoa.push(sigRow3);
    merges.push({ s: { r: sigRow3Idx, c: 5 }, e: { r: sigRow3Idx, c: 10 } });
    merges.push({ s: { r: sigRow3Idx, c: 11 }, e: { r: sigRow3Idx, c: 15 } });

    const sigRow4Idx = aoa.length;
    const sigRow4: string[] = Array(totalCols).fill('');
    sigRow4[5] = 'ដើមឆ្នាំ';
    sigRow4[11] = 'ចុងឆ្នាំ';
    aoa.push(sigRow4);
    merges.push({ s: { r: sigRow4Idx, c: 5 }, e: { r: sigRow4Idx, c: 10 } });
    merges.push({ s: { r: sigRow4Idx, c: 11 }, e: { r: sigRow4Idx, c: 15 } });

    aoa.push([]);
    aoa.push([]);
    pushFullRow('បានឃើញ និងឯកភាព');
    pushFullRow('ប្រធានគគថ');

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!merges'] = merges;
    ws['!cols'] = [
      { wch: 18 },
      { wch: 14 },
      ...Array.from({ length: months.length * 2 + 2 }, () => ({ wch: 7.5 })),
    ];

    const tabLabel = form.studentId4
      ? `${form.studentId4}_${form.studentName}`
      : form.studentName;
    XLSX.utils.book_append_sheet(wb, ws, makeUniqueSheetName(tabLabel));
  });

  const today = new Date().toISOString().slice(0, 10);
  const outName =
    forms.length === 1
      ? `ផែនការសិស្ស_${forms[0].templateType === 'grade7' ? 'ថ្នាក់ទី៧' : 'ថ្នាក់ទី៨_១២'}_${forms[0].studentId4 || forms[0].studentName}_${today}.xlsx`
      : `ផែនការសិស្ស_ឧបសម្ព័ន្ធ_១.១_${forms.length}_នាក់_${today}.xlsx`;
  XLSX.writeFile(wb, outName.replace(/[\\/:*?"<>|]/g, '_'));
}
