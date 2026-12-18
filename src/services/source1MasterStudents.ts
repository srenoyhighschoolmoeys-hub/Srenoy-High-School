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
import {
  detect4DigitIdColumnIndex,
  normalizeKhmerDigitsStr,
  pickBestStudentTab,
} from './studentPlanGenerator';

export interface DualSourceSavedConfig {
  studentSheetId?: string;
  studentTab?: string;
  studentRange?: string;
  studentFirstRowHeader?: boolean;
  studentColMap?: Record<string, string>;
  studentDefaultGrade?: string;
  homeroomTeacherTab?: string;
  scoreSheetId?: string;
  scoreTab?: string;
  scoreRange?: string;
  scoreFirstRowHeader?: boolean;
  source3SheetId?: string;
  source3Tab?: string;
  source3Range?: string;
  source3FirstRowHeader?: boolean;
}

export interface HomeroomTeacherInfo {
  classCode: string;
  teacherName: string;
  teacherPhone: string;
}

export const DEFAULT_SOURCE3_SHEET_ID = '1-bpvMyMzUbE8-ikXRJ5UeO0t_YJNsJDHml9zsH5AYeU';

export const DUAL_CONFIG_KEY = 'sg_dual_source_config_v1';
const MAX_CLOUD_DUAL_CONFIG_LEN = 4000;

let cloudSyncListener: ((config: DualSourceSavedConfig) => void) | null = null;
let lastCloudSyncedJson = '';
let cloudSyncTimer: ReturnType<typeof setTimeout> | null = null;

export function sanitizeDualSourceConfig(cfg: DualSourceSavedConfig): DualSourceSavedConfig {
  const clean: DualSourceSavedConfig = {};
  const strKeys: Array<keyof DualSourceSavedConfig> = [
    'studentSheetId',
    'studentTab',
    'studentRange',
    'studentDefaultGrade',
    'homeroomTeacherTab',
    'scoreSheetId',
    'scoreTab',
    'scoreRange',
    'source3SheetId',
    'source3Tab',
    'source3Range',
  ];
  strKeys.forEach((k) => {
    const val = cfg[k];
    if (typeof val === 'string' && val.trim()) {
      (clean as Record<string, unknown>)[k] = val.trim().slice(0, 240);
    }
  });
  if (typeof cfg.studentFirstRowHeader === 'boolean') {
    clean.studentFirstRowHeader = cfg.studentFirstRowHeader;
  }
  if (typeof cfg.scoreFirstRowHeader === 'boolean') {
    clean.scoreFirstRowHeader = cfg.scoreFirstRowHeader;
  }
  if (typeof cfg.source3FirstRowHeader === 'boolean') {
    clean.source3FirstRowHeader = cfg.source3FirstRowHeader;
  }
  if (cfg.studentColMap && typeof cfg.studentColMap === 'object') {
    const cleanMap: Record<string, string> = {};
    Object.entries(cfg.studentColMap)
      .slice(0, 30)
      .forEach(([k, v]) => {
        if (typeof v === 'string' && v.trim() !== '') {
          cleanMap[k.slice(0, 40)] = v.trim().slice(0, 20);
        }
      });
    if (Object.keys(cleanMap).length > 0) {
      clean.studentColMap = cleanMap;
    }
  }
  return clean;
}

export function serializeDualSourceConfig(cfg: DualSourceSavedConfig): string {
  const clean = sanitizeDualSourceConfig(cfg);
  let json = JSON.stringify(clean);
  if (json.length > MAX_CLOUD_DUAL_CONFIG_LEN && clean.studentColMap) {
    const { studentColMap: _drop, ...withoutMap } = clean;
    json = JSON.stringify(withoutMap);
  }
  return json.slice(0, MAX_CLOUD_DUAL_CONFIG_LEN);
}

export function parseDualSourceConfigJson(raw?: string | null): DualSourceSavedConfig | null {
  if (!raw || typeof raw !== 'string') return null;
  const trimmed = raw.trim();
  if (!trimmed) return null;
  try {
    const parsed = JSON.parse(trimmed) as DualSourceSavedConfig;
    if (!parsed || typeof parsed !== 'object') return null;
    const clean = sanitizeDualSourceConfig(parsed);
    return Object.keys(clean).length > 0 ? clean : null;
  } catch {
    return null;
  }
}

export function hasConfiguredDualSources(cfg: DualSourceSavedConfig | null | undefined): boolean {
  if (!cfg) return false;
  return Boolean(
    (cfg.studentSheetId && cfg.studentSheetId.trim()) ||
      (cfg.scoreSheetId && cfg.scoreSheetId.trim()) ||
      (cfg.homeroomTeacherTab && cfg.homeroomTeacherTab.trim()) ||
      (cfg.source3SheetId && cfg.source3SheetId.trim())
  );
}

export function registerDualSourceCloudSync(
  listener: ((config: DualSourceSavedConfig) => void) | null
): void {
  cloudSyncListener = listener;
  if (!listener && cloudSyncTimer) {
    clearTimeout(cloudSyncTimer);
    cloudSyncTimer = null;
  }
}

export function markDualSourceCloudSynced(cfg: DualSourceSavedConfig): void {
  lastCloudSyncedJson = serializeDualSourceConfig(cfg);
}

export function loadDualSourceConfig(): DualSourceSavedConfig {
  try {
    const raw = localStorage.getItem(DUAL_CONFIG_KEY);
    if (!raw) return {};
    return JSON.parse(raw) as DualSourceSavedConfig;
  } catch {
    return {};
  }
}

/**
 * Hydrates localStorage with the school's shared Firestore Source 1–3 config
 * so Vercel, AI Studio, and every teacher device share the exact same data sources.
 */
export function hydrateDualSourceConfigFromCloud(
  cloudCfg: DualSourceSavedConfig
): DualSourceSavedConfig {
  const local = sanitizeDualSourceConfig(loadDualSourceConfig());
  const cleanCloud = sanitizeDualSourceConfig(cloudCfg);
  const merged: DualSourceSavedConfig = {
    ...local,
    ...cleanCloud,
  };
  try {
    localStorage.setItem(DUAL_CONFIG_KEY, JSON.stringify(merged));
  } catch {
    // ignore storage quota errors
  }
  lastCloudSyncedJson = serializeDualSourceConfig(merged);
  return merged;
}

export function saveDualSourceConfig(patch: Partial<DualSourceSavedConfig>): DualSourceSavedConfig {
  const next = { ...loadDualSourceConfig(), ...patch };
  try {
    localStorage.setItem(DUAL_CONFIG_KEY, JSON.stringify(next));
  } catch {
    // ignore storage quota errors
  }

  if (cloudSyncListener) {
    const cleanNext = sanitizeDualSourceConfig(next);
    const snapshot = serializeDualSourceConfig(cleanNext);
    if (snapshot !== lastCloudSyncedJson && hasConfiguredDualSources(cleanNext)) {
      if (cloudSyncTimer) clearTimeout(cloudSyncTimer);
      cloudSyncTimer = setTimeout(() => {
        lastCloudSyncedJson = snapshot;
        cloudSyncListener?.(cleanNext);
      }, 900);
    }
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
  {
    key: 'fullName',
    hints: ['គោត្តនាម', 'ឈ្មោះសិស្ស', 'ឈ្មោះ', 'នាមត្រកូល', 'នាមខ្លួន', 'name', 'student'],
  },
  { key: 'gender', hints: ['ភេទ', 'sex', 'gender'] },
  { key: 'dob', hints: ['កំណើត', 'ថ្ងៃខែ', 'dob', 'birth'] },
  { key: 'gradeClass', hints: ['ថ្នាក់', 'កម្រិត', 'class', 'grade'] },
  { key: 'guardianName', hints: ['អាណាព្យាបាល', 'ឪពុក', 'ម្តាយ', 'guardian', 'parent'] },
  { key: 'guardianPhone', hints: ['ទូរស័ព្ទ', 'phone', 'tel', 'contact'] },
  { key: 'status', hints: ['ស្ថានភាព', 'status'] },
  { key: 'note', hints: ['ផ្សេង', 'សម្គាល់', 'note', 'អាសយដ្ឋាន'] },
];

function isLatinHeaderLabel(label: string): boolean {
  const low = label.toLowerCase();
  return (
    low.includes('ឡាតាំង') ||
    low.includes('អង់គ្លេស') ||
    low.includes('latin') ||
    low.includes('english') ||
    /\(en\)|\ben\b/.test(low)
  );
}

/**
 * Accurately detects split Surname + Given Name columns from sheet headers,
 * including Cambodian MoEYS «4-៣.០_ព័ត៌.សិស្ស» layout: [E] នាមត្រកូល + [F] នាមខ្លួន.
 * Prefers Khmer columns over Latin/English duplicate columns when both exist.
 */
export function detectSplitNameColumns(labels: string[]): {
  surnameColIdx: number;
  givenNameColIdx: number;
} {
  const isSurnameLabel = (raw: string): boolean => {
    const l = raw.trim().toLowerCase();
    if (!l) return false;
    if (
      l.includes('នាមត្រកូល') ||
      l.includes('ត្រកូល') ||
      l.includes('surname') ||
      l.includes('last name') ||
      l.includes('lastname') ||
      l.includes('family name')
    ) {
      return true;
    }
    // Standalone គោត្តនាម (NOT combined គោត្តនាម-នាម / គោត្តនាម និងនាម)
    if (
      l.includes('គោត្តនាម') &&
      !l.includes('នាមខ្លួន') &&
      !l.includes('-នាម') &&
      !l.includes('–នាម') &&
      !l.includes('និងនាម') &&
      !l.includes(' នាម')
    ) {
      return true;
    }
    return false;
  };

  const isGivenNameLabel = (raw: string): boolean => {
    const l = raw.trim().toLowerCase();
    if (!l) return false;
    if (
      l.includes('នាមខ្លួន') ||
      l.includes('first name') ||
      l.includes('firstname') ||
      l.includes('given name')
    ) {
      return true;
    }
    // Standalone នាម (not នាមត្រកូល, not គោត្តនាម)
    if (
      (l === 'នាម' || l.startsWith('នាម ') || l.startsWith('នាម(')) &&
      !l.includes('ត្រកូល') &&
      !l.includes('គោត្តនាម')
    ) {
      return true;
    }
    return false;
  };

  // First pass: prefer Khmer (non-Latin) columns
  let surnameColIdx = labels.findIndex((l) => !isLatinHeaderLabel(l) && isSurnameLabel(l));
  let givenNameColIdx = labels.findIndex(
    (l, i) => i !== surnameColIdx && !isLatinHeaderLabel(l) && isGivenNameLabel(l)
  );

  // Fallback pass: allow Latin/English split columns if no Khmer split columns were found
  if (surnameColIdx < 0) {
    surnameColIdx = labels.findIndex((l) => isSurnameLabel(l));
  }
  if (givenNameColIdx < 0) {
    givenNameColIdx = labels.findIndex((l, i) => i !== surnameColIdx && isGivenNameLabel(l));
  }

  return { surnameColIdx, givenNameColIdx };
}

/**
 * Extracts a student's authoritative full name from a Source 1 cell dictionary
 * (e.g., combining [E] នាមត្រកូល = "កែវ" + [F] នាមខ្លួន = "សុខចំរើន" -> "កែវ សុខចំរើន").
 */
export function extractFullNameFromCells(cells: Record<string, string> | undefined): string {
  if (!cells) return '';
  const entries = Object.entries(cells);
  if (entries.length === 0) return '';
  const labels = entries.map(([k]) => k);
  const values = entries.map(([, v]) => (v || '').trim());

  const { surnameColIdx, givenNameColIdx } = detectSplitNameColumns(labels);
  if (surnameColIdx >= 0 && givenNameColIdx >= 0) {
    const combined = [values[surnameColIdx], values[givenNameColIdx]].filter(Boolean).join(' ').trim();
    if (combined) return combined;
  }

  // Combined full name column fallback (prefer non-Latin)
  const fullHints = ['គោត្តនាម-នាម', 'គោត្តនាម និងនាម', 'គោត្តនាម', 'ឈ្មោះសិស្ស', 'ឈ្មោះពេញ', 'ឈ្មោះ', 'full name', 'student name', 'name'];
  for (const hint of fullHints) {
    const lowHint = hint.toLowerCase();
    const khHit = entries.find(
      ([k, v]) => v && v.trim() && !isLatinHeaderLabel(k) && k.toLowerCase().includes(lowHint)
    );
    if (khHit) return khHit[1].trim();
  }
  for (const hint of fullHints) {
    const lowHint = hint.toLowerCase();
    const anyHit = entries.find(([k, v]) => v && v.trim() && k.toLowerCase().includes(lowHint));
    if (anyHit) return anyHit[1].trim();
  }

  return '';
}

/**
 * Detects [O] ថ្នាក់ទី (grade level) and [P] បន្ទប់ (room/section) columns in sheet headers.
 */
export function detectGradeAndRoomColumns(labels: string[]): {
  gradeColIdx: number;
  roomColIdx: number;
} {
  const isExcludedGradeHeader = (l: string) =>
    l.includes('គ្រូ') ||
    l.includes('ប្រធាន') ||
    l.includes('ចំណាត់ថ្នាក់') ||
    l.includes('ស្ថានភាព') ||
    l.includes('បន្ទប់') ||
    l.includes('teacher') ||
    l.includes('rank');

  // Prefer explicit ថ្នាក់ទី first, then ថ្នាក់, then grade/class
  let gradeColIdx = labels.findIndex((raw) => {
    const l = raw.trim().toLowerCase();
    return l.includes('ថ្នាក់ទី') && !isExcludedGradeHeader(l);
  });
  if (gradeColIdx < 0) {
    gradeColIdx = labels.findIndex((raw) => {
      const l = raw.trim().toLowerCase();
      return l.includes('ថ្នាក់') && !isExcludedGradeHeader(l);
    });
  }
  if (gradeColIdx < 0) {
    gradeColIdx = labels.findIndex((raw) => {
      const l = raw.trim().toLowerCase();
      return (l.includes('grade') || l.includes('class')) && !isExcludedGradeHeader(l);
    });
  }

  const roomColIdx = labels.findIndex((raw, idx) => {
    if (idx === gradeColIdx) return false;
    const l = raw.trim().toLowerCase();
    if (!l || l.includes('គ្រូ') || l.includes('បន្ទប់ទឹក')) return false;
    return l.includes('បន្ទប់') || l === 'room' || l.includes('room') || l.includes('section');
  });

  return { gradeColIdx, roomColIdx };
}

/**
 * Formats [O] ថ្នាក់ទី + [P] បន្ទប់ into a concise class code like "12A" or "7B".
 * Strips extra labels ("ថ្នាក់ទី", "បន្ទប់"), converts Khmer digits to Latin digits,
 * and avoids duplicating grade/room when either cell already holds the full code.
 */
export function formatGradeRoomClass(rawGrade: string, rawRoom = ''): string {
  const cleanPart = (s: string) =>
    normalizeKhmerDigitsStr(s || '')
      .replace(/ថ្នាក់ទី|ថ្នាក់|បន្ទប់|grade|class|room|section/gi, '')
      .replace(/[:៖\-–—./\s]+/g, '')
      .trim()
      .toUpperCase();

  let g = cleanPart(rawGrade);
  let r = cleanPart(rawRoom);

  // Extract clean grade number (and optional section letter when room cell is empty)
  const gNumMatch = g.match(/^(1[0-2]|[1-9])([A-Zក-អ]\d?)?/);
  if (gNumMatch) {
    g = r ? gNumMatch[1] : `${gNumMatch[1]}${gNumMatch[2] || ''}`;
  }

  // If room cell already has full grade+room (e.g. "12A" or "7B"), use it directly
  if (r) {
    const rFullMatch = r.match(/^(1[0-2]|[1-9])([A-Zក-អ]\d?)$/);
    if (rFullMatch) {
      return `${rFullMatch[1]}${rFullMatch[2]}`;
    }
    const rTokenMatch = r.match(/^[A-Zក-អ]\d?/);
    if (rTokenMatch) {
      r = rTokenMatch[0];
    }
  }

  if (!g) return r;
  if (!r) return g;
  if (r.startsWith(g)) return r;
  if (g.endsWith(r)) return g;
  return `${g}${r}`;
}

/**
 * Extracts concise grade+room (e.g. "12A" or "7B") from Source 1 cell dictionary ([O] ថ្នាក់ទី + [P] បន្ទប់).
 */
export function extractGradeClassFromCells(cells: Record<string, string> | undefined): string {
  if (!cells) return '';
  const entries = Object.entries(cells);
  if (entries.length === 0) return '';
  const labels = entries.map(([k]) => k);
  const values = entries.map(([, v]) => (v || '').trim());

  const { gradeColIdx, roomColIdx } = detectGradeAndRoomColumns(labels);
  const rawGrade = gradeColIdx >= 0 ? values[gradeColIdx] : '';
  const rawRoom = roomColIdx >= 0 ? values[roomColIdx] : '';
  if (!rawGrade && !rawRoom) return '';
  return formatGradeRoomClass(rawGrade, rawRoom);
}

/**
 * Extracts Parents' Names & Occupations from Source 1 columns:
 * [AM] ឈ្មោះឪពុក + [AN] មុខរបរ  and  [AP] ឈ្មោះម្តាយ + [AQ] មុខរបរ
 * Formats cleanly as: "ឪពុក៖ <ឈ្មោះ> (<មុខរបរ>) / ម្តាយ៖ <ឈ្មោះ> (<មុខរបរ>)"
 */
export function extractParentsWithOccupationFromColumns(
  labels: string[],
  values: string[]
): string {
  const isJobHeader = (raw: string) => {
    const l = raw.trim().toLowerCase();
    return l.includes('មុខរបរ') || l.includes('របរ') || l.includes('occupation') || l.includes('job');
  };

  const isExcludedNameHeader = (l: string) =>
    l.includes('ទូរស័ព្ទ') ||
    l.includes('phone') ||
    l.includes('tel') ||
    l.includes('មុខរបរ') ||
    l.includes('របរ') ||
    l.includes('occupation') ||
    l.includes('job') ||
    l.includes('អាយុ') ||
    l.includes('កំណើត') ||
    l.includes('ស្ថានភាព') ||
    l.includes('លេខ');

  const cleanText = (v: string | undefined) => {
    const t = (v || '').trim();
    if (!t || t === '-' || t === '—' || t === '–') return '';
    return t;
  };

  // Detect [AM] ឈ្មោះឪពុក
  let fatherNameIdx = labels.findIndex((raw) => {
    const l = raw.trim().toLowerCase();
    return !isLatinHeaderLabel(l) && l.includes('ឈ្មោះឪពុក') && !isExcludedNameHeader(l);
  });
  if (fatherNameIdx < 0) {
    fatherNameIdx = labels.findIndex((raw) => {
      const l = raw.trim().toLowerCase();
      return !isLatinHeaderLabel(l) && l.includes('ឪពុក') && !isExcludedNameHeader(l);
    });
  }
  if (fatherNameIdx < 0) {
    fatherNameIdx = labels.findIndex((raw) => {
      const l = raw.trim().toLowerCase();
      return (l.includes('ឪពុក') || l.includes('father')) && !isExcludedNameHeader(l);
    });
  }

  // Detect [AN] មុខរបរ immediately following father's name (or explicitly labeled father's job)
  let fatherJobIdx = -1;
  if (fatherNameIdx >= 0 && fatherNameIdx + 1 < labels.length && isJobHeader(labels[fatherNameIdx + 1])) {
    fatherJobIdx = fatherNameIdx + 1;
  } else {
    fatherJobIdx = labels.findIndex((raw) => {
      const l = raw.trim().toLowerCase();
      return isJobHeader(l) && (l.includes('ឪពុក') || l.includes('father') || l.includes('(an)'));
    });
  }

  // Detect [AP] ឈ្មោះម្តាយ / ឈ្មោះម្ដាយ
  let motherNameIdx = labels.findIndex((raw, idx) => {
    if (idx === fatherNameIdx) return false;
    const l = raw.trim().toLowerCase();
    return (
      !isLatinHeaderLabel(l) &&
      (l.includes('ឈ្មោះម្តាយ') || l.includes('ឈ្មោះម្ដាយ')) &&
      !isExcludedNameHeader(l)
    );
  });
  if (motherNameIdx < 0) {
    motherNameIdx = labels.findIndex((raw, idx) => {
      if (idx === fatherNameIdx) return false;
      const l = raw.trim().toLowerCase();
      return (
        !isLatinHeaderLabel(l) &&
        (l.includes('ម្តាយ') || l.includes('ម្ដាយ')) &&
        !isExcludedNameHeader(l)
      );
    });
  }
  if (motherNameIdx < 0) {
    motherNameIdx = labels.findIndex((raw, idx) => {
      if (idx === fatherNameIdx) return false;
      const l = raw.trim().toLowerCase();
      return (
        (l.includes('ម្តាយ') || l.includes('ម្ដាយ') || l.includes('mother')) &&
        !isExcludedNameHeader(l)
      );
    });
  }

  // Detect [AQ] មុខរបរ immediately following mother's name (or explicitly labeled mother's job)
  let motherJobIdx = -1;
  if (
    motherNameIdx >= 0 &&
    motherNameIdx + 1 < labels.length &&
    motherNameIdx + 1 !== fatherJobIdx &&
    isJobHeader(labels[motherNameIdx + 1])
  ) {
    motherJobIdx = motherNameIdx + 1;
  } else {
    motherJobIdx = labels.findIndex((raw, idx) => {
      if (idx === fatherJobIdx) return false;
      const l = raw.trim().toLowerCase();
      return (
        isJobHeader(l) &&
        (l.includes('ម្តាយ') || l.includes('ម្ដាយ') || l.includes('mother') || l.includes('(aq)'))
      );
    });
  }

  const fName = fatherNameIdx >= 0 ? cleanText(values[fatherNameIdx]) : '';
  const fJob = fatherJobIdx >= 0 ? cleanText(values[fatherJobIdx]) : '';
  const mName = motherNameIdx >= 0 ? cleanText(values[motherNameIdx]) : '';
  const mJob = motherJobIdx >= 0 ? cleanText(values[motherJobIdx]) : '';

  const parts: string[] = [];
  if (fName || fJob) {
    parts.push(
      fName && fJob
        ? `ឪពុក៖ ${fName} (${fJob})`
        : fName
        ? `ឪពុក៖ ${fName}`
        : `ឪពុក (${fJob})`
    );
  }
  if (mName || mJob) {
    parts.push(
      mName && mJob
        ? `ម្តាយ៖ ${mName} (${mJob})`
        : mName
        ? `ម្តាយ៖ ${mName}`
        : `ម្តាយ (${mJob})`
    );
  }

  return parts.join(' / ');
}

/**
 * Extracts Parents' Names & Occupations from a Source 1 cell dictionary.
 */
export function extractParentsWithOccupationFromCells(
  cells: Record<string, string> | undefined
): string {
  if (!cells) return '';
  const entries = Object.entries(cells);
  if (entries.length === 0) return '';
  const labels = entries.map(([k]) => k);
  const values = entries.map(([, v]) => (v || '').trim());
  return extractParentsWithOccupationFromColumns(labels, values);
}

/**
 * Ranks Source 1 tabs most likely to hold Homeroom Teacher (គ្រូបន្ទុកថ្នាក់) assignments.
 */
export function pickCandidateHomeroomTabs(
  tabs: Array<{ title: string }>,
  studentTab: string,
  savedTab?: string
): string[] {
  const otherTabs = tabs.filter((t) => t.title && t.title !== studentTab);
  if (otherTabs.length === 0) return [];

  if (savedTab && otherTabs.some((t) => t.title === savedTab)) {
    return [savedTab];
  }

  const scored = otherTabs.map((t, idx) => {
    const low = t.title.toLowerCase();
    let score = 0;
    if (low.includes('គ្រូបន្ទុក') || low.includes('បន្ទុកថ្នាក់') || low.includes('homeroom')) {
      score += 120;
    } else if (
      low.includes('ព័ត៌.គ្រូ') ||
      low.includes('ព័ត៌មានគ្រូ') ||
      low.includes('បញ្ជីគ្រូ') ||
      low.includes('គ្រូ') ||
      low.includes('teacher')
    ) {
      score += 85;
    } else if (low.includes('បុគ្គលិក') || low.includes('staff')) {
      score += 70;
    } else if (low.includes('ថ្នាក់') || low.includes('បន្ទប់') || low.includes('class')) {
      score += 55;
    }
    return { title: t.title, score, idx };
  });

  scored.sort((a, b) => b.score - a.score || a.idx - b.idx);
  // Check top 4 ranked tabs (prioritizing any with positive score)
  const topMatched = scored.filter((s) => s.score > 0).slice(0, 4);
  if (topMatched.length > 0) return topMatched.map((s) => s.title);
  return scored.slice(0, 3).map((s) => s.title);
}

function looksLikeClassCodeCell(raw: string): boolean {
  const formatted = formatGradeRoomClass(raw);
  return /^(1[0-2]|[7-9])[A-Zក-អ]\d?$/.test(formatted);
}

function looksLikeKhmerOrLatinPersonName(raw: string): boolean {
  const t = (raw || '').trim();
  if (t.length < 2) return false;
  if (/^\d[\d\s\-/.]*$/.test(t)) return false;
  if (looksLikeClassCodeCell(t)) return false;
  const low = t.toLowerCase();
  if (
    low === 'ប្រុស' ||
    low === 'ស្រី' ||
    low === 'm' ||
    low === 'f' ||
    low === 'គ្មាន' ||
    low === 'មិនមាន' ||
    low === 'ធម្មតា'
  ) {
    return false;
  }
  return /[A-Za-z\u1780-\u17FF]{2,}/.test(t);
}

function looksLikePhoneCell(raw: string): boolean {
  const digits = normalizeKhmerDigitsStr(raw || '').replace(/[^\d]/g, '');
  return digits.length >= 8 && digits.length <= 12 && digits.startsWith('0');
}

/**
 * Parses a Source 1 Homeroom Teacher / Staff / Class tab into a map keyed by concise class code ("12A", "7B", ...).
 * Supports BOTH:
 * - Class-list layout: [ថ្នាក់ទី] + [បន្ទប់] + [គ្រូបន្ទុកថ្នាក់] + [លេខទូរស័ព្ទ]
 * - Staff-directory layout: [នាមត្រកូល] + [នាមខ្លួន] (or [ឈ្មោះ]) + [បន្ទុកថ្នាក់ / គ្រូបន្ទុកថ្នាក់] ("12A", "7B") + [លេខទូរស័ព្ទ]
 */
export function parseHomeroomTeachersFromRawRows(
  rawRows: string[][]
): Record<string, HomeroomTeacherInfo> {
  const result: Record<string, HomeroomTeacherInfo> = {};
  if (!rawRows || rawRows.length < 2) return result;

  // 1. Find the real header row within the first 10 rows
  let headerRowIdx = 0;
  let bestHeaderScore = -1;
  const maxScan = Math.min(10, rawRows.length - 1);
  for (let r = 0; r < maxScan; r++) {
    const cells = rawRows[r] || [];
    let score = 0;
    cells.forEach((c) => {
      const l = (c || '').trim().toLowerCase();
      if (!l) return;
      if (l.includes('គ្រូបន្ទុក') || l.includes('បន្ទុកថ្នាក់') || l.includes('homeroom')) score += 6;
      if (l.includes('ថ្នាក់') || l.includes('បន្ទប់') || l.includes('class') || l.includes('grade')) score += 4;
      if (
        l.includes('នាមត្រកូល') ||
        l.includes('នាមខ្លួន') ||
        l.includes('គោត្តនាម') ||
        l.includes('ឈ្មោះ') ||
        l.includes('គ្រូ') ||
        l.includes('name') ||
        l.includes('teacher')
      ) {
        score += 4;
      }
      if (l.includes('ទូរស័ព្ទ') || l.includes('phone') || l.includes('tel')) score += 3;
    });
    if (score > bestHeaderScore) {
      bestHeaderScore = score;
      headerRowIdx = r;
    }
  }

  const headerRow = rawRows[headerRowIdx] || [];
  const dataRows = rawRows
    .slice(headerRowIdx + 1)
    .filter((row) => row.some((c) => (c || '').trim() !== ''));
  if (dataRows.length === 0) return result;

  const maxCols = Math.max(
    headerRow.length,
    ...dataRows.slice(0, 60).map((r) => r.length)
  );
  const labels = Array.from({ length: maxCols }, (_, i) => (headerRow[i] || '').trim());
  const sample = dataRows.slice(0, 80);

  // Measure per-column data patterns (class codes vs person names vs phone numbers)
  const colStats = labels.map((label, idx) => {
    let classCodeHits = 0;
    let gradeNumHits = 0;
    let roomLetterHits = 0;
    let nameHits = 0;
    let phoneHits = 0;
    let nonEmpty = 0;

    sample.forEach((row) => {
      const val = (row[idx] || '').trim();
      if (!val || val === '-' || val === '—') return;
      nonEmpty += 1;
      const norm = normalizeKhmerDigitsStr(val).replace(/ថ្នាក់ទី|ថ្នាក់|បន្ទប់/gi, '').trim().toUpperCase();
      if (looksLikeClassCodeCell(val)) classCodeHits += 1;
      if (/^(1[0-2]|[7-9])$/.test(norm)) gradeNumHits += 1;
      if (/^[A-Zក-អ]\d?$/.test(norm)) roomLetterHits += 1;
      if (looksLikePhoneCell(val)) phoneHits += 1;
      else if (looksLikeKhmerOrLatinPersonName(val)) nameHits += 1;
    });

    return {
      idx,
      label,
      low: label.toLowerCase(),
      nonEmpty,
      classCodeHits,
      gradeNumHits,
      roomLetterHits,
      nameHits,
      phoneHits,
    };
  });

  // 2. Detect Class column(s): either a single column holding "12A"/"7B" OR split [ថ្នាក់ទី] + [បន្ទប់]
  let singleClassColIdx = -1;
  let bestClassScore = -1;
  colStats.forEach((st) => {
    if (st.classCodeHits === 0) return;
    let s = st.classCodeHits * 3;
    if (st.low.includes('បន្ទុកថ្នាក់') || st.low.includes('គ្រូបន្ទុក')) s += 45;
    if (st.low.includes('ថ្នាក់') || st.low.includes('បន្ទប់') || st.low.includes('class')) s += 30;
    if (s > bestClassScore) {
      bestClassScore = s;
      singleClassColIdx = st.idx;
    }
  });

  const { gradeColIdx, roomColIdx } = detectGradeAndRoomColumns(labels);
  const useSplitGradeRoom =
    gradeColIdx >= 0 &&
    roomColIdx >= 0 &&
    (colStats[gradeColIdx]?.gradeNumHits > 0 || colStats[roomColIdx]?.roomLetterHits > 0);

  // 3. Detect Teacher Name column(s): split [នាមត្រកូល] + [នាមខ្លួន] OR explicit teacher/name column
  const { surnameColIdx, givenNameColIdx } = detectSplitNameColumns(labels);
  const hasSplitName =
    surnameColIdx >= 0 &&
    givenNameColIdx >= 0 &&
    surnameColIdx !== singleClassColIdx &&
    givenNameColIdx !== singleClassColIdx;

  let singleNameColIdx = -1;
  if (!hasSplitName) {
    let bestNameScore = -1;
    colStats.forEach((st) => {
      if (st.idx === singleClassColIdx || st.idx === gradeColIdx || st.idx === roomColIdx) return;
      if (st.nameHits === 0) return;
      // Skip if this column is mostly class codes or phones
      if (st.classCodeHits > st.nameHits || st.phoneHits > st.nameHits) return;
      let s = st.nameHits;
      if (!isLatinHeaderLabel(st.low)) s += 15;
      if (st.low.includes('ឈ្មោះគ្រូបន្ទុក') || st.low.includes('គ្រូបន្ទុក')) s += 80;
      else if (st.low.includes('ឈ្មោះគ្រូ') || st.low.includes('teacher')) s += 65;
      else if (st.low.includes('គោត្តនាម') || st.low.includes('ឈ្មោះ') || st.low.includes('name')) s += 45;
      else if (st.low.includes('គ្រូ')) s += 30;
      if (st.low.includes('មុខវិជ្ជា') || st.low.includes('ឯកទេស') || st.low.includes('តួនាទី') || st.low.includes('ភេទ')) {
        s -= 60;
      }
      if (s > bestNameScore) {
        bestNameScore = s;
        singleNameColIdx = st.idx;
      }
    });
  }

  // 4. Detect Teacher Phone column
  let phoneColIdx = colStats.find(
    (st) =>
      st.idx !== singleClassColIdx &&
      (st.low.includes('ទូរស័ព្ទ') || st.low.includes('phone') || st.low.includes('tel'))
  )?.idx ?? -1;
  if (phoneColIdx < 0) {
    const byPhonePattern = colStats
      .filter((st) => st.phoneHits >= 1 && st.phoneHits / Math.max(1, st.nonEmpty) >= 0.4)
      .sort((a, b) => b.phoneHits - a.phoneHits)[0];
    if (byPhonePattern) phoneColIdx = byPhonePattern.idx;
  }

  if (!hasSplitName && singleNameColIdx < 0) return result;
  if (!useSplitGradeRoom && singleClassColIdx < 0 && gradeColIdx < 0) return result;

  // 5. Build classCode -> { teacherName, teacherPhone } lookup map
  dataRows.forEach((row) => {
    let teacherName = '';
    if (hasSplitName) {
      const sn = (row[surnameColIdx] || '').trim();
      const gn = (row[givenNameColIdx] || '').trim();
      teacherName = [sn, gn].filter(Boolean).join(' ').trim();
    } else if (singleNameColIdx >= 0) {
      teacherName = (row[singleNameColIdx] || '').trim();
    }
    if (!teacherName || !looksLikeKhmerOrLatinPersonName(teacherName)) return;

    const teacherPhone =
      phoneColIdx >= 0
        ? (row[phoneColIdx] || '').trim()
        : (row.find((cell) => looksLikePhoneCell(cell)) || '').trim();

    let rawClassCandidates: string[] = [];
    if (useSplitGradeRoom) {
      const g = (row[gradeColIdx] || '').trim();
      const r = (row[roomColIdx] || '').trim();
      const combined = formatGradeRoomClass(g, r);
      if (combined) rawClassCandidates.push(combined);
    } else {
      const clsIdx = singleClassColIdx >= 0 ? singleClassColIdx : gradeColIdx;
      const rawCell = clsIdx >= 0 ? (row[clsIdx] || '').trim() : '';
      if (rawCell) {
        // Support multiple classes in one cell like "7A, 7B" or "12A / 12B"
        rawClassCandidates = rawCell
          .split(/[,;/|]+/)
          .map((part) => formatGradeRoomClass(part))
          .filter(Boolean);
      }
    }

    rawClassCandidates.forEach((code) => {
      if (!/^(1[0-2]|[7-9])[A-Zក-អ]?\d?$/.test(code)) return;
      const key = code.toUpperCase();
      if (!result[key]) {
        result[key] = {
          classCode: code,
          teacherName,
          teacherPhone,
        };
      }
    });
  });

  return result;
}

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

  // Check if Source 1 separates surname (នាមត្រកូល / គោត្តនាម) and given name (នាមខ្លួន / នាម)
  const { surnameColIdx, givenNameColIdx } = detectSplitNameColumns(labels);
  // Check if Source 1 separates grade level ([O] ថ្នាក់ទី) and room ([P] បន្ទប់)
  const { gradeColIdx, roomColIdx } = detectGradeAndRoomColumns(labels);

  // Merge auto-detected columns with valid saved override indices
  const colMap: Record<string, string> = { ...autoMap };
  if (colMapOverride) {
    Object.entries(colMapOverride).forEach(([k, v]) => {
      if (v !== undefined && v !== '' && Number(v) < columns.length) {
        colMap[k] = v;
      }
    });
  }

  // Always prefer an explicit អត្តលេខ column over a stale ល.រ / No override
  const explicitIdColIdx = labels.findIndex((l) => {
    const low = l.toLowerCase();
    return low.includes('អត្តលេខ') || low.includes('student id') || low.includes('student_id');
  });
  if (explicitIdColIdx >= 0) {
    const mappedIdIdx = colMap.studentId !== '' && colMap.studentId !== undefined ? Number(colMap.studentId) : -1;
    const mappedLabel = mappedIdIdx >= 0 ? (labels[mappedIdIdx] || '').toLowerCase() : '';
    if (mappedIdIdx < 0 || (!mappedLabel.includes('អត្តលេខ') && !mappedLabel.includes('student id'))) {
      colMap.studentId = String(explicitIdColIdx);
    }
  }
  // Prefer explicit ថ្នាក់ទី column when detected
  if (gradeColIdx >= 0) {
    colMap.gradeClass = String(gradeColIdx);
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
        fullName = [sn, gn].filter(Boolean).join(' ').trim();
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
    const rawGradeVal = gradeColIdx >= 0 ? (cells[gradeColIdx] || '').trim() : getCell(cells, 'gradeClass');
    const rawRoomVal = roomColIdx >= 0 ? (cells[roomColIdx] || '').trim() : '';
    const formattedGradeRoom = formatGradeRoomClass(rawGradeVal, rawRoomVal);
    const gradeClass = formattedGradeRoom || defaultGrade.trim() || tabTitle || 'មិនទាន់បញ្ជាក់';

    // Combine [AM] ឈ្មោះឪពុក + [AN] មុខរបរ and [AP] ឈ្មោះម្តាយ + [AQ] មុខរបរ
    const parentsCombined = extractParentsWithOccupationFromColumns(labels, cells);
    const guardianName = parentsCombined || getCell(cells, 'guardianName');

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

  const { surnameColIdx, givenNameColIdx } = detectSplitNameColumns(labels);

  let fullName = getVal('fullName');
  if (surnameColIdx >= 0 && givenNameColIdx >= 0) {
    const sn = (cells[surnameColIdx] || '').trim();
    const gn = (cells[givenNameColIdx] || '').trim();
    if (sn || gn) fullName = [sn, gn].filter(Boolean).join(' ').trim();
  }
  if (!fullName) {
    fullName = cells.find((c) => c.length >= 2 && !/^\d+$/.test(c)) || cells.find(Boolean) || '';
  }

  const parentsCombined = extractParentsWithOccupationFromColumns(labels, cells);
  const guardianName = parentsCombined || getVal('guardianName');

  const extraFields: Record<string, string> = {};
  columns.forEach((col, i) => {
    extraFields[col.label] = cells[i] || '';
  });

  const { gradeColIdx, roomColIdx } = detectGradeAndRoomColumns(labels);
  const rawGradeVal = gradeColIdx >= 0 ? (cells[gradeColIdx] || '').trim() : getVal('gradeClass');
  const rawRoomVal = roomColIdx >= 0 ? (cells[roomColIdx] || '').trim() : '';
  const formattedGradeRoom = formatGradeRoomClass(rawGradeVal, rawRoomVal);

  return {
    studentId: getVal('studentId') || `ST-${String(fallbackIndex + 1).padStart(4, '0')}`,
    fullName,
    gender: normalizeGender(getVal('gender')),
    dob: getVal('dob'),
    gradeClass: formattedGradeRoom || 'មិនទាន់បញ្ជាក់',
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
