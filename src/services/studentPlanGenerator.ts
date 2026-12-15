import { BookEntryRow, SheetTabInfo, StudentRecord } from '../types/governance';

export type MoeysGradeLetter = 'A' | 'B' | 'C' | 'D' | 'E' | 'F' | '';
export type PlanPriorityTier = 'urgent_ef' | 'improve_d' | 'excel_abc' | 'no_score';

export interface SubjectScoreItem {
  subject: string;
  rawScore: string;
  numericScore: number | null;
  maxScore: number;
  pct: number | null;
  grade: MoeysGradeLetter;
  targetGrade: MoeysGradeLetter;
  needsSupport: boolean;
}

export interface JoinedStudentScoreRecord {
  rowNum: number;
  studentId: string;
  studentName: string;
  gender: string;
  dob: string;
  gradeClass: string;
  subject: string;
  rawScore: string;
  numericScore: number | null;
  grade: MoeysGradeLetter;
  matchedProfile: boolean;
  guardianName: string;
  guardianPhone: string;
  detectedWeakSubjects: string[];
  subjectScores: SubjectScoreItem[];
  rawCells?: Record<string, string>;
}

export interface StudentPlanDraft {
  key: string;
  studentId: string;
  studentId4: string;
  studentName: string;
  gender: string;
  dob: string;
  gradeClass: string;
  guardianName: string;
  guardianPhone: string;
  homeroomTeacherName?: string;
  homeroomTeacherPhone?: string;
  baselineScore: string;
  baselineGrade: MoeysGradeLetter;
  baselineLabel: string;
  priority: PlanPriorityTier;
  targetGrade: string;
  weakSubjects: string;
  actionPlan: string;
  monthlyMilestones: string;
  completionStatus: string;
  hasScoreData: boolean;
  matchedProfile: boolean;
  source1Cells?: Record<string, string>;
  source2Cells?: Record<string, string>;
  matchedSource3: boolean;
  source3Cells?: Record<string, string>;
  source3Rows?: Array<Record<string, string>>;
  source3Summary?: string;
  alreadySavedInP2: boolean;
  subjectScores: SubjectScoreItem[];
}

export interface TriSourceJoinedRecord {
  key: string;
  studentId4: string;
  rawId: string;
  studentName: string;
  gender: string;
  gradeClass: string;
  guardianPhone: string;
  hasSource1: boolean;
  hasSource2: boolean;
  hasSource3: boolean;
  source1Cells: Record<string, string>;
  source2Cells: Record<string, string>;
  source3Cells: Record<string, string>;
  baselineScore: string;
  baselineGrade: MoeysGradeLetter;
  subjectScores: SubjectScoreItem[];
  source3Summary: string;
}

export interface Source3JoinedEntry {
  cells: Record<string, string>;
  allRows: Array<Record<string, string>>;
  summary: string;
  rowNum: number;
}

export interface TriSourceJoinResult {
  records: TriSourceJoinedRecord[];
  source3ById4: Map<string, Source3JoinedEntry>;
  counts: {
    total: number;
    all3: number;
    s1AndS2: number;
    s1AndS3: number;
    s2AndS3: number;
    onlyS1: number;
    onlyS2: number;
    onlyS3: number;
    missingIdCount: number;
  };
}

export const TARGET_GRADE_OPTIONS = [
  'និទ្ទេស A (៩០–១០០)',
  'និទ្ទេស B (៨០–៨៩)',
  'និទ្ទេស C (៧១–៧៩)',
];

const NON_SUBJECT_COLUMN_HINTS = [
  'ល.រ',
  'លេខរៀង',
  'no',
  'id',
  'អត្តលេខ',
  'កូដ',
  'code',
  'ឈ្មោះ',
  'គោត្តនាម',
  'នាម',
  'name',
  'student',
  'ភេទ',
  'sex',
  'gender',
  'ថ្នាក់',
  'កម្រិត',
  'class',
  'grade',
  'សរុប',
  'total',
  'sum',
  'មធ្យមភាគ',
  'ម.ភាគ',
  'avg',
  'average',
  'ចំណាត់ថ្នាក់',
  'ចំ.ថ្នាក់',
  'rank',
  'និទ្ទេស',
  'លទ្ធផល',
  'result',
  'ផ្សេង',
  'សម្គាល់',
  'note',
  'remark',
  'ទូរស័ព្ទ',
  'phone',
  'tel',
  'កំណើត',
  'dob',
  'birth',
  'អវត្តមាន',
  'ច្បាប់',
  'ឥតច្បាប់',
  'absent',
  'អាណាព្យាបាល',
  'ឪពុក',
  'ម្តាយ',
  'ម្ដាយ',
  'អាសយដ្ឋាន',
  'ភូមិ',
  'ឃុំ',
  'ស្រុក',
  'ខេត្ត',
  'ស្ថានភាព',
  'status',
  'ឆ្នាំសិក្សា',
  'ខែ',
  'ត្រីមាស',
  'ឆមាស',
];

export function normalizeKhmerDigitsStr(val: string): string {
  return val.replace(/[០-៩]/g, (d) => String('០១២៣៤៥៦៧៨៩'.indexOf(d)));
}

/**
 * Normalizes any student ID representation into a canonical numeric match key.
 * - "02247" and "2247" both normalize to "2247" (leading zero stripped then padded to >=4 digits)
 * - "0042", "00042", "42" all normalize to "0042"
 * - "12247" (5 significant digits) stays "12247" so it never collides with "02247" ("2247")
 * - Prefixed IDs ("ST-02247", "2026-0142") extract the last digit group and apply the same rule.
 */
export function normalize4DigitStudentId(raw: string): string {
  const cleaned = normalizeKhmerDigitsStr(raw || '').trim();
  if (!cleaned) return '';

  const normalizeDigits = (digits: string): string => {
    const stripped = digits.replace(/^0+/, '') || '0';
    if (stripped.length <= 4) return stripped.padStart(4, '0');
    if (stripped.length <= 6) return stripped;
    return stripped.slice(-4);
  };

  // Pure numeric value (e.g., "42", "0042", "02247", "2247", "12247")
  if (/^\d+$/.test(cleaned)) {
    return normalizeDigits(cleaned);
  }

  // Extract digit groups (preferring the last one in case of year/code prefix like "2026-02247")
  const digitGroups = cleaned.match(/\d+/g);
  if (!digitGroups || digitGroups.length === 0) return '';

  return normalizeDigits(digitGroups[digitGroups.length - 1]);
}

/**
 * Automatically detects the column index holding 4-digit Student IDs (អត្តលេខ ៤ខ្ទង់)
 * by scoring both column header labels and actual cell data patterns.
 */
export function detect4DigitIdColumnIndex(
  columns: Array<{ index: number; label: string }>,
  dataRows: Array<{ cells: string[] }>
): number {
  if (columns.length === 0) return -1;

  const STRONG_ID_HINTS = ['អត្តលេខ', 'លេខសម្គាល់', 'កូដសិស្ស', 'student id', 'student_id', 'studentid'];
  const MEDIUM_ID_HINTS = ['លេខកូដ', 'កូដ', 'id', 'code'];
  const EXCLUDE_HINTS = [
    'ទូរស័ព្ទ',
    'phone',
    'tel',
    'កំណើត',
    'dob',
    'birth',
    'ថ្ងៃ',
    'date',
    'ឆ្នាំ',
    'year',
    'ថ្នាក់',
    'class',
    'ពិន្ទុ',
    'score',
    'មធ្យម',
    'avg',
    'សរុប',
    'total',
  ];

  const sample = dataRows.slice(0, 60);
  let bestIdx = -1;
  let bestScore = -1;

  columns.forEach((col) => {
    const label = (col.label || '').trim().toLowerCase();
    if (EXCLUDE_HINTS.some((h) => label.includes(h))) return;

    let score = 0;
    if (STRONG_ID_HINTS.some((h) => label.includes(h))) score += 100;
    else if (MEDIUM_ID_HINTS.some((h) => label === h || label.includes(h))) score += 55;
    else if (label === 'ល.រ' || label === 'no' || label === 'លេខរៀង') score += 5;

    let nonEmpty = 0;
    let exact4DigitCount = 0;
    let shortNumericCount = 0;
    let phoneOrLongCount = 0;
    const uniqueIds = new Set<string>();

    sample.forEach((r) => {
      const raw = normalizeKhmerDigitsStr((r.cells[col.index] || '').trim());
      if (!raw) return;
      nonEmpty += 1;
      if (/^\d{4,6}$/.test(raw) || /^[a-zA-Z]+[-_\s]?\d{4,6}$/.test(raw)) {
        exact4DigitCount += 1;
        uniqueIds.add(normalize4DigitStudentId(raw));
      } else if (/^\d{1,3}$/.test(raw)) {
        shortNumericCount += 1;
        uniqueIds.add(raw.padStart(4, '0'));
      } else if (/^\d{8,}$/.test(raw.replace(/[\s-]/g, ''))) {
        phoneOrLongCount += 1;
      }
    });

    if (nonEmpty > 0) {
      const exact4Ratio = exact4DigitCount / nonEmpty;
      const shortNumRatio = (exact4DigitCount + shortNumericCount) / nonEmpty;
      const uniqueRatio = uniqueIds.size / nonEmpty;

      // Penalize phone numbers or long IDs unless explicitly named អត្តលេខ
      if (phoneOrLongCount / nonEmpty > 0.5 && score < 80) {
        score -= 50;
      }
      score += exact4Ratio * 75;
      score += shortNumRatio * 20;
      score += uniqueRatio * 15;
    }

    if (score > bestScore && score >= 25) {
      bestScore = score;
      bestIdx = col.index;
    }
  });

  return bestIdx;
}

/**
 * Joins Source 1 (Student Info), Source 2 (Student Scores), and Source 3 (External Sheet)
 * using the canonical 4-digit Student ID (អត្តលេខ ៤ខ្ទង់) as the unified primary key.
 */
export function joinAllThreeSourcesBy4DigitId(params: {
  source1Students: Array<Omit<StudentRecord, 'rowNumber'>>;
  existingStudents: StudentRecord[];
  source2Records: JoinedStudentScoreRecord[];
  source3Columns: Array<{ index: number; colLetter: string; label: string }>;
  source3Rows: Array<{ sheetRowNum: number; cells: string[] }>;
  source3IdColIdx: number;
}): TriSourceJoinResult {
  const {
    source1Students,
    existingStudents,
    source2Records,
    source3Columns,
    source3Rows,
    source3IdColIdx,
  } = params;

  const baseRoster = source1Students.length > 0 ? source1Students : existingStudents;

  const s1Map = new Map<
    string,
    {
      student: Omit<StudentRecord, 'rowNumber'>;
      id4: string;
      rawId: string;
      cells: Record<string, string>;
    }
  >();

  baseRoster.forEach((stu, idx) => {
    const id4 = normalize4DigitStudentId(stu.studentId);
    const key = id4 ? `id4:${id4}` : `s1-row:${idx}:${stu.fullName.trim().toLowerCase()}`;
    const cells: Record<string, string> = stu.extraFields
      ? { ...stu.extraFields }
      : {
          អត្តលេខ: stu.studentId,
          ឈ្មោះសិស្ស: stu.fullName,
          ភេទ: stu.gender,
          ថ្នាក់: stu.gradeClass,
          ថ្ងៃខែឆ្នាំកំណើត: stu.dob,
          អាណាព្យាបាល: stu.guardianName,
          ទូរស័ព្ទ: stu.guardianPhone,
        };
    if (!s1Map.has(key)) {
      s1Map.set(key, { student: stu, id4, rawId: stu.studentId, cells });
    }
  });

  const s2Map = new Map<
    string,
    {
      records: JoinedStudentScoreRecord[];
      id4: string;
      rawId: string;
      cells: Record<string, string>;
      subjectMap: Map<string, SubjectScoreItem>;
    }
  >();

  source2Records.forEach((rec, idx) => {
    const id4 = normalize4DigitStudentId(rec.studentId);
    const key = id4 ? `id4:${id4}` : `s2-row:${idx}:${rec.studentName.trim().toLowerCase()}`;
    const existing = s2Map.get(key) || {
      records: [],
      id4,
      rawId: rec.studentId,
      cells: {},
      subjectMap: new Map<string, SubjectScoreItem>(),
    };
    existing.records.push(rec);
    if (rec.rawCells) {
      Object.entries(rec.rawCells).forEach(([k, v]) => {
        if (v || !(k in existing.cells)) existing.cells[k] = v;
      });
    }
    rec.subjectScores.forEach((sub) => {
      existing.subjectMap.set(sub.subject, sub);
    });
    s2Map.set(key, existing);
  });

  const s3Map = new Map<
    string,
    {
      id4: string;
      rawId: string;
      cells: Record<string, string>;
      summary: string;
      rowNum: number;
      guessName: string;
    }
  >();
  const source3ById4 = new Map<string, Source3JoinedEntry>();

  const s3NameColIdx = source3Columns.findIndex((c) => {
    const l = c.label.toLowerCase();
    return l.includes('ឈ្មោះ') || l.includes('គោត្តនាម') || l.includes('name');
  });

  source3Rows.forEach((row, idx) => {
    const rawId = source3IdColIdx >= 0 ? (row.cells[source3IdColIdx] || '').trim() : '';
    const id4 = normalize4DigitStudentId(rawId);
    const cells: Record<string, string> = {};
    const summaryParts: string[] = [];

    source3Columns.forEach((col) => {
      const val = (row.cells[col.index] || '').trim();
      cells[col.label] = val;
      if (val && col.index !== source3IdColIdx && col.index !== s3NameColIdx && summaryParts.length < 4) {
        summaryParts.push(`${col.label}: ${val}`);
      }
    });

    const summary = summaryParts.join(' · ');
    const guessName = s3NameColIdx >= 0 ? (row.cells[s3NameColIdx] || '').trim() : '';
    const key = id4 ? `id4:${id4}` : rawId ? `id:${rawId.toLowerCase()}` : `s3-row:${idx}:${row.sheetRowNum}`;

    const mergeIntoSource3Entry = (targetMapKey: string) => {
      const existing = source3ById4.get(targetMapKey);
      if (!existing) {
        source3ById4.set(targetMapKey, {
          cells: { ...cells },
          allRows: [{ ...cells }],
          summary,
          rowNum: row.sheetRowNum,
        });
      } else {
        Object.entries(cells).forEach(([colLabel, val]) => {
          if (val && !existing.cells[colLabel]) {
            existing.cells[colLabel] = val;
          }
        });
        existing.allRows.push({ ...cells });
        if (summary && !existing.summary.includes(summary)) {
          existing.summary = existing.summary ? `${existing.summary} | ${summary}` : summary;
        }
      }
    };

    if (id4) {
      mergeIntoSource3Entry(id4);
    }
    if (rawId && rawId.toLowerCase() !== id4) {
      mergeIntoSource3Entry(`raw:${rawId.toLowerCase()}`);
    }

    const existingS3 = s3Map.get(key);
    if (!existingS3) {
      s3Map.set(key, { id4, rawId, cells, summary, rowNum: row.sheetRowNum, guessName });
    } else {
      Object.entries(cells).forEach(([colLabel, val]) => {
        if (val && !existingS3.cells[colLabel]) {
          existingS3.cells[colLabel] = val;
        }
      });
      if (summary && !existingS3.summary.includes(summary)) {
        existingS3.summary = existingS3.summary ? `${existingS3.summary} | ${summary}` : summary;
      }
    }
  });

  const allKeys = new Set<string>([...s1Map.keys(), ...s2Map.keys(), ...s3Map.keys()]);
  const records: TriSourceJoinedRecord[] = [];
  const counts = {
    total: 0,
    all3: 0,
    s1AndS2: 0,
    s1AndS3: 0,
    s2AndS3: 0,
    onlyS1: 0,
    onlyS2: 0,
    onlyS3: 0,
    missingIdCount: 0,
  };

  allKeys.forEach((key) => {
    const s1 = s1Map.get(key);
    const s2 = s2Map.get(key);
    const s3 = s3Map.get(key);

    const hasSource1 = Boolean(s1);
    const hasSource2 = Boolean(s2);
    const hasSource3 = Boolean(s3);

    const id4 = s1?.id4 || s2?.id4 || s3?.id4 || '';
    const rawId = s1?.rawId || s2?.rawId || s3?.rawId || '';
    const firstS2 = s2?.records[0];

    const studentName =
      s1?.student.fullName || firstS2?.studentName || s3?.guessName || (id4 ? `អត្តលេខ ${id4}` : '—');
    const gender = s1?.student.gender || firstS2?.gender || '—';
    const gradeClass = s1?.student.gradeClass || firstS2?.gradeClass || '—';
    const guardianPhone = s1?.student.guardianPhone || firstS2?.guardianPhone || '';

    const subjectScores = s2 ? Array.from(s2.subjectMap.values()) : [];
    const baselineScore = firstS2?.rawScore || '';
    const baselineGrade: MoeysGradeLetter = firstS2?.grade || '';

    counts.total += 1;
    if (!id4) counts.missingIdCount += 1;
    if (hasSource1 && hasSource2 && hasSource3) counts.all3 += 1;
    if (hasSource1 && hasSource2) counts.s1AndS2 += 1;
    if (hasSource1 && hasSource3) counts.s1AndS3 += 1;
    if (hasSource2 && hasSource3) counts.s2AndS3 += 1;
    if (hasSource1 && !hasSource2 && !hasSource3) counts.onlyS1 += 1;
    if (!hasSource1 && hasSource2 && !hasSource3) counts.onlyS2 += 1;
    if (!hasSource1 && !hasSource2 && hasSource3) counts.onlyS3 += 1;

    records.push({
      key,
      studentId4: id4,
      rawId,
      studentName,
      gender,
      gradeClass,
      guardianPhone,
      hasSource1,
      hasSource2,
      hasSource3,
      source1Cells: s1?.cells || {},
      source2Cells: s2?.cells || {},
      source3Cells: s3?.cells || {},
      baselineScore,
      baselineGrade,
      subjectScores,
      source3Summary: s3?.summary || '',
    });
  });

  // Sort: matched all 3 sources first, then by 4-digit ID ascending
  records.sort((a, b) => {
    const scoreA = (a.hasSource1 ? 1 : 0) + (a.hasSource2 ? 1 : 0) + (a.hasSource3 ? 1 : 0);
    const scoreB = (b.hasSource1 ? 1 : 0) + (b.hasSource2 ? 1 : 0) + (b.hasSource3 ? 1 : 0);
    if (scoreB !== scoreA) return scoreB - scoreA;
    if (a.studentId4 && b.studentId4) return a.studentId4.localeCompare(b.studentId4);
    if (a.studentId4) return -1;
    if (b.studentId4) return 1;
    return a.studentName.localeCompare(b.studentName, 'km');
  });

  return { records, source3ById4, counts };
}

export function parseNumericScore(raw: string): number | null {
  const cleaned = normalizeKhmerDigitsStr(raw).replace(/[^\d.-]/g, '');
  if (!cleaned || cleaned === '-' || cleaned === '.') return null;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

export function pctToMoeysGrade(pct: number | null): MoeysGradeLetter {
  if (pct === null || !Number.isFinite(pct)) return '';
  if (pct >= 90) return 'A';
  if (pct >= 80) return 'B';
  if (pct >= 71) return 'C';
  if (pct >= 61) return 'D';
  if (pct >= 51) return 'E';
  return 'F';
}

export function suggestSubjectTargetLetter(grade: MoeysGradeLetter): MoeysGradeLetter {
  switch (grade) {
    case 'A':
    case 'B':
      return 'A';
    case 'C':
    case 'D':
      return 'B';
    case 'E':
    case 'F':
      return 'C';
    default:
      return 'C';
  }
}

export function formatBaselineLabel(grade: MoeysGradeLetter, rawScore: string): string {
  const scoreSuffix = rawScore ? ` (${rawScore})` : '';
  switch (grade) {
    case 'A':
      return `A (៩០–១០០)${scoreSuffix}`;
    case 'B':
      return `B (៨០–៨៩)${scoreSuffix}`;
    case 'C':
      return `C (៧១–៧៩)${scoreSuffix}`;
    case 'D':
      return `D (៦១–៧០)${scoreSuffix}`;
    case 'E':
      return `E (៥១–៦០)${scoreSuffix}`;
    case 'F':
      return `F (<៥០)${scoreSuffix}`;
    default:
      return rawScore ? `ពិន្ទុ ${rawScore}` : 'មិនទាន់មានពិន្ទុដើមឆ្នាំ';
  }
}

export function getPlanPriority(grade: MoeysGradeLetter): PlanPriorityTier {
  if (grade === 'E' || grade === 'F') return 'urgent_ef';
  if (grade === 'D') return 'improve_d';
  if (grade === 'A' || grade === 'B' || grade === 'C') return 'excel_abc';
  return 'no_score';
}

export function suggestTargetGrade(grade: MoeysGradeLetter): string {
  switch (grade) {
    case 'A':
    case 'B':
      return 'និទ្ទេស A (៩០–១០០)';
    case 'C':
    case 'D':
      return 'និទ្ទេស B (៨០–៨៩)';
    case 'E':
    case 'F':
    default:
      return 'និទ្ទេស C (៧១–៧៩)';
  }
}

export function suggestActionPlan(
  grade: MoeysGradeLetter,
  weakSubjects: string
): { actionPlan: string; monthlyMilestones: string } {
  const subjNote = weakSubjects ? `លើមុខវិជ្ជា (${weakSubjects})` : 'លើមុខវិជ្ជាគោល';
  switch (grade) {
    case 'F':
      return {
        actionPlan: `បំប៉នបន្ថែមក្រោយម៉ោង ៣ ដង/សប្តាហ៍ ${subjNote} · ស្វ័យសិក្សា MoEYS EdTech ៤៥ នាទី/ថ្ងៃ · ជួបពិភាក្សាអាណាព្យាបាលប្រចាំខែ`,
        monthlyMilestones: 'ខែ១–៣: ឡើងដល់ E → ខែ៤–៦: ឡើងដល់ D → ខែ៧–៩: សម្រេចនិទ្ទេស C',
      };
    case 'E':
      return {
        actionPlan: `បំប៉នបន្ថែម ២ ដង/សប្តាហ៍ ${subjNote} · ចូលក្លឹបសិក្សាមិត្តជួយមិត្ត · ធ្វើលំហាត់តេស្តស្តង់ដាប្រចាំសប្តាហ៍`,
        monthlyMilestones: 'ខែ១–៣: ឡើងដល់ D → ខែ៤–៦: ឡើងដល់ C → ខែ៧–៩: រក្សា C ឬឡើង B',
      };
    case 'D':
      return {
        actionPlan: `ស្វ័យសិក្សាតាមសន្លឹកកិច្ចការ និង EdTech App ១ ម៉ោង/ថ្ងៃ ${subjNote} · ពិនិត្យលទ្ធផលជាមួយគ្រូប្រចាំខែ`,
        monthlyMilestones: 'ខែ១–៣: ឡើងដល់ C → ខែ៤–៦: ពង្រឹងដល់ C+/B → ខែ៧–៩: សម្រេចនិទ្ទេស B',
      };
    case 'C':
      return {
        actionPlan: `រក្សាកាលវិភាគស្វ័យសិក្សាប្រចាំថ្ងៃ · អនុវត្តលំហាត់កម្រិតខ្ពស់ ${subjNote} · ចូលរួមគម្រោងស្រាវជ្រាវក្រុម`,
        monthlyMilestones: 'ខែ១–៣: ពង្រឹង C → ខែ៤–៦: ឡើងដល់ B → ខែ៧–៩: រក្សានិទ្ទេស B',
      };
    case 'B':
      return {
        actionPlan: `អនុវត្តវិញ្ញាសាស្តង់ដាកម្រិតខ្ពស់ និងគម្រោង STEAM · ជួយសម្របសម្រួលក្រុមសិក្សាមិត្តរួមថ្នាក់`,
        monthlyMilestones: 'ខែ១–៣: រក្សា B → ខែ៤–៦: ឡើងដល់ A → ខែ៧–៩: សម្រេចនិទ្ទេស A',
      };
    case 'A':
      return {
        actionPlan: `រក្សាឧត្តមភាពសិក្សានិទ្ទេស A · ដឹកនាំក្រុមមិត្តជួយមិត្ត (Peer Tutor) និងចូលរួមប្រកួតសិស្សពូកែ`,
        monthlyMilestones: 'ខែ១–៩: រក្សានិទ្ទេស A ជាប់លាប់គ្រប់មុខវិជ្ជា និងជួយមិត្តក្រុម E/F',
      };
    default:
      return {
        actionPlan: `រៀបចំកាលវិភាគស្វ័យសិក្សាប្រចាំថ្ងៃ · ធ្វើតេស្តវិនិច្ឆ័យដើមឆ្នាំ និងកំណត់មុខវិជ្ជាត្រូវពង្រឹងជាមួយគ្រូ`,
        monthlyMilestones: 'ខែ១: តេស្តដើមឆ្នាំ → ខែ២–៦: អនុវត្តផែនការរៀន → ខែ៧–៩: ឈានដល់ ABC',
      };
  }
}

function isCandidateSubjectColumn(label: string): boolean {
  const clean = label.trim();
  if (!clean || clean.startsWith('ជួរឈរ ')) return false;
  const lower = clean.toLowerCase();
  return !NON_SUBJECT_COLUMN_HINTS.some((h) => lower.includes(h.toLowerCase()));
}

function extractMaxScoreFromHeader(label: string): number | null {
  const normalized = normalizeKhmerDigitsStr(label);
  // Match patterns like "គណិតវិទ្យា (125)", "រូប/75", "ភាសាខ្មែរ [100]", "គីមី 50"
  const match = normalized.match(/(?:[(/\[]|\s)(10|15|20|25|30|40|50|60|75|100|125|150|200)\s*[)\]]?$/);
  if (match && match[1]) {
    const n = Number(match[1]);
    if (Number.isFinite(n) && n > 0) return n;
  }
  return null;
}

function parseStandaloneMoeysGrade(raw: string): MoeysGradeLetter {
  const cleaned = (raw || '').trim().toUpperCase().replace(/[+\-]/g, '');
  if (
    cleaned === 'A' ||
    cleaned === 'B' ||
    cleaned === 'C' ||
    cleaned === 'D' ||
    cleaned === 'E' ||
    cleaned === 'F'
  ) {
    return cleaned;
  }
  return '';
}

/**
 * Scans all Source 2 rows to detect every subject column (numeric scores OR A–F letter grades)
 * and infer each subject's max score scale (e.g., 10, 20, 50, 75, 100, 125).
 */
export function inferSubjectColumnsFromSheet(
  columns: Array<{ index: number; label: string }>,
  dataRows: Array<{ cells: string[] }>,
  mappedIndices: Set<number>,
  fallbackMaxScore = 100
): Array<{ index: number; label: string; maxScore: number }> {
  const detected: Array<{ index: number; label: string; maxScore: number }> = [];

  for (const col of columns) {
    if (mappedIndices.has(col.index)) continue;
    if (!isCandidateSubjectColumn(col.label)) continue;

    let numericCount = 0;
    let gradeLetterCount = 0;
    let nonEmptyCount = 0;
    let observedMax = 0;

    for (const row of dataRows) {
      const raw = (row.cells[col.index] || '').trim();
      if (!raw || raw === '-' || raw === '—') continue;
      nonEmptyCount += 1;
      const num = parseNumericScore(raw);
      if (num !== null && num >= 0 && num <= 500) {
        numericCount += 1;
        if (num > observedMax) observedMax = num;
      } else if (parseStandaloneMoeysGrade(raw)) {
        gradeLetterCount += 1;
      }
    }

    const validCount = numericCount + gradeLetterCount;
    // Must contain mostly numeric scores or MoEYS A–F letter grades
    if (validCount === 0 || validCount / Math.max(1, nonEmptyCount) < 0.4) continue;

    const headerHintMax = extractMaxScoreFromHeader(col.label);
    let maxScore = headerHintMax || fallbackMaxScore;

    if (!headerHintMax && numericCount > 0) {
      if (observedMax <= 10) {
        maxScore = fallbackMaxScore <= 10 ? fallbackMaxScore : 10;
      } else if (observedMax <= 20 && fallbackMaxScore === 20) {
        maxScore = 20;
      } else if (observedMax <= 50) {
        maxScore = fallbackMaxScore === 50 || observedMax > 25 ? 50 : fallbackMaxScore <= 50 ? fallbackMaxScore : 50;
      } else if (observedMax <= 75) {
        maxScore = fallbackMaxScore === 100 && observedMax > 65 ? 100 : 75;
      } else if (observedMax <= 100) {
        maxScore = 100;
      } else if (observedMax <= 125) {
        maxScore = 125;
      } else {
        maxScore = Math.max(fallbackMaxScore, Math.ceil(observedMax / 25) * 25);
      }
    }

    detected.push({
      index: col.index,
      label: col.label.trim(),
      maxScore,
    });
  }

  return detected;
}

/**
 * Extracts ALL per-subject scores (numeric scores OR A–F letter grades) for a single Source 2 row.
 */
export function extractSubjectScoresFromRow(
  subjectCols: Array<{ index: number; label: string; maxScore: number }>,
  cells: string[]
): SubjectScoreItem[] {
  const items: SubjectScoreItem[] = [];
  for (const col of subjectCols) {
    const raw = (cells[col.index] || '').trim();
    if (!raw || raw === '-' || raw === '—') continue;

    const num = parseNumericScore(raw);
    const letterOnly = num === null ? parseStandaloneMoeysGrade(raw) : '';
    if ((num === null || num < 0) && !letterOnly) continue;

    const pct =
      num !== null && col.maxScore > 0 ? Math.round((num / col.maxScore) * 1000) / 10 : null;
    const grade: MoeysGradeLetter = letterOnly || pctToMoeysGrade(pct);
    items.push({
      subject: col.label,
      rawScore: letterOnly || raw,
      numericScore: num,
      maxScore: col.maxScore,
      pct,
      grade,
      targetGrade: suggestSubjectTargetLetter(grade),
      needsSupport: grade === 'D' || grade === 'E' || grade === 'F' || (pct !== null && pct < 71),
    });
  }
  return items;
}

/**
 * Detect individual weak subject columns from a wide score sheet row.
 */
export function detectWeakSubjectsFromColumns(
  columns: Array<{ index: number; label: string }>,
  cells: string[],
  mappedIndices: Set<number>,
  subjectScaleGuess = 100
): string[] {
  const weak: string[] = [];
  for (const col of columns) {
    if (mappedIndices.has(col.index)) continue;
    if (!isCandidateSubjectColumn(col.label)) continue;

    const raw = (cells[col.index] || '').trim();
    if (!raw) continue;
    const num = parseNumericScore(raw);
    if (num === null || num < 0) continue;

    const headerMax = extractMaxScoreFromHeader(col.label);
    const maxForSubj =
      headerMax ||
      (num <= 10 && subjectScaleGuess <= 10
        ? 10
        : num <= 50 && subjectScaleGuess === 50
        ? 50
        : subjectScaleGuess);
    const pct = maxForSubj > 0 ? (num / maxForSubj) * 100 : num;
    if (pct < 71) {
      weak.push(`${col.label.trim()} (${raw})`);
    }
  }
  return weak;
}

/**
 * Smartly picks the best default tab for Students or Scores when auto-fetching.
 */
export function pickBestStudentTab(tabs: SheetTabInfo[], preferredTab?: string): string {
  if (preferredTab && tabs.some((t) => t.title === preferredTab)) {
    return preferredTab;
  }
  const hints = ['students', 'student', 'សិស្ស', 'បញ្ជីសិស្ស', 'បញ្ជីឈ្មោះ', 'ព័ត៌មានសិស្ស', 'roster'];
  const hit = tabs.find((t) =>
    hints.some((h) => t.title.toLowerCase().includes(h.toLowerCase()))
  );
  return hit?.title || tabs[0]?.title || '';
}

export function pickBestScoreTab(
  tabs: SheetTabInfo[],
  preferredTab?: string,
  excludeTab?: string
): string {
  if (preferredTab && tabs.some((t) => t.title === preferredTab)) {
    return preferredTab;
  }
  const hints = ['score', 'grade', 'result', 'exam', 'test', 'ពិន្ទុ', 'និទ្ទេស', 'លទ្ធផល', 'តេស្ត', 'មធ្យមភាគ'];
  const hit = tabs.find(
    (t) =>
      t.title !== excludeTab &&
      hints.some((h) => t.title.toLowerCase().includes(h.toLowerCase()))
  );
  if (hit) return hit.title;
  const fallback = tabs.find((t) => t.title !== excludeTab);
  return fallback?.title || tabs[0]?.title || '';
}

/**
 * Builds unified Student Plan drafts by joining Source 1 (Student Info) + Source 2 (Per-Subject Scores)
 * + Source 3 (External Sheet) using the 4-digit Student ID (អត្តលេខ ៤ខ្ទង់) as the primary key.
 */
export function buildStudentPlanDrafts(params: {
  source1Students: Array<Omit<StudentRecord, 'rowNumber'>>;
  existingStudents: StudentRecord[];
  joinedScoreRecords: JoinedStudentScoreRecord[];
  source3ById4?: Map<string, Source3JoinedEntry>;
  homeroomTeachersByClass?: Record<string, { teacherName: string; teacherPhone: string }>;
  existingP2Rows: BookEntryRow[];
  defaultSubject: string;
  maxScore?: number;
}): StudentPlanDraft[] {
  const {
    source1Students,
    existingStudents,
    joinedScoreRecords,
    source3ById4,
    homeroomTeachersByClass,
    existingP2Rows,
    defaultSubject,
    maxScore = 100,
  } = params;

  const savedP2Targets = existingP2Rows
    .filter((r) => (r.values.planLevel || '').includes('ផែនការសិស្ស'))
    .map((r) => (r.values.targetUnit || '').trim().toLowerCase());

  const isSavedInP2 = (name: string, id4: string) => {
    const clean = name.trim().toLowerCase();
    return savedP2Targets.some(
      (t) => (clean && t.includes(clean)) || (id4 && t.includes(id4))
    );
  };

  // Aggregate scores & ALL per-subject scores per student (primary key = Student ID!)
  const scoreMap = new Map<
    string,
    {
      records: JoinedStudentScoreRecord[];
      subjectMap: Map<string, SubjectScoreItem>;
      weakSubjects: Set<string>;
      rawCells: Record<string, string>;
    }
  >();

  const makeKey = (id: string, name: string) => {
    const id4 = normalize4DigitStudentId(id);
    if (id4) return `id4:${id4}`;
    if (id.trim()) return `id:${id.trim().toLowerCase()}`;
    return `name:${name.trim().toLowerCase()}`;
  };

  const scoreByNameFallback = new Map<string, string>();

  joinedScoreRecords.forEach((rec) => {
    const k = makeKey(rec.studentId, rec.studentName);
    if (rec.studentName) {
      scoreByNameFallback.set(rec.studentName.trim().toLowerCase(), k);
    }
    const bucket = scoreMap.get(k) || {
      records: [],
      subjectMap: new Map<string, SubjectScoreItem>(),
      weakSubjects: new Set<string>(),
      rawCells: {},
    };
    bucket.records.push(rec);

    // Preserve ALL raw Source 2 columns ([B] អត្តលេខ .. [Z] និទ្ទេសរួម)
    if (rec.rawCells) {
      Object.entries(rec.rawCells).forEach(([colLabel, val]) => {
        if (val || !(colLabel in bucket.rawCells)) {
          bucket.rawCells[colLabel] = val;
        }
      });
    }

    // 1. Add all wide-format subject scores from this row
    rec.subjectScores.forEach((item) => {
      bucket.subjectMap.set(item.subject, item);
    });

    // 2. Also handle tall-format (1 row per subject) if a specific subject column was mapped
    if (
      rec.subject &&
      rec.subject !== 'គ្រប់មុខវិជ្ជា (សរុប)' &&
      (rec.rawScore || rec.grade) &&
      !bucket.subjectMap.has(rec.subject)
    ) {
      const pct =
        rec.numericScore !== null && maxScore > 0
          ? Math.round((rec.numericScore / maxScore) * 1000) / 10
          : null;
      const g = rec.grade || pctToMoeysGrade(pct);
      bucket.subjectMap.set(rec.subject, {
        subject: rec.subject,
        rawScore: rec.rawScore || g,
        numericScore: rec.numericScore,
        maxScore,
        pct,
        grade: g,
        targetGrade: suggestSubjectTargetLetter(g),
        needsSupport: g === 'D' || g === 'E' || g === 'F' || (pct !== null && pct < 71),
      });
    }

    rec.detectedWeakSubjects.forEach((ws) => bucket.weakSubjects.add(ws));
    scoreMap.set(k, bucket);
  });

  // Merge base student roster (Source 1 freshly fetched takes priority over existingStudents)
  const unifiedStudents = new Map<
    string,
    {
      studentId: string;
      fullName: string;
      gender: string;
      dob: string;
      gradeClass: string;
      guardianName: string;
      guardianPhone: string;
      matchedProfile: boolean;
      source1Cells?: Record<string, string>;
    }
  >();

  const baseRoster = source1Students.length > 0 ? source1Students : existingStudents;
  baseRoster.forEach((s) => {
    const k = makeKey(s.studentId, s.fullName);
    unifiedStudents.set(k, {
      studentId: s.studentId,
      fullName: s.fullName,
      gender: s.gender,
      dob: s.dob,
      gradeClass: s.gradeClass,
      guardianName: s.guardianName,
      guardianPhone: s.guardianPhone,
      matchedProfile: true,
      source1Cells: s.extraFields ? { ...s.extraFields } : undefined,
    });
  });

  const consumedScoreKeys = new Set<string>();
  const drafts: StudentPlanDraft[] = [];

  const createDraftFromEntry = (
    key: string,
    profile: {
      studentId: string;
      fullName: string;
      gender: string;
      dob: string;
      gradeClass: string;
      guardianName: string;
      guardianPhone: string;
      matchedProfile: boolean;
      source1Cells?: Record<string, string>;
    },
    scoreBucket?: {
      records: JoinedStudentScoreRecord[];
      subjectMap: Map<string, SubjectScoreItem>;
      weakSubjects: Set<string>;
      rawCells: Record<string, string>;
    }
  ): StudentPlanDraft => {
    const subjectScores: SubjectScoreItem[] = scoreBucket
      ? Array.from(scoreBucket.subjectMap.values())
      : [];

    let baselineScore = '';
    let baselineGrade: MoeysGradeLetter = '';

    if (scoreBucket && scoreBucket.records.length > 0) {
      const numericVals = scoreBucket.records
        .map((r) => r.numericScore)
        .filter((n): n is number => n !== null);
      if (scoreBucket.records.length === 1 && (scoreBucket.records[0].rawScore || scoreBucket.records[0].grade)) {
        baselineScore = scoreBucket.records[0].rawScore;
        baselineGrade = scoreBucket.records[0].grade;
      } else if (numericVals.length > 0) {
        const avg = Math.round((numericVals.reduce((a, b) => a + b, 0) / numericVals.length) * 10) / 10;
        baselineScore = String(avg);
        baselineGrade =
          scoreBucket.records.find((r) => r.grade)?.grade ||
          pctToMoeysGrade(maxScore > 0 ? (avg / maxScore) * 100 : avg);
      } else {
        baselineScore = scoreBucket.records[0].rawScore;
        baselineGrade = scoreBucket.records[0].grade;
      }
    }

    // If Source 2 only has individual subject columns (no summary Total/Average column mapped),
    // automatically compute baseline average % and MoEYS grade directly from Source 2 subject scores!
    if (!baselineGrade && subjectScores.length > 0) {
      const validPcts = subjectScores
        .map((s) => s.pct)
        .filter((p): p is number => p !== null);
      if (validPcts.length > 0) {
        const avgPct =
          Math.round((validPcts.reduce((a, b) => a + b, 0) / validPcts.length) * 10) / 10;
        baselineGrade = pctToMoeysGrade(avgPct);
        if (!baselineScore) {
          baselineScore = `${avgPct}%`;
        }
      }
    }

    // Build prioritized weak subjects directly from Source 2 subject scores (weakest first!)
    const weakFromSubjects = [...subjectScores]
      .filter((s) => s.needsSupport)
      .sort((a, b) => (a.pct ?? 999) - (b.pct ?? 999))
      .map((s) => `${s.subject} (${s.rawScore}${s.grade ? `·${s.grade}` : ''})`);

    const fallbackWeakList = scoreBucket ? Array.from(scoreBucket.weakSubjects) : [];
    const weakSubjects =
      weakFromSubjects.length > 0
        ? weakFromSubjects.join(', ')
        : fallbackWeakList.length > 0
        ? fallbackWeakList.join(', ')
        : baselineGrade === 'D' || baselineGrade === 'E' || baselineGrade === 'F'
        ? defaultSubject
        : subjectScores.length > 0
        ? 'ជាប់ស្តង់ដា ABC គ្រប់មុខវិជ្ជា (រក្សាឧត្តមភាព)'
        : 'ពង្រឹងមុខវិជ្ជាគោលទាំងអស់';

    const priority = getPlanPriority(baselineGrade);
    const targetGrade = suggestTargetGrade(baselineGrade);
    const { actionPlan, monthlyMilestones } = suggestActionPlan(baselineGrade, weakSubjects);

    const studentId4 = normalize4DigitStudentId(profile.studentId);
    const rawIdKey = profile.studentId.trim() ? `raw:${profile.studentId.trim().toLowerCase()}` : '';
    const s3Hit = source3ById4
      ? (studentId4 ? source3ById4.get(studentId4) : undefined) ||
        (rawIdKey ? source3ById4.get(rawIdKey) : undefined)
      : undefined;

    const normalizedClassKey = normalizeKhmerDigitsStr(profile.gradeClass || '')
      .replace(/ថ្នាក់ទី|ថ្នាក់|បន្ទប់|[\s\-–—./]+/gi, '')
      .trim()
      .toUpperCase();
    const homeroomHit = homeroomTeachersByClass
      ? homeroomTeachersByClass[normalizedClassKey] ||
        homeroomTeachersByClass[(profile.gradeClass || '').trim().toUpperCase()]
      : undefined;

    return {
      key,
      studentId: profile.studentId,
      studentId4,
      studentName: profile.fullName,
      gender: profile.gender || '—',
      dob: profile.dob || '',
      gradeClass: profile.gradeClass || 'មិនទាន់បញ្ជាក់',
      guardianName: profile.guardianName || '',
      guardianPhone: profile.guardianPhone || '',
      homeroomTeacherName: homeroomHit?.teacherName || '',
      homeroomTeacherPhone: homeroomHit?.teacherPhone || '',
      baselineScore,
      baselineGrade,
      baselineLabel: formatBaselineLabel(baselineGrade, baselineScore),
      priority,
      targetGrade,
      weakSubjects,
      actionPlan,
      monthlyMilestones,
      completionStatus: 'កំពុងរៀបចំ',
      hasScoreData: Boolean(
        (scoreBucket && scoreBucket.records.length > 0) || subjectScores.length > 0
      ),
      matchedProfile: profile.matchedProfile,
      source1Cells: profile.source1Cells,
      source2Cells: scoreBucket ? scoreBucket.rawCells : undefined,
      matchedSource3: Boolean(s3Hit),
      source3Cells: s3Hit?.cells,
      source3Rows: s3Hit?.allRows,
      source3Summary: s3Hit?.summary || '',
      alreadySavedInP2: isSavedInP2(profile.fullName, studentId4),
      subjectScores,
    };
  };

  unifiedStudents.forEach((stu, k) => {
    const stuHasId = Boolean(normalize4DigitStudentId(stu.studentId) || stu.studentId.trim());
    let scoreKey = scoreMap.has(k) ? k : undefined;
    // Strictly match by Student ID (អត្តលេខ) when student has an ID; only use name fallback if student has no ID
    if (!scoreKey && !stuHasId && stu.fullName) {
      const nameHit = scoreByNameFallback.get(stu.fullName.trim().toLowerCase());
      if (nameHit && scoreMap.has(nameHit)) {
        scoreKey = nameHit;
      }
    }
    if (scoreKey) consumedScoreKeys.add(scoreKey);
    const bucket = scoreKey ? scoreMap.get(scoreKey) : undefined;
    drafts.push(createDraftFromEntry(k, stu, bucket));
  });

  scoreMap.forEach((bucket, k) => {
    if (consumedScoreKeys.has(k)) return;
    const first = bucket.records[0];
    if (!first) return;
    drafts.push(
      createDraftFromEntry(
        k,
        {
          studentId: first.studentId,
          fullName: first.studentName,
          gender: first.gender,
          dob: first.dob,
          gradeClass: first.gradeClass,
          guardianName: first.guardianName,
          guardianPhone: first.guardianPhone,
          matchedProfile: first.matchedProfile,
        },
        bucket
      )
    );
  });

  const priorityOrder: Record<PlanPriorityTier, number> = {
    urgent_ef: 0,
    improve_d: 1,
    excel_abc: 2,
    no_score: 3,
  };
  drafts.sort((a, b) => {
    const pDiff = priorityOrder[a.priority] - priorityOrder[b.priority];
    if (pDiff !== 0) return pDiff;
    const cDiff = a.gradeClass.localeCompare(b.gradeClass, 'km');
    if (cDiff !== 0) return cDiff;
    return a.studentName.localeCompare(b.studentName, 'km');
  });

  return drafts;
}

/**
 * Maps a StudentPlanDraft to the exact column schema of Book P2_School_Plans (ន-០២ · ឧបសម្ព័ន្ធ ១.១)
 */
export function mapStudentPlanToP2Row(
  plan: StudentPlanDraft,
  planDate: string,
  monthPeriod: string
): Record<string, string> {
  const targetArea =
    plan.priority === 'urgent_ef'
      ? 'គ. ជួយសិស្សរៀនយឺត (ស្តង់ដា ២)'
      : 'ក. លើកកម្ពស់លទ្ធផលសិក្សាសិស្ស (ស្តង់ដា ១)';

  const subjSummary =
    plan.subjectScores.length > 0
      ? ` · ពិន្ទុមុខវិជ្ជា (ប្រភពទី២)៖ ${plan.subjectScores
          .map((s) => `${s.subject}:${s.rawScore}${s.grade ? `(${s.grade})` : ''}`)
          .join(', ')}`
      : '';

  const s3Note = plan.source3Summary ? ` · ប្រភពទី៣៖ ${plan.source3Summary}` : '';
  const idDisplay = plan.studentId4 || plan.studentId;

  return {
    date: planDate,
    monthPeriod,
    planLevel: 'ផែនការសិស្ស ១ឆ្នាំ (១.១)',
    targetUnit: `${plan.studentName}${idDisplay ? ` [${idDisplay}]` : ''} (ថ្នាក់ ${plan.gradeClass})`,
    targetArea,
    completionStatus: plan.completionStatus || 'មានគ្រប់លក្ខខណ្ឌ (✓)',
    monthlyReview: 'បានពិនិត្យ (✓)',
    evidenceReady: 'មាន (✓)',
    scoreOrCount: plan.baselineScore || '1',
    note: `[ឧបសម្ព័ន្ធ ១.១] ដើមឆ្នាំ ${plan.baselineLabel} → គោលដៅ ${plan.targetGrade} · ពង្រឹង៖ ${plan.weakSubjects}${subjSummary}${s3Note} · ${plan.actionPlan}${plan.guardianPhone ? ` · អាណាព្យាបាល៖ ${plan.guardianName || ''} (${plan.guardianPhone})` : ''}`,
  };
}
