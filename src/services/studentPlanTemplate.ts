import * as XLSX from 'xlsx';
import { SchoolProfile } from '../types/governance';
import {
  MoeysGradeLetter,
  StudentPlanDraft,
  SubjectScoreItem,
  normalizeKhmerDigitsStr,
  pctToMoeysGrade,
  suggestSubjectTargetLetter,
} from './studentPlanGenerator';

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
    matchHints: ['ខ្មែរ', 'ភាសាខ្មែរ', 'អក្សរសាស្ត្រ', 'khmer', 'khm', 'km'],
  },
  {
    id: 'math',
    orderKm: '២',
    labelKm: '២. គណិត',
    defaultMaxScore: 100,
    matchHints: ['គណិត', 'គណិតវិទ្យា', 'math', 'mat'],
  },
  {
    id: 'english',
    orderKm: '៣',
    labelKm: '៣. អង់គ្លេស',
    defaultMaxScore: 50,
    matchHints: ['អង់គ្លេស', 'ភាសាបរទេស', 'english', 'eng'],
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
    matchHints: ['ផែនដី', 'ផែនដីវិទ្យា', 'ផែនដី-បរិស្ថាន', 'earth', 'geology'],
  },
  {
    id: 'civics',
    orderKm: '៨',
    labelKm: '៨. ពលរដ្ឋវិជ្ជា',
    defaultMaxScore: 50,
    matchHints: ['ពលរដ្ឋ', 'សីលធម៌', 'ពលរដ្ឋវិជ្ជា', 'civic', 'moral'],
  },
  {
    id: 'history',
    orderKm: '៩',
    labelKm: '៩. ប្រវត្តិវិទ្យា',
    defaultMaxScore: 50,
    matchHints: ['ប្រវត្តិ', 'ប្រវត្តិវិទ្យា', 'history', 'hist'],
  },
  {
    id: 'geography',
    orderKm: '១០',
    labelKm: '១០. ភូមិវិទ្យា',
    defaultMaxScore: 50,
    matchHints: ['ភូមិ', 'ភូមិវិទ្យា', 'geo', 'geography'],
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
  const normalized = normalizeKhmerDigitsStr(gradeClass || '').trim();
  const match = normalized.match(/\d+/);
  if (match) {
    const gradeNum = Number(match[0]);
    if (gradeNum === 7) return 'grade7';
  }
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

function buildProgressiveMonthlyPlan(
  baselineGrade: MoeysGradeLetter,
  targetGrade: MoeysGradeLetter,
  monthIndex: number,
  totalMonths: number
): string {
  if (!baselineGrade) return '';
  const ladder: MoeysGradeLetter[] = ['F', 'E', 'D', 'C', 'B', 'A'];
  const startIdx = ladder.indexOf(baselineGrade);
  const endIdx = ladder.indexOf(targetGrade || suggestSubjectTargetLetter(baselineGrade));
  if (startIdx < 0 || endIdx < 0) return '';
  if (endIdx <= startIdx) return ladder[startIdx];

  const progress = (monthIndex + 1) / totalMonths;
  const step = Math.round(startIdx + (endIdx - startIdx) * progress);
  return ladder[Math.min(endIdx, Math.max(startIdx, step))];
}

const PLAN_STORAGE_PREFIX = 'sg_student_plan_form_v1_';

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

function buildDefaultGrade7KhmerDiag(
  savedRows?: Grade7KhmerDiagRow[],
  khmerHit?: SubjectScoreItem
): Grade7KhmerDiagRow[] {
  return GRADE_7_DIAGNOSTIC_LEVELS.map((levelKm, idx) => {
    const saved = savedRows?.find((r) => r.levelKm === levelKm);
    const isGrade7Row = idx === 0;
    const baseGrade = isGrade7Row ? khmerHit?.grade || '' : '';
    const targetGrade =
      isGrade7Row && khmerHit
        ? khmerHit.targetGrade
        : baseGrade
        ? suggestSubjectTargetLetter(baseGrade)
        : '';
    const baseScoreText =
      isGrade7Row && khmerHit
        ? `${khmerHit.rawScore}${khmerHit.grade ? ` (${khmerHit.grade})` : ''}`
        : '';

    return {
      levelKm,
      letters: saved?.letters ?? '',
      phonics: saved?.phonics ?? '',
      vocab: saved?.vocab ?? '',
      fluency: saved?.fluency ?? '',
      comprehension: saved?.comprehension ?? '',
      baselineScore: saved?.baselineScore ?? baseScoreText,
      q1: {
        plan: saved?.q1?.plan ?? (isGrade7Row ? buildProgressiveMonthlyPlan(baseGrade, targetGrade, 0, 4) : ''),
        actual: saved?.q1?.actual ?? '',
      },
      q2: {
        plan: saved?.q2?.plan ?? (isGrade7Row ? buildProgressiveMonthlyPlan(baseGrade, targetGrade, 1, 4) : ''),
        actual: saved?.q2?.actual ?? '',
      },
      q3: {
        plan: saved?.q3?.plan ?? (isGrade7Row ? buildProgressiveMonthlyPlan(baseGrade, targetGrade, 2, 4) : ''),
        actual: saved?.q3?.actual ?? '',
      },
      q4: {
        plan: saved?.q4?.plan ?? (isGrade7Row ? buildProgressiveMonthlyPlan(baseGrade, targetGrade, 3, 4) : ''),
        actual: saved?.q4?.actual ?? '',
      },
      endYear: {
        plan: saved?.endYear?.plan ?? (isGrade7Row ? targetGrade : ''),
        actual: saved?.endYear?.actual ?? '',
      },
    };
  });
}

function buildDefaultGrade7MathDiag(
  savedRows?: Grade7MathDiagRow[],
  mathHit?: SubjectScoreItem
): Grade7MathDiagRow[] {
  return GRADE_7_DIAGNOSTIC_LEVELS.map((levelKm, idx) => {
    const saved = savedRows?.find((r) => r.levelKm === levelKm);
    const isGrade7Row = idx === 0;
    const baseGrade = isGrade7Row ? mathHit?.grade || '' : '';
    const targetGrade =
      isGrade7Row && mathHit
        ? mathHit.targetGrade
        : baseGrade
        ? suggestSubjectTargetLetter(baseGrade)
        : '';
    const markFor = (letter: MoeysGradeLetter) =>
      isGrade7Row && baseGrade === letter ? mathHit?.rawScore || '✓' : '';

    return {
      levelKm,
      gradeA: saved?.gradeA ?? markFor('A'),
      gradeB: saved?.gradeB ?? markFor('B'),
      gradeC: saved?.gradeC ?? markFor('C'),
      gradeD: saved?.gradeD ?? markFor('D'),
      gradeE: saved?.gradeE ?? markFor('E'),
      gradeF: saved?.gradeF ?? markFor('F'),
      q1: {
        plan: saved?.q1?.plan ?? (isGrade7Row ? buildProgressiveMonthlyPlan(baseGrade, targetGrade, 0, 4) : ''),
        actual: saved?.q1?.actual ?? '',
      },
      q2: {
        plan: saved?.q2?.plan ?? (isGrade7Row ? buildProgressiveMonthlyPlan(baseGrade, targetGrade, 1, 4) : ''),
        actual: saved?.q2?.actual ?? '',
      },
      q3: {
        plan: saved?.q3?.plan ?? (isGrade7Row ? buildProgressiveMonthlyPlan(baseGrade, targetGrade, 2, 4) : ''),
        actual: saved?.q3?.actual ?? '',
      },
      q4: {
        plan: saved?.q4?.plan ?? (isGrade7Row ? buildProgressiveMonthlyPlan(baseGrade, targetGrade, 3, 4) : ''),
        actual: saved?.q4?.actual ?? '',
      },
      endYear: {
        plan: saved?.endYear?.plan ?? (isGrade7Row ? targetGrade : ''),
        actual: saved?.endYear?.actual ?? '',
      },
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
  templateTypeOverride?: StudentPlanTemplateType;
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
}): StudentPlanFormState {
  const { plan, templateTypeOverride, schoolTitle, schoolProfile } = params;
  const templateType = templateTypeOverride || detectStudentPlanTemplateType(plan.gradeClass);
  const months = getMonthsForTemplate(templateType);
  const storageKey = `${plan.studentId4 || plan.key}_${templateType}`;
  const saved = loadSavedStudentPlanForm(storageKey);

  const familyStatusAuto =
    pickFieldFromCells(plan.source3Cells, ['ស្ថានភាពគ្រួសារ', 'គ្រួសារ', 'ក្រីក្រ', 'family', 'poor']) ||
    '';
  const primarySchoolAuto =
    pickFieldFromCells(plan.source3Cells, ['បឋម', 'សាលាដើម', 'primary']) || '';
  const teacherNameAuto =
    pickFieldFromCells(plan.source3Cells, ['គ្រូបន្ទុក', 'គ្រូ', 'teacher']) || '';
  const teacherPhoneAuto =
    pickFieldFromCells(plan.source3Cells, ['ទូរស័ព្ទគ្រូ', 'teacher phone']) || '';

  // Map Source 2 scores into the exact 10 official MoEYS subjects (and preserve any extra Source 2 subjects too)
  const matchedScoreSet = new Set<SubjectScoreItem>();
  const rows: StudentPlanSubjectRowState[] = OFFICIAL_10_SUBJECTS.map((subj) => {
    const hit = findMatchingSubjectScore(subj, plan.subjectScores);
    if (hit) matchedScoreSet.add(hit);

    const baselineGrade: MoeysGradeLetter = hit?.grade || (plan.subjectScores.length === 0 ? plan.baselineGrade : '');
    const baselineVal = hit
      ? `${hit.rawScore}${hit.grade ? ` (${hit.grade})` : ''}`
      : '';
    const endPlan = hit
      ? hit.targetGrade
      : baselineGrade
      ? suggestSubjectTargetLetter(baselineGrade)
      : '';

    const savedRow = saved?.rows?.find((r) => r.subjectId === subj.id);
    const monthCells: Record<string, StudentPlanMonthlyCell> = {};
    months.forEach((m, mIdx) => {
      const savedCell = savedRow?.months?.[m.key];
      monthCells[m.key] = {
        plan:
          savedCell?.plan ??
          buildProgressiveMonthlyPlan(baselineGrade, (endPlan as MoeysGradeLetter) || 'C', mIdx, months.length),
        actual: savedCell?.actual ?? '',
      };
    });

    return {
      subjectId: subj.id,
      labelKm: subj.labelKm,
      maxScore: hit?.maxScore || subj.defaultMaxScore,
      baseline: savedRow?.baseline ?? baselineVal,
      baselineGrade,
      months: monthCells,
      endPlan: savedRow?.endPlan ?? endPlan,
      endActual: savedRow?.endActual ?? '',
    };
  });

  // Append any additional Source 2 subjects not covered by the 10 core subjects
  let extraCounter = OFFICIAL_10_SUBJECTS.length + 1;
  plan.subjectScores.forEach((extra) => {
    if (matchedScoreSet.has(extra)) return;
    const subId = `extra_${extraCounter}`;
    const savedRow = saved?.rows?.find((r) => r.subjectId === subId);
    const monthCells: Record<string, StudentPlanMonthlyCell> = {};
    months.forEach((m, mIdx) => {
      const savedCell = savedRow?.months?.[m.key];
      monthCells[m.key] = {
        plan:
          savedCell?.plan ??
          buildProgressiveMonthlyPlan(extra.grade, extra.targetGrade, mIdx, months.length),
        actual: savedCell?.actual ?? '',
      };
    });
    rows.push({
      subjectId: subId,
      labelKm: `${extraCounter}. ${extra.subject}`,
      maxScore: extra.maxScore,
      baseline: savedRow?.baseline ?? `${extra.rawScore}${extra.grade ? ` (${extra.grade})` : ''}`,
      baselineGrade: extra.grade,
      months: monthCells,
      endPlan: savedRow?.endPlan ?? extra.targetGrade,
      endActual: savedRow?.endActual ?? '',
    });
    extraCounter += 1;
  });

  const khmerScoreHit = findMatchingSubjectScore(OFFICIAL_10_SUBJECTS[0], plan.subjectScores);
  const mathScoreHit = findMatchingSubjectScore(OFFICIAL_10_SUBJECTS[1], plan.subjectScores);

  return {
    templateType,
    studentName: saved?.studentName ?? plan.studentName,
    studentId4: saved?.studentId4 ?? (plan.studentId4 || plan.studentId || ''),
    gender: saved?.gender ?? plan.gender,
    gradeClass: saved?.gradeClass ?? plan.gradeClass,
    familyStatus: saved?.familyStatus ?? familyStatusAuto,
    previousPrimarySchool: saved?.previousPrimarySchool ?? primarySchoolAuto,
    schoolName: saved?.schoolName ?? (schoolProfile?.schoolName || schoolTitle || ''),
    province: saved?.province ?? (schoolProfile?.province || ''),
    parentName: saved?.parentName ?? plan.guardianName,
    parentPhone: saved?.parentPhone ?? plan.guardianPhone,
    homeroomTeacherName: saved?.homeroomTeacherName ?? teacherNameAuto,
    homeroomTeacherPhone: saved?.homeroomTeacherPhone ?? teacherPhoneAuto,
    academicYear: saved?.academicYear ?? (schoolProfile?.academicYear || '២០២៥–២០២៦'),
    grade7KhmerDiag: buildDefaultGrade7KhmerDiag(saved?.grade7KhmerDiag, khmerScoreHit),
    grade7MathDiag: buildDefaultGrade7MathDiag(saved?.grade7MathDiag, mathScoreHit),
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

    <div class="date-row">
      <span>ថ្ងៃ .................. ខែ .................. ឆ្នាំ .................. ព.ស ២៥៦...</span>
      <span>.................. ថ្ងៃទី ........ ខែ .................. ឆ្នាំ ២០២...</span>
    </div>

    <div class="sig-grid">
      <div class="sig-box">
        <div class="sig-title">បានឃើញ និងឯកភាព</div>
        <div class="sig-sub">គ្រូទទួលបន្ទុកថ្នាក់</div>
        <div class="sig-space"></div>
      </div>
      <div class="sig-box">
        <div class="sig-title">ហត្ថលេខា ឬស្នាមមេដៃមាតាបិតា</div>
        <div class="sig-sub">ឬអ្នកអាណាព្យាបាលសិស្ស (ដើមឆ្នាំ)</div>
        <div class="sig-space"></div>
      </div>
      <div class="sig-box">
        <div class="sig-title">ហត្ថលេខា ឬស្នាមមេដៃមាតាបិតា</div>
        <div class="sig-sub">ឬអ្នកអាណាព្យាបាលសិស្ស (ចុងឆ្នាំ)</div>
        <div class="sig-space"></div>
      </div>
      <div class="sig-box">
        <div class="sig-title">ហត្ថលេខា / ឈ្មោះសិស្ស</div>
        <div class="sig-sub">${escapeHtml(form.studentName || '')}</div>
        <div class="sig-space"></div>
      </div>
    </div>

    <div class="chair-sig">
      <div>បានឃើញ និងឯកភាព</div>
      <div><strong>ប្រធាន គ.គ.ថ.</strong></div>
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
      color: #1e40af;
      background: #f8fbff;
    }
    .plan-table td.end-plan {
      font-weight: 700;
      color: #047857;
      background: #ecfdf5;
    }
    .date-row {
      display: flex;
      justify-content: space-between;
      font-size: 9px;
      margin: 6px 0 4px;
    }
    .sig-grid {
      display: grid;
      grid-template-columns: repeat(4, 1fr);
      gap: 10px;
      text-align: center;
      font-size: 9px;
    }
    .sig-title { font-weight: 700; }
    .sig-sub { color: #334155; font-size: 8.5px; }
    .sig-space { height: 28px; }
    .chair-sig {
      text-align: center;
      font-size: 9px;
      margin-top: 2px;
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
    pushFullRow(
      'បានឃើញ និងឯកភាព (គ្រូទទួលបន្ទុកថ្នាក់)    |    ហត្ថលេខាមាតាបិតា (ដើមឆ្នាំ)    |    ហត្ថលេខាមាតាបិតា (ចុងឆ្នាំ)    |    ហត្ថលេខា/ឈ្មោះសិស្ស    |    ប្រធាន គ.គ.ថ.'
    );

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
