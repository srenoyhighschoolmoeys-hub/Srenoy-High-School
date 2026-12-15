import React, { useEffect, useMemo, useState } from 'react';
import {
  Save,
  ExternalLink,
  CheckSquare,
  Square,
  FileBarChart2,
  RotateCcw,
  ArrowRight,
  Calculator,
  Calendar,
  FileText,
  ListChecks,
  BarChart3,
} from 'lucide-react';
import {
  BookEntryRow,
  GovernanceBookConfig,
  SchoolProfile,
  StudentRecord,
} from '../types/governance';
import {
  AppendixToolKind,
  AppendixToolSpec,
  buildLiveSummaryForAppendix,
  getAppendixToolsForBook,
} from '../data/appendixDefinitions';
import {
  exportKeyValueFormToAppendixExcel,
  exportOfficialAppendixPdf,
  exportTableToAppendixExcel,
  parseKeyValueFormFromExcelRows,
  parseTableFromExcelRows,
  readExcelFileRows,
} from '../services/appendixExportImport';
import { ExcelPdfToolbar } from './ExcelPdfToolbar';

interface AppendixWorkspaceProps {
  book: GovernanceBookConfig;
  entries: BookEntryRow[];
  students: StudentRecord[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  tabExists: boolean;
  selectedAppendixId: string | null;
  onSelectAppendix: (id: string) => void;
  onAddEntry: (book: GovernanceBookConfig, values: Record<string, string>) => void;
  onOpenPart3: () => void;
}

const WEEK_DAYS = ['ចន្ទ', 'អង្គារ', 'ពុធ', 'ព្រហស្បតិ៍', 'សុក្រ', 'សៅរ៍', 'អាទិត្យ'];

const TIME_SLOTS: Array<{ id: string; period: string; label: string }> = [
  { id: 'm1', period: 'ព្រឹក', label: '០៥:០០ – ០៧:០០' },
  { id: 'm2', period: 'ព្រឹក', label: '០៧:០០ – ១១:០០' },
  { id: 'a1', period: 'រសៀល', label: '១១:០០ – ០១:០០' },
  { id: 'a2', period: 'រសៀល', label: '០១:០០ – ០៥:០០' },
  { id: 'e1', period: 'យប់', label: '០៥:០០ – ០៧:០០' },
  { id: 'e2', period: 'យប់', label: '០៧:០០ – ០៩:០០' },
];

const ACTIVITY_CODE_OPTIONS = [
  { value: '', label: '—' },
  { value: '១', label: '១ - ស្វ័យសិក្សា App/សន្លឹកកិច្ចការ' },
  { value: '២', label: '២ - រៀនជាមួយគ្រូនៅសាលា' },
  { value: '៣', label: '៣ - ក្លឹបសិក្សានៅសាលា' },
  { value: '៤', label: '៤ - ក្លឹបសិក្សានៅផ្ទះ' },
  { value: '៥', label: '៥ - គម្រោង៖ ប្រធានបទ/សំណើ' },
  { value: '៦', label: '៦ - គម្រោង៖ ទិន្នន័យកុំព្យូទ័រ/ទូរស័ព្ទ' },
  { value: '៧', label: '៧ - គម្រោង៖ បណ្ណាល័យ/សម្ភាសន៍' },
  { value: '៨', label: '៨ - គម្រោង៖ ផលិតផល/កសិដ្ឋាន' },
  { value: '៩', label: '៩ - ជួយផ្ទះ៖ សម្អាតផ្ទះ' },
  { value: '១០', label: '១០ - ជួយផ្ទះ៖ ដាំបាយ/មើលប្អូន' },
  { value: '១១', label: '១១ - ជួយផ្ទះ៖ ដងទឹក/បោកគក់' },
  { value: '១២', label: '១២ - ជួយផ្ទះ៖ លក់ដូរ/ដាំដុះ/ចំណូល' },
];

function detectEducationLevel(gradeClass: string): string {
  const normalized = gradeClass.replace(/[០-៩]/g, (d) =>
    String('០១២៣៤៥៦៧៨៩'.indexOf(d))
  );
  if (/10|11|12/.test(normalized)) {
    return 'មធ្យមសិក្សាទុតិយភូមិ (ទី១០-១២)';
  }
  return 'មធ្យមសិក្សាបឋមភូមិ (ទី៧-៩)';
}

function getKindMeta(kind: AppendixToolKind): { label: string; icon: React.ComponentType<{ className?: string }> } {
  switch (kind) {
    case 'schedule-matrix':
      return { label: 'តារាងកាលវិភាគ', icon: Calendar };
    case 'model-school-calc':
      return { label: 'គណនាពិន្ទុ ៥ ស្តង់ដា', icon: Calculator };
    case 'abc-analyzer':
      return { label: 'វិភាគនិទ្ទេស A–F', icon: Calculator };
    case 'roster-checklist':
      return { label: 'បញ្ជីផ្ទៀងផ្ទាត់ / សមាសភាព', icon: ListChecks };
    case 'live-summary':
      return { label: 'បូកសរុបស្វ័យប្រវត្តិ', icon: BarChart3 };
    case 'part3-redirect':
      return { label: 'របាយការណ៍ផ្នែកទី៣', icon: FileBarChart2 };
    default:
      return { label: 'ទម្រង់ផ្លូវការ', icon: FileText };
  }
}

function buildInitialFormValues(tool: AppendixToolSpec): Record<string, string> {
  const today = new Date().toISOString().slice(0, 10);
  const initial: Record<string, string> = {};
  (tool.fields || []).forEach((f) => {
    if (f.defaultValue !== undefined) {
      initial[f.key] = f.defaultValue;
    } else if (f.type === 'date') {
      initial[f.key] = today;
    } else if (f.type === 'select' && f.options && f.options.length > 0) {
      initial[f.key] = f.options[0];
    } else {
      initial[f.key] = '';
    }
  });
  return initial;
}

function buildInitialRosterNotes(tool: AppendixToolSpec): Record<string, string> {
  const notes: Record<string, string> = {};
  (tool.rosterItems || []).forEach((item) => {
    notes[item.code] = item.defaultRoleOrDetail || '';
  });
  return notes;
}

export const AppendixWorkspace: React.FC<AppendixWorkspaceProps> = ({
  book,
  entries,
  students,
  schoolTitle,
  schoolProfile,
  tabExists,
  selectedAppendixId,
  onSelectAppendix,
  onAddEntry,
  onOpenPart3,
}) => {
  const tools = useMemo(() => getAppendixToolsForBook(book.id), [book.id]);

  const activeTool = useMemo(() => {
    if (tools.length === 0) return null;
    return tools.find((t) => t.id === selectedAppendixId) || tools[0];
  }, [tools, selectedAppendixId]);

  const activeStudents = useMemo(
    () => students.filter((s) => s.status === 'កំពុងសិក្សា'),
    [students]
  );

  // Generic Form + Roster state
  const [formValues, setFormValues] = useState<Record<string, string>>({});
  const [rosterChecked, setRosterChecked] = useState<Record<string, boolean>>({});
  const [rosterNotes, setRosterNotes] = useState<Record<string, string>>({});
  const [selectedStudentId, setSelectedStudentId] = useState('');

  // Specialized: Teacher Book 1 Schedule Matrix (Appendix 1.1)
  const [schedStudentName, setSchedStudentName] = useState('');
  const [schedGender, setSchedGender] = useState<'ប្រុស' | 'ស្រី'>('ប្រុស');
  const [schedGradeClass, setSchedGradeClass] = useState('');
  const [schedHomeroomTeacher, setSchedHomeroomTeacher] = useState('');
  const [schedPathway, setSchedPathway] = useState('គន្លងវិទ្យាសាស្ត្រ');
  const [schedParentSigned, setSchedParentSigned] = useState('មាន (✓)');
  const [schedCctSigned, setSchedCctSigned] = useState('មាន (✓)');
  const [scheduleGrid, setScheduleGrid] = useState<Record<string, string>>({});

  // Specialized: Principal Book 2 Model School 5-Standard Calculator (Appendix 1.3)
  const [schoolLevel, setSchoolLevel] = useState<'secondary' | 'primary'>('secondary');
  const [evalPeriod, setEvalPeriod] = useState('ត្រីមាសទី២');
  const [stdScores, setStdScores] = useState<Record<string, string>>({
    s1: '',
    s2: '',
    s3: '',
    s4: '',
    s5: '',
  });

  // Specialized: Principal Book 1 A–F Grade Analyzer (Table 2.1–2.3)
  const [abcDate, setAbcDate] = useState(() => new Date().toISOString().slice(0, 10));
  const [abcCycle, setAbcCycle] = useState('តេស្តប្រចាំខែ');
  const [abcMonth, setAbcMonth] = useState('ខែទី១');
  const [abcClass, setAbcClass] = useState('');
  const [abcSubject, setAbcSubject] = useState('គណិតវិទ្យា');
  const [abcMode, setAbcMode] = useState('លើក្រដាស');
  const [gradeCounts, setGradeCounts] = useState<Record<'A' | 'B' | 'C' | 'D' | 'E' | 'F', string>>({
    A: '',
    B: '',
    C: '',
    D: '',
    E: '',
    F: '',
  });
  const [abcRemedialNote, setAbcRemedialNote] = useState('');

  // Re-initialize form & checklist cleanly whenever activeTool changes
  useEffect(() => {
    if (!activeTool) return;
    setFormValues(buildInitialFormValues(activeTool));
    setRosterChecked({});
    setRosterNotes(buildInitialRosterNotes(activeTool));
    setSelectedStudentId('');
  }, [activeTool?.id]);

  // Model School Calculator totals
  const modelSchoolStandards = useMemo(
    () => [
      {
        key: 's1',
        code: 'ស្តង់ដាទី ១',
        label: 'លទ្ធផលសិក្សារបស់សិស្ស',
        indicators: schoolLevel === 'secondary' ? '២១ សូចនាករ' : '២០ សូចនាករ',
        max: schoolLevel === 'secondary' ? 105 : 100,
      },
      {
        key: 's2',
        code: 'ស្តង់ដាទី ២',
        label: 'ដំណើរការបង្រៀន និងរៀន',
        indicators: '២៩ សូចនាករ',
        max: 145,
      },
      {
        key: 's3',
        code: 'ស្តង់ដាទី ៣',
        label: 'ការចូលរួមរបស់សហគមន៍',
        indicators: '៦ សូចនាករ',
        max: 30,
      },
      {
        key: 's4',
        code: 'ស្តង់ដាទី ៤',
        label: 'ដំណើរការប្រតិបត្តិការ និងរដ្ឋបាលសាលារៀន',
        indicators: '២៣ សូចនាករ',
        max: 115,
      },
      {
        key: 's5',
        code: 'ស្តង់ដាទី ៥',
        label: 'គណនេយ្យភាពរបស់សាលារៀន',
        indicators: '៤ សូចនាករ',
        max: 20,
      },
    ],
    [schoolLevel]
  );

  const modelSchoolTotals = useMemo(() => {
    const maxTotal = schoolLevel === 'secondary' ? 415 : 410;
    const passThreshold = schoolLevel === 'secondary' ? 249 : 246;
    const total = modelSchoolStandards.reduce((sum, st) => {
      const n = Number(stdScores[st.key] || 0);
      if (!Number.isFinite(n) || n < 0) return sum;
      return sum + Math.min(n, st.max);
    }, 0);
    const percent = maxTotal > 0 ? Math.round((total / maxTotal) * 1000) / 10 : 0;
    const hasAnyInput = Object.values(stdScores).some((v) => v.trim() !== '');
    return {
      total,
      maxTotal,
      passThreshold,
      percent,
      passed: total >= passThreshold,
      hasAnyInput,
    };
  }, [modelSchoolStandards, schoolLevel, stdScores]);

  // A-F Grade Analyzer totals
  const abcStats = useMemo(() => {
    const num = (k: 'A' | 'B' | 'C' | 'D' | 'E' | 'F') => {
      const v = Number(gradeCounts[k] || 0);
      return Number.isFinite(v) && v >= 0 ? Math.floor(v) : 0;
    };
    const a = num('A');
    const b = num('B');
    const c = num('C');
    const d = num('D');
    const e = num('E');
    const f = num('F');
    const abc = a + b + c;
    const def = d + e + f;
    const total = abc + def;
    const abcPct = total > 0 ? Math.round((abc / total) * 1000) / 10 : 0;
    const defPct = total > 0 ? Math.round((def / total) * 1000) / 10 : 0;
    return { a, b, c, d, e, f, abc, def, total, abcPct, defPct };
  }, [gradeCounts]);

  // Live summary computation
  const liveSummary = useMemo(() => {
    if (!activeTool || activeTool.kind !== 'live-summary') return null;
    return buildLiveSummaryForAppendix(activeTool.id, entries);
  }, [activeTool, entries]);

  if (!activeTool) {
    return (
      <div className="py-10 text-center text-sm text-slate-500">
        មិនមានឧបសម្ព័ន្ធសម្រាប់សៀវភៅនេះទេ។
      </div>
    );
  }

  const displaySchoolName = schoolProfile?.schoolName || schoolTitle || 'សាលារៀន';

  // Generic student picker auto-fill
  const handlePickStudentForForm = (studentId: string) => {
    setSelectedStudentId(studentId);
    const match = activeStudents.find((s) => s.studentId === studentId);
    if (!match) return;

    if (activeTool.kind === 'schedule-matrix') {
      setSchedStudentName(match.fullName);
      setSchedGender(match.gender);
      setSchedGradeClass(match.gradeClass);
      return;
    }

    const fieldKeys = new Set((activeTool.fields || []).map((f) => f.key));
    setFormValues((prev) => {
      const next = { ...prev };
      if (fieldKeys.has('studentName')) next.studentName = match.fullName;
      if (fieldKeys.has('studentOrGroup')) next.studentOrGroup = match.fullName;
      if (fieldKeys.has('gender')) next.gender = match.gender;
      if (fieldKeys.has('gradeClass')) next.gradeClass = match.gradeClass;
      if (fieldKeys.has('educationLevel')) {
        next.educationLevel = detectEducationLevel(match.gradeClass);
      }
      return next;
    });
  };

  // Required fields validation for form-builder & roster-checklist
  const missingRequiredField = (activeTool.fields || []).some(
    (f) => f.required && !(formValues[f.key] || '').trim()
  );

  const handleSaveGenericToSheet = () => {
    if (!activeTool.mapToSheetRow || !tabExists || missingRequiredField) return;
    const mappedRow = activeTool.mapToSheetRow(
      formValues,
      rosterChecked,
      rosterNotes,
      book
    );
    onAddEntry(book, mappedRow);
  };

  const handleSaveScheduleToSheet = () => {
    if (!tabExists || !schedStudentName.trim() || !schedGradeClass.trim()) return;
    const filledSlotsCount = Object.values(scheduleGrid).filter(Boolean).length;
    onAddEntry(book, {
      date: new Date().toISOString().slice(0, 10),
      monthPeriod: 'ខែទី១',
      studentName: schedStudentName.trim(),
      gender: schedGender,
      gradeClass: schedGradeClass.trim(),
      hasSchedule: 'មាន (✓)',
      parentSigned: schedParentSigned,
      cctSigned: schedCctSigned,
      educationPathway: schedPathway,
      monthlyStatus: 'អនុវត្តបានល្អ',
      homeroomTeacher: schedHomeroomTeacher.trim(),
      note:
        filledSlotsCount > 0
          ? `[ឧបសម្ព័ន្ធ ១.១] បានបំពេញកាលវិភាគពេញមួយថ្ងៃចំនួន ${filledSlotsCount} វេន`
          : '[ឧបសម្ព័ន្ធ ១.១] បានរៀបចំកាលវិភាគរៀនសូត្រពេញមួយថ្ងៃ',
    });
  };

  const handleSaveModelSchoolToSheet = () => {
    if (!tabExists || !modelSchoolTotals.hasAnyInput) return;
    const detailSummary = modelSchoolStandards
      .map((st) => `${st.code}: ${Number(stdScores[st.key] || 0)}/${st.max}`)
      .join(' · ');
    onAddEntry(book, {
      date: new Date().toISOString().slice(0, 10),
      monthPeriod: evalPeriod,
      planLevel: 'ស្វ័យវាយតម្លៃស្តង់ដាសាលាគំរូ ៥ ស្តង់ដា',
      targetUnit: displaySchoolName,
      targetArea: 'សរុបស្តង់ដាសាលាគំរូទាំង ៥ ស្តង់ដា',
      completionStatus: 'មានគ្រប់លក្ខខណ្ឌ (✓)',
      monthlyReview: 'បានពិនិត្យ (✓)',
      evidenceReady: 'មាន (✓)',
      scoreOrCount: String(modelSchoolTotals.total),
      note: `[ឧបសម្ព័ន្ធ ១.៣] ${
        schoolLevel === 'secondary' ? 'កម្រិតមធ្យមសិក្សា' : 'កម្រិតបឋមសិក្សា'
      } — ពិន្ទុសរុប ${modelSchoolTotals.total}/${modelSchoolTotals.maxTotal} (${
        modelSchoolTotals.percent
      }% · ${
        modelSchoolTotals.passed ? 'ជាប់ស្តង់ដាសាលាគំរូ ≥៦០%' : 'មិនទាន់ដល់កម្រិត ៦០%'
      }) | ${detailSummary}`,
    });
  };

  const handleSaveAbcToSheet = () => {
    if (!tabExists || !abcClass.trim() || abcStats.total === 0) return;
    const breakdown = `A:${abcStats.a}, B:${abcStats.b}, C:${abcStats.c}, D:${abcStats.d}, E:${abcStats.e}, F:${abcStats.f} (${abcStats.abcPct}% ABC)`;
    onAddEntry(book, {
      date: abcDate,
      testCycle: abcCycle,
      monthPeriod: abcMonth,
      gradeClass: abcClass.trim(),
      subject: abcSubject,
      testMode: abcMode,
      totalTested: String(abcStats.total),
      countABC: String(abcStats.abc),
      countDEF: String(abcStats.def),
      publishedPublicly: 'បានផ្សព្វផ្សាយ (✓)',
      remediationAction: abcRemedialNote.trim()
        ? `[តារាង ២.១–២.៣] ${abcRemedialNote.trim()} | ${breakdown}`
        : `[តារាង ២.១–២.៣] ${breakdown}`,
    });
  };

  const rosterItems = activeTool.rosterItems || [];
  const checkedCount = rosterItems.filter((item) => Boolean(rosterChecked[item.code])).length;

  const canSaveToSheet =
    tabExists &&
    ((activeTool.kind === 'form-builder' || activeTool.kind === 'roster-checklist') &&
      Boolean(activeTool.mapToSheetRow) &&
      !missingRequiredField) ||
    (activeTool.kind === 'schedule-matrix' &&
      tabExists &&
      Boolean(schedStudentName.trim()) &&
      Boolean(schedGradeClass.trim())) ||
    (activeTool.kind === 'model-school-calc' && tabExists && modelSchoolTotals.hasAnyInput) ||
    (activeTool.kind === 'abc-analyzer' &&
      tabExists &&
      Boolean(abcClass.trim()) &&
      abcStats.total > 0);

  const handlePrimarySave = () => {
    if (activeTool.kind === 'schedule-matrix') {
      handleSaveScheduleToSheet();
    } else if (activeTool.kind === 'model-school-calc') {
      handleSaveModelSchoolToSheet();
    } else if (activeTool.kind === 'abc-analyzer') {
      handleSaveAbcToSheet();
    } else {
      handleSaveGenericToSheet();
    }
  };

  const handleResetActive = () => {
    if (activeTool.kind === 'schedule-matrix') {
      setSelectedStudentId('');
      setSchedStudentName('');
      setSchedGradeClass('');
      setSchedHomeroomTeacher('');
      setScheduleGrid({});
    } else if (activeTool.kind === 'model-school-calc') {
      setStdScores({ s1: '', s2: '', s3: '', s4: '', s5: '' });
    } else if (activeTool.kind === 'abc-analyzer') {
      setAbcClass('');
      setGradeCounts({ A: '', B: '', C: '', D: '', E: '', F: '' });
      setAbcRemedialNote('');
    } else {
      setFormValues(buildInitialFormValues(activeTool));
      setRosterChecked({});
      setRosterNotes(buildInitialRosterNotes(activeTool));
      setSelectedStudentId('');
    }
  };

  const showSaveButton =
    activeTool.kind !== 'live-summary' &&
    activeTool.kind !== 'part3-redirect' &&
    (activeTool.kind === 'schedule-matrix' ||
      activeTool.kind === 'model-school-calc' ||
      activeTool.kind === 'abc-analyzer' ||
      Boolean(activeTool.mapToSheetRow));

  const todayStamp = new Date().toISOString().slice(0, 10);
  const safeBaseName = `${book.code}_${activeTool.code}_${todayStamp}`;

  // ==================== APPENDIX EXCEL EXPORT ====================
  const handleExportAppendixExcel = () => {
    const titleKm = activeTool.formalDocHeader || activeTool.titleKm;
    const sigs = activeTool.signatories;

    if (activeTool.kind === 'schedule-matrix') {
      exportTableToAppendixExcel({
        filename: safeBaseName,
        sheetName: activeTool.code,
        appendixCode: activeTool.code,
        titleKm,
        subtitleKm: activeTool.subtitleKm,
        schoolTitle: displaySchoolName,
        schoolProfile,
        metaRows: [
          { label: 'ឈ្មោះសិស្ស', value: schedStudentName },
          { label: 'ភេទ', value: schedGender },
          { label: 'ថ្នាក់', value: schedGradeClass },
          { label: 'គ្រូបន្ទុកថ្នាក់', value: schedHomeroomTeacher },
          { label: 'គន្លងអប់រំ', value: schedPathway },
          { label: 'ហត្ថលេខាអាណាព្យាបាល', value: schedParentSigned },
          { label: 'ហត្ថលេខា គគថ', value: schedCctSigned },
        ],
        columns: [
          { key: 'period', label: 'វេន', width: 10 },
          { key: 'time', label: 'ម៉ោងសិក្សា', width: 18 },
          ...WEEK_DAYS.map((day, idx) => ({ key: `d${idx}`, label: day, width: 16 })),
        ],
        rows: TIME_SLOTS.map((slot) => {
          const row: Record<string, string> = { period: slot.period, time: slot.label };
          WEEK_DAYS.forEach((_, dIdx) => {
            const code = scheduleGrid[`${slot.id}-${dIdx}`] || '';
            const opt = ACTIVITY_CODE_OPTIONS.find((o) => o.value === code);
            row[`d${dIdx}`] = code ? opt?.label || code : '';
          });
          return row;
        }),
        signatureRoles: sigs,
      });
      return;
    }

    if (activeTool.kind === 'model-school-calc') {
      exportTableToAppendixExcel({
        filename: safeBaseName,
        sheetName: activeTool.code,
        appendixCode: activeTool.code,
        titleKm,
        subtitleKm: activeTool.subtitleKm,
        schoolTitle: displaySchoolName,
        schoolProfile,
        metaRows: [
          {
            label: 'កម្រិតសាលារៀន',
            value: schoolLevel === 'secondary' ? 'មធ្យមសិក្សា (៤១៥ ពិន្ទុ)' : 'បឋមសិក្សា (៤១០ ពិន្ទុ)',
          },
          { label: 'ដំណាក់កាលវាយតម្លៃ', value: evalPeriod },
          {
            label: 'លទ្ធផលសរុប',
            value: `${modelSchoolTotals.total} / ${modelSchoolTotals.maxTotal} (${modelSchoolTotals.percent}%) — ${
              modelSchoolTotals.passed ? 'ជាប់ស្តង់ដាសាលាគំរូ (≥៦០%)' : 'មិនទាន់ដល់កម្រិត ៦០%'
            }`,
          },
        ],
        columns: [
          { key: 'code', label: 'ស្តង់ដា', width: 14 },
          { key: 'label', label: 'បរិយាយស្តង់ដាសាលាគំរូ', width: 38 },
          { key: 'indicators', label: 'ចំនួនសូចនាករ', width: 16 },
          { key: 'max', label: 'ពិន្ទុអតិបរមា', width: 16 },
          { key: 'score', label: 'ពិន្ទុទទួលបាន', width: 16 },
        ],
        rows: modelSchoolStandards.map((st) => ({
          code: st.code,
          label: st.label,
          indicators: st.indicators,
          max: st.max,
          score: stdScores[st.key] || '',
        })),
        footerSummaryRows: [
          [
            'សរុប',
            modelSchoolTotals.passed ? 'ជាប់ស្តង់ដាសាលាគំរូ (≥៦០%)' : 'មិនទាន់ដល់កម្រិត ៦០%',
            '',
            modelSchoolTotals.maxTotal,
            `${modelSchoolTotals.total} (${modelSchoolTotals.percent}%)`,
          ],
        ],
        signatureRoles: sigs,
      });
      return;
    }

    if (activeTool.kind === 'abc-analyzer') {
      const gradeMeta: Array<{ g: 'A' | 'B' | 'C' | 'D' | 'E' | 'F'; desc: string; group: string }> = [
        { g: 'A', desc: 'ល្អប្រសើរ (៩០% – ១០០%)', group: 'ABC (ជាប់ស្តង់ដា)' },
        { g: 'B', desc: 'ល្អណាស់ (៨០% – ៨៩%)', group: 'ABC (ជាប់ស្តង់ដា)' },
        { g: 'C', desc: 'ល្អ (៧១% – ៧៩%)', group: 'ABC (ជាប់ស្តង់ដា)' },
        { g: 'D', desc: 'ល្អបង្គួរ (៦១% – ៧០%)', group: 'DEF (ត្រូវបំប៉ន)' },
        { g: 'E', desc: 'មធ្យម (៥១% – ៦០%)', group: 'DEF (ត្រូវបំប៉ន)' },
        { g: 'F', desc: 'ខ្សោយ (< ៥១%)', group: 'DEF (ត្រូវបំប៉ន)' },
      ];
      exportTableToAppendixExcel({
        filename: safeBaseName,
        sheetName: activeTool.code,
        appendixCode: activeTool.code,
        titleKm,
        subtitleKm: activeTool.subtitleKm,
        schoolTitle: displaySchoolName,
        schoolProfile,
        metaRows: [
          { label: 'កាលបរិច្ឆេទ', value: abcDate },
          { label: 'វដ្តតេស្ត', value: abcCycle },
          { label: 'ខែ/ត្រីមាស', value: abcMonth },
          { label: 'ថ្នាក់', value: abcClass },
          { label: 'មុខវិជ្ជា', value: abcSubject },
          { label: 'ទម្រង់តេស្ត', value: abcMode },
          { label: 'ផែនការបំប៉ន', value: abcRemedialNote },
        ],
        columns: [
          { key: 'grade', label: 'និទ្ទេស', width: 12 },
          { key: 'desc', label: 'កម្រិតពិន្ទុតាមក្រសួង', width: 28 },
          { key: 'group', label: 'ក្រុម', width: 20 },
          { key: 'count', label: 'ចំនួនសិស្ស', width: 16 },
          { key: 'pct', label: 'ភាគរយ (%)', width: 16 },
        ],
        rows: gradeMeta.map((item) => {
          const cnt = Number(gradeCounts[item.g] || 0);
          const pct = abcStats.total > 0 ? `${Math.round((cnt / abcStats.total) * 1000) / 10}%` : '0%';
          return {
            grade: item.g,
            desc: item.desc,
            group: item.group,
            count: gradeCounts[item.g] || '0',
            pct,
          };
        }),
        footerSummaryRows: [
          ['ABC', 'ជាប់ស្តង់ដាសរុប', 'A+B+C', abcStats.abc, `${abcStats.abcPct}%`],
          ['DEF', 'ត្រូវបំប៉នសរុប', 'D+E+F', abcStats.def, `${abcStats.defPct}%`],
          ['សរុប', 'សិស្សប្រឡងសរុប', 'A–F', abcStats.total, '100%'],
        ],
        signatureRoles: sigs,
      });
      return;
    }

    if (activeTool.kind === 'roster-checklist') {
      exportTableToAppendixExcel({
        filename: safeBaseName,
        sheetName: activeTool.code,
        appendixCode: activeTool.code,
        titleKm,
        subtitleKm: activeTool.subtitleKm,
        schoolTitle: displaySchoolName,
        schoolProfile,
        metaRows: (activeTool.fields || []).map((f) => ({
          label: f.labelKm,
          value: formValues[f.key] || '',
        })),
        columns: [
          { key: 'code', label: 'លេខកូដ', width: 12 },
          { key: 'label', label: 'ចំណុចផ្ទៀងផ្ទាត់ / តួនាទី', width: 42 },
          { key: 'checked', label: 'ស្ថានភាព (✓/☐)', width: 16 },
          { key: 'note', label: 'ឈ្មោះ / កំណត់សម្គាល់បំពេញ', width: 38 },
        ],
        rows: rosterItems.map((item) => ({
          code: item.code,
          label: item.labelKm,
          checked: rosterChecked[item.code] ? '✓' : '☐',
          note: rosterNotes[item.code] || '',
        })),
        signatureRoles: sigs,
      });
      return;
    }

    if (activeTool.kind === 'live-summary' && liveSummary) {
      exportTableToAppendixExcel({
        filename: safeBaseName,
        sheetName: activeTool.code,
        appendixCode: activeTool.code,
        titleKm,
        subtitleKm: activeTool.subtitleKm,
        schoolTitle: displaySchoolName,
        schoolProfile,
        metaRows: liveSummary.kpis.map((k) => ({ label: k.label, value: k.value })),
        columns: liveSummary.headers.map((c, idx) => ({ key: `c${idx}`, label: c })),
        rows: liveSummary.rows.map((r) => {
          const obj: Record<string, string | number> = {};
          r.forEach((cell, idx) => {
            obj[`c${idx}`] = cell;
          });
          return obj;
        }),
        signatureRoles: sigs,
      });
      return;
    }

    // Default: form-builder
    exportKeyValueFormToAppendixExcel({
      filename: safeBaseName,
      appendixCode: activeTool.code,
      titleKm,
      subtitleKm: activeTool.subtitleKm,
      schoolTitle: displaySchoolName,
      schoolProfile,
      fields: (activeTool.fields || []).map((f) => ({
        key: f.key,
        label: f.labelKm,
        value: formValues[f.key] || '',
      })),
      signatureRoles: sigs,
    });
  };

  // ==================== APPENDIX EXCEL IMPORT ====================
  const handleImportAppendixExcel = async (file: File): Promise<string> => {
    const { allRows } = await readExcelFileRows(file);
    if (allRows.length === 0) {
      throw new Error('ឯកសារ Excel ទំនេរ មិនមានទិន្នន័យទេ។');
    }

    if (activeTool.kind === 'schedule-matrix') {
      const metaFields = parseKeyValueFormFromExcelRows(allRows, [
        { key: 'studentName', label: 'ឈ្មោះសិស្ស' },
        { key: 'gender', label: 'ភេទ' },
        { key: 'gradeClass', label: 'ថ្នាក់' },
        { key: 'homeroom', label: 'គ្រូបន្ទុកថ្នាក់' },
        { key: 'pathway', label: 'គន្លងអប់រំ' },
        { key: 'parentSigned', label: 'ហត្ថលេខាអាណាព្យាបាល' },
        { key: 'cctSigned', label: 'ហត្ថលេខា គគថ' },
      ]);
      if (metaFields.studentName) setSchedStudentName(metaFields.studentName);
      if (metaFields.gender) setSchedGender(metaFields.gender.includes('ស្រី') ? 'ស្រី' : 'ប្រុស');
      if (metaFields.gradeClass) setSchedGradeClass(metaFields.gradeClass);
      if (metaFields.homeroom) setSchedHomeroomTeacher(metaFields.homeroom);
      if (metaFields.pathway) setSchedPathway(metaFields.pathway);
      if (metaFields.parentSigned) setSchedParentSigned(metaFields.parentSigned);
      if (metaFields.cctSigned) setSchedCctSigned(metaFields.cctSigned);

      const cols = [
        { key: 'period', label: 'វេន' },
        { key: 'time', label: 'ម៉ោងសិក្សា' },
        ...WEEK_DAYS.map((day, idx) => ({ key: `d${idx}`, label: day })),
      ];
      const parsed = parseTableFromExcelRows(allRows, cols);
      const nextGrid: Record<string, string> = {};
      let loadedSlots = 0;
      parsed.slice(0, TIME_SLOTS.length).forEach((row, sIdx) => {
        const slotId = TIME_SLOTS[sIdx]?.id;
        if (!slotId) return;
        WEEK_DAYS.forEach((_, dIdx) => {
          const rawCell = (row[`d${dIdx}`] || '').trim();
          if (!rawCell) return;
          const codeMatch = rawCell.match(/^([០-៩0-9]+)/);
          if (codeMatch) {
            const khCode = codeMatch[1].replace(/[0-9]/g, (d) => '០១២៣៤៥៦៧៨៩'[Number(d)]);
            nextGrid[`${slotId}-${dIdx}`] = khCode;
            loadedSlots += 1;
          }
        });
      });
      setScheduleGrid(nextGrid);
      return `បាននាំចូលកាលវិភាគ (${loadedSlots} វេន) ពី Excel ដោយជោគជ័យ`;
    }

    if (activeTool.kind === 'model-school-calc') {
      const parsed = parseTableFromExcelRows(allRows, [
        { key: 'code', label: 'ស្តង់ដា', hints: ['code'] },
        { key: 'score', label: 'ពិន្ទុទទួលបាន', hints: ['score', 'ពិន្ទុ'] },
      ]);
      const nextScores = { ...stdScores };
      let filled = 0;
      parsed.forEach((row, idx) => {
        const key = modelSchoolStandards[idx]?.key;
        if (!key) return;
        const num = row.score.replace(/[០-៩]/g, (d) => String('០១២៣៤៥៦៧៨៩'.indexOf(d))).replace(/[^\d.]/g, '');
        if (num) {
          nextScores[key] = num;
          filled += 1;
        }
      });
      setStdScores(nextScores);
      return `បាននាំចូលពិន្ទុ ${filled} ស្តង់ដាពី Excel`;
    }

    if (activeTool.kind === 'abc-analyzer') {
      const metaFields = parseKeyValueFormFromExcelRows(allRows, [
        { key: 'date', label: 'កាលបរិច្ឆេទ' },
        { key: 'cycle', label: 'វដ្តតេស្ត' },
        { key: 'month', label: 'ខែ/ត្រីមាស' },
        { key: 'gradeClass', label: 'ថ្នាក់' },
        { key: 'subject', label: 'មុខវិជ្ជា' },
        { key: 'remedial', label: 'ផែនការបំប៉ន' },
      ]);
      if (metaFields.date) setAbcDate(metaFields.date);
      if (metaFields.cycle) setAbcCycle(metaFields.cycle);
      if (metaFields.month) setAbcMonth(metaFields.month);
      if (metaFields.gradeClass) setAbcClass(metaFields.gradeClass);
      if (metaFields.subject) setAbcSubject(metaFields.subject);
      if (metaFields.remedial) setAbcRemedialNote(metaFields.remedial);

      const summaryRows = parseTableFromExcelRows(allRows, [
        { key: 'grade', label: 'និទ្ទេស', hints: ['grade'] },
        { key: 'count', label: 'ចំនួនសិស្ស', hints: ['count', 'សរុប'] },
      ]);
      const counts: Record<'A' | 'B' | 'C' | 'D' | 'E' | 'F', number> = {
        A: 0,
        B: 0,
        C: 0,
        D: 0,
        E: 0,
        F: 0,
      };
      let matchedSummary = false;
      summaryRows.forEach((r) => {
        const g = r.grade.trim().toUpperCase();
        if (g === 'A' || g === 'B' || g === 'C' || g === 'D' || g === 'E' || g === 'F') {
          const n = Number(r.count.replace(/[^\d]/g, ''));
          if (Number.isFinite(n)) {
            counts[g] = n;
            matchedSummary = true;
          }
        }
      });

      if (!matchedSummary) {
        // Auto-tally from a student-by-student score/grade Excel sheet
        const stuRows = parseTableFromExcelRows(allRows, [
          { key: 'score', label: 'ពិន្ទុ', hints: ['មធ្យមភាគ', 'score', 'avg'] },
          { key: 'grade', label: 'និទ្ទេស', hints: ['grade'] },
        ]);
        stuRows.forEach((r) => {
          const g = r.grade.trim().toUpperCase();
          if (g === 'A' || g === 'B' || g === 'C' || g === 'D' || g === 'E' || g === 'F') {
            counts[g] += 1;
            return;
          }
          const numStr = r.score.replace(/[០-៩]/g, (d) => String('០១២៣៤៥៦៧៨៩'.indexOf(d))).replace(/[^\d.]/g, '');
          if (!numStr) return;
          const n = Number(numStr);
          if (!Number.isFinite(n)) return;
          if (n >= 90) counts.A += 1;
          else if (n >= 80) counts.B += 1;
          else if (n >= 71) counts.C += 1;
          else if (n >= 61) counts.D += 1;
          else if (n >= 51) counts.E += 1;
          else counts.F += 1;
        });
      }

      setGradeCounts({
        A: String(counts.A),
        B: String(counts.B),
        C: String(counts.C),
        D: String(counts.D),
        E: String(counts.E),
        F: String(counts.F),
      });
      const totalImported = counts.A + counts.B + counts.C + counts.D + counts.E + counts.F;
      return `បាននាំចូល និងគណនានិទ្ទេស A–F (${totalImported} នាក់) ពី Excel`;
    }

    if (activeTool.kind === 'roster-checklist') {
      const headerFields = parseKeyValueFormFromExcelRows(
        allRows,
        (activeTool.fields || []).map((f) => ({ key: f.key, label: f.labelKm }))
      );
      if (Object.keys(headerFields).length > 0) {
        setFormValues((prev) => ({ ...prev, ...headerFields }));
      }
      const parsed = parseTableFromExcelRows(allRows, [
        { key: 'code', label: 'លេខកូដ', hints: ['ល.រ', 'code'] },
        { key: 'label', label: 'ចំណុចផ្ទៀងផ្ទាត់ / តួនាទី', hints: ['បរិយាយ', 'តួនាទី'] },
        { key: 'checked', label: 'ស្ថានភាព (✓/☐)', hints: ['ស្ថានភាព', 'check'] },
        { key: 'note', label: 'ឈ្មោះ / កំណត់សម្គាល់បំពេញ', hints: ['ឈ្មោះ', 'កំណត់សម្គាល់'] },
      ]);
      const nextChecked: Record<string, boolean> = { ...rosterChecked };
      const nextNotes: Record<string, string> = { ...rosterNotes };
      let updated = 0;
      parsed.forEach((row, idx) => {
        const target =
          rosterItems.find((it) => it.code === row.code || it.labelKm === row.label) ||
          rosterItems[idx];
        if (!target) return;
        const cVal = row.checked.toLowerCase();
        nextChecked[target.code] =
          cVal.includes('✓') || cVal === 'yes' || cVal === 'true' || cVal === '1' || cVal.includes('មាន');
        if (row.note) nextNotes[target.code] = row.note;
        updated += 1;
      });
      setRosterChecked(nextChecked);
      setRosterNotes(nextNotes);
      return `បាននាំចូលបញ្ជីផ្ទៀងផ្ទាត់ ${updated} ចំណុចពី Excel`;
    }

    // Default: form-builder
    const parsedMap = parseKeyValueFormFromExcelRows(
      allRows,
      (activeTool.fields || []).map((f) => ({ key: f.key, label: f.labelKm }))
    );
    const count = Object.keys(parsedMap).length;
    if (count === 0) {
      throw new Error('មិនរកឃើញប្រអប់ទិន្នន័យត្រូវគ្នាទេ។ សូមប្រើឯកសារដែលបាននាំចេញពីឧបសម្ព័ន្ធនេះជាគំរូ។');
    }
    setFormValues((prev) => ({ ...prev, ...parsedMap }));
    return `បាននាំចូលទិន្នន័យ ${count} ប្រអប់ពី Excel ដោយជោគជ័យ`;
  };

  // ==================== APPENDIX OFFICIAL A4 PDF EXPORT ====================
  const handleExportAppendixPdf = () => {
    const titleKm = activeTool.formalDocHeader || activeTool.titleKm;
    const bookLabel = `${book.code} · ${book.titleKm}`;

    if (activeTool.kind === 'schedule-matrix') {
      exportOfficialAppendixPdf({
        titleKm,
        subtitleKm: activeTool.subtitleKm,
        appendixCode: activeTool.code,
        bookLabel,
        schoolTitle: displaySchoolName,
        schoolProfile,
        orientation: 'landscape',
        metaRows: [
          { label: 'ឈ្មោះសិស្ស', value: schedStudentName },
          { label: 'ភេទ / ថ្នាក់', value: `${schedGender} · ${schedGradeClass}` },
          { label: 'គ្រូបន្ទុកថ្នាក់', value: schedHomeroomTeacher },
          { label: 'គន្លងអប់រំ', value: schedPathway },
        ],
        sections: [
          {
            kind: 'table',
            heading: 'តារាងកាលវិភាគរៀនសូត្រពេញមួយថ្ងៃ (៦ វេន × ៧ ថ្ងៃ)',
            columns: [
              { key: 'period', label: 'វេន', align: 'center' },
              { key: 'time', label: 'ម៉ោង', align: 'center' },
              ...WEEK_DAYS.map((day, idx) => ({ key: `d${idx}`, label: day })),
            ],
            rows: TIME_SLOTS.map((slot) => {
              const row: Record<string, string> = { period: slot.period, time: slot.label };
              WEEK_DAYS.forEach((_, dIdx) => {
                const code = scheduleGrid[`${slot.id}-${dIdx}`] || '';
                const opt = ACTIVITY_CODE_OPTIONS.find((o) => o.value === code);
                row[`d${dIdx}`] = code ? opt?.label || code : '—';
              });
              return row;
            }),
          },
        ],
        signatureRoles: activeTool.signatories,
      });
      return;
    }

    if (activeTool.kind === 'model-school-calc') {
      exportOfficialAppendixPdf({
        titleKm,
        subtitleKm: activeTool.subtitleKm,
        appendixCode: activeTool.code,
        bookLabel,
        schoolTitle: displaySchoolName,
        schoolProfile,
        orientation: 'portrait',
        metaRows: [
          {
            label: 'កម្រិតសាលារៀន',
            value: schoolLevel === 'secondary' ? 'មធ្យមសិក្សា (៤១៥ ពិន្ទុ)' : 'បឋមសិក្សា (៤១០ ពិន្ទុ)',
          },
          { label: 'ដំណាក់កាលវាយតម្លៃ', value: evalPeriod },
        ],
        kpis: [
          { label: 'ពិន្ទុសរុប', value: `${modelSchoolTotals.total} / ${modelSchoolTotals.maxTotal}` },
          { label: 'ភាគរយសម្រេច', value: `${modelSchoolTotals.percent}%` },
          {
            label: 'លទ្ធផលវាយតម្លៃ',
            value: modelSchoolTotals.passed ? 'ជាប់ស្តង់ដា ≥៦០%' : 'ក្រោម ៦០%',
          },
        ],
        sections: [
          {
            kind: 'table',
            heading: 'ពិន្ទុស្វ័យវាយតម្លៃតាមស្តង់ដាសាលាគំរូទាំង ៥',
            columns: [
              { key: 'code', label: 'ស្តង់ដា' },
              { key: 'label', label: 'បរិយាយស្តង់ដា' },
              { key: 'indicators', label: 'សូចនាករ', align: 'center' },
              { key: 'max', label: 'ពិន្ទុអតិបរមា', align: 'right' },
              { key: 'score', label: 'ពិន្ទុទទួលបាន', align: 'right' },
            ],
            rows: modelSchoolStandards.map((st) => ({
              code: st.code,
              label: st.label,
              indicators: st.indicators,
              max: st.max,
              score: stdScores[st.key] || '0',
            })),
          },
        ],
        signatureRoles: activeTool.signatories,
      });
      return;
    }

    if (activeTool.kind === 'abc-analyzer') {
      const gradeList: Array<{ g: 'A' | 'B' | 'C' | 'D' | 'E' | 'F'; range: string }> = [
        { g: 'A', range: '៩០% – ១០០%' },
        { g: 'B', range: '៨០% – ៨៩%' },
        { g: 'C', range: '៧១% – ៧៩%' },
        { g: 'D', range: '៦១% – ៧០%' },
        { g: 'E', range: '៥១% – ៦០%' },
        { g: 'F', range: '< ៥១%' },
      ];
      exportOfficialAppendixPdf({
        titleKm,
        subtitleKm: activeTool.subtitleKm,
        appendixCode: activeTool.code,
        bookLabel,
        schoolTitle: displaySchoolName,
        schoolProfile,
        orientation: 'portrait',
        metaRows: [
          { label: 'កាលបរិច្ឆេទ', value: abcDate },
          { label: 'វដ្តតេស្ត / ខែ', value: `${abcCycle} · ${abcMonth}` },
          { label: 'ថ្នាក់', value: abcClass },
          { label: 'មុខវិជ្ជា / ទម្រង់', value: `${abcSubject} (${abcMode})` },
        ],
        kpis: [
          { label: 'សិស្សប្រឡងសរុប', value: `${abcStats.total} នាក់` },
          { label: 'និទ្ទេស ABC (ជាប់)', value: `${abcStats.abc} (${abcStats.abcPct}%)` },
          { label: 'និទ្ទេស DEF (បំប៉ន)', value: `${abcStats.def} (${abcStats.defPct}%)` },
        ],
        sections: [
          {
            kind: 'table',
            heading: 'បែងចែកចំនួនសិស្សតាមនិទ្ទេស A–F',
            columns: [
              { key: 'g', label: 'និទ្ទេស', align: 'center' },
              { key: 'range', label: 'កម្រិតពិន្ទុ' },
              { key: 'count', label: 'ចំនួនសិស្ស', align: 'right' },
              { key: 'pct', label: 'ភាគរយ (%)', align: 'right' },
            ],
            rows: gradeList.map((item) => {
              const cnt = Number(gradeCounts[item.g] || 0);
              const pct = abcStats.total > 0 ? `${Math.round((cnt / abcStats.total) * 1000) / 10}%` : '0%';
              return { g: item.g, range: item.range, count: cnt, pct };
            }),
          },
          ...(abcRemedialNote.trim()
            ? [{ kind: 'text' as const, heading: 'វិធានការបំប៉នសិស្ស DEF', text: abcRemedialNote }]
            : []),
        ],
        signatureRoles: activeTool.signatories,
      });
      return;
    }

    if (activeTool.kind === 'roster-checklist') {
      exportOfficialAppendixPdf({
        titleKm,
        subtitleKm: activeTool.subtitleKm,
        appendixCode: activeTool.code,
        bookLabel,
        schoolTitle: displaySchoolName,
        schoolProfile,
        orientation: 'portrait',
        metaRows: (activeTool.fields || []).map((f) => ({
          label: f.labelKm,
          value: formValues[f.key] || '',
        })),
        sections: [
          {
            kind: 'table',
            heading: `តារាងផ្ទៀងផ្ទាត់ / សមាសភាព (${checkedCount}/${rosterItems.length} បានធីក)`,
            columns: [
              { key: 'code', label: 'កូដ', align: 'center' },
              { key: 'label', label: 'ចំណុចផ្ទៀងផ្ទាត់ / តួនាទី' },
              { key: 'checked', label: 'ស្ថានភាព', align: 'center' },
              { key: 'note', label: 'ឈ្មោះ / ព័ត៌មានបំពេញ' },
            ],
            rows: rosterItems.map((item) => ({
              code: item.code,
              label: item.labelKm,
              checked: rosterChecked[item.code] ? '✓' : '☐',
              note: rosterNotes[item.code] || '',
            })),
          },
        ],
        signatureRoles: activeTool.signatories,
      });
      return;
    }

    if (activeTool.kind === 'live-summary' && liveSummary) {
      exportOfficialAppendixPdf({
        titleKm,
        subtitleKm: activeTool.subtitleKm,
        appendixCode: activeTool.code,
        bookLabel,
        schoolTitle: displaySchoolName,
        schoolProfile,
        orientation: liveSummary.headers.length > 5 ? 'landscape' : 'portrait',
        kpis: liveSummary.kpis,
        sections: [
          {
            kind: 'table',
            columns: liveSummary.headers.map((c, idx) => ({ key: `c${idx}`, label: c })),
            rows: liveSummary.rows.map((r) => {
              const obj: Record<string, string | number> = {};
              r.forEach((cell, idx) => {
                obj[`c${idx}`] = cell;
              });
              return obj;
            }),
          },
        ],
        signatureRoles: activeTool.signatories,
      });
      return;
    }

    // Default: form-builder
    exportOfficialAppendixPdf({
      titleKm,
      subtitleKm: activeTool.subtitleKm,
      appendixCode: activeTool.code,
      bookLabel,
      schoolTitle: displaySchoolName,
      schoolProfile,
      orientation: 'portrait',
      sections: [
        {
          kind: 'kv',
          heading: 'ខ្លឹមសារទម្រង់ផ្លូវការតាមឧបសម្ព័ន្ធ',
          kvItems: (activeTool.fields || []).map((f) => ({
            label: f.labelKm,
            value: formValues[f.key] || '',
          })),
        },
      ],
      signatureRoles: activeTool.signatories,
    });
  };

  return (
    <div className="space-y-5">
      {/* Appendix Selector Strip */}
      <div className="no-print bg-slate-50 border border-slate-200 rounded-xl p-4">
        <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
          <div>
            <h3 className="text-sm font-bold text-slate-900">
              ជ្រើសរើសឧបសម្ព័ន្ធ / តារាងផ្លូវការដើម្បីប្រើប្រាស់ ({tools.length} មុខងារ)
            </h3>
            <p className="text-xs text-slate-600 mt-0.5">
              ឧបសម្ព័ន្ធនីមួយៗអាចបំពេញទិន្នន័យ បោះពុម្ពជាឯកសារផ្លូវការ និងរក្សាទុកចូល Google Sheet «{book.sheetName}» ដោយផ្ទាល់។
            </p>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5">
          {tools.map((tool) => {
            const isSelected = tool.id === activeTool.id;
            const meta = getKindMeta(tool.kind);
            const KindIcon = meta.icon;
            return (
              <button
                key={tool.id}
                type="button"
                onClick={() => onSelectAppendix(tool.id)}
                className={`text-left p-3 rounded-lg border transition-colors cursor-pointer ${
                  isSelected
                    ? 'bg-blue-950 text-white border-blue-950'
                    : 'bg-white text-slate-900 border-slate-200 hover:border-slate-300 hover:bg-slate-50'
                }`}
              >
                <div className="flex items-center justify-between gap-2 text-xs">
                  <span
                    className={`font-mono font-semibold ${
                      isSelected ? 'text-blue-200' : 'text-blue-900'
                    }`}
                  >
                    {tool.code}
                  </span>
                  <span
                    className={`inline-flex items-center gap-1 ${
                      isSelected ? 'text-slate-300' : 'text-slate-500'
                    }`}
                  >
                    <KindIcon className="w-3 h-3 shrink-0" />
                    <span className="truncate">{meta.label}</span>
                  </span>
                </div>
                <p className="mt-1 text-xs sm:text-sm font-semibold leading-snug line-clamp-2">
                  {tool.titleKm}
                </p>
              </button>
            );
          })}
        </div>
      </div>

      {/* Active Appendix Functional Card */}
      <div className="print-container bg-white border border-slate-200 rounded-xl p-6 space-y-6">
        {/* Official Khmer Printable Header */}
        {activeTool.kind !== 'part3-redirect' && (
          <div className="border-b border-slate-200 pb-5">
            <div className="hidden print:block text-center mb-4">
              <p className="text-sm font-bold text-slate-900">ព្រះរាជាណាចក្រកម្ពុជា</p>
              <p className="text-xs font-semibold text-slate-800">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
              <div className="mt-2 flex items-center justify-between text-xs text-slate-700 text-left">
                <div>
                  <p>
                    មន្ទីរអប់រំ យុវជន និងកីឡា {schoolProfile?.province || 'ខេត្ត/រាជធានី ................'}
                  </p>
                  <p>
                    ការិយាល័យអប់រំ យុវជន និងកីឡា {schoolProfile?.district || 'ក្រុង/ស្រុក/ខណ្ឌ ................'}
                  </p>
                  <p className="font-semibold text-slate-900">{displaySchoolName}</p>
                </div>
                <div className="text-right">
                  <p>ឆ្នាំសិក្សា {schoolProfile?.academicYear || '២០២៥–២០២៦'}</p>
                  <p className="font-mono">{book.code} · {activeTool.code}</p>
                </div>
              </div>
            </div>

            <div className="flex flex-col lg:flex-row lg:items-start justify-between gap-4">
              <div>
                <p className="text-xs text-slate-500">
                  <span className="font-mono font-semibold text-blue-900">{activeTool.code}</span>
                  <span className="mx-2" aria-hidden="true">·</span>
                  <span>{book.code} ({book.sheetName})</span>
                  {schoolProfile?.academicYear && (
                    <>
                      <span className="mx-2" aria-hidden="true">·</span>
                      <span>ឆ្នាំសិក្សា {schoolProfile.academicYear}</span>
                    </>
                  )}
                </p>
                <h4 className="text-lg font-bold text-slate-900 mt-1">
                  {activeTool.formalDocHeader || activeTool.titleKm}
                </h4>
                <p className="text-xs sm:text-sm text-slate-600 mt-1 leading-relaxed max-w-3xl">
                  {activeTool.subtitleKm}
                </p>
              </div>

              <div className="no-print flex flex-wrap items-center gap-2 shrink-0">
                {activeTool.externalLinks &&
                  activeTool.externalLinks.map((lnk) => (
                    <a
                      key={lnk.url}
                      href={lnk.url}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="px-3 py-1.5 text-xs font-medium text-blue-900 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                    >
                      <span>{lnk.label}</span>
                      <ExternalLink className="w-3.5 h-3.5" />
                    </a>
                  ))}

                <ExcelPdfToolbar
                  compact
                  onExportExcel={handleExportAppendixExcel}
                  onExportPdf={handleExportAppendixPdf}
                  onImportExcel={
                    activeTool.kind !== 'live-summary' ? handleImportAppendixExcel : undefined
                  }
                />

                {activeTool.kind !== 'live-summary' && (
                  <button
                    type="button"
                    onClick={handleResetActive}
                    className="px-2.5 py-1.5 text-xs font-medium text-slate-600 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    <span>សម្អាត</span>
                  </button>
                )}

                {showSaveButton && (
                  <button
                    type="button"
                    disabled={!canSaveToSheet}
                    onClick={handlePrimarySave}
                    className="px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-900 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
                  >
                    <Save className="w-3.5 h-3.5" />
                    <span>រក្សាទុកចូល Sheet</span>
                  </button>
                )}
              </div>
            </div>
          </div>
        )}

        {/* ==================== MODE 1: PART 3 REDIRECT ==================== */}
        {activeTool.kind === 'part3-redirect' && (
          <div className="py-6 text-center max-w-xl mx-auto space-y-4">
            <div className="w-12 h-12 rounded-xl bg-blue-50 border border-blue-200 flex items-center justify-center mx-auto">
              <FileBarChart2 className="w-6 h-6 text-blue-900" />
            </div>
            <div>
              <p className="text-xs font-mono font-semibold text-blue-900">{activeTool.code}</p>
              <h4 className="text-lg font-bold text-slate-900 mt-1">{activeTool.titleKm}</h4>
              <p className="text-sm text-slate-600 mt-1.5 leading-relaxed">
                {activeTool.subtitleKm} — ប្រព័ន្ធបានបូកសរុបទិន្នន័យពិតពីផ្ទាំង «{book.sheetName}»
                ({entries.length} កំណត់ត្រា) ដោយស្វ័យប្រវត្តិក្នុងរបាយការណ៍ផ្នែកទី៣ រួចជាស្រេចសម្រាប់បោះពុម្ពជូនការិយាល័យអប់រំ។
              </p>
            </div>
            <button
              type="button"
              onClick={onOpenPart3}
              className="px-5 py-2.5 text-sm font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg inline-flex items-center gap-2 cursor-pointer"
            >
              <span>បើករបាយការណ៍សរុបផ្នែកទី៣ ឥឡូវនេះ</span>
              <ArrowRight className="w-4 h-4" />
            </button>
          </div>
        )}

        {/* ==================== MODE 2: LIVE SUMMARY ==================== */}
        {activeTool.kind === 'live-summary' && liveSummary && (
          <div className="space-y-5">
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
              {liveSummary.kpis.map((kpi) => (
                <div
                  key={kpi.label}
                  className="bg-slate-50 border border-slate-200 rounded-lg p-3.5"
                >
                  <p className="text-xs text-slate-600">{kpi.label}</p>
                  <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1">
                    {kpi.value}
                  </p>
                </div>
              ))}
            </div>

            {entries.length === 0 ? (
              <div className="py-10 text-center border border-dashed border-slate-200 rounded-xl">
                <p className="text-sm font-medium text-slate-700">
                  មិនទាន់មានទិន្នន័យក្នុងផ្ទាំង «{book.sheetName}» នៅឡើយទេ
                </p>
                <p className="text-xs text-slate-500 mt-1">
                  សូមបន្ថែមកំណត់ត្រាក្នុងផ្នែកទី២ ឬប្រើឧបសម្ព័ន្ធបញ្ចូលទិន្នន័យ ដើម្បីឱ្យតារាងបូកសរុបនេះបង្ហាញលទ្ធផលស្វ័យប្រវត្តិ។
                </p>
              </div>
            ) : (
              <div className="overflow-x-auto border border-slate-200 rounded-lg">
                <table className="w-full text-sm text-left border-collapse">
                  <thead className="bg-slate-50 text-xs font-semibold text-slate-700 border-b border-slate-200">
                    <tr>
                      <th className="px-4 py-2.5 w-12">ល.រ</th>
                      {liveSummary.headers.map((h) => (
                        <th key={h} className="px-4 py-2.5 whitespace-nowrap">
                          {h}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {liveSummary.rows.map((row, rIdx) => (
                      <tr key={rIdx} className="hover:bg-slate-50/70">
                        <td className="px-4 py-2.5 font-mono tabular-nums text-xs text-slate-500">
                          {rIdx + 1}
                        </td>
                        {row.map((cell, cIdx) => (
                          <td
                            key={cIdx}
                            className={`px-4 py-2.5 ${
                              cIdx === 0
                                ? 'font-medium text-slate-900'
                                : 'font-mono tabular-nums text-slate-700'
                            }`}
                          >
                            {cell}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}

        {/* ==================== MODE 3: TEACHER BOOK 1 SCHEDULE MATRIX ==================== */}
        {activeTool.kind === 'schedule-matrix' && (
          <div className="space-y-5">
            {activeStudents.length > 0 && (
              <div className="no-print">
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  ជ្រើសរើសសិស្សពីបញ្ជីទិន្នន័យសិស្ស (Students Google Sheet)
                </label>
                <select
                  value={selectedStudentId}
                  onChange={(e) => handlePickStudentForForm(e.target.value)}
                  className="w-full max-w-md px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="">-- ជ្រើសរើសសិស្ស ឬវាយបញ្ចូលខាងក្រោម --</option>
                  {activeStudents.map((s) => (
                    <option key={s.studentId} value={s.studentId}>
                      {s.studentId} · {s.fullName} ({s.gender} · ថ្នាក់ {s.gradeClass})
                    </option>
                  ))}
                </select>
              </div>
            )}

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">ឈ្មោះសិស្ស *</label>
                <input
                  type="text"
                  value={schedStudentName}
                  onChange={(e) => setSchedStudentName(e.target.value)}
                  placeholder="គោត្តនាម-នាមសិស្ស"
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">ភេទ</label>
                <select
                  value={schedGender}
                  onChange={(e) => setSchedGender(e.target.value as 'ប្រុស' | 'ស្រី')}
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="ប្រុស">ប្រុស</option>
                  <option value="ស្រី">ស្រី</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">ថ្នាក់រៀន *</label>
                <input
                  type="text"
                  value={schedGradeClass}
                  onChange={(e) => setSchedGradeClass(e.target.value)}
                  placeholder="ឧ. ៩A ឬ ១០B"
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">គ្រូបន្ទុកថ្នាក់</label>
                <input
                  type="text"
                  value={schedHomeroomTeacher}
                  onChange={(e) => setSchedHomeroomTeacher(e.target.value)}
                  placeholder="ឈ្មោះគ្រូបន្ទុកថ្នាក់"
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                />
              </div>
              <div className="sm:col-span-2">
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  គន្លងអប់រំដែលសិស្សជ្រើសរើស
                </label>
                <select
                  value={schedPathway}
                  onChange={(e) => setSchedPathway(e.target.value)}
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="គន្លងវិទ្យាសាស្ត្រ">គន្លងវិទ្យាសាស្ត្រ</option>
                  <option value="គន្លងវិទ្យាសាស្ត្រសង្គម">គន្លងវិទ្យាសាស្ត្រសង្គម</option>
                  <option value="គន្លងវិជ្ជាជីវៈ">គន្លងវិជ្ជាជីវៈ</option>
                  <option value="មិនទាន់កំណត់ (ថ្នាក់ទី៧-៩)">មិនទាន់កំណត់ (ថ្នាក់ទី៧-៩)</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  ហត្ថលេខាអាណាព្យាបាល
                </label>
                <select
                  value={schedParentSigned}
                  onChange={(e) => setSchedParentSigned(e.target.value)}
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="មាន (✓)">មាន (✓)</option>
                  <option value="មិនទាន់មាន">មិនទាន់មាន</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  ហត្ថលេខា គគថ
                </label>
                <select
                  value={schedCctSigned}
                  onChange={(e) => setSchedCctSigned(e.target.value)}
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="មាន (✓)">មាន (✓)</option>
                  <option value="មិនទាន់មាន">មិនទាន់មាន</option>
                </select>
              </div>
            </div>

            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full text-xs text-center border-collapse">
                <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200">
                  <tr>
                    <th className="px-2.5 py-2.5 text-left border-r border-slate-200 w-16">ពេល</th>
                    <th className="px-2.5 py-2.5 text-left border-r border-slate-200 min-w-[115px]">
                      ម៉ោងសិក្សា
                    </th>
                    {WEEK_DAYS.map((day) => (
                      <th
                        key={day}
                        className="px-2 py-2.5 border-r last:border-r-0 border-slate-200 min-w-[92px]"
                      >
                        {day}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {TIME_SLOTS.map((slot) => (
                    <tr key={slot.id}>
                      <td className="px-2.5 py-2 text-left font-semibold text-slate-700 bg-slate-50/70 border-r border-slate-200">
                        {slot.period}
                      </td>
                      <td className="px-2.5 py-2 text-left font-mono text-slate-700 border-r border-slate-200 whitespace-nowrap">
                        {slot.label}
                      </td>
                      {WEEK_DAYS.map((day, dIdx) => {
                        const cellKey = `${slot.id}_${dIdx}`;
                        const val = scheduleGrid[cellKey] || '';
                        return (
                          <td
                            key={day}
                            className="p-1.5 border-r last:border-r-0 border-slate-200"
                          >
                            <select
                              aria-label={`${slot.period} ${slot.label} ថ្ងៃ${day}`}
                              value={val}
                              onChange={(e) =>
                                setScheduleGrid((prev) => ({
                                  ...prev,
                                  [cellKey]: e.target.value,
                                }))
                              }
                              className="w-full px-1.5 py-1 text-xs font-medium text-center border border-slate-200 rounded bg-white text-slate-900"
                            >
                              {ACTIVITY_CODE_OPTIONS.map((opt) => (
                                <option key={opt.value} value={opt.value}>
                                  {opt.value ? `កូដ ${opt.value}` : '—'}
                                </option>
                              ))}
                            </select>
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5">
              <p className="text-xs font-bold text-slate-800 mb-2">
                សម្គាល់កូដសកម្មភាពទាំង ១២ (ក្រសួងអប់រំ ២០២៦)
              </p>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-x-4 gap-y-1 text-xs text-slate-600">
                {ACTIVITY_CODE_OPTIONS.filter((o) => o.value).map((opt) => (
                  <p key={opt.value}>{opt.label}</p>
                ))}
              </div>
            </div>
          </div>
        )}

        {/* ==================== MODE 4: MODEL SCHOOL 5-STANDARD CALCULATOR ==================== */}
        {activeTool.kind === 'model-school-calc' && (
          <div className="space-y-5">
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  កម្រិតសាលារៀន (ស្តង់ដាសាលាគំរូ)
                </label>
                <select
                  value={schoolLevel}
                  onChange={(e) => setSchoolLevel(e.target.value as 'secondary' | 'primary')}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="secondary">
                    មធ្យមសិក្សា (៨៣ សូចនាករ · ពិន្ទុអតិបរមា ៤១៥ · ជាប់ ≥២៤៩)
                  </option>
                  <option value="primary">
                    បឋមសិក្សា (៨២ សូចនាករ · ពិន្ទុអតិបរមា ៤១០ · ជាប់ ≥២៤៦)
                  </option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  កាលបរិច្ឆេទ / វគ្គស្វ័យវាយតម្លៃ
                </label>
                <select
                  value={evalPeriod}
                  onChange={(e) => setEvalPeriod(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="ដើមឆ្នាំសិក្សា">ដើមឆ្នាំសិក្សា</option>
                  <option value="ត្រីមាសទី១">ត្រីមាសទី១</option>
                  <option value="ត្រីមាសទី២">ត្រីមាសទី២ (ឆមាសទី១)</option>
                  <option value="ត្រីមាសទី៣">ត្រីមាសទី៣ (ចុងឆ្នាំសិក្សា)</option>
                </select>
              </div>
            </div>

            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full text-sm text-left border-collapse">
                <thead className="bg-slate-50 text-xs font-semibold text-slate-700 border-b border-slate-200">
                  <tr>
                    <th className="px-4 py-2.5">ស្តង់ដាទាំង ៥</th>
                    <th className="px-4 py-2.5">ចំនួនសូចនាករ</th>
                    <th className="px-4 py-2.5 text-right">ពិន្ទុអតិបរមា</th>
                    <th className="px-4 py-2.5 w-44">ពិន្ទុសាលាទទួលបាន</th>
                    <th className="px-4 py-2.5 text-right">ភាគរយ</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {modelSchoolStandards.map((st) => {
                    const val = Math.min(Math.max(Number(stdScores[st.key] || 0), 0), st.max);
                    const pct = st.max > 0 ? Math.round((val / st.max) * 1000) / 10 : 0;
                    return (
                      <tr key={st.key}>
                        <td className="px-4 py-2.5">
                          <span className="font-mono font-semibold text-blue-900 mr-2">
                            {st.code}
                          </span>
                          <span className="text-slate-900 font-medium">{st.label}</span>
                        </td>
                        <td className="px-4 py-2.5 text-slate-600 text-xs">{st.indicators}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums text-slate-700">
                          {st.max}
                        </td>
                        <td className="px-4 py-2">
                          <input
                            type="number"
                            min={0}
                            max={st.max}
                            value={stdScores[st.key]}
                            onChange={(e) =>
                              setStdScores((prev) => ({ ...prev, [st.key]: e.target.value }))
                            }
                            placeholder={`0–${st.max}`}
                            className="w-full px-3 py-1.5 text-sm font-mono tabular-nums border border-slate-300 rounded-lg"
                          />
                        </td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums font-semibold text-slate-800">
                          {stdScores[st.key] ? `${pct}%` : '—'}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
                <tfoot className="bg-slate-50 border-t-2 border-slate-300 font-bold text-slate-900">
                  <tr>
                    <td colSpan={2} className="px-4 py-3">
                      សរុបលទ្ធផលស្វ័យវាយតម្លៃសាលាគំរូ (កម្រិតជាប់ ≥៦០% = ≥{modelSchoolTotals.passThreshold} ពិន្ទុ)
                    </td>
                    <td className="px-4 py-3 text-right font-mono tabular-nums">
                      {modelSchoolTotals.maxTotal}
                    </td>
                    <td className="px-4 py-3 font-mono tabular-nums text-blue-900 text-base">
                      {modelSchoolTotals.total} ពិន្ទុ
                    </td>
                    <td
                      className={`px-4 py-3 text-right font-mono tabular-nums ${
                        !modelSchoolTotals.hasAnyInput
                          ? 'text-slate-400'
                          : modelSchoolTotals.passed
                          ? 'text-emerald-700'
                          : 'text-amber-700'
                      }`}
                    >
                      {modelSchoolTotals.hasAnyInput
                        ? `${modelSchoolTotals.percent}% · ${
                            modelSchoolTotals.passed ? 'ជាប់ស្តង់ដា' : 'ត្រូវកែលម្អ'
                          }`
                        : '—'}
                    </td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>
        )}

        {/* ==================== MODE 5: PRINCIPAL BOOK 1 A–F GRADE ANALYZER ==================== */}
        {activeTool.kind === 'abc-analyzer' && (
          <div className="space-y-5">
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">កាលបរិច្ឆេទ</label>
                <input
                  type="date"
                  value={abcDate}
                  onChange={(e) => setAbcDate(e.target.value)}
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">ប្រភេទតេស្ត</label>
                <select
                  value={abcCycle}
                  onChange={(e) => setAbcCycle(e.target.value)}
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="តេស្តវិនិច្ឆ័យដើមឆ្នាំ">តេស្តវិនិច្ឆ័យដើមឆ្នាំ</option>
                  <option value="តេស្តប្រចាំខែ">តេស្តប្រចាំខែ</option>
                  <option value="ប្រឡងឆមាសទី១">ប្រឡងឆមាសទី១</option>
                  <option value="ប្រឡងឆមាសទី២">ប្រឡងឆមាសទី២</option>
                  <option value="តេស្តត្រៀមប្រឡងជាតិ">តេស្តត្រៀមប្រឡងជាតិ</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">ខែ / ឆមាស</label>
                <input
                  type="text"
                  value={abcMonth}
                  onChange={(e) => setAbcMonth(e.target.value)}
                  placeholder="ឧ. ខែមករា / ឆមាសទី១"
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">ថ្នាក់រៀន *</label>
                <input
                  type="text"
                  value={abcClass}
                  onChange={(e) => setAbcClass(e.target.value)}
                  placeholder="ឧ. ៩A ឬ សរុបថ្នាក់ទី១២"
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">មុខវិជ្ជា</label>
                <select
                  value={abcSubject}
                  onChange={(e) => setAbcSubject(e.target.value)}
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="អក្សរសាស្ត្រខ្មែរ">អក្សរសាស្ត្រខ្មែរ</option>
                  <option value="គណិតវិទ្យា">គណិតវិទ្យា</option>
                  <option value="រូបវិទ្យា">រូបវិទ្យា</option>
                  <option value="គីមីវិទ្យា">គីមីវិទ្យា</option>
                  <option value="ជីវវិទ្យា">ជីវវិទ្យា</option>
                  <option value="ផែនដីវិទ្យា">ផែនដីវិទ្យា</option>
                  <option value="ប្រវត្តិវិទ្យា">ប្រវត្តិវិទ្យា</option>
                  <option value="ភូមិវិទ្យា">ភូមិវិទ្យា</option>
                  <option value="ភាសាអង់គ្លេស">ភាសាអង់គ្លេស</option>
                  <option value="ព័ត៌មានវិទ្យា (ICT)">ព័ត៌មានវិទ្យា (ICT)</option>
                  <option value="សរុបគ្រប់មុខវិជ្ជា">សរុបគ្រប់មុខវិជ្ជា</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  ទម្រង់ធ្វើតេស្ត
                </label>
                <select
                  value={abcMode}
                  onChange={(e) => setAbcMode(e.target.value)}
                  className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="លើក្រដាស">លើក្រដាស</option>
                  <option value="MoEYS-EdTech App">MoEYS-EdTech App</option>
                  <option value="ចម្រុះ (ក្រដាស + App)">ចម្រុះ (ក្រដាស + App)</option>
                </select>
              </div>
            </div>

            {/* Grade A-F numeric inputs */}
            <div>
              <p className="text-xs font-bold text-slate-800 mb-2">
                បញ្ចូលចំនួនសិស្សតាមនិទ្ទេស A ដល់ F (គណនា ABC vs DEF ដោយស្វ័យប្រវត្តិ)
              </p>
              <div className="grid grid-cols-3 sm:grid-cols-6 gap-3">
                {(['A', 'B', 'C', 'D', 'E', 'F'] as const).map((g) => {
                  const isPass = g === 'A' || g === 'B' || g === 'C';
                  return (
                    <div
                      key={g}
                      className={`p-3 rounded-lg border ${
                        isPass
                          ? 'bg-emerald-50/40 border-emerald-200'
                          : 'bg-amber-50/40 border-amber-200'
                      }`}
                    >
                      <label className="block text-xs font-bold text-slate-800 mb-1">
                        និទ្ទេស {g}
                      </label>
                      <input
                        type="number"
                        min={0}
                        value={gradeCounts[g]}
                        onChange={(e) =>
                          setGradeCounts((prev) => ({ ...prev, [g]: e.target.value }))
                        }
                        placeholder="0"
                        className="w-full px-2.5 py-1.5 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-md"
                      />
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Real-time Computed Summary */}
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div className="bg-slate-50 border border-slate-200 rounded-lg p-4">
                <p className="text-xs text-slate-600">សិស្សប្រឡងសរុប (A–F)</p>
                <p className="text-2xl font-bold font-mono tabular-nums text-slate-900 mt-1">
                  {abcStats.total} នាក់
                </p>
              </div>
              <div className="bg-emerald-50/60 border border-emerald-200 rounded-lg p-4">
                <p className="text-xs text-emerald-800">សិស្សនិទ្ទេស A, B, C (ជាប់ស្តង់ដា)</p>
                <p className="text-2xl font-bold font-mono tabular-nums text-emerald-900 mt-1">
                  {abcStats.abc} នាក់ ({abcStats.abcPct}%)
                </p>
              </div>
              <div className="bg-amber-50/60 border border-amber-200 rounded-lg p-4">
                <p className="text-xs text-amber-900">សិស្សនិទ្ទេស D, E, F (ត្រូវបំប៉នបន្ថែម)</p>
                <p className="text-2xl font-bold font-mono tabular-nums text-amber-900 mt-1">
                  {abcStats.def} នាក់ ({abcStats.defPct}%)
                </p>
              </div>
            </div>

            {abcStats.total > 0 && (
              <div className="space-y-1.5">
                <div className="h-3 w-full rounded-full bg-slate-100 overflow-hidden flex border border-slate-200">
                  <div
                    style={{ width: `${abcStats.abcPct}%` }}
                    className="bg-emerald-600 transition-all"
                  />
                  <div
                    style={{ width: `${abcStats.defPct}%` }}
                    className="bg-amber-500 transition-all"
                  />
                </div>
                <div className="flex items-center justify-between text-xs font-mono tabular-nums text-slate-600">
                  <span>ABC: {abcStats.abcPct}%</span>
                  <span>DEF: {abcStats.defPct}%</span>
                </div>
              </div>
            )}

            <div>
              <label className="block text-xs font-medium text-slate-600 mb-1">
                វិធានការបំប៉នសិស្សនិទ្ទេស D, E, F (កំណត់ត្រាក្រោយប្រជុំ)
              </label>
              <textarea
                rows={2}
                value={abcRemedialNote}
                onChange={(e) => setAbcRemedialNote(e.target.value)}
                placeholder="បញ្ជាក់ផែនការបង្រៀនបំប៉ន ក្រុមសិក្សា ឬជួបអាណាព្យាបាល..."
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
              />
            </div>
          </div>
        )}

        {/* ==================== MODE 6 & 7: FORM BUILDER & ROSTER CHECKLIST ==================== */}
        {(activeTool.kind === 'form-builder' || activeTool.kind === 'roster-checklist') && (
          <div className="space-y-5">
            {/* Optional Student Picker */}
            {activeTool.supportsStudentPicker && activeStudents.length > 0 && (
              <div className="no-print">
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  ជ្រើសរើសសិស្សពីបញ្ជីទិន្នន័យសិស្ស (បំពេញឈ្មោះ ភេទ ថ្នាក់ ដោយស្វ័យប្រវត្តិ)
                </label>
                <select
                  value={selectedStudentId}
                  onChange={(e) => handlePickStudentForForm(e.target.value)}
                  className="w-full max-w-md px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="">-- ជ្រើសរើសសិស្ស ឬវាយបញ្ចូលខាងក្រោម --</option>
                  {activeStudents.map((s) => (
                    <option key={s.studentId} value={s.studentId}>
                      {s.studentId} · {s.fullName} ({s.gender} · ថ្នាក់ {s.gradeClass})
                    </option>
                  ))}
                </select>
              </div>
            )}

            {/* Dynamic Structured Form Fields */}
            {activeTool.fields && activeTool.fields.length > 0 && (
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                {activeTool.fields.map((field) => (
                  <div
                    key={field.key}
                    className={field.fullWidth ? 'md:col-span-2' : undefined}
                  >
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      {field.labelKm}
                      {field.required && <span className="text-rose-600 ml-1">*</span>}
                    </label>
                    {field.type === 'textarea' ? (
                      <textarea
                        rows={3}
                        value={formValues[field.key] || ''}
                        onChange={(e) =>
                          setFormValues((prev) => ({ ...prev, [field.key]: e.target.value }))
                        }
                        placeholder={field.placeholder}
                        className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                      />
                    ) : field.type === 'select' ? (
                      <select
                        value={formValues[field.key] || ''}
                        onChange={(e) =>
                          setFormValues((prev) => ({ ...prev, [field.key]: e.target.value }))
                        }
                        className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                      >
                        {(field.options || []).map((opt) => (
                          <option key={opt} value={opt}>
                            {opt}
                          </option>
                        ))}
                      </select>
                    ) : (
                      <input
                        type={field.type}
                        value={formValues[field.key] || ''}
                        onChange={(e) =>
                          setFormValues((prev) => ({ ...prev, [field.key]: e.target.value }))
                        }
                        placeholder={field.placeholder}
                        className={`w-full px-3 py-2 text-sm border border-slate-300 rounded-lg ${
                          field.type === 'number' ? 'font-mono tabular-nums' : ''
                        }`}
                      />
                    )}
                  </div>
                ))}
              </div>
            )}

            {/* Interactive Roster / Checklist Table */}
            {activeTool.kind === 'roster-checklist' && rosterItems.length > 0 && (
              <div className="space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h5 className="text-sm font-bold text-slate-900">
                      {activeTool.rosterTitle || 'តារាងផ្ទៀងផ្ទាត់ និងកត់ត្រា'}
                    </h5>
                    <p className="text-xs text-slate-600 font-mono tabular-nums mt-0.5">
                      បានធីកបញ្ជាក់៖ {checkedCount} / {rosterItems.length} ចំណុច
                    </p>
                  </div>
                  <div className="no-print flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        const all: Record<string, boolean> = {};
                        rosterItems.forEach((item) => {
                          all[item.code] = true;
                        });
                        setRosterChecked(all);
                      }}
                      className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg cursor-pointer"
                    >
                      ជ្រើសទាំងអស់
                    </button>
                    <button
                      type="button"
                      onClick={() => setRosterChecked({})}
                      className="px-3 py-1.5 text-xs font-medium text-slate-600 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg cursor-pointer"
                    >
                      ដកចេញទាំងអស់
                    </button>
                  </div>
                </div>

                <div className="overflow-x-auto border border-slate-200 rounded-lg">
                  <table className="w-full text-sm text-left border-collapse">
                    <thead className="bg-slate-50 text-xs font-semibold text-slate-700 border-b border-slate-200">
                      <tr>
                        <th className="px-3 py-2.5 w-14 text-center">✓</th>
                        <th className="px-3 py-2.5 w-20">កូដ</th>
                        <th className="px-3 py-2.5 min-w-[220px]">
                          {activeTool.rosterColumn1Label || 'បរិយាយ / តួនាទី'}
                        </th>
                        <th className="px-3 py-2.5 min-w-[240px]">
                          {activeTool.rosterColumn2Label || 'ឈ្មោះ / កំណត់សម្គាល់ជាក់ស្តែង'}
                        </th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {rosterItems.map((item) => {
                        const isChecked = Boolean(rosterChecked[item.code]);
                        return (
                          <tr
                            key={item.code}
                            className={isChecked ? 'bg-blue-50/40' : 'hover:bg-slate-50/60'}
                          >
                            <td className="px-3 py-2 text-center">
                              <button
                                type="button"
                                onClick={() =>
                                  setRosterChecked((prev) => ({
                                    ...prev,
                                    [item.code]: !prev[item.code],
                                  }))
                                }
                                aria-label={`ធីក ${item.labelKm}`}
                                className="inline-flex items-center justify-center text-blue-900 cursor-pointer"
                              >
                                {isChecked ? (
                                  <CheckSquare className="w-4 h-4 text-blue-900" />
                                ) : (
                                  <Square className="w-4 h-4 text-slate-400" />
                                )}
                              </button>
                            </td>
                            <td className="px-3 py-2 font-mono text-xs font-semibold text-blue-900 whitespace-nowrap">
                              {item.code}
                            </td>
                            <td className="px-3 py-2 text-xs sm:text-sm font-medium text-slate-900">
                              {item.labelKm}
                            </td>
                            <td className="px-3 py-1.5">
                              <input
                                type="text"
                                value={rosterNotes[item.code] ?? ''}
                                onChange={(e) =>
                                  setRosterNotes((prev) => ({
                                    ...prev,
                                    [item.code]: e.target.value,
                                  }))
                                }
                                placeholder="វាយបញ្ចូលឈ្មោះ លេខទូរស័ព្ទ ឬព័ត៌មានលម្អិត..."
                                className="w-full px-2.5 py-1 text-xs sm:text-sm border border-slate-200 rounded bg-white"
                              />
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>
        )}

        {/* Official Signatory Strip (for printable forms & summaries) */}
        {activeTool.kind !== 'part3-redirect' &&
          (activeTool.signatories?.length || activeTool.kind === 'schedule-matrix' || activeTool.kind === 'model-school-calc' || activeTool.kind === 'abc-analyzer') && (
            <div className="pt-5 border-t border-slate-200">
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-4 text-center text-xs text-slate-700">
                {(
                  activeTool.signatories || [
                    'អ្នករៀបចំ / គ្រូបន្ទុក',
                    'ប្រធាន គគថ / ប្រធានក្រុម',
                    'ប្រធាន គគស',
                    'បានឃើញ និងឯកភាព នាយកសាលា',
                  ]
                ).map((sig) => (
                  <div key={sig} className="space-y-8">
                    <p className="font-semibold text-slate-800">{sig}</p>
                    <p className="text-slate-400">....................................</p>
                  </div>
                ))}
              </div>
            </div>
          )}

        {/* Helpful Sheet Tab notice when tab is missing */}
        {showSaveButton && !tabExists && (
          <p className="no-print text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded-lg px-3.5 py-2.5">
            ផ្ទាំង «{book.sheetName}» មិនទាន់មានក្នុង Google Sheet ទេ — អ្នកអាចបោះពុម្ពទម្រង់នេះបានភ្លាម ឬបង្កើត Tab ក្នុងផ្នែកទី២ ដើម្បីរក្សាទុកចូល Google Sheet។
          </p>
        )}
      </div>
    </div>
  );
};
