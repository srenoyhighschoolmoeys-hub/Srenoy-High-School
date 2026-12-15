import React, { useEffect, useMemo, useState } from 'react';
import {
  RefreshCw,
  Loader2,
  CheckCircle2,
  AlertCircle,
  Search,
  Users,
  Award,
  FileText,
  Save,
  SlidersHorizontal,
  Printer,
  X,
  CheckSquare,
  Square,
  ArrowRight,
  Target,
  BookOpen,
  FileSpreadsheet,
} from 'lucide-react';
import {
  GovernanceBookConfig,
  SchoolProfile,
  SpreadsheetSummary,
} from '../types/governance';
import {
  MoeysGradeLetter,
  PlanPriorityTier,
  StudentPlanDraft,
  TARGET_GRADE_OPTIONS,
  mapStudentPlanToP2Row,
} from '../services/studentPlanGenerator';
import {
  AppendixExportColumn,
  AppendixPdfSection,
  exportOfficialAppendixPdf,
  exportTableToAppendixExcel,
} from '../services/appendixExportImport';
import {
  StudentPlanTemplateType,
  buildBlankStudentPlanFormState,
  buildStudentPlanFormState,
  detectStudentPlanTemplateType,
  exportOfficialStudentPlanExcel,
  exportOfficialStudentPlanPdf,
} from '../services/studentPlanTemplate';
import { ExcelPdfToolbar } from './ExcelPdfToolbar';
import { OfficialStudentPlanSheet } from './OfficialStudentPlanSheet';

interface StudentPlanBuilderProps {
  drafts: StudentPlanDraft[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  p2Book: GovernanceBookConfig | null;
  hasP2Tab: boolean;
  isAutoSyncing: boolean;
  lastSyncedAt: string | null;
  source1Summary: {
    connected: boolean;
    title: string;
    tab: string;
    count: number;
    error: string | null;
  };
  source2Summary: {
    connected: boolean;
    sheetInput: string;
    title: string;
    tab: string;
    count: number;
    matchedCount: number;
    subjects?: Array<{ subject: string; maxScore: number }>;
    error: string | null;
  };
  source3Summary?: {
    connected: boolean;
    title: string;
    tab: string;
    count: number;
    columnsCount: number;
    matchedAll3: number;
    matchedS1S3: number;
    error: string | null;
  };
  source2ExactColumns?: Array<{ index: number; colLetter: string; label: string }>;
  source2ExactRows?: Array<{ sheetRowNum: number; cells: string[] }>;
  currentSpreadsheet: SpreadsheetSummary;
  onAutoSyncBoth: (overrideScoreSheetInput?: string) => Promise<void>;
  onScoreSheetInputChange: (val: string) => void;
  onOpenSourceTab: (tab: 'students-source' | 'scores-source' | 'book-source' | 'tri-join') => void;
  onSavePlansToP2: (book: GovernanceBookConfig, rows: Array<Record<string, string>>) => void;
  onInitializeMissingTabs: () => void;
}

const PLAN_PERIOD_OPTIONS = [
  'ដើមឆ្នាំសិក្សា',
  'ខែទី១',
  'ខែទី២',
  'ខែទី៣',
  'ត្រីមាសទី១',
  'ឆមាសទី១',
  'ត្រីមាសទី២',
  'ឆមាសទី២',
];

const PRIORITY_LABELS: Record<PlanPriorityTier, string> = {
  urgent_ef: 'បំប៉នបន្ទាន់ (E & F)',
  improve_d: 'លើកកម្ពស់ទៅ ABC (D)',
  excel_abc: 'រក្សា & ពង្រីក (ABC)',
  no_score: 'មិនទាន់មានពិន្ទុ',
};

function getGradeBadgeClasses(grade: MoeysGradeLetter): string {
  if (grade === 'E' || grade === 'F') {
    return 'bg-rose-50 text-rose-800 border-rose-200';
  }
  if (grade === 'D') {
    return 'bg-amber-50 text-amber-800 border-amber-200';
  }
  if (grade === 'A' || grade === 'B' || grade === 'C') {
    return 'bg-emerald-50 text-emerald-800 border-emerald-200';
  }
  return 'bg-slate-50 text-slate-700 border-slate-200';
}

function getGradeTextClasses(grade: MoeysGradeLetter): string {
  if (grade === 'E' || grade === 'F') return 'text-rose-700';
  if (grade === 'D') return 'text-amber-700';
  if (grade === 'A' || grade === 'B' || grade === 'C') return 'text-emerald-700';
  return 'text-slate-500';
}

export const StudentPlanBuilder: React.FC<StudentPlanBuilderProps> = ({
  drafts,
  schoolTitle,
  schoolProfile,
  p2Book,
  hasP2Tab,
  isAutoSyncing,
  lastSyncedAt,
  source1Summary,
  source2Summary,
  source3Summary,
  source2ExactColumns = [],
  source2ExactRows = [],
  onAutoSyncBoth,
  onScoreSheetInputChange,
  onOpenSourceTab,
  onSavePlansToP2,
  onInitializeMissingTabs,
}) => {
  const [planDate, setPlanDate] = useState(() => new Date().toISOString().slice(0, 10));
  const [monthPeriod, setMonthPeriod] = useState('ដើមឆ្នាំសិក្សា');
  const [priorityFilter, setPriorityFilter] = useState<'all' | PlanPriorityTier>('all');
  const [classFilter, setClassFilter] = useState('all');
  const [subjectFilter, setSubjectFilter] = useState<string>('all');
  const [viewMode, setViewMode] = useState<'plan' | 'official-template' | 'subjects' | 'source2-raw'>('plan');
  const [templateMode, setTemplateMode] = useState<'auto' | StudentPlanTemplateType>('auto');
  const [templateStudentKey, setTemplateStudentKey] = useState<string>('');
  const [searchQuery, setSearchQuery] = useState('');
  const [skipAlreadySaved, setSkipAlreadySaved] = useState(false);

  // Per-student user overrides so edits persist while filtering or refreshing
  const [editsByKey, setEditsByKey] = useState<
    Record<
      string,
      Partial<
        Pick<
          StudentPlanDraft,
          'targetGrade' | 'weakSubjects' | 'actionPlan' | 'monthlyMilestones' | 'completionStatus'
        >
      >
    >
  >({});

  // Selected student keys for batch Save / Excel / PDF
  const [selectedKeys, setSelectedKeys] = useState<Set<string>>(new Set());
  const [hasInitializedSelection, setHasInitializedSelection] = useState(false);

  // Individual Appendix 1.1 preview modal
  const [previewKey, setPreviewKey] = useState<string | null>(null);
  const [modalTab, setModalTab] = useState<'official' | 'summary'>('official');

  // Inline quick Score Sheet ID input when Source 2 isn't connected yet
  const [quickScoreId, setQuickScoreId] = useState(source2Summary.sheetInput || '');

  useEffect(() => {
    if (source2Summary.sheetInput && !quickScoreId) {
      setQuickScoreId(source2Summary.sheetInput);
    }
  }, [source2Summary.sheetInput, quickScoreId]);

  // Merge auto-generated drafts with any user inline edits
  const mergedDrafts = useMemo<StudentPlanDraft[]>(() => {
    return drafts.map((d) => {
      const patch = editsByKey[d.key];
      return patch ? { ...d, ...patch } : d;
    });
  }, [drafts, editsByKey]);

  // Collect all detected subjects from Source 2 (preserving exact Source 2 column order)
  const detectedSubjects = useMemo<Array<{ subject: string; maxScore: number; weakCount: number }>>(() => {
    const orderMap = new Map<string, { subject: string; maxScore: number; weakCount: number }>();
    (source2Summary.subjects || []).forEach((s) => {
      orderMap.set(s.subject, { subject: s.subject, maxScore: s.maxScore, weakCount: 0 });
    });
    mergedDrafts.forEach((d) => {
      d.subjectScores.forEach((item) => {
        const existing = orderMap.get(item.subject) || {
          subject: item.subject,
          maxScore: item.maxScore,
          weakCount: 0,
        };
        if (item.needsSupport) existing.weakCount += 1;
        orderMap.set(item.subject, existing);
      });
    });
    return Array.from(orderMap.values());
  }, [source2Summary.subjects, mergedDrafts]);

  // Auto-select all unsaved drafts when data first arrives from auto-sync
  useEffect(() => {
    if (mergedDrafts.length > 0 && !hasInitializedSelection) {
      const initial = new Set(
        mergedDrafts.filter((d) => !d.alreadySavedInP2).map((d) => d.key)
      );
      setSelectedKeys(initial.size > 0 ? initial : new Set(mergedDrafts.map((d) => d.key)));
      setHasInitializedSelection(true);
    }
  }, [mergedDrafts, hasInitializedSelection]);

  const classOptions = useMemo(() => {
    const set = new Set<string>();
    mergedDrafts.forEach((d) => {
      if (d.gradeClass) set.add(d.gradeClass);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'km'));
  }, [mergedDrafts]);

  const kpis = useMemo(() => {
    let urgentEf = 0;
    let improveD = 0;
    let excelAbc = 0;
    let noScore = 0;
    let alreadySaved = 0;
    mergedDrafts.forEach((d) => {
      if (d.priority === 'urgent_ef') urgentEf += 1;
      else if (d.priority === 'improve_d') improveD += 1;
      else if (d.priority === 'excel_abc') excelAbc += 1;
      else noScore += 1;
      if (d.alreadySavedInP2) alreadySaved += 1;
    });
    return {
      total: mergedDrafts.length,
      urgentEf,
      improveD,
      excelAbc,
      noScore,
      alreadySaved,
    };
  }, [mergedDrafts]);

  const filteredDrafts = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return mergedDrafts.filter((d) => {
      if (skipAlreadySaved && d.alreadySavedInP2) return false;
      if (priorityFilter !== 'all' && d.priority !== priorityFilter) return false;
      if (classFilter !== 'all' && d.gradeClass !== classFilter) return false;
      if (subjectFilter !== 'all') {
        const hit = d.subjectScores.find((s) => s.subject === subjectFilter && s.needsSupport);
        if (!hit) return false;
      }
      if (q) {
        const subjHay = d.subjectScores.map((s) => `${s.subject} ${s.rawScore}`).join(' ');
        const hay = `${d.studentId} ${d.studentName} ${d.gradeClass} ${d.weakSubjects} ${subjHay}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [mergedDrafts, skipAlreadySaved, priorityFilter, classFilter, subjectFilter, searchQuery]);

  const selectedPlans = useMemo(() => {
    return mergedDrafts.filter((d) => {
      if (!selectedKeys.has(d.key)) return false;
      if (skipAlreadySaved && d.alreadySavedInP2) return false;
      return true;
    });
  }, [mergedDrafts, selectedKeys, skipAlreadySaved]);

  const previewPlan = useMemo(
    () => (previewKey ? mergedDrafts.find((d) => d.key === previewKey) || null : null),
    [previewKey, mergedDrafts]
  );

  const previewIndex = useMemo(
    () => (previewKey ? filteredDrafts.findIndex((d) => d.key === previewKey) : -1),
    [previewKey, filteredDrafts]
  );

  const templateGradeCounts = useMemo(() => {
    let grade7 = 0;
    let grade8_12 = 0;
    filteredDrafts.forEach((d) => {
      if (detectStudentPlanTemplateType(d.gradeClass) === 'grade7') grade7 += 1;
      else grade8_12 += 1;
    });
    return { grade7, grade8_12 };
  }, [filteredDrafts]);

  const activeTemplateStudent = useMemo(() => {
    if (templateStudentKey === '__blank__') return null;
    if (templateStudentKey) {
      const hit = filteredDrafts.find((d) => d.key === templateStudentKey);
      if (hit) return hit;
    }
    return filteredDrafts[0] || null;
  }, [templateStudentKey, filteredDrafts]);

  const activeTemplateStudentIndex = useMemo(() => {
    if (!activeTemplateStudent) return -1;
    return filteredDrafts.findIndex((d) => d.key === activeTemplateStudent.key);
  }, [activeTemplateStudent, filteredDrafts]);

  const openStudentModal = (key: string, tab: 'official' | 'summary' = 'official') => {
    setModalTab(tab);
    setPreviewKey(key);
  };

  const updateDraftField = (
    key: string,
    field: 'targetGrade' | 'weakSubjects' | 'actionPlan' | 'monthlyMilestones' | 'completionStatus',
    value: string
  ) => {
    setEditsByKey((prev) => ({
      ...prev,
      [key]: { ...(prev[key] || {}), [field]: value },
    }));
  };

  const toggleSelectOne = (key: string) => {
    setSelectedKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const selectFiltered = () => {
    setSelectedKeys((prev) => {
      const next = new Set(prev);
      filteredDrafts.forEach((d) => next.add(d.key));
      return next;
    });
  };

  const selectOnlyUrgentEf = () => {
    setSelectedKeys(new Set(mergedDrafts.filter((d) => d.priority === 'urgent_ef').map((d) => d.key)));
  };

  const clearSelection = () => {
    setSelectedKeys(new Set());
  };

  // Export single student Official MoEYS Appendix 1.1 PDF (including full per-subject score table from Source 2)
  const exportSingleStudentPdf = (plan: StudentPlanDraft) => {
    const sections: AppendixPdfSection[] = [
      {
        heading: '១. ព័ត៌មានផ្ទាល់ខ្លួនរបស់សិស្ស (ទាញពីប្រភពទី ១)',
        kind: 'kv',
        kvItems: [
          { label: 'គោត្តនាម-នាមសិស្ស', value: plan.studentName },
          { label: 'អត្តលេខសិស្ស', value: plan.studentId || '—' },
          { label: 'ភេទ / ថ្ងៃខែឆ្នាំកំណើត', value: `${plan.gender}${plan.dob ? ` · ${plan.dob}` : ''}` },
          { label: 'ថ្នាក់រៀន', value: plan.gradeClass },
          {
            label: 'អាណាព្យាបាលសិស្ស',
            value: `${plan.guardianName || '—'}${plan.guardianPhone ? ` (${plan.guardianPhone})` : ''}`,
          },
          { label: 'ខែ/ត្រីមាសរៀបចំផែនការ', value: monthPeriod },
        ],
      },
    ];

    if (plan.subjectScores.length > 0) {
      sections.push({
        heading: `២. តារាងពិន្ទុសិស្សតាមមុខវិជ្ជាដើមឆ្នាំ និងគោលដៅតាមមុខវិជ្ជា (ទាញពីប្រភពទី ២ · ${plan.subjectScores.length} មុខវិជ្ជា)`,
        kind: 'table',
        columns: [
          { key: 'idx', label: 'ល.រ', width: 6, align: 'center' },
          { key: 'subject', label: 'មុខវិជ្ជា', width: 24 },
          { key: 'score', label: 'ពិន្ទុដើមឆ្នាំ', width: 14, align: 'center' },
          { key: 'pct', label: 'ភាគរយ (%)', width: 12, align: 'center' },
          { key: 'grade', label: 'និទ្ទេសដើមឆ្នាំ', width: 14, align: 'center' },
          { key: 'target', label: 'គោលដៅចុងឆ្នាំ', width: 14, align: 'center' },
          { key: 'status', label: 'ការវិភាគ', width: 18 },
        ],
        rows: plan.subjectScores.map((s, idx) => ({
          idx: idx + 1,
          subject: s.subject,
          score: `${s.rawScore} / ${s.maxScore}`,
          pct: s.pct !== null ? `${s.pct}%` : '—',
          grade: s.grade ? `និទ្ទេស ${s.grade}` : '—',
          target: `និទ្ទេស ${s.targetGrade}`,
          status: s.needsSupport ? 'ត្រូវបំប៉នបន្ថែម' : 'ជាប់ស្តង់ដា ABC',
        })),
      });
    }

    sections.push(
      {
        heading: `${plan.subjectScores.length > 0 ? '៣' : '២'}. សង្ខេបលទ្ធផលរួម និងគោលដៅប្រចាំឆ្នាំ`,
        kind: 'kv',
        kvItems: [
          { label: 'ពិន្ទុ និងនិទ្ទេសដើមឆ្នាំរួម', value: plan.baselineLabel },
          { label: 'គោលដៅនិទ្ទេសចុងឆ្នាំសិក្សា', value: plan.targetGrade },
          { label: 'មុខវិជ្ជាត្រូវពង្រឹងបន្ថែម', value: plan.weakSubjects || '—' },
          { label: 'គោលដៅដំណាក់កាលប្រចាំខែ', value: plan.monthlyMilestones },
        ],
      },
      {
        heading: `${plan.subjectScores.length > 0 ? '៤' : '៣'}. សកម្មភាពរៀនសូត្រប្រចាំខែ និងការគាំទ្រ (ស្វ័យសិក្សា EdTech / ក្លឹបសិក្សា / បំប៉ន)`,
        kind: 'text',
        text: plan.actionPlan,
      }
    );

    exportOfficialAppendixPdf({
      titleKm: 'ផែនការរៀនសូត្រប្រចាំឆ្នាំសិក្សារបស់សិស្ស',
      subtitleKm: `ឧបសម្ព័ន្ធ ១.១ (សៀវភៅ ន-០២) · សិស្ស ${plan.studentName} · ថ្នាក់ ${plan.gradeClass}`,
      appendixCode: 'ឧបសម្ព័ន្ធ ១.១ · ផែនការសិស្ស ១ឆ្នាំ',
      bookLabel: 'កិច្ចការទី២៖ ផែនការសិស្ស ផែនការគ្រូ និងផែនការសាលារៀន',
      schoolTitle,
      schoolProfile,
      orientation: 'portrait',
      dateText: planDate,
      kpis: [
        { label: 'ពិន្ទុ/និទ្ទេសដើមឆ្នាំ', value: plan.baselineLabel },
        { label: 'គោលដៅនិទ្ទេសចុងឆ្នាំ', value: plan.targetGrade },
        {
          label: 'មុខវិជ្ជា (ប្រភពទី ២)',
          value:
            plan.subjectScores.length > 0
              ? `${plan.subjectScores.length} មុខវិជ្ជា (ត្រូវបំប៉ន ${plan.subjectScores.filter((s) => s.needsSupport).length})`
              : PRIORITY_LABELS[plan.priority],
        },
      ],
      sections,
      signatureRoles: ['សិស្សសាមីខ្លួន', 'អាណាព្យាបាលសិស្ស', 'គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ'],
    });
  };

  // Batch Export Excel for Selected Plans (including ALL per-subject score columns from Source 2!)
  const handleBatchExportExcel = () => {
    const targetList = selectedPlans.length > 0 ? selectedPlans : filteredDrafts;
    if (targetList.length === 0) return;

    const subjectCols: AppendixExportColumn[] = detectedSubjects.map((s, idx) => ({
      key: `subj_${idx}`,
      label: `${s.subject} (/${s.maxScore})`,
      width: 15,
      align: 'center',
    }));

    const columns: AppendixExportColumn[] = [
      { key: 'idx', label: 'ល.រ', width: 6, align: 'center' },
      { key: 'studentId', label: 'អត្តលេខ', width: 14 },
      { key: 'studentName', label: 'គោត្តនាម-នាមសិស្ស', width: 24 },
      { key: 'gender', label: 'ភេទ', width: 8, align: 'center' },
      { key: 'gradeClass', label: 'ថ្នាក់', width: 10, align: 'center' },
      ...subjectCols,
      { key: 'baselineLabel', label: 'ពិន្ទុ/និទ្ទេសដើមឆ្នាំ', width: 20 },
      { key: 'targetGrade', label: 'គោលដៅចុងឆ្នាំ', width: 20 },
      { key: 'weakSubjects', label: 'មុខវិជ្ជាត្រូវពង្រឹង', width: 28 },
      { key: 'actionPlan', label: 'សកម្មភាពរៀនសូត្រប្រចាំខែ', width: 42 },
      { key: 'guardianPhone', label: 'ទូរស័ព្ទអាណាព្យាបាល', width: 16 },
    ];

    exportTableToAppendixExcel({
      filename: `ផែនការសិស្ស_១ឆ្នាំ_ឧបសម្ព័ន្ធ_១.១_${planDate}.xlsx`,
      sheetName: 'Student_Plans_1_1',
      appendixCode: 'ឧបសម្ព័ន្ធ ១.១ (សៀវភៅ ន-០២)',
      titleKm: 'តារាងផែនការរៀនសូត្រប្រចាំឆ្នាំ និងពិន្ទុតាមមុខវិជ្ជារបស់សិស្ស (ប្រភពទី ១ & ទី ២)',
      subtitleKm: `ខែ/ត្រីមាស៖ ${monthPeriod} · កាលបរិច្ឆេទ៖ ${planDate}`,
      schoolTitle,
      schoolProfile,
      metaRows: [
        { label: 'ចំនួនផែនការសិស្សសរុប', value: `${targetList.length} នាក់` },
        { label: 'មុខវិជ្ជាទាញពីប្រភពទី ២', value: `${detectedSubjects.length} មុខវិជ្ជា` },
        {
          label: 'សិស្សត្រូវបំប៉នបន្ទាន់ (E & F)',
          value: `${targetList.filter((p) => p.priority === 'urgent_ef').length} នាក់`,
        },
        {
          label: 'សិស្សលើកកម្ពស់ទៅ ABC (D)',
          value: `${targetList.filter((p) => p.priority === 'improve_d').length} នាក់`,
        },
      ],
      columns,
      rows: targetList.map((p, i) => {
        const subjMap = new Map(p.subjectScores.map((s) => [s.subject, s]));
        const subjValues: Record<string, string> = {};
        detectedSubjects.forEach((s, idx) => {
          const hit = subjMap.get(s.subject);
          subjValues[`subj_${idx}`] = hit
            ? `${hit.rawScore}${hit.grade ? ` (${hit.grade})` : ''}`
            : '—';
        });
        return {
          idx: i + 1,
          studentId: p.studentId || '—',
          studentName: p.studentName,
          gender: p.gender,
          gradeClass: p.gradeClass,
          ...subjValues,
          baselineLabel: p.baselineLabel,
          targetGrade: p.targetGrade,
          weakSubjects: p.weakSubjects,
          actionPlan: p.actionPlan,
          guardianPhone: p.guardianPhone || '—',
        };
      }),
      signatureRoles: ['គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ', 'នាយកសាលា'],
    });
  };

  // Batch Export Official A4 Landscape PDF for Selected Plans
  const handleBatchExportPdf = () => {
    const targetList = selectedPlans.length > 0 ? selectedPlans : filteredDrafts;
    if (targetList.length === 0) return;

    const columns: AppendixExportColumn[] = [
      { key: 'idx', label: 'ល.រ', width: 6, align: 'center' },
      { key: 'studentName', label: 'គោត្តនាម-នាមសិស្ស', width: 20 },
      { key: 'gradeClass', label: 'ថ្នាក់', width: 9, align: 'center' },
      { key: 'baselineLabel', label: 'ដើមឆ្នាំ', width: 14 },
      { key: 'subjectBreakdown', label: 'ពិន្ទុតាមមុខវិជ្ជា (ប្រភពទី ២)', width: 30 },
      { key: 'targetGrade', label: 'គោលដៅចុងឆ្នាំ', width: 16 },
      { key: 'actionPlan', label: 'សកម្មភាពរៀនសូត្រប្រចាំខែ (១.១)', width: 32 },
    ];

    exportOfficialAppendixPdf({
      titleKm: 'តារាងតាមដានផែនការរៀនសូត្រប្រចាំឆ្នាំរបស់សិស្ស',
      subtitleKm: `ឧបសម្ព័ន្ធ ១.១ (សៀវភៅ ន-០២) · ${monthPeriod} · ពិន្ទុតាមមុខវិជ្ជាទាញពីប្រភពទី ២`,
      appendixCode: 'ឧបសម្ព័ន្ធ ១.១ · តារាង ២.១',
      bookLabel: 'កិច្ចការទី២៖ ផែនការសិស្ស ផែនការគ្រូ និងផែនការសាលារៀន',
      schoolTitle,
      schoolProfile,
      orientation: 'landscape',
      dateText: planDate,
      kpis: [
        { label: 'ផែនការសិស្សសរុប', value: `${targetList.length} នាក់` },
        { label: 'មុខវិជ្ជា (ប្រភពទី ២)', value: `${detectedSubjects.length} មុខវិជ្ជា` },
        {
          label: 'បំប៉នបន្ទាន់ (E & F)',
          value: `${targetList.filter((p) => p.priority === 'urgent_ef').length} នាក់`,
        },
        {
          label: 'លើកកម្ពស់ (D)',
          value: `${targetList.filter((p) => p.priority === 'improve_d').length} នាក់`,
        },
      ],
      sections: [
        {
          heading: `បញ្ជីផែនការសិក្សាសិស្សទាំង ${targetList.length} នាក់`,
          kind: 'table',
          columns,
          rows: targetList.map((p, i) => ({
            idx: i + 1,
            studentName: `${p.studentName}${p.studentId ? ` (${p.studentId})` : ''}`,
            gradeClass: p.gradeClass,
            baselineLabel: p.baselineLabel,
            subjectBreakdown:
              p.subjectScores.length > 0
                ? p.subjectScores
                    .map((s) => `${s.subject}: ${s.rawScore}${s.grade ? `(${s.grade})` : ''}`)
                    .join(' · ')
                : p.weakSubjects,
            targetGrade: p.targetGrade,
            actionPlan: p.actionPlan,
          })),
        },
      ],
      signatureRoles: ['គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ', 'នាយកសាលា'],
    });
  };

  const buildBatchOfficialForms = () => {
    const targetList = selectedPlans.length > 0 ? selectedPlans : filteredDrafts;
    if (targetList.length === 0) {
      const fallbackType: StudentPlanTemplateType =
        templateMode === 'auto' ? 'grade8_12' : templateMode;
      return [
        buildBlankStudentPlanFormState({
          templateType: fallbackType,
          schoolTitle,
          schoolProfile,
        }),
      ];
    }
    return targetList.map((plan) =>
      buildStudentPlanFormState({
        plan,
        templateTypeOverride: templateMode === 'auto' ? undefined : templateMode,
        schoolTitle,
        schoolProfile,
      })
    );
  };

  const handleBatchOfficialTemplatePdf = () => {
    const forms = buildBatchOfficialForms();
    exportOfficialStudentPlanPdf(forms);
  };

  const handleBatchOfficialTemplateExcel = () => {
    const forms = buildBatchOfficialForms();
    exportOfficialStudentPlanExcel(forms);
  };

  const handleSaveSelectedToP2 = () => {
    if (!p2Book || !hasP2Tab || selectedPlans.length === 0) return;
    const rows = selectedPlans.map((plan) => mapStudentPlanToP2Row(plan, planDate, monthPeriod));
    onSavePlansToP2(p2Book, rows);
  };

  return (
    <div className="space-y-6">
      {/* Dual-Source Auto-Sync Live Connection Panel */}
      <div className="surface-card rounded-2xl p-6 space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="space-y-1">
            <p className="text-xs font-medium text-blue-700">
              ឧបសម្ព័ន្ធ ១.១ (សៀវភៅ ន-០២) · ព័ត៌មានសិស្ស (ប្រភពទី ១) + ពិន្ទុតាមមុខវិជ្ជា (ប្រភពទី ២)
            </p>
            <h3 className="text-lg font-bold text-slate-900 tracking-tight">
              រៀបចំផែនការរៀនសូត្រប្រចាំឆ្នាំរបស់សិស្សតាមមុខវិជ្ជា
            </h3>
            <p className="text-xs text-slate-600 max-w-2xl">
              ប្រព័ន្ធទាញព័ត៌មានសិស្សពីប្រភពទី ១ និងពិន្ទុសិស្សតាមមុខវិជ្ជានីមួយៗពីប្រភពទី ២ ដោយស្វ័យប្រវត្តិ
              ដើម្បីវិភាគនិទ្ទេស A–F តាមមុខវិជ្ជា កំណត់មុខវិជ្ជាត្រូវបំប៉ន និងបង្កើតផែនការសិស្ស ១ ឆ្នាំ។
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 shrink-0">
            {lastSyncedAt && (
              <span className="text-xs font-mono tabular-nums text-slate-500">
                ធ្វើបច្ចុប្បន្នភាព៖ {lastSyncedAt}
              </span>
            )}
            <button
              type="button"
              disabled={isAutoSyncing}
              onClick={() => void onAutoSyncBoth()}
              className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl shadow-xs inline-flex items-center gap-2 whitespace-nowrap cursor-pointer disabled:opacity-50 transition-colors"
            >
              {isAutoSyncing ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <RefreshCw className="w-3.5 h-3.5" />
              )}
              <span>{isAutoSyncing ? 'កំពុងទាញប្រភពទី ១ & ២...' : 'ទាញប្រភពទី ១ & ២ ឡើងវិញ'}</span>
            </button>
          </div>
        </div>

        {/* Source 1, Source 2 & Source 3 Status Strip (Matched by 4-Digit ID) */}
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-4 pt-4 border-t border-slate-100">
          {/* Source 1 Status */}
          <div className="p-4 rounded-xl bg-slate-50/90 border border-slate-200/80 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold text-slate-900 inline-flex items-center gap-1.5">
                <Users className="w-4 h-4 text-blue-700" />
                <span>ប្រភពទី ១ · ព័ត៌មានសិស្សសម្រេច</span>
              </span>
              <button
                type="button"
                onClick={() => onOpenSourceTab('students-source')}
                className="text-xs font-medium text-blue-700 hover:underline inline-flex items-center gap-1 cursor-pointer"
              >
                <SlidersHorizontal className="w-3 h-3" />
                <span>កែសម្រួលប្រភពទី ១</span>
              </button>
            </div>
            {source1Summary.error ? (
              <p className="text-xs text-rose-700 flex items-center gap-1.5">
                <AlertCircle className="w-3.5 h-3.5 shrink-0" />
                <span className="truncate">{source1Summary.error}</span>
              </p>
            ) : (
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
                <span className="inline-flex items-center gap-1.5 truncate">
                  <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                  <span className="truncate">
                    {source1Summary.title} · សន្លឹក {source1Summary.tab || 'Students'}
                  </span>
                </span>
                <span className="font-mono tabular-nums font-bold text-slate-900 shrink-0">
                  {source1Summary.count} នាក់
                </span>
              </div>
            )}
          </div>

          {/* Source 2 Status + Detected Subjects Count + Inline Quick Connect */}
          <div className="p-4 rounded-xl bg-slate-50/90 border border-slate-200/80 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold text-slate-900 inline-flex items-center gap-1.5">
                <Award className="w-4 h-4 text-emerald-700" />
                <span>ប្រភពទី ២ · ពិន្ទុសិស្សតាមមុខវិជ្ជា</span>
              </span>
              <button
                type="button"
                onClick={() => onOpenSourceTab('scores-source')}
                className="text-xs font-medium text-blue-700 hover:underline inline-flex items-center gap-1 cursor-pointer"
              >
                <SlidersHorizontal className="w-3 h-3" />
                <span>កែសម្រួលប្រភពទី ២</span>
              </button>
            </div>

            {source2Summary.connected && source2Summary.count > 0 ? (
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
                <span className="inline-flex items-center gap-1.5 truncate">
                  <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                  <span className="truncate">
                    {source2Summary.title} · សន្លឹក {source2Summary.tab}
                  </span>
                </span>
                <span className="font-mono tabular-nums font-bold text-slate-900 shrink-0">
                  {source2ExactRows.length > 0 ? source2ExactRows.length : source2Summary.count} ជួរដេក ·{' '}
                  {source2ExactColumns.length > 0 ? source2ExactColumns.length : detectedSubjects.length} ជួរឈរ
                </span>
              </div>
            ) : (
              <form
                onSubmit={(e) => {
                  e.preventDefault();
                  if (!quickScoreId.trim()) return;
                  onScoreSheetInputChange(quickScoreId.trim());
                  void onAutoSyncBoth(quickScoreId.trim());
                }}
                className="space-y-2"
              >
                {source2Summary.error && (
                  <p className="text-xs text-rose-700 flex items-center gap-1.5">
                    <AlertCircle className="w-3.5 h-3.5 shrink-0" />
                    <span className="truncate">{source2Summary.error}</span>
                  </p>
                )}
                <div className="flex gap-2">
                  <input
                    type="text"
                    value={quickScoreId}
                    onChange={(e) => setQuickScoreId(e.target.value)}
                    placeholder="បិទភ្ជាប់ Sheet ID ឬ URL ពិន្ទុសិស្សតាមមុខវិជ្ជា (ប្រភពទី ២)..."
                    className="flex-1 px-3 py-1.5 text-xs font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700/20 focus:border-blue-700"
                  />
                  <button
                    type="submit"
                    disabled={isAutoSyncing || !quickScoreId.trim()}
                    className="px-3 py-1.5 text-xs font-semibold text-white bg-[#0B1324] hover:bg-slate-800 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer disabled:opacity-50"
                  >
                    <span>ភ្ជាប់ &amp; ទាញ</span>
                    <ArrowRight className="w-3 h-3" />
                  </button>
                </div>
              </form>
            )}
          </div>

          {/* Source 3 Status + 4-Digit ID Tri-Source Match Link */}
          <div className="p-4 rounded-xl bg-slate-50/90 border border-slate-200/80 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold text-slate-900 inline-flex items-center gap-1.5">
                <BookOpen className="w-4 h-4 text-violet-700" />
                <span>ប្រភពទី ៣ · ផ្គូផ្គងអត្តលេខ ៤ខ្ទង់</span>
              </span>
              <button
                type="button"
                onClick={() => onOpenSourceTab('tri-join')}
                className="text-xs font-medium text-blue-700 hover:underline inline-flex items-center gap-1 cursor-pointer"
              >
                <SlidersHorizontal className="w-3 h-3" />
                <span>មើលតារាង ១+២+៣</span>
              </button>
            </div>
            {source3Summary?.error ? (
              <p className="text-xs text-rose-700 flex items-center gap-1.5">
                <AlertCircle className="w-3.5 h-3.5 shrink-0" />
                <span className="truncate">{source3Summary.error}</span>
              </p>
            ) : source3Summary?.connected ? (
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
                <span className="inline-flex items-center gap-1.5 truncate">
                  <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                  <span className="truncate">
                    {source3Summary.title} · {source3Summary.tab}
                  </span>
                </span>
                <span className="font-mono tabular-nums font-bold text-violet-800 shrink-0">
                  គ្រប់ ៣: {source3Summary.matchedAll3} · {source3Summary.count} ជួរ
                </span>
              </div>
            ) : (
              <div className="flex items-center justify-between gap-2 text-xs text-slate-500">
                <span>កំពុងភ្ជាប់ប្រភពទី ៣...</span>
                <button
                  type="button"
                  onClick={() => onOpenSourceTab('book-source')}
                  className="text-blue-700 font-medium hover:underline cursor-pointer"
                >
                  បើកប្រភពទី ៣
                </button>
              </div>
            )}
          </div>
        </div>

        {/* Detected Source 2 Subjects Interactive Filter Strip */}
        {detectedSubjects.length > 0 && (
          <div className="pt-4 border-t border-slate-100 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <p className="text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5">
                <BookOpen className="w-3.5 h-3.5 text-emerald-700" />
                <span>
                  មុខវិជ្ជាដែលទាញបានពីប្រភពទី ២ ({detectedSubjects.length} មុខវិជ្ជា) — ចុចដើម្បីច្រោះសិស្សត្រូវបំប៉នតាមមុខវិជ្ជា៖
                </span>
              </p>
              {subjectFilter !== 'all' && (
                <button
                  type="button"
                  onClick={() => setSubjectFilter('all')}
                  className="text-xs font-medium text-blue-700 hover:underline cursor-pointer"
                >
                  បង្ហាញគ្រប់មុខវិជ្ជា
                </button>
              )}
            </div>
            <div className="flex flex-wrap gap-1.5">
              {detectedSubjects.map((s) => {
                const isActive = subjectFilter === s.subject;
                return (
                  <button
                    key={s.subject}
                    type="button"
                    onClick={() =>
                      setSubjectFilter((prev) => (prev === s.subject ? 'all' : s.subject))
                    }
                    className={`px-2.5 py-1 text-xs rounded-lg border transition-colors inline-flex items-center gap-1.5 cursor-pointer ${
                      isActive
                        ? 'bg-[#0B1324] text-white border-[#0B1324] font-semibold'
                        : 'bg-white text-slate-700 border-slate-200 hover:border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <span>{s.subject}</span>
                    <span
                      className={`font-mono text-[10px] ${
                        isActive
                          ? 'text-blue-200'
                          : s.weakCount > 0
                          ? 'text-rose-700 font-semibold'
                          : 'text-emerald-700'
                      }`}
                    >
                      {s.weakCount > 0 ? `បំប៉ន ${s.weakCount}` : '✓'}
                    </span>
                  </button>
                );
              })}
            </div>
          </div>
        )}
      </div>

      {/* 4-Column Quantitative KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="surface-card rounded-2xl p-4">
          <p className="text-xs text-slate-500">សិស្សត្រៀមធ្វើផែនការសរុប</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-slate-900 mt-1.5">
            {kpis.total}
            <span className="text-xs font-sans font-normal text-slate-500 ml-1.5">នាក់</span>
          </p>
          <p className="text-[11px] text-slate-500 mt-1">
            បានរក្សាទុកក្នុង ន-០២ រួច៖{' '}
            <span className="font-mono tabular-nums font-semibold text-slate-700">
              {kpis.alreadySaved}
            </span>
          </p>
        </div>

        <div className="surface-card rounded-2xl p-4">
          <p className="text-xs text-rose-700 font-medium">ត្រូវបំប៉នបន្ទាន់ (និទ្ទេស E &amp; F)</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-rose-700 mt-1.5">
            {kpis.urgentEf}
            <span className="text-xs font-sans font-normal text-slate-500 ml-1.5">នាក់</span>
          </p>
          <p className="text-[11px] text-slate-500 mt-1">
            អាទិភាពទី ១ · បំប៉នក្រោយម៉ោង &amp; ជួបអាណាព្យាបាល
          </p>
        </div>

        <div className="surface-card rounded-2xl p-4">
          <p className="text-xs text-amber-700 font-medium">លើកកម្ពស់ទៅ ABC (និទ្ទេស D)</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-amber-700 mt-1.5">
            {kpis.improveD}
            <span className="text-xs font-sans font-normal text-slate-500 ml-1.5">នាក់</span>
          </p>
          <p className="text-[11px] text-slate-500 mt-1">
            អាទិភាពទី ២ · ស្វ័យសិក្សា EdTech ឡើងទៅ C/B
          </p>
        </div>

        <div className="surface-card rounded-2xl p-4">
          <p className="text-xs text-emerald-700 font-medium">ជាប់ស្តង់ដា ABC រួចហើយ</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-emerald-700 mt-1.5">
            {kpis.excelAbc}
            <span className="text-xs font-sans font-normal text-slate-500 ml-1.5">នាក់</span>
          </p>
          <p className="text-[11px] text-slate-500 mt-1">
            {kpis.noScore > 0
              ? `មិនទាន់មានពិន្ទុ៖ ${kpis.noScore} នាក់`
              : 'រក្សាឧត្តមភាព និងជួយមិត្តរួមថ្នាក់'}
          </p>
        </div>
      </div>

      {/* Main Editable Student Plan Workspace */}
      <div className="surface-card rounded-2xl p-6 space-y-5">
        {/* Top Controls: Filters + Plan Metadata */}
        <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-4 pb-4 border-b border-slate-100">
          {/* Interactive Priority Segmented Control */}
          <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-xl w-fit">
            {(
              [
                { id: 'all', label: `ទាំងអស់ (${kpis.total})` },
                { id: 'urgent_ef', label: `បន្ទាន់ E & F (${kpis.urgentEf})` },
                { id: 'improve_d', label: `និទ្ទេស D (${kpis.improveD})` },
                { id: 'excel_abc', label: `និទ្ទេស ABC (${kpis.excelAbc})` },
              ] as const
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => setPriorityFilter(tab.id)}
                className={`px-3 py-1.5 text-xs font-medium rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
                  priorityFilter === tab.id
                    ? 'bg-white text-slate-900 shadow-xs font-semibold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>

          {/* Search, Class & Date Settings */}
          <div className="flex flex-wrap items-center gap-2.5">
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="ស្វែងរកឈ្មោះ ឬមុខវិជ្ជា..."
                className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-xl bg-white w-48 focus:outline-none focus:ring-2 focus:ring-blue-700/20 focus:border-blue-700"
              />
            </div>

            <select
              value={classFilter}
              onChange={(e) => setClassFilter(e.target.value)}
              className="px-3 py-1.5 text-xs border border-slate-300 rounded-xl bg-white focus:outline-none focus:ring-2 focus:ring-blue-700/20"
            >
              <option value="all">គ្រប់ថ្នាក់ទាំងអស់</option>
              {classOptions.map((cls) => (
                <option key={cls} value={cls}>
                  ថ្នាក់ {cls}
                </option>
              ))}
            </select>

            <select
              value={monthPeriod}
              onChange={(e) => setMonthPeriod(e.target.value)}
              className="px-3 py-1.5 text-xs border border-slate-300 rounded-xl bg-white focus:outline-none focus:ring-2 focus:ring-blue-700/20"
            >
              {PLAN_PERIOD_OPTIONS.map((m) => (
                <option key={m} value={m}>
                  {m}
                </option>
              ))}
            </select>

            <input
              type="date"
              value={planDate}
              onChange={(e) => setPlanDate(e.target.value)}
              className="px-2.5 py-1.5 text-xs font-mono border border-slate-300 rounded-xl bg-white focus:outline-none focus:ring-2 focus:ring-blue-700/20"
            />
          </div>
        </div>

        {/* Batch Selection Quick Bar + View Mode Switch (Plan vs Full Subject Matrix) */}
        <div className="flex flex-wrap items-center justify-between gap-3 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={selectFiltered}
              className="px-3 py-1.5 font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg cursor-pointer whitespace-nowrap"
            >
              ជ្រើសទាំងអស់ ({filteredDrafts.length})
            </button>
            <button
              type="button"
              onClick={selectOnlyUrgentEf}
              className="px-3 py-1.5 font-medium text-rose-800 bg-rose-50 hover:bg-rose-100 rounded-lg cursor-pointer whitespace-nowrap"
            >
              ជ្រើសតែសិស្សបំប៉ន E &amp; F ({kpis.urgentEf})
            </button>
            <button
              type="button"
              onClick={clearSelection}
              className="px-3 py-1.5 font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg cursor-pointer whitespace-nowrap"
            >
              ដកការជ្រើស
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-3">
            <div className="inline-flex flex-wrap items-center p-0.5 bg-slate-100 rounded-lg">
              <button
                type="button"
                onClick={() => setViewMode('plan')}
                className={`px-2.5 py-1 text-xs rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                  viewMode === 'plan'
                    ? 'bg-white text-slate-900 shadow-2xs font-semibold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                តារាងផែនការ (១.១)
              </button>
              <button
                type="button"
                onClick={() => setViewMode('official-template')}
                className={`px-2.5 py-1 text-xs rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                  viewMode === 'official-template'
                    ? 'bg-white text-blue-900 shadow-2xs font-semibold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                គំរូទម្រង់ ថ្នាក់ទី ៧ &amp; ៨–១២
              </button>
              {detectedSubjects.length > 0 && (
                <button
                  type="button"
                  onClick={() => setViewMode('subjects')}
                  className={`px-2.5 py-1 text-xs rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                    viewMode === 'subjects'
                      ? 'bg-white text-slate-900 shadow-2xs font-semibold'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  ពិន្ទុគ្រប់មុខវិជ្ជា ({detectedSubjects.length})
                </button>
              )}
              {source2ExactRows.length > 0 && source2ExactColumns.length > 0 && (
                <button
                  type="button"
                  onClick={() => setViewMode('source2-raw')}
                  className={`px-2.5 py-1 text-xs rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                    viewMode === 'source2-raw'
                      ? 'bg-white text-slate-900 shadow-2xs font-semibold'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  ប្រភពទី ២ ពេញ ({source2ExactRows.length} ជួរ · {source2ExactColumns.length} ជួរឈរ)
                </button>
              )}
            </div>

            <label className="inline-flex items-center gap-2 text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={skipAlreadySaved}
                onChange={(e) => setSkipAlreadySaved(e.target.checked)}
                className="rounded border-slate-300"
              />
              <span>រំលងសិស្សមានផែនការរួច</span>
            </label>
          </div>
        </div>

        {/* Loading / Official Template / Raw Source 2 / Empty / Data Table */}
        {viewMode === 'official-template' ? (
          <div className="space-y-4">
            {/* Student Picker & Template Mode Controls for Inline Official Form */}
            <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200/80 flex flex-wrap items-center justify-between gap-3 text-xs">
              <div className="flex flex-wrap items-center gap-3">
                <label className="inline-flex items-center gap-2">
                  <span className="font-semibold text-slate-700 whitespace-nowrap">
                    ជ្រើសសិស្សសម្រាប់បំពេញទម្រង់៖
                  </span>
                  <select
                    value={activeTemplateStudent ? activeTemplateStudent.key : '__blank__'}
                    onChange={(e) => setTemplateStudentKey(e.target.value)}
                    className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white max-w-[280px] focus:outline-none focus:ring-2 focus:ring-blue-700/20"
                  >
                    <option value="__blank__">— គំរូទម្រង់ទទេ (បំពេញដោយផ្ទាល់) —</option>
                    {filteredDrafts.map((d) => {
                      const detected = detectStudentPlanTemplateType(d.gradeClass);
                      return (
                        <option key={d.key} value={d.key}>
                          {d.studentId4 ? `[${d.studentId4}] ` : ''}
                          {d.studentName} · ថ្នាក់ {d.gradeClass} (
                          {detected === 'grade7' ? 'ទម្រង់ទី ៧' : 'ទម្រង់ ៨–១២'})
                        </option>
                      );
                    })}
                  </select>
                </label>

                <label className="inline-flex items-center gap-2">
                  <span className="text-slate-600 whitespace-nowrap">ជម្រើសទម្រង់៖</span>
                  <select
                    value={templateMode}
                    onChange={(e) =>
                      setTemplateMode(e.target.value as 'auto' | StudentPlanTemplateType)
                    }
                    className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-700/20"
                  >
                    <option value="auto">ស្វ័យប្រវត្តិតាមថ្នាក់ (ទី ៧ ឬ ៨–១២)</option>
                    <option value="grade7">បង្ហាញទម្រង់ថ្នាក់ទី ៧</option>
                    <option value="grade8_12">បង្ហាញទម្រង់ថ្នាក់ទី ៨ ដល់ ១២</option>
                  </select>
                </label>
              </div>

              <div className="flex items-center gap-3 text-slate-600 whitespace-nowrap">
                <span>
                  ថ្នាក់ទី ៧៖{' '}
                  <strong className="font-mono tabular-nums text-slate-900">
                    {templateGradeCounts.grade7}
                  </strong>{' '}
                  នាក់
                </span>
                <span aria-hidden="true">·</span>
                <span>
                  ថ្នាក់ទី ៨–១២៖{' '}
                  <strong className="font-mono tabular-nums text-slate-900">
                    {templateGradeCounts.grade8_12}
                  </strong>{' '}
                  នាក់
                </span>
              </div>
            </div>

            <OfficialStudentPlanSheet
              plan={activeTemplateStudent}
              templateTypeOverride={templateMode}
              schoolTitle={schoolTitle}
              schoolProfile={schoolProfile}
              studentIndex={activeTemplateStudentIndex >= 0 ? activeTemplateStudentIndex : undefined}
              totalStudents={activeTemplateStudent ? filteredDrafts.length : undefined}
              onPrevStudent={
                activeTemplateStudentIndex > 0
                  ? () => setTemplateStudentKey(filteredDrafts[activeTemplateStudentIndex - 1].key)
                  : undefined
              }
              onNextStudent={
                activeTemplateStudentIndex >= 0 &&
                activeTemplateStudentIndex < filteredDrafts.length - 1
                  ? () => setTemplateStudentKey(filteredDrafts[activeTemplateStudentIndex + 1].key)
                  : undefined
              }
              onTemplateTypeChange={(nextType) => setTemplateMode(nextType)}
            />
          </div>
        ) : isAutoSyncing && mergedDrafts.length === 0 && source2ExactRows.length === 0 ? (
          <div className="py-16 flex flex-col items-center justify-center text-center gap-3">
            <Loader2 className="w-7 h-7 text-blue-700 animate-spin" />
            <p className="text-sm font-semibold text-slate-800">
              កំពុងទាញទិន្នន័យសិស្ស (ប្រភពទី ១) និងពិន្ទុតាមមុខវិជ្ជា (ប្រភពទី ២) ដោយស្វ័យប្រវត្តិ...
            </p>
            <p className="text-xs text-slate-500">
              សូមរង់ចាំបន្តិច ប្រព័ន្ធកំពុងផ្គូផ្គងទិន្នន័យ និងរៀបចំផែនការសិស្ស ១ ឆ្នាំ។
            </p>
          </div>
        ) : viewMode === 'source2-raw' && source2ExactRows.length > 0 && source2ExactColumns.length > 0 ? (
          /* EXACT 1:1 VERBATIM MIRROR OF EVERY SINGLE ROW & EVERY SINGLE COLUMN FROM SOURCE 2 */
          (() => {
            const q = searchQuery.trim().toLowerCase();
            const visibleRawRows = q
              ? source2ExactRows.filter((r) =>
                  r.cells.some((c) => (c || '').toLowerCase().includes(q))
                )
              : source2ExactRows;
            return (
              <div className="space-y-2">
                <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
                  <span>
                    ទិន្នន័យដើមដូចគ្នា ១០០% នឹងប្រភពទី ២៖{' '}
                    <strong className="font-mono text-slate-900">{visibleRawRows.length}</strong> /{' '}
                    <strong className="font-mono text-slate-900">{source2ExactRows.length}</strong> ជួរដេក ·{' '}
                    <strong className="font-mono text-blue-700">{source2ExactColumns.length}</strong> ជួរឈរ
                  </span>
                </div>
                <div className="overflow-auto max-h-[560px] border border-slate-200/90 rounded-xl">
                  <table className="w-full text-xs text-left border-collapse">
                    <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
                      <tr>
                        <th className="px-2.5 py-3 font-mono text-slate-400 bg-slate-50 border-r border-slate-200 whitespace-nowrap">
                          ជួរ
                        </th>
                        {source2ExactColumns.map((col) => (
                          <th key={col.index} className="px-3 py-3 whitespace-nowrap bg-slate-50">
                            <span className="font-mono text-[10px] text-blue-700 mr-1">
                              [{col.colLetter}]
                            </span>
                            <span>{col.label}</span>
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 bg-white">
                      {visibleRawRows.map((r) => (
                        <tr key={r.sheetRowNum} className="hover:bg-blue-50/30">
                          <td className="px-2.5 py-2 font-mono tabular-nums text-slate-400 border-r border-slate-100 whitespace-nowrap">
                            {r.sheetRowNum}
                          </td>
                          {source2ExactColumns.map((col) => {
                            const val = (r.cells[col.index] || '').trim();
                            return (
                              <td
                                key={col.index}
                                className="px-3 py-2 text-slate-800 whitespace-nowrap max-w-[220px] truncate"
                                title={val}
                              >
                                {val || '—'}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            );
          })()
        ) : filteredDrafts.length === 0 ? (
          <div className="py-14 px-6 text-center bg-slate-50/70 rounded-xl border border-dashed border-slate-300 space-y-3">
            <Target className="w-8 h-8 text-slate-400 mx-auto" />
            <div className="space-y-1">
              <p className="text-sm font-bold text-slate-900">
                មិនមានទិន្នន័យសិស្សត្រូវនឹងតម្រងនេះទេ
              </p>
              <p className="text-xs text-slate-600 max-w-md mx-auto">
                សូមភ្ជាប់ Sheet ព័ត៌មានសិស្ស (ប្រភពទី ១) និង Sheet ពិន្ទុតាមមុខវិជ្ជា (ប្រភពទី ២) ឬប្ដូរតម្រងខាងលើ។
              </p>
            </div>
            <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
              <button
                type="button"
                onClick={() => onOpenSourceTab('students-source')}
                className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl cursor-pointer"
              >
                កំណត់ប្រភពទី ១ (សិស្ស)
              </button>
              <button
                type="button"
                onClick={() => onOpenSourceTab('scores-source')}
                className="px-4 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-xl cursor-pointer"
              >
                កំណត់ប្រភពទី ២ (ពិន្ទុតាមមុខវិជ្ជា)
              </button>
            </div>
          </div>
        ) : viewMode === 'subjects' && detectedSubjects.length > 0 ? (
          /* FULL PER-SUBJECT SCORE MATRIX FROM SOURCE 2 */
          <div className="overflow-x-auto border border-slate-200/90 rounded-xl">
            <table className="w-full text-xs text-left border-collapse">
              <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200">
                <tr>
                  <th className="px-3 py-3 w-10 text-center">ជ្រើស</th>
                  <th className="px-3 py-3 whitespace-nowrap">សិស្ស &amp; ថ្នាក់ (ប្រភពទី ១)</th>
                  {detectedSubjects.map((s) => (
                    <th key={s.subject} className="px-3 py-3 text-center whitespace-nowrap">
                      <span>{s.subject}</span>
                      <span className="block font-mono text-[10px] font-normal text-slate-400">
                        /{s.maxScore}
                      </span>
                    </th>
                  ))}
                  <th className="px-3 py-3 text-center whitespace-nowrap">ដើមឆ្នាំរួម</th>
                  <th className="px-3 py-3 whitespace-nowrap">គោលដៅ</th>
                  <th className="px-3 py-3 text-right whitespace-nowrap sticky right-0 bg-slate-50 border-l border-slate-200">
                    ឯកសារ ១.១
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 bg-white">
                {filteredDrafts.map((plan) => {
                  const isSelected = selectedKeys.has(plan.key);
                  const scoreBySubj = new Map(plan.subjectScores.map((s) => [s.subject, s]));
                  return (
                    <tr
                      key={plan.key}
                      className={`transition-colors ${
                        isSelected ? 'bg-blue-50/30 hover:bg-blue-50/50' : 'hover:bg-slate-50/70'
                      }`}
                    >
                      <td className="px-3 py-2.5 text-center">
                        <button
                          type="button"
                          onClick={() => toggleSelectOne(plan.key)}
                          aria-label={`ជ្រើស ${plan.studentName}`}
                          className="text-slate-500 hover:text-blue-700 cursor-pointer"
                        >
                          {isSelected ? (
                            <CheckSquare className="w-4 h-4 text-blue-700" />
                          ) : (
                            <Square className="w-4 h-4" />
                          )}
                        </button>
                      </td>
                      <td className="px-3 py-2.5 whitespace-nowrap">
                        <p className="font-semibold text-slate-900">{plan.studentName}</p>
                        <p className="text-[11px] text-slate-500">
                          {plan.studentId || '—'} · ថ្នាក់ {plan.gradeClass}
                        </p>
                      </td>
                      {detectedSubjects.map((s) => {
                        const hit = scoreBySubj.get(s.subject);
                        return (
                          <td
                            key={s.subject}
                            className="px-3 py-2.5 text-center font-mono tabular-nums whitespace-nowrap"
                          >
                            {hit ? (
                              <span
                                className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded border text-[11px] font-semibold ${getGradeBadgeClasses(
                                  hit.grade
                                )}`}
                              >
                                <span>{hit.rawScore}</span>
                                {hit.grade && <span className="opacity-80">·{hit.grade}</span>}
                              </span>
                            ) : (
                              <span className="text-slate-300">—</span>
                            )}
                          </td>
                        );
                      })}
                      <td className="px-3 py-2.5 text-center whitespace-nowrap">
                        <span
                          className={`font-mono font-bold ${getGradeTextClasses(plan.baselineGrade)}`}
                        >
                          {plan.baselineGrade ? `${plan.baselineGrade}` : '—'}
                          {plan.baselineScore ? ` (${plan.baselineScore})` : ''}
                        </span>
                      </td>
                      <td className="px-3 py-2.5 whitespace-nowrap text-slate-700 font-medium">
                        {plan.targetGrade}
                      </td>
                      <td className="px-3 py-2.5 text-right whitespace-nowrap sticky right-0 bg-white border-l border-slate-100">
                        <button
                          type="button"
                          onClick={() => openStudentModal(plan.key, 'official')}
                          className="px-2.5 py-1.5 text-xs font-medium text-blue-800 bg-blue-50 hover:bg-blue-100 rounded-lg inline-flex items-center gap-1 whitespace-nowrap cursor-pointer"
                        >
                          <FileText className="w-3.5 h-3.5" />
                          <span>បើកទម្រង់ ១.១</span>
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        ) : (
          /* STANDARD EDITABLE STUDENT PLAN TABLE WITH INLINE SOURCE 2 SUBJECT SCORES */
          <div className="overflow-x-auto border border-slate-200/90 rounded-xl">
            <table className="w-full text-xs text-left border-collapse min-w-[1060px]">
              <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200">
                <tr>
                  <th className="px-3 py-3 w-10 text-center">ជ្រើស</th>
                  <th className="px-3 py-3 w-48">សិស្ស &amp; ថ្នាក់ (ប្រភពទី ១)</th>
                  <th className="px-3 py-3 w-64">ពិន្ទុតាមមុខវិជ្ជា (ប្រភពទី ២)</th>
                  <th className="px-3 py-3 w-40">គោលដៅចុងឆ្នាំ</th>
                  <th className="px-3 py-3 w-48">មុខវិជ្ជាត្រូវពង្រឹង</th>
                  <th className="px-3 py-3">សកម្មភាពរៀនសូត្រប្រចាំខែ (១.១)</th>
                  <th className="px-3 py-3 w-28 text-right">ឯកសារ ១.១</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 bg-white">
                {filteredDrafts.map((plan) => {
                  const isSelected = selectedKeys.has(plan.key);
                  const sortedSubjects = [...plan.subjectScores].sort(
                    (a, b) => (a.pct ?? 999) - (b.pct ?? 999)
                  );
                  return (
                    <tr
                      key={plan.key}
                      className={`transition-colors ${
                        isSelected ? 'bg-blue-50/30 hover:bg-blue-50/50' : 'hover:bg-slate-50/70'
                      }`}
                    >
                      <td className="px-3 py-2.5 text-center align-top pt-3">
                        <button
                          type="button"
                          onClick={() => toggleSelectOne(plan.key)}
                          aria-label={`ជ្រើស ${plan.studentName}`}
                          className="text-slate-500 hover:text-blue-700 cursor-pointer"
                        >
                          {isSelected ? (
                            <CheckSquare className="w-4 h-4 text-blue-700" />
                          ) : (
                            <Square className="w-4 h-4" />
                          )}
                        </button>
                      </td>

                      <td className="px-3 py-2.5 align-top">
                        <div className="flex items-center gap-1.5 flex-wrap">
                          {plan.studentId4 && (
                            <span className="px-1.5 py-0.5 text-[10px] font-mono font-bold text-blue-900 bg-blue-50 border border-blue-200 rounded">
                              {plan.studentId4}
                            </span>
                          )}
                          <p className="font-semibold text-slate-900">{plan.studentName}</p>
                        </div>
                        <p className="text-[11px] text-slate-500 mt-0.5">
                          {!plan.studentId4 && (
                            <>
                              <span className="font-mono">{plan.studentId || '—'}</span>
                              <span aria-hidden="true"> · </span>
                            </>
                          )}
                          <span>{plan.gender}</span>
                          <span aria-hidden="true"> · </span>
                          <span className="font-medium text-slate-700">ថ្នាក់ {plan.gradeClass}</span>
                          <span aria-hidden="true"> · </span>
                          <span className="text-blue-700 font-medium">
                            {detectStudentPlanTemplateType(plan.gradeClass) === 'grade7'
                              ? 'ទម្រង់ទី ៧'
                              : 'ទម្រង់ ៨–១២'}
                          </span>
                        </p>
                        {plan.matchedSource3 && (
                          <p
                            className="text-[11px] text-violet-700 font-medium mt-0.5 truncate max-w-[190px]"
                            title={plan.source3Summary || 'ផ្គូផ្គងប្រភពទី ៣ តាមអត្តលេខ ៤ខ្ទង់'}
                          >
                            ✓ ប្រភពទី ៣៖ {plan.source3Summary || 'ផ្គូផ្គងរួច'}
                          </p>
                        )}
                        {plan.alreadySavedInP2 && (
                          <p className="text-[11px] text-emerald-700 font-medium mt-0.5">
                            ✓ មានផែនការក្នុង ន-០២ រួចហើយ
                          </p>
                        )}
                      </td>

                      <td className="px-3 py-2.5 align-top space-y-1.5">
                        <div className="flex items-center justify-between gap-2">
                          <p
                            className={`font-mono tabular-nums font-bold ${getGradeTextClasses(
                              plan.baselineGrade
                            )}`}
                          >
                            {plan.baselineGrade
                              ? `និទ្ទេស ${plan.baselineGrade}${plan.baselineScore ? ` · ${plan.baselineScore}` : ''}`
                              : plan.baselineScore || 'មិនទាន់មានពិន្ទុ'}
                          </p>
                          <span className="text-[10px] text-slate-500">
                            {PRIORITY_LABELS[plan.priority]}
                          </span>
                        </div>
                        {sortedSubjects.length > 0 && (
                          <div className="flex flex-wrap gap-1">
                            {sortedSubjects.slice(0, 6).map((s) => (
                              <span
                                key={s.subject}
                                title={`${s.subject}: ${s.rawScore}/${s.maxScore} (${s.pct ?? '—'}% · និទ្ទេស ${s.grade || '—'})`}
                                className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded border text-[10px] font-medium ${getGradeBadgeClasses(
                                  s.grade
                                )}`}
                              >
                                <span className="truncate max-w-[78px]">{s.subject}</span>
                                <span className="font-mono font-bold">{s.rawScore}</span>
                                {s.grade && <span className="font-mono opacity-80">{s.grade}</span>}
                              </span>
                            ))}
                            {sortedSubjects.length > 6 && (
                              <button
                                type="button"
                                onClick={() => openStudentModal(plan.key, 'summary')}
                                className="px-1.5 py-0.5 text-[10px] font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 rounded cursor-pointer"
                              >
                                +{sortedSubjects.length - 6} មុខវិជ្ជាទៀត
                              </button>
                            )}
                          </div>
                        )}
                      </td>

                      <td className="px-3 py-2.5 align-top">
                        <select
                          value={plan.targetGrade}
                          onChange={(e) =>
                            updateDraftField(plan.key, 'targetGrade', e.target.value)
                          }
                          className="w-full px-2 py-1.5 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-700/20 focus:border-blue-700"
                        >
                          {TARGET_GRADE_OPTIONS.map((opt) => (
                            <option key={opt} value={opt}>
                              {opt}
                            </option>
                          ))}
                        </select>
                      </td>

                      <td className="px-3 py-2.5 align-top">
                        <input
                          type="text"
                          value={plan.weakSubjects}
                          onChange={(e) =>
                            updateDraftField(plan.key, 'weakSubjects', e.target.value)
                          }
                          placeholder="មុខវិជ្ជាត្រូវពង្រឹង..."
                          className="w-full px-2.5 py-1.5 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-700/20 focus:border-blue-700"
                        />
                      </td>

                      <td className="px-3 py-2.5 align-top">
                        <input
                          type="text"
                          value={plan.actionPlan}
                          onChange={(e) =>
                            updateDraftField(plan.key, 'actionPlan', e.target.value)
                          }
                          className="w-full px-2.5 py-1.5 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-700/20 focus:border-blue-700"
                        />
                      </td>

                      <td className="px-3 py-2.5 align-top text-right">
                        <button
                          type="button"
                          onClick={() => openStudentModal(plan.key, 'official')}
                          className="px-2.5 py-1.5 text-xs font-medium text-blue-800 bg-blue-50 hover:bg-blue-100 rounded-lg inline-flex items-center gap-1 whitespace-nowrap cursor-pointer"
                        >
                          <FileText className="w-3.5 h-3.5" />
                          <span>បើកទម្រង់ ១.១</span>
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}

        {/* Missing P2_School_Plans Tab Warning */}
        {!hasP2Tab && (
          <div className="p-3.5 bg-amber-50 border border-amber-200 rounded-xl flex flex-wrap items-center justify-between gap-3 text-xs text-amber-900">
            <span>
              មិនទាន់មានផ្ទាំង P2_School_Plans (សៀវភៅ ន-០២) ក្នុងឯកសារសាលារៀនទេ។
            </span>
            <button
              type="button"
              onClick={onInitializeMissingTabs}
              className="px-3 py-1.5 bg-amber-700 hover:bg-amber-800 text-white rounded-lg font-semibold cursor-pointer"
            >
              បង្កើត Tabs ដែលខ្វះ
            </button>
          </div>
        )}

        {/* Bottom Batch Save + Official Template & Summary Excel/PDF Export Action Bar */}
        <div className="pt-4 border-t border-slate-200/80 flex flex-wrap items-center justify-between gap-4">
          <div className="flex flex-wrap items-center gap-2.5">
            <button
              type="button"
              onClick={handleBatchOfficialTemplatePdf}
              className="px-3.5 py-2 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer transition-colors"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>បោះពុម្ពគំរូ ១.១ (PDF ផ្តេក)</span>
            </button>
            <button
              type="button"
              onClick={handleBatchOfficialTemplateExcel}
              className="px-3.5 py-2 text-xs font-semibold text-emerald-900 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer transition-colors"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>Excel គំរូ ១.១</span>
            </button>
            <ExcelPdfToolbar
              compact
              onExportExcel={handleBatchExportExcel}
              onExportPdf={handleBatchExportPdf}
            />
            <span className="text-xs text-slate-500">
              បានជ្រើស{' '}
              <strong className="font-mono tabular-nums text-slate-900">
                {selectedPlans.length}
              </strong>{' '}
              ផែនការសិស្ស
            </span>
          </div>

          {p2Book && (
            <button
              type="button"
              disabled={!hasP2Tab || selectedPlans.length === 0}
              onClick={handleSaveSelectedToP2}
              className="px-5 py-2.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl shadow-xs inline-flex items-center gap-2 whitespace-nowrap cursor-pointer disabled:opacity-50 transition-colors"
            >
              <Save className="w-4 h-4" />
              <span>
                រក្សាទុកផែនការសិស្ស {selectedPlans.length} នាក់ ចូលសៀវភៅ ន-០២ (P2)
              </span>
            </button>
          )}
        </div>
      </div>

      {/* Individual Official MoEYS Appendix 1.1 Modal (Grade 7 & Grades 8-12 Official Form + P2 Summary) */}
      {previewPlan && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-4">
          <div
            className={`bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-h-[92vh] flex flex-col overflow-hidden animate-ui-modal ${
              modalTab === 'official' ? 'max-w-[1260px]' : 'max-w-3xl'
            }`}
          >
            <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
              <div>
                <p className="text-xs font-medium text-blue-700">
                  ឧបសម្ព័ន្ធ ១.១ · សៀវភៅ ន-០២ ·{' '}
                  {detectStudentPlanTemplateType(previewPlan.gradeClass) === 'grade7'
                    ? 'ទម្រង់សម្រាប់សិស្សថ្នាក់ទី ៧'
                    : 'ទម្រង់សម្រាប់សិស្សថ្នាក់ទី ៨ ដល់ ១២'}
                </p>
                <h4 className="text-base font-bold text-slate-900">
                  ផែនការរៀនសូត្រប្រចាំឆ្នាំរបស់សិស្ស — {previewPlan.studentName} (ថ្នាក់ {previewPlan.gradeClass})
                </h4>
              </div>

              <div className="flex items-center gap-2.5">
                <div className="inline-flex items-center p-1 bg-slate-100 rounded-xl">
                  <button
                    type="button"
                    onClick={() => setModalTab('official')}
                    className={`px-3 py-1.5 text-xs rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
                      modalTab === 'official'
                        ? 'bg-white text-blue-900 shadow-xs font-bold'
                        : 'text-slate-600 hover:text-slate-900 font-medium'
                    }`}
                  >
                    ទម្រង់ផ្លូវការ (ថ្នាក់ទី ៧ / ៨–១២)
                  </button>
                  <button
                    type="button"
                    onClick={() => setModalTab('summary')}
                    className={`px-3 py-1.5 text-xs rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
                      modalTab === 'summary'
                        ? 'bg-white text-slate-900 shadow-xs font-bold'
                        : 'text-slate-600 hover:text-slate-900 font-medium'
                    }`}
                  >
                    កែសម្រួលសង្ខេប ន-០២
                  </button>
                </div>

                <button
                  type="button"
                  onClick={() => setPreviewKey(null)}
                  aria-label="បិទផ្ទាំង"
                  className="p-2 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-xl cursor-pointer"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            {modalTab === 'official' ? (
              <div className="p-5 overflow-y-auto bg-slate-50/70">
                <OfficialStudentPlanSheet
                  plan={previewPlan}
                  templateTypeOverride={templateMode}
                  schoolTitle={schoolTitle}
                  schoolProfile={schoolProfile}
                  studentIndex={previewIndex >= 0 ? previewIndex : undefined}
                  totalStudents={previewIndex >= 0 ? filteredDrafts.length : undefined}
                  onPrevStudent={
                    previewIndex > 0
                      ? () => setPreviewKey(filteredDrafts[previewIndex - 1].key)
                      : undefined
                  }
                  onNextStudent={
                    previewIndex >= 0 && previewIndex < filteredDrafts.length - 1
                      ? () => setPreviewKey(filteredDrafts[previewIndex + 1].key)
                      : undefined
                  }
                />
              </div>
            ) : (
            <div className="p-6 overflow-y-auto space-y-5 text-xs">
              {/* Official Info Grid (Source 1) */}
              <div className="grid grid-cols-2 sm:grid-cols-3 gap-3 p-4 bg-slate-50 rounded-xl border border-slate-200/80">
                <div>
                  <p className="text-slate-500">គោត្តនាម-នាម</p>
                  <p className="font-bold text-slate-900 mt-0.5">{previewPlan.studentName}</p>
                </div>
                <div>
                  <p className="text-slate-500">អត្តលេខ / ភេទ</p>
                  <p className="font-mono text-slate-900 mt-0.5">
                    {previewPlan.studentId || '—'} · {previewPlan.gender}
                  </p>
                </div>
                <div>
                  <p className="text-slate-500">ថ្នាក់រៀន</p>
                  <p className="font-semibold text-slate-900 mt-0.5">{previewPlan.gradeClass}</p>
                </div>
                <div>
                  <p className="text-slate-500">អាណាព្យាបាល</p>
                  <p className="text-slate-900 mt-0.5">
                    {previewPlan.guardianName || '—'}
                    {previewPlan.guardianPhone ? ` (${previewPlan.guardianPhone})` : ''}
                  </p>
                </div>
                <div>
                  <p className="text-slate-500">ពិន្ទុ/និទ្ទេសដើមឆ្នាំរួម</p>
                  <p className="font-mono font-bold text-blue-900 mt-0.5">
                    {previewPlan.baselineLabel}
                  </p>
                </div>
                <div>
                  <p className="text-slate-500">កម្រិតអាទិភាព</p>
                  <p className="font-semibold text-slate-900 mt-0.5">
                    {PRIORITY_LABELS[previewPlan.priority]}
                  </p>
                </div>
              </div>

              {/* Per-Subject Score Breakdown Table from Source 2 */}
              {previewPlan.subjectScores.length > 0 && (
                <div className="space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <p className="font-bold text-slate-800 inline-flex items-center gap-1.5">
                      <Award className="w-4 h-4 text-emerald-700" />
                      <span>
                        ពិន្ទុតាមមុខវិជ្ជាដើមឆ្នាំ និងគោលដៅ (ទាញពីប្រភពទី ២ ·{' '}
                        {previewPlan.subjectScores.length} មុខវិជ្ជា)
                      </span>
                    </p>
                  </div>
                  <div className="overflow-x-auto border border-slate-200 rounded-xl">
                    <table className="w-full text-xs text-left border-collapse">
                      <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200">
                        <tr>
                          <th className="px-3 py-2">#</th>
                          <th className="px-3 py-2">មុខវិជ្ជា</th>
                          <th className="px-3 py-2 text-center">ពិន្ទុដើមឆ្នាំ</th>
                          <th className="px-3 py-2 text-center">ភាគរយ</th>
                          <th className="px-3 py-2 text-center">និទ្ទេស</th>
                          <th className="px-3 py-2 text-center">គោលដៅ</th>
                          <th className="px-3 py-2">ការវិភាគ</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {previewPlan.subjectScores.map((s, idx) => (
                          <tr key={s.subject} className="hover:bg-slate-50/70">
                            <td className="px-3 py-2 font-mono text-slate-400">{idx + 1}</td>
                            <td className="px-3 py-2 font-semibold text-slate-900">{s.subject}</td>
                            <td className="px-3 py-2 text-center font-mono tabular-nums text-slate-800">
                              {s.rawScore} <span className="text-slate-400">/ {s.maxScore}</span>
                            </td>
                            <td className="px-3 py-2 text-center font-mono tabular-nums text-slate-700">
                              {s.pct !== null ? `${s.pct}%` : '—'}
                            </td>
                            <td className="px-3 py-2 text-center">
                              <span
                                className={`inline-block px-2 py-0.5 font-mono font-bold rounded border ${getGradeBadgeClasses(
                                  s.grade
                                )}`}
                              >
                                {s.grade || '—'}
                              </span>
                            </td>
                            <td className="px-3 py-2 text-center font-mono font-bold text-blue-700">
                              {s.targetGrade}
                            </td>
                            <td className="px-3 py-2">
                              <span
                                className={
                                  s.needsSupport
                                    ? 'text-rose-700 font-medium'
                                    : 'text-emerald-700 font-medium'
                                }
                              >
                                {s.needsSupport ? 'ត្រូវបំប៉នបន្ថែម' : 'ជាប់ស្តង់ដា ABC'}
                              </span>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {/* Matched Source 3 Fields (Joined by 4-Digit Student ID) */}
              {previewPlan.matchedSource3 && previewPlan.source3Cells && (
                <div className="p-4 rounded-xl bg-violet-50/50 border border-violet-200/80 space-y-2">
                  <p className="font-bold text-violet-900 inline-flex items-center gap-1.5">
                    <BookOpen className="w-4 h-4 text-violet-700" />
                    <span>
                      ទិន្នន័យផ្គូផ្គងពីប្រភពទី ៣ (អត្តលេខ ៤ខ្ទង់៖ {previewPlan.studentId4})
                    </span>
                  </p>
                  <div className="grid grid-cols-2 sm:grid-cols-3 gap-2">
                    {Object.entries(previewPlan.source3Cells)
                      .filter(([, val]) => val !== '')
                      .map(([label, val]) => (
                        <div key={label} className="bg-white/90 border border-violet-100 rounded-lg px-2.5 py-1.5">
                          <p className="text-[10px] text-slate-500 truncate">{label}</p>
                          <p className="text-xs font-semibold text-slate-900 truncate" title={val}>
                            {val}
                          </p>
                        </div>
                      ))}
                  </div>
                </div>
              )}

              {/* Editable Plan Details */}
              <div className="space-y-3.5">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      គោលដៅនិទ្ទេសចុងឆ្នាំសិក្សា
                    </label>
                    <select
                      value={previewPlan.targetGrade}
                      onChange={(e) =>
                        updateDraftField(previewPlan.key, 'targetGrade', e.target.value)
                      }
                      className="w-full px-3 py-2 text-xs border border-slate-300 rounded-xl bg-white"
                    >
                      {TARGET_GRADE_OPTIONS.map((opt) => (
                        <option key={opt} value={opt}>
                          {opt}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      មុខវិជ្ជាត្រូវពង្រឹងបន្ថែម
                    </label>
                    <input
                      type="text"
                      value={previewPlan.weakSubjects}
                      onChange={(e) =>
                        updateDraftField(previewPlan.key, 'weakSubjects', e.target.value)
                      }
                      className="w-full px-3 py-2 text-xs border border-slate-300 rounded-xl bg-white"
                    />
                  </div>
                </div>

                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    ដំណាក់កាលគោលដៅប្រចាំខែ (ខែទី១ – ខែទី៩)
                  </label>
                  <input
                    type="text"
                    value={previewPlan.monthlyMilestones}
                    onChange={(e) =>
                      updateDraftField(previewPlan.key, 'monthlyMilestones', e.target.value)
                    }
                    className="w-full px-3 py-2 text-xs border border-slate-300 rounded-xl bg-white"
                  />
                </div>

                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    សកម្មភាពរៀនសូត្រប្រចាំខែ (ស្វ័យសិក្សា EdTech / ក្លឹបសិក្សា / បំប៉ន)
                  </label>
                  <textarea
                    rows={3}
                    value={previewPlan.actionPlan}
                    onChange={(e) =>
                      updateDraftField(previewPlan.key, 'actionPlan', e.target.value)
                    }
                    className="w-full px-3 py-2 text-xs border border-slate-300 rounded-xl bg-white"
                  />
                </div>
              </div>

              {/* Official 4 Signatories Preview */}
              <div className="pt-3 border-t border-slate-200 grid grid-cols-2 sm:grid-cols-4 gap-3 text-center text-[11px] text-slate-600">
                {['សិស្សសាមីខ្លួន', 'អាណាព្យាបាលសិស្ស', 'គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ'].map(
                  (role) => (
                    <div key={role} className="p-2.5 rounded-lg bg-slate-50 border border-slate-200/70">
                      <p className="font-semibold text-slate-800">{role}</p>
                      <p className="text-slate-400 mt-4">ហត្ថលេខា / ស្នាមមេដៃ</p>
                    </div>
                  )
                )}
              </div>
            </div>
            )}

            <div className="px-6 py-3.5 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3">
              <button
                type="button"
                onClick={() => setPreviewKey(null)}
                className="px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-xl cursor-pointer"
              >
                បិទ
              </button>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => exportSingleStudentPdf(previewPlan)}
                  className="px-4 py-2 text-xs font-semibold text-slate-800 bg-white border border-slate-300 hover:bg-slate-50 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
                >
                  <Printer className="w-3.5 h-3.5 text-rose-600" />
                  <span>បោះពុម្ព / PDF ឧបសម្ព័ន្ធ ១.១</span>
                </button>
                {p2Book && hasP2Tab && (
                  <button
                    type="button"
                    onClick={() => {
                      onSavePlansToP2(p2Book, [
                        mapStudentPlanToP2Row(previewPlan, planDate, monthPeriod),
                      ]);
                      setPreviewKey(null);
                    }}
                    className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
                  >
                    <Save className="w-3.5 h-3.5" />
                    <span>រក្សាទុកចូល ន-០២</span>
                  </button>
                )}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
