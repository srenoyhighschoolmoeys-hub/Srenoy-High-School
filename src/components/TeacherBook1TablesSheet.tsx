import React, { useEffect, useMemo, useState } from 'react';
import {
  Check,
  Download,
  FileSpreadsheet,
  Plus,
  Printer,
  RotateCcw,
  Save,
  Trash2,
  Users,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import {
  BookEntryRow,
  GovernanceBookConfig,
  SchoolProfile,
  StudentRecord,
} from '../types/governance';

function printHtmlDocument(title: string, bodyContent: string): void {
  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  document.body.appendChild(iframe);
  const doc = iframe.contentDocument || iframe.contentWindow?.document;
  if (!doc) {
    document.body.removeChild(iframe);
    return;
  }
  doc.open();
  doc.write(`<!doctype html><html lang="km"><head><meta charset="utf-8" /><title>${title}</title></head><body>${bodyContent}</body></html>`);
  doc.close();
  window.setTimeout(() => {
    try {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
    } finally {
      window.setTimeout(() => {
        if (iframe.parentNode) iframe.parentNode.removeChild(iframe);
      }, 1000);
    }
  }, 250);
}

export type TeacherBook1TableVariant =
  | 't1-app-1-2'
  | 't1-app-2-1'
  | 't1-app-2-2'
  | 't1-app-2-3'
  | 't1-app-2-4'
  | 't1-app-3-1'
  | 't1-app-3-2';

interface TeacherBook1TablesSheetProps {
  variant: TeacherBook1TableVariant;
  book: GovernanceBookConfig;
  students: StudentRecord[];
  entries: BookEntryRow[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  tabExists: boolean;
  onSaveToSheet?: (book: GovernanceBookConfig, values: Record<string, string>) => void;
}

const KH_DIGITS = ['០', '១', '២', '៣', '៤', '៥', '៦', '៧', '៨', '៩'];
const toKhNum = (n: number | string) =>
  String(n).replace(/[0-9]/g, (d) => KH_DIGITS[Number(d)] || d);

const MONTHS_10 = ['ខែ១', 'ខែ២', 'ខែ៣', 'ខែ៤', 'ខែ៥', 'ខែ៦', 'ខែ៧', 'ខែ៨', 'ខែ៩', 'ខែ១០'];
const GRADES_AF = ['A', 'B', 'C', 'D', 'E', 'F'] as const;
const PATHWAY_OPTIONS = [
  '១ គន្លងវិទ្យាសាស្រ្ត',
  '២ គន្លងវិទ្យាសាស្រ្តសង្គម',
  '៣ គន្លងអប់រំវិជ្ជាជីវៈ',
] as const;

const SIGNATORY_7_ROLES = [
  'ឈ្មោះសិស្ស',
  'ឈ្មោះអ្នកអាណាព្យាបាល',
  'ឈ្មោះគគថ',
  'ឈ្មោះមេភូមិ / ឃុំសង្កាត់',
  'ឈ្មោះគ្រូបន្ទុកថ្នាក់',
  'នាយក',
  'គគស',
];

function escHtml(v: string): string {
  return (v || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function pickStudentCell(student: StudentRecord | undefined, hints: string[]): string {
  if (!student?.extraFields) return '';
  for (const [k, v] of Object.entries(student.extraFields)) {
    const val = (v || '').trim();
    if (!val) continue;
    const low = k.toLowerCase();
    if (hints.some((h) => low.includes(h.toLowerCase()))) return val;
  }
  return '';
}

// =========================================================================
// State types per table variant (persisted in localStorage per school+variant)
// =========================================================================

interface Pathway12State {
  studentName: string;
  gender: string;
  gradeClass: string;
  guardianName: string;
  guardianGender: string;
  guardianPhone: string;
  cctName: string;
  cctGender: string;
  cctPhone: string;
  villageChiefName: string;
  villageChiefGender: string;
  villageChiefPhone: string;
  homeroomName: string;
  homeroomGender: string;
  homeroomPhone: string;
  // End-of-year Science & Social grades for G7..G11
  grades: Record<string, { science: string; social: string }>;
  // Pathway choice entering G10, G11, G12
  choices: Record<'g10' | 'g11' | 'g12', string>;
  // Signatory dates & names per block
  sigNames: Record<string, string>;
  sigDates: Record<string, string>;
}

interface StudentTrackRow {
  id: string;
  studentName: string;
  gender: string;
  c1: boolean; // មានកាលវិភាគ / មានតារាងជ្រើសរើសគន្លងអប់រំ
  c2: boolean; // មានហត្ថលេខាមាតាបិតា
  c3: boolean; // មានហត្ថលេខាគគថ
  months: boolean[]; // 10 months
}

interface TeacherTrackRow {
  id: string;
  teacherName: string;
  gradeClass: string;
  c1Count: string;
  c2Count: string;
  c3Count: string;
  note: string;
  months: boolean[]; // 10 months
}

interface ReportPeriodRow {
  period: string;
  col1: string;
  col2: string;
  col3: string;
  note: string;
}

const DEFAULT_PATHWAY_12: Pathway12State = {
  studentName: '',
  gender: '',
  gradeClass: '',
  guardianName: '',
  guardianGender: '',
  guardianPhone: '',
  cctName: '',
  cctGender: '',
  cctPhone: '',
  villageChiefName: '',
  villageChiefGender: '',
  villageChiefPhone: '',
  homeroomName: '',
  homeroomGender: '',
  homeroomPhone: '',
  grades: {
    g7: { science: '', social: '' },
    g8: { science: '', social: '' },
    g9: { science: '', social: '' },
    g10: { science: '', social: '' },
    g11: { science: '', social: '' },
  },
  choices: { g10: '', g11: '', g12: '' },
  sigNames: {},
  sigDates: {},
};

function makeEmptyStudentRows(count = 10): StudentTrackRow[] {
  return Array.from({ length: count }, (_, i) => ({
    id: `sr-${Date.now()}-${i}`,
    studentName: '',
    gender: '',
    c1: false,
    c2: false,
    c3: false,
    months: Array(10).fill(false),
  }));
}

function makeDefaultTeacherRows(classes: string[]): TeacherTrackRow[] {
  if (classes.length > 0) {
    return classes.map((cls, i) => ({
      id: `tr-${i}-${cls}`,
      teacherName: '',
      gradeClass: cls,
      c1Count: '',
      c2Count: '',
      c3Count: '',
      note: '',
      months: Array(10).fill(false),
    }));
  }
  return ['៧ក', '៧ខ', '៧គ', '៨ក', '៨ខ', '៩ក', '៩ខ'].map((cls, i) => ({
    id: `tr-def-${i}`,
    teacherName: '',
    gradeClass: cls,
    c1Count: '',
    c2Count: '',
    c3Count: '',
    note: '',
    months: Array(10).fill(false),
  }));
}

function makeDefaultReportRows(count: number): ReportPeriodRow[] {
  return Array.from({ length: count }, (_, i) => ({
    period: toKhNum(i + 1),
    col1: '',
    col2: '',
    col3: '',
    note: '',
  }));
}

export const TeacherBook1TablesSheet: React.FC<TeacherBook1TablesSheetProps> = ({
  variant,
  book,
  students,
  entries,
  schoolTitle,
  schoolProfile,
  tabExists,
  onSaveToSheet,
}) => {
  const activeStudents = useMemo(
    () => students.filter((s) => s.status !== 'ផ្អាកការសិក្សា' && s.status !== 'ផ្លាស់ចេញ'),
    [students]
  );

  const uniqueClasses = useMemo(() => {
    const set = new Set<string>();
    activeStudents.forEach((s) => {
      if (s.gradeClass.trim()) set.add(s.gradeClass.trim());
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  }, [activeStudents]);

  const storageKey = `moeys_t1_exact_v1_${variant}`;
  const displaySchool = schoolProfile?.schoolName || schoolTitle || 'សាលារៀន';
  const province = schoolProfile?.province || '......................................';
  const district = schoolProfile?.district || '......................................';

  const [selectedClass, setSelectedClass] = useState<string>('');
  const [selectedStudentId, setSelectedStudentId] = useState<string>('');
  const [statusMsg, setStatusMsg] = useState<string | null>(null);

  // Header metadata shared across 2.1, 2.2, 2.3, 2.4, 3.1, 3.2
  const [regionLabel, setRegionLabel] = useState<string>(district);
  const [classLabel, setClassLabel] = useState<string>('');
  const [lead1Name, setLead1Name] = useState<string>('');
  const [lead1Phone, setLead1Phone] = useState<string>('');
  const [lead2Name, setLead2Name] = useState<string>('');
  const [lead2Phone, setLead2Phone] = useState<string>('');
  const [lead3Name, setLead3Name] = useState<string>('');
  const [lead3Phone, setLead3Phone] = useState<string>('');

  // Variant-specific state
  const [pathway12, setPathway12] = useState<Pathway12State>(DEFAULT_PATHWAY_12);
  const [studentRows, setStudentRows] = useState<StudentTrackRow[]>(() => makeEmptyStudentRows(10));
  const [teacherRows, setTeacherRows] = useState<TeacherTrackRow[]>(() =>
    makeDefaultTeacherRows(uniqueClasses)
  );
  const [reportRows, setReportRows] = useState<ReportPeriodRow[]>(() =>
    makeDefaultReportRows(variant === 't1-app-3-1' ? 12 : 4)
  );

  // Load saved state when variant changes
  useEffect(() => {
    setStatusMsg(null);
    setSelectedStudentId('');
    setRegionLabel(schoolProfile?.district || '');
    setLead1Name(
      variant === 't1-app-3-1' || variant === 't1-app-3-2'
        ? schoolProfile?.principalName || ''
        : ''
    );
    setLead2Name(
      variant === 't1-app-3-1' || variant === 't1-app-3-2'
        ? schoolProfile?.smcChairName || ''
        : ''
    );
    setLead3Name(
      variant === 't1-app-2-2' || variant === 't1-app-2-4'
        ? schoolProfile?.smcChairName || ''
        : ''
    );
    setLead1Phone('');
    setLead2Phone('');
    setLead3Phone('');

    try {
      const raw = localStorage.getItem(storageKey);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed.regionLabel !== undefined) setRegionLabel(parsed.regionLabel);
        if (parsed.classLabel !== undefined) setClassLabel(parsed.classLabel);
        if (parsed.lead1Name !== undefined) setLead1Name(parsed.lead1Name);
        if (parsed.lead1Phone !== undefined) setLead1Phone(parsed.lead1Phone);
        if (parsed.lead2Name !== undefined) setLead2Name(parsed.lead2Name);
        if (parsed.lead2Phone !== undefined) setLead2Phone(parsed.lead2Phone);
        if (parsed.lead3Name !== undefined) setLead3Name(parsed.lead3Name);
        if (parsed.lead3Phone !== undefined) setLead3Phone(parsed.lead3Phone);
        if (variant === 't1-app-1-2' && parsed.pathway12) {
          setPathway12({ ...DEFAULT_PATHWAY_12, ...parsed.pathway12 });
          return;
        }
        if ((variant === 't1-app-2-1' || variant === 't1-app-2-3') && Array.isArray(parsed.studentRows)) {
          setStudentRows(parsed.studentRows);
          return;
        }
        if ((variant === 't1-app-2-2' || variant === 't1-app-2-4') && Array.isArray(parsed.teacherRows)) {
          setTeacherRows(parsed.teacherRows);
          return;
        }
        if ((variant === 't1-app-3-1' || variant === 't1-app-3-2') && Array.isArray(parsed.reportRows)) {
          setReportRows(parsed.reportRows);
          return;
        }
      }
    } catch {
      // ignore storage errors
    }

    // Fresh defaults
    setPathway12({
      ...DEFAULT_PATHWAY_12,
      sigNames: {
        'g10-5': schoolProfile?.principalName || '',
        'g10-6': schoolProfile?.smcChairName || '',
        'g11-5': schoolProfile?.principalName || '',
        'g11-6': schoolProfile?.smcChairName || '',
        'g12-5': schoolProfile?.principalName || '',
        'g12-6': schoolProfile?.smcChairName || '',
      },
    });
    setStudentRows(makeEmptyStudentRows(10));
    setTeacherRows(makeDefaultTeacherRows(uniqueClasses));
    setReportRows(makeDefaultReportRows(variant === 't1-app-3-1' ? 12 : 4));
  }, [variant, storageKey, schoolProfile?.district, schoolProfile?.principalName, schoolProfile?.smcChairName]);

  // Auto-save to localStorage
  useEffect(() => {
    try {
      const payload: Record<string, unknown> = {
        regionLabel,
        classLabel,
        lead1Name,
        lead1Phone,
        lead2Name,
        lead2Phone,
        lead3Name,
        lead3Phone,
      };
      if (variant === 't1-app-1-2') payload.pathway12 = pathway12;
      if (variant === 't1-app-2-1' || variant === 't1-app-2-3') payload.studentRows = studentRows;
      if (variant === 't1-app-2-2' || variant === 't1-app-2-4') payload.teacherRows = teacherRows;
      if (variant === 't1-app-3-1' || variant === 't1-app-3-2') payload.reportRows = reportRows;
      localStorage.setItem(storageKey, JSON.stringify(payload));
    } catch {
      // ignore
    }
  }, [
    storageKey,
    variant,
    regionLabel,
    classLabel,
    lead1Name,
    lead1Phone,
    lead2Name,
    lead2Phone,
    lead3Name,
    lead3Phone,
    pathway12,
    studentRows,
    teacherRows,
    reportRows,
  ]);

  const studentsInSelectedClass = useMemo(() => {
    if (!selectedClass) return activeStudents;
    return activeStudents.filter((s) => s.gradeClass.trim() === selectedClass);
  }, [activeStudents, selectedClass]);

  // Pick single student for 1.2
  const handlePickStudent12 = (studentId: string) => {
    setSelectedStudentId(studentId);
    const st = activeStudents.find((s) => s.studentId === studentId);
    if (!st) return;
    const gName =
      st.guardianName ||
      pickStudentCell(st, ['អាណាព្យាបាល', 'ឪពុក', 'ម្តាយ', 'guardian', 'parent']);
    const gPhone =
      st.guardianPhone || pickStudentCell(st, ['ទូរស័ព្ទ', 'លេខទំនាក់ទំនង', 'phone']);
    setPathway12((prev) => ({
      ...prev,
      studentName: st.fullName,
      gender: st.gender,
      gradeClass: st.gradeClass,
      guardianName: gName || prev.guardianName,
      guardianPhone: gPhone || prev.guardianPhone,
      sigNames: {
        ...prev.sigNames,
        'g10-0': st.fullName,
        'g10-1': gName || prev.guardianName,
        'g11-0': st.fullName,
        'g11-1': gName || prev.guardianName,
        'g12-0': st.fullName,
        'g12-1': gName || prev.guardianName,
      },
    }));
    setStatusMsg(`បានបំពេញព័ត៌មានសិស្ស «${st.fullName}» (${st.gradeClass}) ពីប្រភពទី ១ រួចរាល់។`);
  };

  // Populate whole class for 2.1 or 2.3
  const handlePopulateWholeClass = () => {
    const list = selectedClass ? studentsInSelectedClass : activeStudents.slice(0, 60);
    if (list.length === 0) return;
    setClassLabel(selectedClass || list[0]?.gradeClass || '');
    setStudentRows(
      list.map((st, idx) => ({
        id: `sr-s1-${st.studentId}-${idx}`,
        studentName: st.fullName,
        gender: st.gender,
        c1: false,
        c2: false,
        c3: false,
        months: Array(10).fill(false),
      }))
    );
    setStatusMsg(
      `បានទាញបញ្ជីសិស្សចំនួន ${list.length} នាក់ (${selectedClass || 'គ្រប់ថ្នាក់'}) ចូលតារាងរួចរាល់។`
    );
  };

  // Populate all classes from Source 1 for 2.2 or 2.4
  const handlePopulateAllClasses = () => {
    if (uniqueClasses.length === 0) return;
    setTeacherRows(
      uniqueClasses.map((cls, i) => {
        const count = activeStudents.filter((s) => s.gradeClass.trim() === cls).length;
        return {
          id: `tr-s1-${i}-${cls}`,
          teacherName: '',
          gradeClass: cls,
          c1Count: String(count),
          c2Count: '',
          c3Count: '',
          note: '',
          months: Array(10).fill(false),
        };
      })
    );
    setStatusMsg(`បានទាញថ្នាក់រៀនទាំង ${uniqueClasses.length} ថ្នាក់ពីប្រភពទី ១ ចូលតារាងរួចរាល់។`);
  };

  // Auto-calculate 3.1 / 3.2 from live Sheet entries
  const handleAutoComputeReportFromSheet = () => {
    const totalStudents = Math.max(activeStudents.length, entries.length, 1);
    const isMonthly = variant === 't1-app-3-1';
    const count = isMonthly ? 12 : 4;
    const nextRows: ReportPeriodRow[] = Array.from({ length: count }, (_, idx) => {
      const num = idx + 1;
      const kh = toKhNum(num);
      const matched = entries.filter((e) => {
        const mp = (e.values.monthPeriod || '').trim();
        if (isMonthly) {
          return mp.includes(`ខែទី${kh}`) || mp.includes(`ខែទី${num}`) || mp.includes(`ខែ${kh}`);
        }
        return mp.includes(`ត្រីមាសទី${kh}`) || mp.includes(`ត្រីមាសទី${num}`);
      });
      if (matched.length === 0) {
        return { period: kh, col1: '', col2: '', col3: '', note: '' };
      }
      const c1 = matched.filter((e) =>
        isMonthly
          ? (e.values.hasSchedule || '').includes('មាន') || (e.values.hasSchedule || '').includes('✓')
          : Boolean((e.values.educationPathway || '').trim())
      ).length;
      const c2 = matched.filter(
        (e) => (e.values.parentSigned || '').includes('មាន') || (e.values.parentSigned || '').includes('✓')
      ).length;
      const c3 = matched.filter(
        (e) => (e.values.cctSigned || '').includes('មាន') || (e.values.cctSigned || '').includes('✓')
      ).length;
      const fmt = (n: number) => `${n} (${Math.round((n / totalStudents) * 1000) / 10}%)`;
      return {
        period: kh,
        col1: fmt(c1),
        col2: fmt(c2),
        col3: fmt(c3),
        note: `ផ្អែកលើ ${matched.length} កំណត់ត្រា`,
      };
    });
    setReportRows(nextRows);
    setStatusMsg(`បានគណនាតារាងរបាយការណ៍ស្វ័យប្រវត្តិពីទិន្នន័យ Sheet (${entries.length} កំណត់ត្រា)។`);
  };

  // Export Excel (.xlsx)
  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    let aoa: (string | number)[][] = [];
    let fileSuffix: string = variant;

    if (variant === 't1-app-1-2') {
      fileSuffix = 'ឧបសម្ព័ន្ធ_១.២_គន្លងអប់រំ';
      aoa = [
        ['ព្រះរាជាណាចក្រកម្ពុជា'],
        ['ជាតិ សាសនា ព្រះមហាក្សត្រ'],
        ['ឧបសម្ព័ន្ធ ១.២ — តារាងសម្រាប់ជំនួយក្នុងការជ្រើសរើសគន្លងអប់រំរបស់សិស្ស'],
        ['សាលារៀន', displaySchool, 'ថ្នាក់ទី', pathway12.gradeClass],
        ['ឈ្មោះសិស្ស', pathway12.studentName, 'ភេទ', pathway12.gender],
        ['អ្នកអាណាព្យាបាល', pathway12.guardianName, 'ទំនាក់ទំនង', pathway12.guardianPhone],
        ['ឈ្មោះគគថ', pathway12.cctName, 'ទំនាក់ទំនង', pathway12.cctPhone],
        ['ឈ្មោះមេភូមិ', pathway12.villageChiefName, 'ទំនាក់ទំនង', pathway12.villageChiefPhone],
        ['ឈ្មោះគ្រូបន្ទុកថ្នាក់', pathway12.homeroomName, 'ទំនាក់ទំនង', pathway12.homeroomPhone],
        [],
        ['កម្រិតថ្នាក់', 'និទ្ទេសវិទ្យាសាស្ត្រ', 'និទ្ទេសវិទ្យាសាស្ត្រសង្គម', 'ជម្រើសគន្លងអប់រំ'],
        ['ថ្នាក់ទី ៧', pathway12.grades.g7?.science || '', pathway12.grades.g7?.social || '', ''],
        ['ថ្នាក់ទី ៨', pathway12.grades.g8?.science || '', pathway12.grades.g8?.social || '', ''],
        ['ថ្នាក់ទី ៩ → ចូលទី១០', pathway12.grades.g9?.science || '', pathway12.grades.g9?.social || '', pathway12.choices.g10 || ''],
        ['ថ្នាក់ទី ១០ → ចូលទី១១', pathway12.grades.g10?.science || '', pathway12.grades.g10?.social || '', pathway12.choices.g11 || ''],
        ['ថ្នាក់ទី ១១ → ចូលទី១២', pathway12.grades.g11?.science || '', pathway12.grades.g11?.social || '', pathway12.choices.g12 || ''],
      ];
    } else if (variant === 't1-app-2-1' || variant === 't1-app-2-3') {
      const is21 = variant === 't1-app-2-1';
      fileSuffix = is21 ? 'ឧបសម្ព័ន្ធ_២.១_សិស្សកាលវិភាគ' : 'ឧបសម្ព័ន្ធ_២.៣_សិស្សគន្លងអប់រំ';
      aoa = [
        [is21 ? 'ឧបសម្ព័ន្ធ ២.១ — បញ្ជីកត់ត្រាឈ្មោះសិស្សអនុវត្តកាលវិភាគរៀន និងជួយការងារផ្ទះ' : 'ឧបសម្ព័ន្ធ ២.៣ — បញ្ជីកត់ត្រាឈ្មោះសិស្សបានធ្វើតារាងជ្រើសរើសគន្លងអប់រំ'],
        ['សាលារៀន', displaySchool, 'ថ្នាក់ទី', classLabel, 'គ្រូបន្ទុកថ្នាក់', lead1Name],
        [
          'ល.រ',
          'ឈ្មោះសិស្ស',
          'ភេទ',
          is21 ? 'មានកាលវិភាគ (√)' : 'មានតារាងជ្រើសរើសគន្លងអប់រំ (√)',
          'មានហត្ថលេខាមាតាបិតា (√)',
          'មានហត្ថលេខាគគថ (√)',
          ...MONTHS_10,
        ],
        ...studentRows.map((r, i) => [
          i + 1,
          r.studentName,
          r.gender,
          r.c1 ? '√' : '',
          r.c2 ? '√' : '',
          r.c3 ? '√' : '',
          ...r.months.map((m) => (m ? '√' : '')),
        ]),
      ];
    } else if (variant === 't1-app-2-2' || variant === 't1-app-2-4') {
      const is22 = variant === 't1-app-2-2';
      fileSuffix = is22 ? 'ឧបសម្ព័ន្ធ_២.២_គ្រូកាលវិភាគ' : 'ឧបសម្ព័ន្ធ_២.៤_គ្រូគន្លងអប់រំ';
      aoa = [
        [is22 ? 'ឧបសម្ព័ន្ធ ២.២ — បញ្ជីកត់ត្រាឈ្មោះគ្រូបន្ទុកថ្នាក់ជួយសិស្សអនុវត្តកាលវិភាគរៀន' : 'ឧបសម្ព័ន្ធ ២.៤ — បញ្ជីកត់ត្រាឈ្មោះគ្រូបន្ទុកថ្នាក់ជួយសិស្សឆ្លុះបញ្ចាំងលទ្ធផលសិក្សា'],
        ['សាលារៀន', displaySchool, 'នាយករងរដ្ឋបាល', lead1Name, 'ប្រធាន គគស', lead3Name],
        [
          'ល.រ',
          'ឈ្មោះគ្រូបន្ទុកថ្នាក់',
          'ថ្នាក់',
          is22 ? 'ចំនួនសិស្សមានកាលវិភាគ' : 'ចំនួនសិស្សមានធ្វើតារាងជ្រើសរើសគន្លងអប់រំ',
          'ចំនួនសិស្សមានការដឹងឮពីមាតាបិតា',
          'ចំនួនសិស្សមានហត្ថលេខាដឹងឮពីគគថ',
          'សម្គាល់',
          ...MONTHS_10,
        ],
        ...teacherRows.map((r, i) => [
          i + 1,
          r.teacherName,
          r.gradeClass,
          r.c1Count,
          r.c2Count,
          r.c3Count,
          r.note,
          ...r.months.map((m) => (m ? '√' : '')),
        ]),
      ];
    } else {
      const is31 = variant === 't1-app-3-1';
      fileSuffix = is31 ? 'ឧបសម្ព័ន្ធ_៣.១_របាយការណ៍កាលវិភាគ' : 'ឧបសម្ព័ន្ធ_៣.២_របាយការណ៍គន្លងអប់រំ';
      aoa = [
        [is31 ? 'ឧបសម្ព័ន្ធ ៣.១ — របាយការណ៍សាលារៀន ស្ដីពីលទ្ធផលសិស្សអនុវត្តកាលវិភាគរៀន' : 'ឧបសម្ព័ន្ធ ៣.២ — របាយការណ៍សាលារៀន ស្ដីពីលទ្ធផលសិស្សធ្វើតារាងជ្រើសរើសគន្លងអប់រំ'],
        ['សាលារៀន', displaySchool, 'នាយកសាលា', lead1Name, 'ប្រធាន គគស', lead2Name],
        [
          is31 ? 'ខែ' : 'ត្រីមាស',
          is31 ? 'ចំនួន និង%សិស្សបានប្រើប្រាស់កាលវិភាគ (√)' : 'ចំនួន និង%សិស្សបានធ្វើតារាងជ្រើសរើសគន្លងអប់រំ (√)',
          is31 ? 'ចំនួន និង%មានហត្ថលេខាមាតាបិតា (√)' : 'ចំនួន និង%មានហត្ថលេខាអ្នកអាណាព្យាបាល (√)',
          is31 ? 'ចំនួន និង%មានហត្ថលេខា គគថ (√)' : 'ចំនួន និង%មានហត្ថលេខាអ្នកពាក់ព័ន្ធ (√)',
          'សម្គាល់',
        ],
        ...reportRows.map((r) => [r.period, r.col1, r.col2, r.col3, r.note]),
      ];
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
    XLSX.writeFile(wb, `គ-០១_${fileSuffix}_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  // Export Official A4 PDF (verbatim Book 1 layout)
  const handlePrintPdf = () => {
    const isLandscape =
      variant === 't1-app-2-1' ||
      variant === 't1-app-2-2' ||
      variant === 't1-app-2-3' ||
      variant === 't1-app-2-4';

    const commonStyle = `
      @page { size: A4 ${isLandscape ? 'landscape' : 'portrait'}; margin: 10mm 11mm; }
      body { font-family: 'Khmer OS Siemreap', 'Battambang', 'Noto Sans Khmer', sans-serif; color: #000; font-size: 10.5pt; line-height: 1.45; margin: 0; }
      .moul { font-family: 'Khmer OS Muol Light', 'Moul', serif; }
      .center { text-align: center; }
      .bold { font-weight: 700; }
      table { width: 100%; border-collapse: collapse; margin-top: 8px; }
      th, td { border: 1px solid #000; padding: 3.5px 4px; font-size: 9.2pt; vertical-align: middle; }
      th { background: #f3f6fa; font-weight: 700; text-align: center; }
      .c { text-align: center; }
      .sigs { display: flex; justify-content: space-between; margin-top: 16px; text-align: center; font-size: 9.5pt; }
      .sig-box { flex: 1; padding: 0 6px; }
      .line-info { font-size: 10pt; margin: 2px 0; }
      .grade-active { font-weight: 700; border: 1.2px solid #000; border-radius: 999px; padding: 0 4px; }
    `;

    let bodyHtml = '';
    let docTitle = 'សៀវភៅគ្រូទី១';

    if (variant === 't1-app-1-2') {
      docTitle = 'ឧបសម្ព័ន្ធ ១.២ — តារាងជ្រើសរើសគន្លងអប់រំរបស់សិស្ស';
      const renderGradesLine = (label: string, key: string) => {
        const g = pathway12.grades[key] || { science: '', social: '' };
        const sci = GRADES_AF.map((l) =>
          g.science === l ? `<span class="grade-active">${l}</span>` : l
        ).join(' / ');
        const soc = GRADES_AF.map((l) =>
          g.social === l ? `<span class="grade-active">${l}</span>` : l
        ).join(' / ');
        return `
          <div style="margin-top:6px;">
            <div class="bold">${label}</div>
            <div>និទ្ទេសមុខវិជ្ជាវិទ្យាសាស្រ្ត ៖ ${sci} &nbsp;&nbsp;&nbsp; និទ្ទេសមុខវិជ្ជាវិទ្យាសាស្រ្តសង្គម ៖ ${soc}</div>
          </div>
        `;
      };
      const renderChoiceBlock = (title: string, blockKey: 'g10' | 'g11' | 'g12') => {
        const chosen = pathway12.choices[blockKey];
        return `
          <div style="margin-top:8px; border:1px solid #000; padding:6px 8px;">
            <div class="bold center">${title} (សូមគូសសញ្ញា √ ក្នុងវង់ក្រចក)</div>
            <div style="display:flex; justify-content:space-around; margin:6px 0;">
              ${PATHWAY_OPTIONS.map((opt) => `<span>${opt} ៖ ( ${chosen === opt ? '<strong>√</strong>' : '&nbsp;&nbsp;'} )</span>`).join('')}
            </div>
            <table>
              <tbody>
                ${SIGNATORY_7_ROLES.map(
                  (role, idx) => `
                  <tr>
                    <td style="width:24%;">ថ្ងៃទី ${escHtml(pathway12.sigDates[`${blockKey}-${idx}`] || '........ ខែ ........ ឆ្នាំ ........')}</td>
                    <td style="width:24%;">${role}</td>
                    <td style="width:26%;">${escHtml(pathway12.sigNames[`${blockKey}-${idx}`] || '')}</td>
                    <td style="width:26%;">ហត្ថលេខា / ស្នាមមេដៃ</td>
                  </tr>
                `
                ).join('')}
              </tbody>
            </table>
          </div>
        `;
      };

      bodyHtml = `
        <div class="center moul" style="font-size:11pt;">ព្រះរាជាណាចក្រកម្ពុជា</div>
        <div class="center moul" style="font-size:10.5pt;">ជាតិ សាសនា ព្រះមហាក្សត្រ</div>
        <div style="display:flex; justify-content:space-between; margin-top:4px;">
          <div class="bold">អនុវិ/វិទ្យាល័យ៖ ${escHtml(displaySchool)}</div>
          <div class="bold">ឧបសម្ព័ន្ធ ១.២</div>
        </div>
        <div class="center bold" style="font-size:11pt; margin:6px 0;">
          តារាងសម្រាប់ជំនួយក្នុងការជ្រើសរើសគន្លងអប់រំរបស់សិស្ស<br/>
          នៅកម្រិតមធ្យមសិក្សាបឋមភូមិ និងបន្តបន្ទាប់ នៅកម្រិតមធ្យមសិក្សាទុតិយភូមិ
        </div>
        <div class="line-info">ឈ្មោះសិស្ស ៖ <strong>${escHtml(pathway12.studentName || '........................')}</strong> &nbsp; ភេទ ៖ ${escHtml(pathway12.gender || '........')} &nbsp; រៀនថ្នាក់ទី ៖ ${escHtml(pathway12.gradeClass || '........')}</div>
        <div class="line-info">ឈ្មោះអ្នកអាណាព្យាបាល ៖ ${escHtml(pathway12.guardianName || '........................')} &nbsp; ភេទ ៖ ${escHtml(pathway12.guardianGender || '........')} &nbsp; លេខទំនាក់ទំនង ៖ ${escHtml(pathway12.guardianPhone || '........................')}</div>
        <div class="line-info"><strong>អ្នកសម្របសម្រួល៖</strong> គគថ៖ ${escHtml(pathway12.cctName || '................')} (${escHtml(pathway12.cctPhone || '........')}) · មេភូមិ៖ ${escHtml(pathway12.villageChiefName || '................')} · គ្រូបន្ទុកថ្នាក់៖ ${escHtml(pathway12.homeroomName || '................')} (${escHtml(pathway12.homeroomPhone || '........')})</div>
        <hr style="border:0; border-top:1px solid #000; margin:6px 0;" />
        ${renderGradesLine('លទ្ធផលសិក្សានៅដំណាច់ឆ្នាំសិក្សា នៅពេលរៀនថ្នាក់ទី ៧ (ទាញលទ្ធផលចេញពីក្នុងអាប់)', 'g7')}
        ${renderGradesLine('លទ្ធផលសិក្សានៅដំណាច់ឆ្នាំសិក្សា នៅពេលរៀនថ្នាក់ទី ៨ (ទាញលទ្ធផលចេញពីក្នុងអាប់)', 'g8')}
        ${renderGradesLine('លទ្ធផលសិក្សានៅដំណាច់ឆ្នាំសិក្សា នៅពេលរៀនថ្នាក់ទី ៩ (ទាញលទ្ធផលចេញពីក្នុងអាប់)', 'g9')}
        ${renderChoiceBlock('ការជ្រើសរើសគន្លងអប់រំរបស់សិស្ស នៅពេលចូលរៀនថ្នាក់ទី ១០', 'g10')}
        ${renderGradesLine('លទ្ធផលសិក្សានៅដំណាច់ឆ្នាំសិក្សា នៅពេលរៀនថ្នាក់ទី ១០ (ទាញលទ្ធផលចេញពីក្នុងអាប់)', 'g10')}
        ${renderChoiceBlock('ការជ្រើសរើសគន្លងអប់រំរបស់សិស្ស នៅពេលចូលរៀនថ្នាក់ទី ១១', 'g11')}
        ${renderGradesLine('លទ្ធផលសិក្សានៅដំណាច់ឆ្នាំសិក្សា នៅពេលរៀនថ្នាក់ទី ១១ (ទាញលទ្ធផលចេញពីក្នុងអាប់)', 'g11')}
        ${renderChoiceBlock('ការជ្រើសរើសគន្លងអប់រំរបស់សិស្ស នៅពេលចូលរៀនថ្នាក់ទី ១២', 'g12')}
        <p style="margin-top:8px; font-size:9.5pt;"><strong>សម្គាល់៖</strong> តារាងជ្រើសរើសគន្លងអប់រំរបស់សិស្ស ត្រូវធ្វើមួយឆ្នាំម្តង ពេលសិស្សចូលរៀននៅដើមឆ្នាំសិក្សាថ្មី។</p>
      `;
    } else if (variant === 't1-app-2-1' || variant === 't1-app-2-3') {
      const is21 = variant === 't1-app-2-1';
      docTitle = is21 ? 'ឧបសម្ព័ន្ធ ២.១' : 'ឧបសម្ព័ន្ធ ២.៣';
      bodyHtml = `
        <div class="center moul">ព្រះរាជាណាចក្រកម្ពុជា<br/>ជាតិ សាសនា ព្រះមហាក្សត្រ</div>
        <div style="display:flex; justify-content:space-between; margin-top:4px; font-size:9.5pt;">
          <div>រាជធានីខេត្ត ៖ ${escHtml(province)} · សាលារៀន ៖ <strong>${escHtml(displaySchool)}</strong> · តំបន់ ៖ ${escHtml(regionLabel || district)}</div>
          <div class="bold">${docTitle}</div>
        </div>
        <div class="center bold" style="font-size:11pt; margin:6px 0;">
          ${is21 ? 'បញ្ជី / តារាងកត់ត្រាឈ្មោះសិស្សអនុវត្តកាលវិភាគរៀន និងជួយការងារផ្ទះប្រចាំសប្តាហ៍តាមខែ' : 'បញ្ជី / តារាងកត់ត្រាឈ្មោះសិស្សបានធ្វើតារាងជ្រើសរើសគន្លងអប់រំ'}
        </div>
        <div class="line-info">
          ថ្នាក់ទី ៖ <strong>${escHtml(classLabel || '............')}</strong> &nbsp;|&nbsp;
          គ្រូបន្ទុកថ្នាក់ ៖ ${escHtml(lead1Name || '........................')} (${escHtml(lead1Phone || '................')}) &nbsp;|&nbsp;
          ប្រធានក្រុមប្រឹក្សាសិស្សថ្នាក់ ៖ ${escHtml(lead2Name || '........................')} &nbsp;|&nbsp;
          ប្រធានគគថ ៖ ${escHtml(lead3Name || '........................')}
        </div>
        <table>
          <thead>
            <tr>
              <th rowspan="2" style="width:28px;">លរ</th>
              <th rowspan="2" style="min-width:130px;">ឈ្មោះសិស្ស</th>
              <th rowspan="2" style="width:40px;">ភេទ</th>
              <th rowspan="2" style="width:65px;">${is21 ? 'មានកាលវិភាគ (√)' : 'មានតារាងគន្លងអប់រំ (√)'}</th>
              <th rowspan="2" style="width:65px;">មានហត្ថលេខាមាតាបិតា (√)</th>
              <th rowspan="2" style="width:60px;">មានហត្ថលេខាគគថ (√)</th>
              <th colspan="10">${is21 ? 'សិស្សបានធ្វើបច្ចុប្បន្នភាពកាលវិភាគរៀនសូត្រប្រចាំខែ ផ្អែកលទ្ធផលតេស្តស្តង់ដាម៉ត់ចត់ប្រចាំខែ គូសសញ្ញា (√)' : 'សិស្សបានពិនិត្យលទ្ធផលសិក្សា ទៅនឹងផែនការរៀនសូត្រប្រចាំខែ ដោយផ្អែកលើលទ្ធផលតេស្តស្តង់ដាក្នុងអាប់ គូសសញ្ញា (√)'}</th>
            </tr>
            <tr>
              ${MONTHS_10.map((m) => `<th>${m}</th>`).join('')}
            </tr>
          </thead>
          <tbody>
            ${studentRows
              .map(
                (r, idx) => `
              <tr>
                <td class="c">${toKhNum(idx + 1)}</td>
                <td>${escHtml(r.studentName)}</td>
                <td class="c">${escHtml(r.gender)}</td>
                <td class="c bold">${r.c1 ? '√' : ''}</td>
                <td class="c bold">${r.c2 ? '√' : ''}</td>
                <td class="c bold">${r.c3 ? '√' : ''}</td>
                ${r.months.map((m) => `<td class="c bold">${m ? '√' : ''}</td>`).join('')}
              </tr>
            `
              )
              .join('')}
          </tbody>
        </table>
        <div class="sigs">
          <div class="sig-box">បានពិនិត្យត្រឹមត្រូវ<br/>ថ្ងៃ...... ខែ...... ឆ្នាំ...... ព.ស.២៥៦...<br/><strong>គណៈកម្មការគ្រប់គ្រងថ្នាក់រៀន</strong></div>
          <div class="sig-box">បានឃើញ និងឯកភាព<br/>ថ្ងៃ...... ខែ...... ឆ្នាំ...... ព.ស.២៥៦...<br/><strong>នាយកសាលា</strong></div>
          <div class="sig-box">ថ្ងៃ...... ខែ...... ឆ្នាំ...... ព.ស.២៥៦...<br/>....................... ថ្ងៃទី..... ខែ..... ឆ្នាំ២០២...<br/><strong>គ្រូទទួលបន្ទុកថ្នាក់</strong></div>
        </div>
      `;
    } else if (variant === 't1-app-2-2' || variant === 't1-app-2-4') {
      const is22 = variant === 't1-app-2-2';
      docTitle = is22 ? 'ឧបសម្ព័ន្ធ ២.២' : 'ឧបសម្ព័ន្ធ ២.៤';
      bodyHtml = `
        <div class="center moul">ព្រះរាជាណាចក្រកម្ពុជា<br/>ជាតិ សាសនា ព្រះមហាក្សត្រ</div>
        <div style="display:flex; justify-content:space-between; margin-top:4px; font-size:9.5pt;">
          <div>រាជធានីខេត្ត ៖ ${escHtml(province)} · សាលារៀន ៖ <strong>${escHtml(displaySchool)}</strong> · តំបន់ ៖ ${escHtml(regionLabel || district)}</div>
          <div class="bold">${docTitle}</div>
        </div>
        <div class="center bold" style="font-size:11pt; margin:6px 0;">
          ${is22 ? 'បញ្ជី / តារាងកត់ត្រាឈ្មោះគ្រូបន្ទុកថ្នាក់ជួយសិស្សអនុវត្តកាលវិភាគរៀន និងជួយការងារផ្ទះប្រចាំសប្តាហ៍តាមខែ' : 'បញ្ជី / តារាងកត់ត្រាឈ្មោះគ្រូបន្ទុកថ្នាក់ជួយសិស្សក្នុងការឆ្លុះបញ្ចាំងលទ្ធផលសិក្សាប្រចាំខែ ទៅនឹងផែនការរៀនសូត្រប្រចាំខែ'}
        </div>
        <div class="line-info">
          នាយករងរដ្ឋបាល ៖ ${escHtml(lead1Name || '........................')} (${escHtml(lead1Phone || '................')}) &nbsp;|&nbsp;
          ប្រធានក្រុមប្រឹក្សាសិស្សសាលា ៖ ${escHtml(lead2Name || '........................')} &nbsp;|&nbsp;
          ប្រធានគគស ៖ ${escHtml(lead3Name || '........................')}
        </div>
        <table>
          <thead>
            <tr>
              <th rowspan="2" style="width:26px;">លរ</th>
              <th rowspan="2" style="min-width:115px;">ឈ្មោះគ្រូបន្ទុកថ្នាក់</th>
              <th rowspan="2" style="width:48px;">ថ្នាក់</th>
              <th rowspan="2" style="width:65px;">${is22 ? 'ចំនួនសិស្សមានកាលវិភាគ' : 'ចំនួនសិស្សមានតារាងគន្លងអប់រំ'}</th>
              <th rowspan="2" style="width:65px;">ចំនួនសិស្សមានការដឹងឮពីមាតាបិតា</th>
              <th rowspan="2" style="width:65px;">ចំនួនសិស្សមានហត្ថលេខាគគថ</th>
              <th rowspan="2" style="width:65px;">សម្គាល់</th>
              <th colspan="10">${is22 ? 'គ្រូបន្ទុកថ្នាក់ធ្វើការជាមួយតំណាងក្រុមប្រឹក្សាសិស្ស តាមដានសិស្សធ្វើបច្ចុប្បន្នភាពកាលវិភាគប្រចាំខែ (√)' : 'គ្រូបន្ទុកថ្នាក់ធ្វើការជាមួយតំណាងក្រុមប្រឹក្សាសិស្សថ្នាក់រៀន ពិនិត្យតាមដាន និងផ្ទៀងផ្ទាត់ សិស្សបានធ្វើបច្ចុប្បន្នភាពផែនការរៀនសូត្រ (√)'}</th>
            </tr>
            <tr>
              ${MONTHS_10.map((m) => `<th>${m}</th>`).join('')}
            </tr>
          </thead>
          <tbody>
            ${teacherRows
              .map(
                (r, idx) => `
              <tr>
                <td class="c">${toKhNum(idx + 1)}</td>
                <td>${escHtml(r.teacherName)}</td>
                <td class="c bold">${escHtml(r.gradeClass)}</td>
                <td class="c">${escHtml(r.c1Count)}</td>
                <td class="c">${escHtml(r.c2Count)}</td>
                <td class="c">${escHtml(r.c3Count)}</td>
                <td>${escHtml(r.note)}</td>
                ${r.months.map((m) => `<td class="c bold">${m ? '√' : ''}</td>`).join('')}
              </tr>
            `
              )
              .join('')}
          </tbody>
        </table>
        <div class="sigs">
          <div class="sig-box">បានពិនិត្យត្រឹមត្រូវ<br/>ថ្ងៃ...... ខែ...... ឆ្នាំ...... ព.ស.២៥៦...<br/><strong>នាយកសាលា</strong></div>
          <div class="sig-box">បានឃើញ និងឯកភាព<br/>ថ្ងៃ...... ខែ...... ឆ្នាំ...... ព.ស.២៥៦...<br/><strong>ប្រធានគណៈកម្មការគ្រប់គ្រងសាលារៀន</strong></div>
          <div class="sig-box">ថ្ងៃ...... ខែ...... ឆ្នាំ...... ព.ស.២៥៦...<br/>....................... ថ្ងៃទី..... ខែ..... ឆ្នាំ២០២...<br/><strong>នាយករងរដ្ឋបាល</strong></div>
        </div>
      `;
    } else {
      const is31 = variant === 't1-app-3-1';
      docTitle = is31 ? 'ឧបសម្ព័ន្ធ ៣.១' : 'ឧបសម្ព័ន្ធ ៣.២';
      bodyHtml = `
        <div class="center moul">ព្រះរាជាណាចក្រកម្ពុជា<br/>ជាតិ សាសនា ព្រះមហាក្សត្រ</div>
        <div style="display:flex; justify-content:space-between; margin-top:4px; font-size:9.5pt;">
          <div>រាជធានីខេត្ត ៖ ${escHtml(province)}<br/>សាលារៀន ៖ <strong>${escHtml(displaySchool)}</strong><br/>តំបន់ ៖ ${escHtml(regionLabel || district)}</div>
          <div class="bold">${docTitle}</div>
        </div>
        <div class="center bold" style="font-size:11pt; margin:8px 0 4px;">
          របាយការណ៍សាលារៀន<br/>
          ${is31 ? 'ស្ដីពីការកត់ត្រា និងរាយការណ៍លទ្ធផលនៃការជួយសិស្សអនុវត្តកាលវិភាគរៀន និងជួយការងារផ្ទះ' : 'ស្ដីពីការកត់ត្រា និងរាយការណ៍លទ្ធផលនៃការជួយសិស្សធ្វើតារាងជ្រើសរើសគន្លងអប់រំ'}
        </div>
        <div class="center" style="font-size:9.2pt; margin-bottom:8px;">
          (របាយការណ៍នេះ សម្រាប់រាយការណ៍ទៅការិយាល័យអប់រំ យុវជន និងកីឡានៃរដ្ឋបាលក្រុង ស្រុក ខណ្ឌ និងអ្នកពាក់ព័ន្ធ តាមពេលវេលាកំណត់)
        </div>
        <div class="line-info">ឈ្មោះនាយក ៖ ${escHtml(lead1Name || '........................................')} &nbsp;&nbsp; លេខទូរស័ព្ទ ៖ ${escHtml(lead1Phone || '........................................')}</div>
        <div class="line-info">ឈ្មោះគគស ៖ ${escHtml(lead2Name || '........................................')} &nbsp;&nbsp; លេខទូរស័ព្ទ ៖ ${escHtml(lead2Phone || '........................................')}</div>
        <table>
          <thead>
            <tr>
              <th rowspan="2" style="width:52px;">${is31 ? 'ខែ' : 'ត្រីមាស'}</th>
              <th colspan="3">${is31 ? 'សិស្សអនុវត្តកាលវិភាគរៀន និងជួយការងារផ្ទះប្រចាំសប្តាហ៍តាមខែ' : 'សិស្សធ្វើតារាងជ្រើសរើសគន្លងអប់រំ ជាមួយអ្នកអាណាព្យាបាល និងមានការដឹងឮពីសាលារៀន និងសហគមន៍'}</th>
              <th rowspan="2" style="width:18%;">សម្គាល់</th>
            </tr>
            <tr>
              <th>${is31 ? 'ចំនួន និង%សិស្ស បានប្រើប្រាស់កាលវិភាគរៀន និងជួយការងារផ្ទះប្រចាំសប្តាហ៍ (√)' : 'ចំនួន និង%សិស្ស បានធ្វើតារាងជ្រើសរើសគន្លងអប់រំ (√)'}</th>
              <th>${is31 ? 'ចំនួន និង%កាលវិភាគរបស់សិស្ស មានហត្ថលេខាពីមាតាបិតា / អ្នកអាណាព្យាបាល (√)' : 'ចំនួន និង% តារាងជ្រើសរើសគន្លងអប់រំ របស់សិស្សមានហត្ថលេខាអ្នកអាណាព្យាបាល (√)'}</th>
              <th>${is31 ? 'ចំនួន និង%កាលវិភាគរបស់សិស្ស មានហត្ថលេខាដឹងឮពីគណៈកម្មការគ្រប់គ្រងថ្នាក់រៀន (√)' : 'ចំនួន និង% តារាងជ្រើសរើសគន្លងអប់រំ របស់សិស្សមានហត្ថលេខាអ្នកពាក់ព័ន្ធ (√)'}</th>
            </tr>
          </thead>
          <tbody>
            ${reportRows
              .map(
                (r) => `
              <tr>
                <td class="c bold">${escHtml(r.period)}</td>
                <td class="c">${escHtml(r.col1)}</td>
                <td class="c">${escHtml(r.col2)}</td>
                <td class="c">${escHtml(r.col3)}</td>
                <td>${escHtml(r.note)}</td>
              </tr>
            `
              )
              .join('')}
          </tbody>
        </table>
        <div class="sigs">
          <div class="sig-box">បានឃើញ និងឯកភាព<br/>ថ្ងៃ...... ខែ...... ឆ្នាំ...... ព.ស.២៥៦...<br/><strong>ប្រធានគណៈកម្មការគ្រប់គ្រងសាលារៀន</strong></div>
          <div class="sig-box">ថ្ងៃ...... ខែ...... ឆ្នាំ...... ព.ស.២៥៦...<br/>....................... ថ្ងៃទី..... ខែ..... ឆ្នាំ២០២...<br/><strong>នាយកសាលា</strong></div>
        </div>
      `;
    }

    printHtmlDocument(docTitle, `<style>${commonStyle}</style>${bodyHtml}`);
  };

  // Save summary record into T1_Study_Schedule Google Sheet
  const handleSaveToSheet = () => {
    if (!onSaveToSheet || !tabExists) return;
    const today = new Date().toISOString().slice(0, 10);
    if (variant === 't1-app-1-2') {
      if (!pathway12.studentName.trim()) {
        setStatusMsg('សូមបញ្ចូល ឬជ្រើសរើសឈ្មោះសិស្សជាមុនសិន។');
        return;
      }
      const chosen = pathway12.choices.g12 || pathway12.choices.g11 || pathway12.choices.g10 || 'គន្លងវិទ្យាសាស្ត្រ';
      onSaveToSheet(book, {
        date: today,
        monthPeriod: 'ត្រីមាសទី១',
        studentName: pathway12.studentName.trim(),
        gender: pathway12.gender.includes('ស្រី') ? 'ស្រី' : 'ប្រុស',
        gradeClass: pathway12.gradeClass.trim() || selectedClass || '—',
        hasSchedule: 'មាន (✓)',
        parentSigned: 'មាន (✓)',
        cctSigned: 'មាន (✓)',
        educationPathway: chosen.replace(/^[១២៣]\s*/, ''),
        monthlyStatus: 'អនុវត្តបានល្អ',
        homeroomTeacher: pathway12.homeroomName.trim(),
        note: `[ឧបសម្ព័ន្ធ ១.២] ទី៧(${pathway12.grades.g7?.science || '-'}/${pathway12.grades.g7?.social || '-'}) ទី៨(${pathway12.grades.g8?.science || '-'}/${pathway12.grades.g8?.social || '-'}) ទី៩(${pathway12.grades.g9?.science || '-'}/${pathway12.grades.g9?.social || '-'}) → ${chosen}`,
      });
      return;
    }

    if (variant === 't1-app-2-1' || variant === 't1-app-2-3') {
      const filled = studentRows.filter((r) => r.studentName.trim());
      const c1 = filled.filter((r) => r.c1).length;
      const c2 = filled.filter((r) => r.c2).length;
      const c3 = filled.filter((r) => r.c3).length;
      onSaveToSheet(book, {
        date: today,
        monthPeriod: 'ខែទី១',
        studentName: `បញ្ជីសរុបថ្នាក់ ${classLabel || selectedClass || '—'} (${filled.length} នាក់)`,
        gender: 'ប្រុស',
        gradeClass: classLabel || selectedClass || '—',
        hasSchedule: c1 > 0 ? 'មាន (✓)' : 'មិនទាន់មាន',
        parentSigned: c2 > 0 ? 'មាន (✓)' : 'មិនទាន់មាន',
        cctSigned: c3 > 0 ? 'មាន (✓)' : 'មិនទាន់មាន',
        educationPathway: 'គន្លងវិទ្យាសាស្ត្រ',
        monthlyStatus: 'អនុវត្តបានល្អ',
        homeroomTeacher: lead1Name.trim(),
        note: `[${variant === 't1-app-2-1' ? 'ឧបសម្ព័ន្ធ ២.១' : 'ឧបសម្ព័ន្ធ ២.៣'}] សរុប ${filled.length} នាក់ · មានឯកសារ=${c1} · ហត្ថលេខាអាណាព្យាបាល=${c2} · ហត្ថលេខាគគថ=${c3}`,
      });
      return;
    }

    if (variant === 't1-app-2-2' || variant === 't1-app-2-4') {
      const filled = teacherRows.filter((r) => r.gradeClass.trim() || r.teacherName.trim());
      onSaveToSheet(book, {
        date: today,
        monthPeriod: 'ខែទី១',
        studentName: `សរុបគ្រូបន្ទុកថ្នាក់ (${filled.length} ថ្នាក់)`,
        gender: 'ប្រុស',
        gradeClass: 'ទូទាំងសាលា',
        hasSchedule: 'មាន (✓)',
        parentSigned: 'មាន (✓)',
        cctSigned: 'មាន (✓)',
        educationPathway: 'គន្លងវិទ្យាសាស្ត្រ',
        monthlyStatus: 'អនុវត្តបានល្អ',
        homeroomTeacher: lead1Name.trim(),
        note: `[${variant === 't1-app-2-2' ? 'ឧបសម្ព័ន្ធ ២.២' : 'ឧបសម្ព័ន្ធ ២.៤'}] តាមដានគ្រូបន្ទុកថ្នាក់ចំនួន ${filled.length} ថ្នាក់`,
      });
      return;
    }

    const filledPeriods = reportRows.filter((r) => r.col1.trim() || r.col2.trim() || r.col3.trim());
    onSaveToSheet(book, {
      date: today,
      monthPeriod: variant === 't1-app-3-1' ? 'ខែទី១' : 'ត្រីមាសទី១',
      studentName: `របាយការណ៍សាលារៀន (${displaySchool})`,
      gender: 'ប្រុស',
      gradeClass: 'ទូទាំងសាលា',
      hasSchedule: 'មាន (✓)',
      parentSigned: 'មាន (✓)',
      cctSigned: 'មាន (✓)',
      educationPathway: 'គន្លងវិទ្យាសាស្ត្រ',
      monthlyStatus: 'អនុវត្តបានល្អ',
      homeroomTeacher: lead1Name.trim(),
      note: `[${variant === 't1-app-3-1' ? 'ឧបសម្ព័ន្ធ ៣.១' : 'ឧបសម្ព័ន្ធ ៣.២'}] បានបំពេញ ${filledPeriods.length} វគ្គ · នាយក៖ ${lead1Name || '—'}`,
    });
  };

  // ==================== SHARED ACTION TOOLBAR ====================
  const renderToolbar = () => (
    <div className="no-print bg-white border border-slate-200 rounded-2xl p-4 space-y-3">
      <div className="flex flex-wrap items-center justify-between gap-2.5">
        <div className="flex flex-wrap items-center gap-2">
          {(variant === 't1-app-1-2' || variant === 't1-app-2-1' || variant === 't1-app-2-3') && (
            <select
              value={selectedClass}
              onChange={(e) => {
                setSelectedClass(e.target.value);
                setSelectedStudentId('');
              }}
              className="px-3 py-1.5 text-xs font-medium text-slate-800 bg-slate-50 border border-slate-200 rounded-xl"
            >
              <option value="">គ្រប់ថ្នាក់ ({activeStudents.length} នាក់)</option>
              {uniqueClasses.map((cls) => (
                <option key={cls} value={cls}>
                  ថ្នាក់ {cls}
                </option>
              ))}
            </select>
          )}

          {variant === 't1-app-1-2' && (
            <select
              value={selectedStudentId}
              onChange={(e) => handlePickStudent12(e.target.value)}
              className="px-3 py-1.5 text-xs font-medium text-slate-800 bg-white border border-slate-200 rounded-xl max-w-[260px]"
            >
              <option value="">ជ្រើសរើសសិស្សពីប្រភពទី ១...</option>
              {studentsInSelectedClass.slice(0, 300).map((s) => (
                <option key={s.studentId} value={s.studentId}>
                  {s.fullName} ({s.gradeClass} · {s.gender})
                </option>
              ))}
            </select>
          )}

          {(variant === 't1-app-2-1' || variant === 't1-app-2-3') && (
            <button
              type="button"
              onClick={handlePopulateWholeClass}
              disabled={activeStudents.length === 0}
              className="px-3 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-xl inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
            >
              <Users className="w-3.5 h-3.5" />
              <span>ទាញសិស្សទាំងថ្នាក់ពីប្រភពទី ១</span>
            </button>
          )}

          {(variant === 't1-app-2-2' || variant === 't1-app-2-4') && (
            <button
              type="button"
              onClick={handlePopulateAllClasses}
              disabled={uniqueClasses.length === 0}
              className="px-3 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-xl inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
            >
              <Users className="w-3.5 h-3.5" />
              <span>ទាញថ្នាក់ទាំង {uniqueClasses.length} ពីប្រភពទី ១</span>
            </button>
          )}

          {(variant === 't1-app-3-1' || variant === 't1-app-3-2') && (
            <button
              type="button"
              onClick={handleAutoComputeReportFromSheet}
              className="px-3 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              <span>បូកសរុបស្វ័យប្រវត្តិពី Sheet ({entries.length})</span>
            </button>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleExportExcel}
            className="px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-200 hover:bg-emerald-100 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>Excel</span>
          </button>

          <button
            type="button"
            onClick={handlePrintPdf}
            className="px-3 py-1.5 text-xs font-semibold text-slate-800 bg-white border border-slate-200 hover:bg-slate-50 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
          >
            <Printer className="w-3.5 h-3.5" />
            <span>បោះពុម្ព PDF A4</span>
          </button>

          <button
            type="button"
            onClick={() => {
              localStorage.removeItem(storageKey);
              setPathway12(DEFAULT_PATHWAY_12);
              setStudentRows(makeEmptyStudentRows(10));
              setTeacherRows(makeDefaultTeacherRows(uniqueClasses));
              setReportRows(makeDefaultReportRows(variant === 't1-app-3-1' ? 12 : 4));
              setStatusMsg('បានសម្អាតតារាងរួចរាល់។');
            }}
            className="px-2.5 py-1.5 text-xs font-medium text-slate-600 bg-white border border-slate-200 hover:bg-slate-50 rounded-xl inline-flex items-center gap-1 cursor-pointer"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            <span>សម្អាត</span>
          </button>

          {onSaveToSheet && (
            <button
              type="button"
              onClick={handleSaveToSheet}
              disabled={!tabExists}
              className="px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-700 rounded-xl inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
            >
              <Save className="w-3.5 h-3.5" />
              <span>រក្សាទុកចូល Sheet</span>
            </button>
          )}
        </div>
      </div>

      {statusMsg && (
        <p className="text-xs text-emerald-700 bg-emerald-50 border border-emerald-200/70 rounded-xl px-3 py-2">
          {statusMsg}
        </p>
      )}
    </div>
  );

  // ==================== VARIANT 1: ឧបសម្ព័ន្ធ ១.២ (Education Pathway Selection) ====================
  if (variant === 't1-app-1-2') {
    const renderGradeSelector = (label: string, key: string) => {
      const val = pathway12.grades[key] || { science: '', social: '' };
      return (
        <div className="border border-slate-300 rounded-lg p-3 bg-slate-50/50 space-y-2">
          <p className="text-xs sm:text-sm font-bold text-slate-900">{label}</p>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5 text-xs">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="font-medium text-slate-700 mr-1">និទ្ទេសមុខវិជ្ជាវិទ្យាសាស្រ្ត ៖</span>
              {GRADES_AF.map((g) => (
                <button
                  key={g}
                  type="button"
                  onClick={() =>
                    setPathway12((prev) => ({
                      ...prev,
                      grades: { ...prev.grades, [key]: { ...val, science: val.science === g ? '' : g } },
                    }))
                  }
                  className={`w-7 h-7 rounded-full font-mono font-bold text-xs border transition-colors cursor-pointer ${
                    val.science === g
                      ? 'bg-blue-700 text-white border-blue-700'
                      : 'bg-white text-slate-700 border-slate-300 hover:border-blue-400'
                  }`}
                >
                  {g}
                </button>
              ))}
            </div>
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="font-medium text-slate-700 mr-1">និទ្ទេសមុខវិជ្ជាវិទ្យាសាស្រ្តសង្គម ៖</span>
              {GRADES_AF.map((g) => (
                <button
                  key={g}
                  type="button"
                  onClick={() =>
                    setPathway12((prev) => ({
                      ...prev,
                      grades: { ...prev.grades, [key]: { ...val, social: val.social === g ? '' : g } },
                    }))
                  }
                  className={`w-7 h-7 rounded-full font-mono font-bold text-xs border transition-colors cursor-pointer ${
                    val.social === g
                      ? 'bg-emerald-700 text-white border-emerald-700'
                      : 'bg-white text-slate-700 border-slate-300 hover:border-emerald-400'
                  }`}
                >
                  {g}
                </button>
              ))}
            </div>
          </div>
        </div>
      );
    };

    const renderPathwayChoiceBlock = (title: string, blockKey: 'g10' | 'g11' | 'g12') => (
      <div className="border-2 border-slate-800 rounded-lg p-3.5 space-y-3 bg-white">
        <div className="text-center border-b border-slate-200 pb-2">
          <p className="text-xs sm:text-sm font-bold text-slate-950">{title}</p>
          <p className="text-[11px] text-slate-500">សូមគូសសញ្ញា (√) ក្នុងប្រអប់ជម្រើសគន្លងអប់រំ</p>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
          {PATHWAY_OPTIONS.map((opt) => {
            const active = pathway12.choices[blockKey] === opt;
            return (
              <button
                key={opt}
                type="button"
                onClick={() =>
                  setPathway12((prev) => ({
                    ...prev,
                    choices: { ...prev.choices, [blockKey]: active ? '' : opt },
                  }))
                }
                className={`px-3 py-2.5 rounded-lg border text-xs font-semibold flex items-center justify-between gap-2 transition-colors cursor-pointer ${
                  active
                    ? 'bg-blue-50 border-blue-600 text-blue-950'
                    : 'bg-white border-slate-300 text-slate-800 hover:bg-slate-50'
                }`}
              >
                <span>{opt}</span>
                <span
                  className={`w-5 h-5 rounded border flex items-center justify-center shrink-0 ${
                    active ? 'bg-blue-600 border-blue-600 text-white' : 'border-slate-400 bg-white'
                  }`}
                >
                  {active && <Check className="w-3.5 h-3.5" />}
                </span>
              </button>
            );
          })}
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr className="bg-slate-100 text-slate-800">
                <th className="border border-slate-400 px-2 py-1.5 w-36">ថ្ងៃទី ខែ ឆ្នាំ</th>
                <th className="border border-slate-400 px-2 py-1.5 w-44">តួនាទី</th>
                <th className="border border-slate-400 px-2 py-1.5">ឈ្មោះ</th>
                <th className="border border-slate-400 px-2 py-1.5 w-36">ហត្ថលេខា / ស្នាមមេដៃ</th>
              </tr>
            </thead>
            <tbody>
              {SIGNATORY_7_ROLES.map((role, idx) => (
                <tr key={role}>
                  <td className="border border-slate-300 p-1">
                    <input
                      type="text"
                      value={pathway12.sigDates[`${blockKey}-${idx}`] || ''}
                      onChange={(e) =>
                        setPathway12((prev) => ({
                          ...prev,
                          sigDates: { ...prev.sigDates, [`${blockKey}-${idx}`]: e.target.value },
                        }))
                      }
                      placeholder="ថ្ងៃ... ខែ... ឆ្នាំ..."
                      className="w-full px-1.5 py-1 text-xs bg-transparent focus:bg-blue-50/40 focus:outline-none"
                    />
                  </td>
                  <td className="border border-slate-300 px-2 py-1 font-medium text-slate-700 bg-slate-50/50">
                    {role}
                  </td>
                  <td className="border border-slate-300 p-1">
                    <input
                      type="text"
                      value={pathway12.sigNames[`${blockKey}-${idx}`] || ''}
                      onChange={(e) =>
                        setPathway12((prev) => ({
                          ...prev,
                          sigNames: { ...prev.sigNames, [`${blockKey}-${idx}`]: e.target.value },
                        }))
                      }
                      placeholder="បំពេញឈ្មោះ..."
                      className="w-full px-1.5 py-1 text-xs bg-transparent focus:bg-blue-50/40 focus:outline-none"
                    />
                  </td>
                  <td className="border border-slate-300 px-2 py-1 text-center text-slate-400">
                    .......................
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    );

    return (
      <div className="space-y-4">
        {renderToolbar()}
        <div className="bg-white border border-slate-300 rounded-2xl p-5 sm:p-7 space-y-5 shadow-xs">
          {/* Official Header */}
          <div className="text-center space-y-0.5">
            <p className="text-sm font-bold text-slate-950">ព្រះរាជាណាចក្រកម្ពុជា</p>
            <p className="text-xs font-semibold text-slate-800">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
            <div className="flex items-center justify-between text-xs pt-2">
              <span className="font-semibold text-slate-800">អនុវិ/វិទ្យាល័យ៖ {displaySchool}</span>
              <span className="font-mono font-bold text-blue-900">ឧបសម្ព័ន្ធ ១.២</span>
            </div>
            <h3 className="text-sm sm:text-base font-bold text-slate-950 pt-2">
              តារាងសម្រាប់ជំនួយក្នុងការជ្រើសរើសគន្លងអប់រំរបស់សិស្ស
            </h3>
            <p className="text-xs text-slate-600">
              នៅកម្រិតមធ្យមសិក្សាបឋមភូមិ និងបន្តបន្ទាប់ នៅកម្រិតមធ្យមសិក្សាទុតិយភូមិ
            </p>
          </div>

          {/* Student & Facilitators Info */}
          <div className="grid grid-cols-1 md:grid-cols-3 gap-2.5 text-xs border-y border-slate-200 py-4">
            <label className="space-y-1">
              <span className="text-slate-600 font-medium">ឈ្មោះសិស្ស</span>
              <input
                type="text"
                value={pathway12.studentName}
                onChange={(e) => setPathway12((p) => ({ ...p, studentName: e.target.value }))}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg"
              />
            </label>
            <label className="space-y-1">
              <span className="text-slate-600 font-medium">ភេទ</span>
              <input
                type="text"
                value={pathway12.gender}
                onChange={(e) => setPathway12((p) => ({ ...p, gender: e.target.value }))}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg"
              />
            </label>
            <label className="space-y-1">
              <span className="text-slate-600 font-medium">រៀនថ្នាក់ទី</span>
              <input
                type="text"
                value={pathway12.gradeClass}
                onChange={(e) => setPathway12((p) => ({ ...p, gradeClass: e.target.value }))}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg"
              />
            </label>

            <label className="space-y-1">
              <span className="text-slate-600 font-medium">ឈ្មោះអ្នកអាណាព្យាបាល</span>
              <input
                type="text"
                value={pathway12.guardianName}
                onChange={(e) => setPathway12((p) => ({ ...p, guardianName: e.target.value }))}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg"
              />
            </label>
            <label className="space-y-1">
              <span className="text-slate-600 font-medium">លេខទំនាក់ទំនងអាណាព្យាបាល</span>
              <input
                type="text"
                value={pathway12.guardianPhone}
                onChange={(e) => setPathway12((p) => ({ ...p, guardianPhone: e.target.value }))}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg"
              />
            </label>
            <label className="space-y-1">
              <span className="text-slate-600 font-medium">ឈ្មោះគ្រូបន្ទុកថ្នាក់ / ទូរស័ព្ទ</span>
              <input
                type="text"
                value={pathway12.homeroomName}
                onChange={(e) => setPathway12((p) => ({ ...p, homeroomName: e.target.value }))}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg"
              />
            </label>

            <label className="space-y-1">
              <span className="text-slate-600 font-medium">អ្នកសម្របសម្រួល — ឈ្មោះគគថ</span>
              <input
                type="text"
                value={pathway12.cctName}
                onChange={(e) => setPathway12((p) => ({ ...p, cctName: e.target.value }))}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg"
              />
            </label>
            <label className="space-y-1">
              <span className="text-slate-600 font-medium">ឈ្មោះមេភូមិ</span>
              <input
                type="text"
                value={pathway12.villageChiefName}
                onChange={(e) => setPathway12((p) => ({ ...p, villageChiefName: e.target.value }))}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg"
              />
            </label>
            <label className="space-y-1">
              <span className="text-slate-600 font-medium">លេខទំនាក់ទំនងគ្រូបន្ទុកថ្នាក់</span>
              <input
                type="text"
                value={pathway12.homeroomPhone}
                onChange={(e) => setPathway12((p) => ({ ...p, homeroomPhone: e.target.value }))}
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-lg"
              />
            </label>
          </div>

          {/* Grade 7–9 Results + Grade 10 Choice */}
          <div className="space-y-3">
            {renderGradeSelector('លទ្ធផលសិក្សានៅដំណាច់ឆ្នាំសិក្សា នៅពេលរៀនថ្នាក់ទី ៧ (ទាញលទ្ធផលចេញពីក្នុងអាប់)', 'g7')}
            {renderGradeSelector('លទ្ធផលសិក្សានៅដំណាច់ឆ្នាំសិក្សា នៅពេលរៀនថ្នាក់ទី ៨ (ទាញលទ្ធផលចេញពីក្នុងអាប់)', 'g8')}
            {renderGradeSelector('លទ្ធផលសិក្សានៅដំណាច់ឆ្នាំសិក្សា នៅពេលរៀនថ្នាក់ទី ៩ (ទាញលទ្ធផលចេញពីក្នុងអាប់)', 'g9')}
            {renderPathwayChoiceBlock('ការជ្រើសរើសគន្លងអប់រំរបស់សិស្ស នៅពេលចូលរៀនថ្នាក់ទី ១០', 'g10')}

            {renderGradeSelector('លទ្ធផលសិក្សានៅដំណាច់ឆ្នាំសិក្សា នៅពេលរៀនថ្នាក់ទី ១០ (ទាញលទ្ធផលចេញពីក្នុងអាប់)', 'g10')}
            {renderPathwayChoiceBlock('ការជ្រើសរើសគន្លងអប់រំរបស់សិស្ស នៅពេលចូលរៀនថ្នាក់ទី ១១', 'g11')}

            {renderGradeSelector('លទ្ធផលសិក្សានៅដំណាច់ឆ្នាំសិក្សា នៅពេលរៀនថ្នាក់ទី ១១ (ទាញលទ្ធផលចេញពីក្នុងអាប់)', 'g11')}
            {renderPathwayChoiceBlock('ការជ្រើសរើសគន្លងអប់រំរបស់សិស្ស នៅពេលចូលរៀនថ្នាក់ទី ១២', 'g12')}
          </div>

          <p className="text-xs text-slate-600 pt-2 border-t border-slate-200">
            <strong>សម្គាល់៖</strong> តារាងជ្រើសរើសគន្លងអប់រំរបស់សិស្ស ត្រូវធ្វើមួយឆ្នាំម្តង ពេលសិស្សចូលរៀននៅដើមឆ្នាំសិក្សាថ្មី។
          </p>
        </div>
      </div>
    );
  }

  // ==================== VARIANT 2: ឧបសម្ព័ន្ធ ២.១ & ២.៣ (Class Student 10-Month Tracking) ====================
  if (variant === 't1-app-2-1' || variant === 't1-app-2-3') {
    const is21 = variant === 't1-app-2-1';
    const c1Total = studentRows.filter((r) => r.c1).length;
    const c2Total = studentRows.filter((r) => r.c2).length;
    const c3Total = studentRows.filter((r) => r.c3).length;

    const toggleCell = (rowIdx: number, field: 'c1' | 'c2' | 'c3') => {
      setStudentRows((prev) =>
        prev.map((r, i) => (i === rowIdx ? { ...r, [field]: !r[field] } : r))
      );
    };

    const toggleMonth = (rowIdx: number, mIdx: number) => {
      setStudentRows((prev) =>
        prev.map((r, i) =>
          i === rowIdx
            ? { ...r, months: r.months.map((v, j) => (j === mIdx ? !v : v)) }
            : r
        )
      );
    };

    return (
      <div className="space-y-4">
        {renderToolbar()}
        <div className="bg-white border border-slate-300 rounded-2xl p-5 sm:p-6 space-y-4 shadow-xs">
          {/* Official Header */}
          <div className="text-center space-y-0.5">
            <p className="text-sm font-bold text-slate-950">ព្រះរាជាណាចក្រកម្ពុជា</p>
            <p className="text-xs font-semibold text-slate-800">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
            <div className="flex flex-wrap items-center justify-between text-xs pt-2 text-slate-700 gap-2">
              <span>រាជធានីខេត្ត៖ {province} · សាលារៀន៖ <strong>{displaySchool}</strong></span>
              <span className="font-mono font-bold text-blue-900">{is21 ? 'ឧបសម្ព័ន្ធ ២.១' : 'ឧបសម្ព័ន្ធ ២.៣'}</span>
            </div>
            <h3 className="text-sm sm:text-base font-bold text-slate-950 pt-2">
              {is21
                ? 'បញ្ជី / តារាងកត់ត្រាឈ្មោះសិស្សអនុវត្តកាលវិភាគរៀន និងជួយការងារផ្ទះប្រចាំសប្តាហ៍តាមខែ'
                : 'បញ្ជី / តារាងកត់ត្រាឈ្មោះសិស្សបានធ្វើតារាងជ្រើសរើសគន្លងអប់រំ'}
            </h3>
          </div>

          {/* Class & Coordinator Metadata */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 text-xs">
            <input
              type="text"
              value={classLabel}
              onChange={(e) => setClassLabel(e.target.value)}
              placeholder="ថ្នាក់ទី (ឧ. ៧ក)"
              className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
            />
            <input
              type="text"
              value={lead1Name}
              onChange={(e) => setLead1Name(e.target.value)}
              placeholder="ឈ្មោះគ្រូបន្ទុកថ្នាក់"
              className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
            />
            <input
              type="text"
              value={lead2Name}
              onChange={(e) => setLead2Name(e.target.value)}
              placeholder="ឈ្មោះប្រធានក្រុមប្រឹក្សាសិស្សថ្នាក់រៀន"
              className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
            />
            <input
              type="text"
              value={lead3Name}
              onChange={(e) => setLead3Name(e.target.value)}
              placeholder="ឈ្មោះប្រធានគគថ"
              className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
            />
          </div>

          {/* Exact 16-column MoEYS Table */}
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-100 text-slate-900">
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-10">លរ</th>
                  <th rowSpan={2} className="border border-slate-400 px-2 py-2 min-w-[160px] text-left">ឈ្មោះសិស្ស</th>
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-14">ភេទ</th>
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-20">
                    {is21 ? 'មានកាលវិភាគ (√)' : 'មានតារាងគន្លងអប់រំ (√)'}
                  </th>
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-20">
                    មានហត្ថលេខាមាតាបិតា (√)
                  </th>
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-20">
                    មានហត្ថលេខាគគថ (√)
                  </th>
                  <th colSpan={10} className="border border-slate-400 px-2 py-1.5 text-center leading-snug">
                    {is21
                      ? 'សិស្សបានធ្វើបច្ចុប្បន្នភាពកាលវិភាគរៀនសូត្រប្រចាំខែ ផ្អែកលទ្ធផលតេស្តស្តង់ដាម៉ត់ចត់ប្រចាំខែ អនុវត្តនៅកម្រិតសាលារៀន គូសសញ្ញា (√)'
                      : 'សិស្សបានពិនិត្យលទ្ធផលសិក្សា ទៅនឹងផែនការរៀនសូត្រប្រចាំខែ ក្នុងឆ្នាំសិក្សា ដោយផ្អែកលើលទ្ធផលតេស្តស្តង់ដាក្នុងអាប់ សូមគូសសញ្ញា (√)'}
                  </th>
                  <th rowSpan={2} className="no-print border border-slate-400 px-1 py-2 w-8" />
                </tr>
                <tr className="bg-slate-50 text-slate-800">
                  {MONTHS_10.map((m) => (
                    <th key={m} className="border border-slate-400 px-1 py-1.5 w-10 text-center">
                      {m}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {studentRows.map((row, rIdx) => (
                  <tr key={row.id} className="hover:bg-blue-50/30">
                    <td className="border border-slate-300 text-center font-mono tabular-nums text-slate-600">
                      {toKhNum(rIdx + 1)}
                    </td>
                    <td className="border border-slate-300 p-0.5">
                      <input
                        type="text"
                        value={row.studentName}
                        onChange={(e) =>
                          setStudentRows((prev) =>
                            prev.map((r, i) => (i === rIdx ? { ...r, studentName: e.target.value } : r))
                          )
                        }
                        className="w-full px-1.5 py-1 text-xs bg-transparent focus:bg-blue-50/50 focus:outline-none"
                      />
                    </td>
                    <td className="border border-slate-300 p-0.5">
                      <input
                        type="text"
                        value={row.gender}
                        onChange={(e) =>
                          setStudentRows((prev) =>
                            prev.map((r, i) => (i === rIdx ? { ...r, gender: e.target.value } : r))
                          )
                        }
                        className="w-full px-1 py-1 text-xs text-center bg-transparent focus:outline-none"
                      />
                    </td>
                    {(['c1', 'c2', 'c3'] as const).map((field) => (
                      <td key={field} className="border border-slate-300 p-0 text-center">
                        <button
                          type="button"
                          onClick={() => toggleCell(rIdx, field)}
                          className={`w-full h-8 flex items-center justify-center font-bold cursor-pointer transition-colors ${
                            row[field] ? 'bg-emerald-50 text-emerald-700' : 'text-slate-300 hover:bg-slate-50'
                          }`}
                        >
                          {row[field] ? '√' : '·'}
                        </button>
                      </td>
                    ))}
                    {row.months.map((checked, mIdx) => (
                      <td key={mIdx} className="border border-slate-300 p-0 text-center">
                        <button
                          type="button"
                          onClick={() => toggleMonth(rIdx, mIdx)}
                          className={`w-full h-8 flex items-center justify-center font-bold cursor-pointer transition-colors ${
                            checked ? 'bg-blue-50 text-blue-700' : 'text-slate-300 hover:bg-slate-50'
                          }`}
                        >
                          {checked ? '√' : '·'}
                        </button>
                      </td>
                    ))}
                    <td className="no-print border border-slate-300 text-center">
                      <button
                        type="button"
                        onClick={() => setStudentRows((prev) => prev.filter((_, i) => i !== rIdx))}
                        className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                        title="លុបជួរ"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-slate-100 font-bold text-slate-900">
                  <td colSpan={3} className="border border-slate-400 px-2 py-1.5 text-right">
                    សរុប ({toKhNum(studentRows.filter((r) => r.studentName.trim()).length)} នាក់)
                  </td>
                  <td className="border border-slate-400 text-center font-mono tabular-nums">{c1Total}</td>
                  <td className="border border-slate-400 text-center font-mono tabular-nums">{c2Total}</td>
                  <td className="border border-slate-400 text-center font-mono tabular-nums">{c3Total}</td>
                  {MONTHS_10.map((_, mIdx) => (
                    <td key={mIdx} className="border border-slate-400 text-center font-mono tabular-nums">
                      {studentRows.filter((r) => r.months[mIdx]).length}
                    </td>
                  ))}
                  <td className="no-print border border-slate-400" />
                </tr>
              </tfoot>
            </table>
          </div>

          <div className="no-print flex items-center justify-between">
            <button
              type="button"
              onClick={() => setStudentRows((prev) => [...prev, ...makeEmptyStudentRows(1)])}
              className="px-3 py-1.5 text-xs font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>បន្ថែមជួរសិស្ស</span>
            </button>
            <p className="text-xs text-slate-500">ចុចលើប្រអប់នីមួយៗដើម្បីគូសសញ្ញា (√)</p>
          </div>
        </div>
      </div>
    );
  }

  // ==================== VARIANT 3: ឧបសម្ព័ន្ធ ២.២ & ២.៤ (Homeroom Teacher Tracking) ====================
  if (variant === 't1-app-2-2' || variant === 't1-app-2-4') {
    const is22 = variant === 't1-app-2-2';

    const toggleMonth = (rowIdx: number, mIdx: number) => {
      setTeacherRows((prev) =>
        prev.map((r, i) =>
          i === rowIdx
            ? { ...r, months: r.months.map((v, j) => (j === mIdx ? !v : v)) }
            : r
        )
      );
    };

    return (
      <div className="space-y-4">
        {renderToolbar()}
        <div className="bg-white border border-slate-300 rounded-2xl p-5 sm:p-6 space-y-4 shadow-xs">
          <div className="text-center space-y-0.5">
            <p className="text-sm font-bold text-slate-950">ព្រះរាជាណាចក្រកម្ពុជា</p>
            <p className="text-xs font-semibold text-slate-800">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
            <div className="flex flex-wrap items-center justify-between text-xs pt-2 text-slate-700 gap-2">
              <span>រាជធានីខេត្ត៖ {province} · សាលារៀន៖ <strong>{displaySchool}</strong></span>
              <span className="font-mono font-bold text-blue-900">{is22 ? 'ឧបសម្ព័ន្ធ ២.២' : 'ឧបសម្ព័ន្ធ ២.៤'}</span>
            </div>
            <h3 className="text-sm sm:text-base font-bold text-slate-950 pt-2">
              {is22
                ? 'បញ្ជី / តារាងកត់ត្រាឈ្មោះគ្រូបន្ទុកថ្នាក់ ជួយសិស្សអនុវត្តកាលវិភាគរៀន និងជួយការងារផ្ទះប្រចាំសប្តាហ៍តាមខែ'
                : 'បញ្ជី / តារាងកត់ត្រាឈ្មោះគ្រូបន្ទុកថ្នាក់ ជួយសិស្សក្នុងការឆ្លុះបញ្ចាំងលទ្ធផលសិក្សាប្រចាំខែ ទៅនឹងផែនការរៀនសូត្រប្រចាំខែ'}
            </h3>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5 text-xs">
            <input
              type="text"
              value={lead1Name}
              onChange={(e) => setLead1Name(e.target.value)}
              placeholder="ឈ្មោះនាយករងរដ្ឋបាល"
              className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
            />
            <input
              type="text"
              value={lead2Name}
              onChange={(e) => setLead2Name(e.target.value)}
              placeholder="ឈ្មោះប្រធានក្រុមប្រឹក្សាសិស្សសាលារៀន"
              className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
            />
            <input
              type="text"
              value={lead3Name}
              onChange={(e) => setLead3Name(e.target.value)}
              placeholder="ឈ្មោះប្រធានគគស"
              className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
            />
          </div>

          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-100 text-slate-900">
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-10">លរ</th>
                  <th rowSpan={2} className="border border-slate-400 px-2 py-2 min-w-[140px] text-left">ឈ្មោះគ្រូបន្ទុកថ្នាក់</th>
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-16">ថ្នាក់</th>
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-20">
                    {is22 ? 'ចំនួនសិស្សមានកាលវិភាគ' : 'ចំនួនសិស្សមានតារាងគន្លងអប់រំ'}
                  </th>
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-20">
                    ចំនួនសិស្សមានការដឹងឮពីមាតាបិតា
                  </th>
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-20">
                    ចំនួនសិស្សមានហត្ថលេខាគគថ
                  </th>
                  <th rowSpan={2} className="border border-slate-400 px-1.5 py-2 w-24">សម្គាល់</th>
                  <th colSpan={10} className="border border-slate-400 px-2 py-1.5 text-center leading-snug">
                    {is22
                      ? 'គ្រូបន្ទុកថ្នាក់ធ្វើការជាមួយតំណាងក្រុមប្រឹក្សាសិស្ស តាមដានសិស្សធ្វើបច្ចុប្បន្នភាពកាលវិភាគប្រចាំខែ សូមគូសសញ្ញា (√)'
                      : 'គ្រូបន្ទុកថ្នាក់ធ្វើការជាមួយតំណាងក្រុមប្រឹក្សាសិស្សថ្នាក់រៀន ពិនិត្យតាមដាន និងផ្ទៀងផ្ទាត់ សិស្សបានធ្វើបច្ចុប្បន្នភាពផែនការរៀនសូត្រ ឆ្លើយតបទៅនឹងគន្លងអប់រំ (√)'}
                  </th>
                  <th rowSpan={2} className="no-print border border-slate-400 w-8" />
                </tr>
                <tr className="bg-slate-50 text-slate-800">
                  {MONTHS_10.map((m) => (
                    <th key={m} className="border border-slate-400 px-1 py-1.5 w-10 text-center">
                      {m}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {teacherRows.map((row, rIdx) => (
                  <tr key={row.id} className="hover:bg-blue-50/30">
                    <td className="border border-slate-300 text-center font-mono tabular-nums text-slate-600">
                      {toKhNum(rIdx + 1)}
                    </td>
                    <td className="border border-slate-300 p-0.5">
                      <input
                        type="text"
                        value={row.teacherName}
                        onChange={(e) =>
                          setTeacherRows((prev) =>
                            prev.map((r, i) => (i === rIdx ? { ...r, teacherName: e.target.value } : r))
                          )
                        }
                        className="w-full px-1.5 py-1 text-xs bg-transparent focus:outline-none"
                      />
                    </td>
                    <td className="border border-slate-300 p-0.5">
                      <input
                        type="text"
                        value={row.gradeClass}
                        onChange={(e) =>
                          setTeacherRows((prev) =>
                            prev.map((r, i) => (i === rIdx ? { ...r, gradeClass: e.target.value } : r))
                          )
                        }
                        className="w-full px-1 py-1 text-xs text-center font-semibold bg-transparent focus:outline-none"
                      />
                    </td>
                    {(['c1Count', 'c2Count', 'c3Count', 'note'] as const).map((field) => (
                      <td key={field} className="border border-slate-300 p-0.5">
                        <input
                          type="text"
                          value={row[field]}
                          onChange={(e) =>
                            setTeacherRows((prev) =>
                              prev.map((r, i) => (i === rIdx ? { ...r, [field]: e.target.value } : r))
                            )
                          }
                          className={`w-full px-1 py-1 text-xs bg-transparent focus:outline-none ${
                            field !== 'note' ? 'text-center font-mono tabular-nums' : ''
                          }`}
                        />
                      </td>
                    ))}
                    {row.months.map((checked, mIdx) => (
                      <td key={mIdx} className="border border-slate-300 p-0 text-center">
                        <button
                          type="button"
                          onClick={() => toggleMonth(rIdx, mIdx)}
                          className={`w-full h-8 flex items-center justify-center font-bold cursor-pointer transition-colors ${
                            checked ? 'bg-blue-50 text-blue-700' : 'text-slate-300 hover:bg-slate-50'
                          }`}
                        >
                          {checked ? '√' : '·'}
                        </button>
                      </td>
                    ))}
                    <td className="no-print border border-slate-300 text-center">
                      <button
                        type="button"
                        onClick={() => setTeacherRows((prev) => prev.filter((_, i) => i !== rIdx))}
                        className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div className="no-print flex items-center justify-between">
            <button
              type="button"
              onClick={() =>
                setTeacherRows((prev) => [
                  ...prev,
                  {
                    id: `tr-${Date.now()}`,
                    teacherName: '',
                    gradeClass: '',
                    c1Count: '',
                    c2Count: '',
                    c3Count: '',
                    note: '',
                    months: Array(10).fill(false),
                  },
                ])
              }
              className="px-3 py-1.5 text-xs font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>បន្ថែមថ្នាក់ / គ្រូបន្ទុកថ្នាក់</span>
            </button>
          </div>
        </div>
      </div>
    );
  }

  // ==================== VARIANT 4: ឧបសម្ព័ន្ធ ៣.១ (12-Month) & ៣.២ (4-Quarter) School Reports ====================
  const is31 = variant === 't1-app-3-1';
  return (
    <div className="space-y-4">
      {renderToolbar()}
      <div className="bg-white border border-slate-300 rounded-2xl p-5 sm:p-7 space-y-5 shadow-xs">
        <div className="text-center space-y-0.5">
          <p className="text-sm font-bold text-slate-950">ព្រះរាជាណាចក្រកម្ពុជា</p>
          <p className="text-xs font-semibold text-slate-800">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
          <div className="flex flex-wrap items-center justify-between text-xs pt-2 text-slate-700 gap-2">
            <span>រាជធានីខេត្ត៖ {province} · សាលារៀន៖ <strong>{displaySchool}</strong> · តំបន់៖ {regionLabel || district}</span>
            <span className="font-mono font-bold text-blue-900">{is31 ? 'ឧបសម្ព័ន្ធ ៣.១' : 'ឧបសម្ព័ន្ធ ៣.២'}</span>
          </div>
          <h3 className="text-sm sm:text-base font-bold text-slate-950 pt-2">
            របាយការណ៍សាលារៀន —{' '}
            {is31
              ? 'ស្ដីពីការកត់ត្រា និងរាយការណ៍លទ្ធផលនៃការជួយសិស្សអនុវត្តកាលវិភាគរៀន និងជួយការងារផ្ទះ'
              : 'ស្ដីពីការកត់ត្រា និងរាយការណ៍លទ្ធផលនៃការជួយសិស្សធ្វើតារាងជ្រើសរើសគន្លងអប់រំ'}
          </h3>
          <p className="text-xs text-slate-500">
            (របាយការណ៍នេះ សម្រាប់រាយការណ៍ទៅការិយាល័យអប់រំ យុវជន និងកីឡានៃរដ្ឋបាលក្រុង ស្រុក ខណ្ឌ និងអ្នកពាក់ព័ន្ធ តាមពេលវេលាកំណត់)
          </p>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 text-xs">
          <input
            type="text"
            value={lead1Name}
            onChange={(e) => setLead1Name(e.target.value)}
            placeholder="ឈ្មោះនាយកសាលា"
            className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
          />
          <input
            type="text"
            value={lead1Phone}
            onChange={(e) => setLead1Phone(e.target.value)}
            placeholder="លេខទូរស័ព្ទនាយក"
            className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
          />
          <input
            type="text"
            value={lead2Name}
            onChange={(e) => setLead2Name(e.target.value)}
            placeholder="ឈ្មោះប្រធាន គគស"
            className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
          />
          <input
            type="text"
            value={lead2Phone}
            onChange={(e) => setLead2Phone(e.target.value)}
            placeholder="លេខទូរស័ព្ទ គគស"
            className="px-2.5 py-1.5 border border-slate-300 rounded-lg"
          />
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr className="bg-slate-100 text-slate-900">
                <th rowSpan={2} className="border border-slate-400 px-2 py-2 w-16">
                  {is31 ? 'ខែ' : 'ត្រីមាស'}
                </th>
                <th colSpan={3} className="border border-slate-400 px-2 py-2 text-center">
                  {is31
                    ? 'សិស្សអនុវត្តកាលវិភាគរៀន និងជួយការងារផ្ទះប្រចាំសប្តាហ៍តាមខែ'
                    : 'សិស្សធ្វើតារាងជ្រើសរើសគន្លងអប់រំ ជាមួយអ្នកអាណាព្យាបាល និងមានការដឹងឮពីសាលារៀន និងសហគមន៍'}
                </th>
                <th rowSpan={2} className="border border-slate-400 px-2 py-2 w-44">សម្គាល់</th>
              </tr>
              <tr className="bg-slate-50 text-slate-800">
                <th className="border border-slate-400 px-2 py-2 leading-snug">
                  {is31
                    ? 'ចំនួន និង%សិស្ស បានប្រើប្រាស់កាលវិភាគរៀន និងជួយការងារផ្ទះប្រចាំសប្តាហ៍ (√)'
                    : 'ចំនួន និង%សិស្ស បានធ្វើតារាងជ្រើសរើសគន្លងអប់រំ (√)'}
                </th>
                <th className="border border-slate-400 px-2 py-2 leading-snug">
                  {is31
                    ? 'ចំនួន និង%កាលវិភាគរបស់សិស្ស មានហត្ថលេខាពីមាតាបិតា / អ្នកអាណាព្យាបាល (√)'
                    : 'ចំនួន និង% តារាងជ្រើសរើសគន្លងអប់រំ របស់សិស្សមានហត្ថលេខាអ្នកអាណាព្យាបាល (√)'}
                </th>
                <th className="border border-slate-400 px-2 py-2 leading-snug">
                  {is31
                    ? 'ចំនួន និង%កាលវិភាគរបស់សិស្ស មានហត្ថលេខាដឹងឮពីគណៈកម្មការគ្រប់គ្រងថ្នាក់រៀន (√)'
                    : 'ចំនួន និង% តារាងជ្រើសរើសគន្លងអប់រំ របស់សិស្សមានហត្ថលេខាអ្នកពាក់ព័ន្ធ (√)'}
                </th>
              </tr>
            </thead>
            <tbody>
              {reportRows.map((row, rIdx) => (
                <tr key={row.period} className="hover:bg-blue-50/30">
                  <td className="border border-slate-300 text-center font-mono font-bold text-slate-800">
                    {row.period}
                  </td>
                  {(['col1', 'col2', 'col3', 'note'] as const).map((field) => (
                    <td key={field} className="border border-slate-300 p-1">
                      <input
                        type="text"
                        value={row[field]}
                        onChange={(e) =>
                          setReportRows((prev) =>
                            prev.map((r, i) => (i === rIdx ? { ...r, [field]: e.target.value } : r))
                          )
                        }
                        placeholder={field === 'note' ? '' : 'ឧ. ៤៥០ (៨៥%)'}
                        className={`w-full px-2 py-1 text-xs bg-transparent focus:bg-blue-50/40 focus:outline-none ${
                          field !== 'note' ? 'text-center font-mono tabular-nums' : ''
                        }`}
                      />
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="grid grid-cols-2 gap-6 pt-4 border-t border-slate-200 text-center text-xs text-slate-700">
          <div className="space-y-8">
            <p className="font-semibold">បានឃើញ និងឯកភាព · ប្រធានគណៈកម្មការគ្រប់គ្រងសាលារៀន</p>
            <p className="text-slate-400">....................................</p>
          </div>
          <div className="space-y-8">
            <p className="font-semibold">នាយកសាលា</p>
            <p className="text-slate-400">....................................</p>
          </div>
        </div>
      </div>
    </div>
  );
};
