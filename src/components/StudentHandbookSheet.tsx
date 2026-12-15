import React, { useEffect, useMemo, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  FileSpreadsheet,
  Printer,
  RotateCcw,
} from 'lucide-react';
import { SchoolProfile, StudentRecord } from '../types/governance';
import {
  exportOfficialAppendixPdf,
  exportTableToAppendixExcel,
} from '../services/appendixExportImport';
import {
  extractFullNameFromCells,
  extractGradeClassFromCells,
  extractParentsWithOccupationFromCells,
  formatGradeRoomClass,
} from '../services/source1MasterStudents';

function pickCellFromRecord(
  cells: Record<string, string> | undefined,
  candidates: string[]
): string {
  if (!cells) return '';
  for (const key of candidates) {
    const direct = (cells[key] || '').trim();
    if (direct) return direct;
  }
  const entries = Object.entries(cells);
  for (const cand of candidates) {
    const hit = entries.find(([k, v]) => k.includes(cand) && String(v || '').trim().length > 0);
    if (hit) return String(hit[1]).trim();
  }
  return '';
}

interface StudentHandbookSheetProps {
  students: StudentRecord[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
}

interface MonthlyTrackingRow {
  monthKm: string;
  attendanceDays: string;
  absentDays: string;
  edtechInClass: string;
  edtechAbove: string;
  edtechNational: string;
  edtechPisa: string;
  readingFluency: string;
  studyClub: string;
  lifeSkillIncome: string;
  parentCheck: string;
}

interface StudentHandbookState {
  academicYear: string;
  studentId: string;
  studentName: string;
  gender: string;
  gradeClass: string;
  studentPhone: string;
  parentName: string;
  parentPhone: string;
  homeroomTeacher: string;
  pathway: string;
  rows: MonthlyTrackingRow[];
  buddhistDateLine: string;
  solarDateLine: string;
  sigTeacher: string;
  sigParent: string;
  sigStudent: string;
  sigCct: string;
}

const STORAGE_PREFIX = 'sg_student_handbook_v1_';

const TRACKING_MONTHS = [
  'ខែវិច្ឆិកា',
  'ខែធ្នូ',
  'ខែមករា',
  'ខែកុម្ភៈ',
  'ខែមីនា (ឆមាសទី១)',
  'ខែមេសា',
  'ខែឧសភា',
  'ខែមិថុនា',
  'ខែកក្កដា',
  'ខែសីហា (ឆមាសទី២)',
];

function createBlankTrackingRows(): MonthlyTrackingRow[] {
  return TRACKING_MONTHS.map((monthKm) => ({
    monthKm,
    attendanceDays: '',
    absentDays: '',
    edtechInClass: '',
    edtechAbove: '',
    edtechNational: '',
    edtechPisa: '',
    readingFluency: '',
    studyClub: '',
    lifeSkillIncome: '',
    parentCheck: '',
  }));
}

function buildStateForStudent(
  student: StudentRecord | null,
  schoolProfile?: SchoolProfile
): StudentHandbookState {
  const cells = student?.extraFields;
  const fullName = student ? extractFullNameFromCells(cells) || student.fullName : '';
  const cls = student
    ? extractGradeClassFromCells(cells) || formatGradeRoomClass(student.gradeClass) || student.gradeClass
    : '';
  const studentPhone = student
    ? pickCellFromRecord(cells, ['លេខទូរស័ព្ទសិស្ស', 'ទូរស័ព្ទសិស្ស'])
    : '';
  const parentName = student
    ? extractParentsWithOccupationFromCells(cells) ||
      student.guardianName ||
      pickCellFromRecord(cells, ['ឈ្មោះឪពុក', 'ឈ្មោះម្តាយ', 'អាណាព្យាបាល'])
    : '';
  const parentPhone = student
    ? student.guardianPhone ||
      pickCellFromRecord(cells, ['លេខទូរស័ព្ទ (AR)', 'លេខទូរស័ព្ទ (AO)', 'លេខទូរស័ព្ទ'])
    : '';

  return {
    academicYear: schoolProfile?.academicYear || '២០២៥-២០២៦',
    studentId: student?.studentId || '',
    studentName: fullName,
    gender: student?.gender || '',
    gradeClass: cls,
    studentPhone,
    parentName,
    parentPhone,
    homeroomTeacher: '',
    pathway: '',
    rows: createBlankTrackingRows(),
    buddhistDateLine: 'ថ្ងៃ ................... ខែ ............... ឆ្នាំ .................. ព.ស ២៥....',
    solarDateLine: '........................ ថ្ងៃទី ....... ខែ .............. ឆ្នាំ២០២...',
    sigTeacher: '',
    sigParent: parentName,
    sigStudent: fullName,
    sigCct: '',
  };
}

function loadHandbookState(
  student: StudentRecord | null,
  schoolProfile?: SchoolProfile
): StudentHandbookState {
  const fresh = buildStateForStudent(student, schoolProfile);
  const key = student ? student.studentId : 'blank';
  try {
    const raw = localStorage.getItem(`${STORAGE_PREFIX}${key}`);
    if (!raw) return fresh;
    const parsed = JSON.parse(raw) as Partial<StudentHandbookState>;
    return {
      ...fresh,
      ...parsed,
      rows:
        Array.isArray(parsed.rows) && parsed.rows.length === TRACKING_MONTHS.length
          ? parsed.rows
          : fresh.rows,
    };
  } catch {
    return fresh;
  }
}

export const StudentHandbookSheet: React.FC<StudentHandbookSheetProps> = ({
  students,
  schoolTitle,
  schoolProfile,
}) => {
  const displaySchoolName = schoolProfile?.schoolName || schoolTitle || 'សាលារៀន';
  const activeStudents = useMemo(
    () => students.filter((s) => s.status !== 'ផ្អាកការសិក្សា' && s.status !== 'ផ្លាស់ចេញ'),
    [students]
  );

  const classOptions = useMemo(() => {
    const set = new Set<string>();
    activeStudents.forEach((s) => {
      const cls =
        extractGradeClassFromCells(s.extraFields) ||
        formatGradeRoomClass(s.gradeClass) ||
        s.gradeClass;
      if (cls) set.add(cls);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  }, [activeStudents]);

  const [selectedClass, setSelectedClass] = useState<string>('ALL');
  const [selectedStudentId, setSelectedStudentId] = useState<string>('');
  const [savedNotice, setSavedNotice] = useState<string | null>(null);

  const filteredStudents = useMemo(() => {
    if (selectedClass === 'ALL') return activeStudents;
    return activeStudents.filter((s) => {
      const cls =
        extractGradeClassFromCells(s.extraFields) ||
        formatGradeRoomClass(s.gradeClass) ||
        s.gradeClass;
      return cls === selectedClass;
    });
  }, [activeStudents, selectedClass]);

  const selectedStudent = useMemo(
    () => filteredStudents.find((s) => s.studentId === selectedStudentId) || null,
    [filteredStudents, selectedStudentId]
  );

  const selectedIndex = useMemo(
    () => (selectedStudent ? filteredStudents.findIndex((s) => s.studentId === selectedStudent.studentId) : -1),
    [filteredStudents, selectedStudent]
  );

  const [state, setState] = useState<StudentHandbookState>(() =>
    loadHandbookState(selectedStudent, schoolProfile)
  );

  useEffect(() => {
    setState(loadHandbookState(selectedStudent, schoolProfile));
    setSavedNotice(null);
  }, [selectedStudent, schoolProfile]);

  const commitState = (updater: (prev: StudentHandbookState) => StudentHandbookState) => {
    setState((prev) => {
      const next = updater(prev);
      const key = selectedStudent ? selectedStudent.studentId : 'blank';
      try {
        localStorage.setItem(`${STORAGE_PREFIX}${key}`, JSON.stringify(next));
      } catch {
        // Ignore
      }
      return next;
    });
    const now = new Date();
    setSavedNotice(
      `រក្សាទុកស្វ័យប្រវត្តិ ${String(now.getHours()).padStart(2, '0')}:${String(
        now.getMinutes()
      ).padStart(2, '0')}`
    );
  };

  const handleReset = () => {
    const key = selectedStudent ? selectedStudent.studentId : 'blank';
    try {
      localStorage.removeItem(`${STORAGE_PREFIX}${key}`);
    } catch {
      // Ignore
    }
    setState(buildStateForStudent(selectedStudent, schoolProfile));
    setSavedNotice('បានកំណត់ឡើងវិញ');
  };

  const handleExportExcel = () => {
    exportTableToAppendixExcel({
      filename: `សៀវភៅសិស្ស_${state.studentName || 'គំរូ'}_${new Date().toISOString().slice(0, 10)}`,
      sheetName: 'សៀវភៅតាមដានសិស្ស',
      appendixCode: 'សៀវភៅសិស្ស',
      titleKm: 'សៀវភៅតាមដានវត្តមាន ការស្វ័យសិក្សា EdTech និងបំណិនជីវិតសិស្សប្រចាំឆ្នាំ',
      subtitleKm: 'តាមដានប្រចាំខែដោយគ្រូបន្ទុកថ្នាក់ សិស្ស មាតាបិតា និងប្រធាន គគថ',
      schoolTitle: displaySchoolName,
      schoolProfile,
      metaRows: [
        { label: 'ឈ្មោះសិស្ស', value: state.studentName },
        { label: 'អត្តលេខ / ភេទ / ថ្នាក់', value: `${state.studentId} · ${state.gender} · ${state.gradeClass}` },
        { label: 'អាណាព្យាបាល', value: `${state.parentName} (${state.parentPhone})` },
        { label: 'គ្រូបន្ទុកថ្នាក់', value: state.homeroomTeacher },
        { label: 'គន្លងអប់រំ', value: state.pathway },
      ],
      columns: [
        { key: 'monthKm', label: 'ខែសិក្សា', width: 18 },
        { key: 'attendanceDays', label: 'មករៀន (ថ្ងៃ)', width: 12 },
        { key: 'absentDays', label: 'អវត្តមាន', width: 10 },
        { key: 'edtechInClass', label: 'EdTech ក្នុងថ្នាក់', width: 14 },
        { key: 'edtechAbove', label: 'EdTech លើសថ្នាក់', width: 14 },
        { key: 'edtechNational', label: 'EdTech ជាតិ', width: 12 },
        { key: 'edtechPisa', label: 'EdTech PISA', width: 12 },
        { key: 'readingFluency', label: 'អានស្ទាត់', width: 14 },
        { key: 'studyClub', label: 'ក្លឹបសិក្សា', width: 14 },
        { key: 'lifeSkillIncome', label: 'បំណិនជីវិត/ចំណូល', width: 18 },
        { key: 'parentCheck', label: 'មាតាបិតាពិនិត្យ', width: 16 },
      ],
      rows: state.rows.map((r) => ({ ...r })),
      signatureRoles: ['គ្រូទទួលបន្ទុកថ្នាក់', 'អាណាព្យាបាលសិស្ស', 'សិស្ស', 'ប្រធាន គគថ'],
    });
  };

  const handleExportPdf = () => {
    exportOfficialAppendixPdf({
      titleKm: 'សៀវភៅតាមដានវត្តមាន ការស្វ័យសិក្សា EdTech និងបំណិនជីវិតសិស្សប្រចាំឆ្នាំ',
      subtitleKm: 'សៀវភៅសិស្ស · ក្រសួងអប់រំ យុវជន និងកីឡា',
      appendixCode: 'សៀវភៅសិស្ស',
      bookLabel: 'សៀវភៅតាមដានសិស្សប្រចាំឆ្នាំ',
      schoolTitle: displaySchoolName,
      schoolProfile,
      orientation: 'landscape',
      metaRows: [
        { label: 'ឈ្មោះសិស្ស', value: state.studentName },
        { label: 'អត្តលេខ / ភេទ / ថ្នាក់', value: `${state.studentId || '—'} · ${state.gender || '—'} · ${state.gradeClass || '—'}` },
        { label: 'អាណាព្យាបាល / ទូរស័ព្ទ', value: `${state.parentName || '—'} (${state.parentPhone || '—'})` },
        { label: 'គ្រូបន្ទុកថ្នាក់ / គន្លងអប់រំ', value: `${state.homeroomTeacher || '—'} · ${state.pathway || '—'}` },
      ],
      sections: [
        {
          kind: 'table',
          heading: 'តារាងតាមដានវត្តមាន លំហាត់ MoEYS-EdTech ៤ កម្រិត ក្លឹបសិក្សា និងបំណិនជីវិតប្រចាំខែ',
          columns: [
            { key: 'monthKm', label: 'ខែសិក្សា' },
            { key: 'attendanceDays', label: 'មករៀន', align: 'center' },
            { key: 'absentDays', label: 'អវត្តមាន', align: 'center' },
            { key: 'edtechInClass', label: 'ក្នុងថ្នាក់', align: 'center' },
            { key: 'edtechAbove', label: 'លើសថ្នាក់', align: 'center' },
            { key: 'edtechNational', label: 'ជាតិ/បាក់ឌុប', align: 'center' },
            { key: 'edtechPisa', label: 'PISA', align: 'center' },
            { key: 'readingFluency', label: 'អានស្ទាត់', align: 'center' },
            { key: 'studyClub', label: 'ក្លឹបសិក្សា', align: 'center' },
            { key: 'lifeSkillIncome', label: 'បំណិនជីវិត/ចំណូល' },
            { key: 'parentCheck', label: 'មាតាបិតាពិនិត្យ', align: 'center' },
          ],
          rows: state.rows.map((r) => ({ ...r })),
        },
      ],
      signatureRoles: ['គ្រូទទួលបន្ទុកថ្នាក់', 'ហត្ថលេខាអាណាព្យាបាល', 'ហត្ថលេខា / ឈ្មោះសិស្ស', 'ប្រធាន គគថ'],
    });
  };

  return (
    <div className="space-y-4">
      {/* Top Selector & Action Toolbar */}
      <div className="no-print bg-slate-50 border border-slate-200 rounded-xl p-3.5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2 flex-1 min-w-[260px]">
          <select
            value={selectedClass}
            onChange={(e) => {
              setSelectedClass(e.target.value);
              setSelectedStudentId('');
            }}
            className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-800"
          >
            <option value="ALL">ថ្នាក់ទាំងអស់ ({activeStudents.length})</option>
            {classOptions.map((cls) => (
              <option key={cls} value={cls}>
                ថ្នាក់ {cls}
              </option>
            ))}
          </select>

          <select
            value={selectedStudentId}
            onChange={(e) => setSelectedStudentId(e.target.value)}
            className="flex-1 min-w-[200px] max-w-sm px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-800"
          >
            <option value="">-- ទម្រង់ទទេ (ឬជ្រើសរើសសិស្សពីប្រភពទី ១) --</option>
            {filteredStudents.map((s) => {
              const cls =
                extractGradeClassFromCells(s.extraFields) ||
                formatGradeRoomClass(s.gradeClass) ||
                s.gradeClass;
              const fullName = extractFullNameFromCells(s.extraFields) || s.fullName;
              return (
                <option key={s.studentId} value={s.studentId}>
                  {s.studentId} · {fullName} ({s.gender} · {cls})
                </option>
              );
            })}
          </select>

          {filteredStudents.length > 1 && (
            <div className="inline-flex items-center gap-1">
              <button
                type="button"
                disabled={selectedIndex <= 0}
                onClick={() => {
                  const prev = filteredStudents[selectedIndex - 1];
                  if (prev) setSelectedStudentId(prev.studentId);
                }}
                aria-label="សិស្សមុន"
                className="p-1.5 text-slate-600 hover:text-slate-900 bg-white border border-slate-200 rounded-lg disabled:opacity-40 cursor-pointer"
              >
                <ChevronLeft className="w-3.5 h-3.5" />
              </button>
              <span className="text-xs font-mono tabular-nums text-slate-600 px-1">
                {selectedIndex >= 0 ? selectedIndex + 1 : 0} / {filteredStudents.length}
              </span>
              <button
                type="button"
                disabled={selectedIndex >= filteredStudents.length - 1}
                onClick={() => {
                  const next = filteredStudents[selectedIndex >= 0 ? selectedIndex + 1 : 0];
                  if (next) setSelectedStudentId(next.studentId);
                }}
                aria-label="សិស្សបន្ទាប់"
                className="p-1.5 text-slate-600 hover:text-slate-900 bg-white border border-slate-200 rounded-lg disabled:opacity-40 cursor-pointer"
              >
                <ChevronRight className="w-3.5 h-3.5" />
              </button>
            </div>
          )}

          {savedNotice && (
            <span className="text-xs text-emerald-700 font-medium whitespace-nowrap">
              {savedNotice}
            </span>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={handleReset}
            className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            <span>កំណត់ឡើងវិញ</span>
          </button>
          <button
            type="button"
            onClick={handleExportExcel}
            className="px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>Excel (.xlsx)</span>
          </button>
          <button
            type="button"
            onClick={handleExportPdf}
            className="px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
          >
            <Printer className="w-3.5 h-3.5" />
            <span>បោះពុម្ព / PDF (A4 ផ្តេក)</span>
          </button>
        </div>
      </div>

      {/* Authentic Official MoEYS Paper Canvas */}
      <div className="bg-white border border-slate-300 rounded-xl shadow-xs p-5 sm:p-7 space-y-5 text-slate-900">
        <div className="text-center space-y-1">
          <p className="text-sm font-bold tracking-wide text-slate-900">ព្រះរាជាណាចក្រកម្ពុជា</p>
          <p className="text-xs font-semibold text-slate-800">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
          <div className="w-24 h-px bg-slate-300 mx-auto my-2" />
          <p className="text-xs font-bold text-blue-900">សៀវភៅតាមដានសិស្សប្រចាំឆ្នាំ</p>
          <h4 className="text-base sm:text-lg font-bold text-slate-950">
            តារាងតាមដានវត្តមាន ការស្វ័យសិក្សា MoEYS-EdTech ក្លឹបសិក្សា និងបំណិនជីវិតសិស្ស
          </h4>
          <div className="flex flex-wrap items-center justify-center gap-2 text-xs text-slate-700 pt-0.5">
            <span className="font-semibold text-slate-900">{displaySchoolName}</span>
            <span aria-hidden="true">·</span>
            <label className="inline-flex items-center gap-1">
              <span>ឆ្នាំសិក្សា៖</span>
              <input
                type="text"
                value={state.academicYear}
                onChange={(e) =>
                  commitState((prev) => ({ ...prev, academicYear: e.target.value }))
                }
                className="w-24 text-center font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none bg-transparent"
              />
            </label>
          </div>
        </div>

        {/* Dotted-Underline Student & Family Profile */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-12 gap-x-4 gap-y-2.5 text-xs pt-2 border-t border-slate-200">
          <label className="lg:col-span-4 flex items-baseline gap-1.5">
            <span className="font-semibold text-slate-700 whitespace-nowrap">ឈ្មោះសិស្ស៖</span>
            <input
              type="text"
              value={state.studentName}
              onChange={(e) => commitState((prev) => ({ ...prev, studentName: e.target.value }))}
              placeholder="គោត្តនាម-នាម"
              className="flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
            />
          </label>
          <label className="lg:col-span-2 flex items-baseline gap-1.5">
            <span className="font-semibold text-slate-700 whitespace-nowrap">ភេទ៖</span>
            <input
              type="text"
              value={state.gender}
              onChange={(e) => commitState((prev) => ({ ...prev, gender: e.target.value }))}
              className="flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
            />
          </label>
          <label className="lg:col-span-2 flex items-baseline gap-1.5">
            <span className="font-semibold text-slate-700 whitespace-nowrap">ថ្នាក់ទី៖</span>
            <input
              type="text"
              value={state.gradeClass}
              onChange={(e) => commitState((prev) => ({ ...prev, gradeClass: e.target.value }))}
              className="flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
            />
          </label>
          <label className="lg:col-span-4 flex items-baseline gap-1.5">
            <span className="font-semibold text-slate-700 whitespace-nowrap">គន្លងអប់រំ៖</span>
            <input
              type="text"
              value={state.pathway}
              onChange={(e) => commitState((prev) => ({ ...prev, pathway: e.target.value }))}
              placeholder="វិទ្យាសាស្ត្រ / សង្គម / វិជ្ជាជីវៈ"
              className="flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
            />
          </label>
          <label className="lg:col-span-5 flex items-baseline gap-1.5">
            <span className="font-semibold text-slate-700 whitespace-nowrap">អាណាព្យាបាល៖</span>
            <input
              type="text"
              value={state.parentName}
              onChange={(e) => commitState((prev) => ({ ...prev, parentName: e.target.value }))}
              className="flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
            />
          </label>
          <label className="lg:col-span-3 flex items-baseline gap-1.5">
            <span className="font-semibold text-slate-700 whitespace-nowrap">ទូរស័ព្ទ៖</span>
            <input
              type="text"
              value={state.parentPhone}
              onChange={(e) => commitState((prev) => ({ ...prev, parentPhone: e.target.value }))}
              className="flex-1 min-w-0 font-mono text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
            />
          </label>
          <label className="lg:col-span-4 flex items-baseline gap-1.5">
            <span className="font-semibold text-slate-700 whitespace-nowrap">គ្រូបន្ទុកថ្នាក់៖</span>
            <input
              type="text"
              value={state.homeroomTeacher}
              onChange={(e) =>
                commitState((prev) => ({ ...prev, homeroomTeacher: e.target.value }))
              }
              className="flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
            />
          </label>
        </div>

        {/* Official Black-Bordered 10-Month Tracking Table */}
        <div className="overflow-x-auto">
          <table className="w-full border-collapse border border-slate-800 text-xs">
            <thead>
              <tr className="bg-slate-100 text-slate-900">
                <th rowSpan={2} className="border border-slate-800 px-2 py-2 text-left font-bold min-w-[130px]">
                  ខែសិក្សា
                </th>
                <th colSpan={2} className="border border-slate-800 px-2 py-1.5 text-center font-bold">
                  វត្តមានសិស្ស
                </th>
                <th colSpan={4} className="border border-slate-800 px-2 py-1.5 text-center font-bold">
                  លំហាត់ស្វ័យសិក្សា MoEYS-EdTech App (៤ កម្រិត)
                </th>
                <th rowSpan={2} className="border border-slate-800 px-2 py-2 text-center font-bold min-w-[85px]">
                  អានស្ទាត់
                </th>
                <th rowSpan={2} className="border border-slate-800 px-2 py-2 text-center font-bold min-w-[85px]">
                  ក្លឹបសិក្សា
                </th>
                <th rowSpan={2} className="border border-slate-800 px-2 py-2 text-center font-bold min-w-[120px]">
                  បំណិនជីវិត/ចំណូល
                </th>
                <th rowSpan={2} className="border border-slate-800 px-2 py-2 text-center font-bold min-w-[90px]">
                  មាតាបិតាពិនិត្យ
                </th>
              </tr>
              <tr className="bg-slate-50 text-slate-800 text-[11px]">
                <th className="border border-slate-800 px-1.5 py-1 text-center font-semibold">មករៀន</th>
                <th className="border border-slate-800 px-1.5 py-1 text-center font-semibold">អវត្តមាន</th>
                <th className="border border-slate-800 px-1.5 py-1 text-center font-semibold">ក្នុងថ្នាក់</th>
                <th className="border border-slate-800 px-1.5 py-1 text-center font-semibold">លើសថ្នាក់</th>
                <th className="border border-slate-800 px-1.5 py-1 text-center font-semibold">ជាតិ</th>
                <th className="border border-slate-800 px-1.5 py-1 text-center font-semibold">PISA</th>
              </tr>
            </thead>
            <tbody>
              {state.rows.map((row, idx) => (
                <tr key={row.monthKm} className="bg-white">
                  <td className="border border-slate-800 px-2.5 py-1.5 font-semibold text-slate-900 whitespace-nowrap">
                    {row.monthKm}
                  </td>
                  {(
                    [
                      'attendanceDays',
                      'absentDays',
                      'edtechInClass',
                      'edtechAbove',
                      'edtechNational',
                      'edtechPisa',
                      'readingFluency',
                      'studyClub',
                      'lifeSkillIncome',
                      'parentCheck',
                    ] as const
                  ).map((colKey) => (
                    <td key={colKey} className="border border-slate-800 p-0">
                      <input
                        type="text"
                        value={row[colKey]}
                        onChange={(e) =>
                          commitState((prev) => {
                            const nextRows = [...prev.rows];
                            nextRows[idx] = { ...nextRows[idx], [colKey]: e.target.value };
                            return { ...prev, rows: nextRows };
                          })
                        }
                        className="w-full px-1.5 py-1.5 text-center text-xs font-mono tabular-nums bg-transparent focus:outline-none focus:bg-blue-50/60"
                      />
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {/* Official Administrative Signature Footer */}
        <div className="pt-4 space-y-5 text-xs">
          <div className="flex justify-end">
            <div className="w-full sm:w-auto sm:min-w-[340px] text-center space-y-1">
              <input
                type="text"
                value={state.buddhistDateLine}
                onChange={(e) =>
                  commitState((prev) => ({ ...prev, buddhistDateLine: e.target.value }))
                }
                className="w-full text-center text-xs text-slate-800 bg-transparent focus:outline-none"
              />
              <input
                type="text"
                value={state.solarDateLine}
                onChange={(e) =>
                  commitState((prev) => ({ ...prev, solarDateLine: e.target.value }))
                }
                className="w-full text-center text-xs text-slate-800 bg-transparent focus:outline-none"
              />
            </div>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-4 gap-6 text-center">
            <div className="space-y-10">
              <p className="font-bold">បានឃើញ និងឯកភាព<br />គ្រូទទួលបន្ទុកថ្នាក់</p>
              <input
                type="text"
                value={state.sigTeacher}
                onChange={(e) => commitState((prev) => ({ ...prev, sigTeacher: e.target.value }))}
                placeholder=".............................."
                className="w-full text-center text-xs bg-transparent border-b border-dotted border-slate-300 focus:outline-none"
              />
            </div>
            <div className="space-y-10">
              <p className="font-bold">ហត្ថលេខា ឬស្នាមមេដៃ<br />អាណាព្យាបាលសិស្ស</p>
              <input
                type="text"
                value={state.sigParent}
                onChange={(e) => commitState((prev) => ({ ...prev, sigParent: e.target.value }))}
                placeholder=".............................."
                className="w-full text-center text-xs bg-transparent border-b border-dotted border-slate-300 focus:outline-none"
              />
            </div>
            <div className="space-y-10">
              <p className="font-bold">ហត្ថលេខា / ឈ្មោះសិស្ស</p>
              <input
                type="text"
                value={state.sigStudent}
                onChange={(e) => commitState((prev) => ({ ...prev, sigStudent: e.target.value }))}
                placeholder=".............................."
                className="w-full text-center text-xs bg-transparent border-b border-dotted border-slate-300 focus:outline-none"
              />
            </div>
            <div className="space-y-10">
              <p className="font-bold">បានឃើញ និងឯកភាព<br />ប្រធាន គគថ</p>
              <input
                type="text"
                value={state.sigCct}
                onChange={(e) => commitState((prev) => ({ ...prev, sigCct: e.target.value }))}
                placeholder=".............................."
                className="w-full text-center text-xs bg-transparent border-b border-dotted border-slate-300 focus:outline-none"
              />
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
