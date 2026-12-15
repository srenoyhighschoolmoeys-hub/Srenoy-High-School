import React, { useEffect, useMemo, useState } from 'react';
import {
  CheckSquare,
  Calendar,
  Save,
  UserCheck,
  AlertCircle,
} from 'lucide-react';
import {
  AttendanceRecord,
  AttendanceStatus,
  SchoolProfile,
  StudentRecord,
} from '../types/governance';
import { CORE_SHEET_NAMES } from '../data/governanceBooks';
import {
  AppendixExportColumn,
  exportOfficialAppendixPdf,
  exportTableToAppendixExcel,
  parseTableFromExcelRows,
  readExcelFileRows,
} from '../services/appendixExportImport';
import { ExcelPdfToolbar } from './ExcelPdfToolbar';

interface DailyAttendanceViewProps {
  students: StudentRecord[];
  attendanceRecords: AttendanceRecord[];
  hasAttendanceTab: boolean;
  isLoading: boolean;
  selectedDate: string;
  onChangeDate: (date: string) => void;
  recordedByLabel: string;
  schoolTitle?: string;
  schoolProfile?: SchoolProfile;
  onSaveAttendanceBatch: (
    date: string,
    gradeClass: string,
    records: Array<Omit<AttendanceRecord, 'rowNumber'>>
  ) => void;
  onInitializeMissingTabs: () => void;
}

const ATTENDANCE_APPENDIX_COLUMNS: AppendixExportColumn[] = [
  { key: 'date', label: 'កាលបរិច្ឆេទ', hints: ['date', 'កាលបរិច្ឆេទ', 'ថ្ងៃ'], width: 14, align: 'center' },
  { key: 'studentId', label: 'អត្តលេខសិស្ស', hints: ['studentid', 'id', 'អត្តលេខ'], width: 15 },
  { key: 'studentName', label: 'គោត្តនាម និងនាម', hints: ['studentname', 'name', 'ឈ្មោះ'], width: 24 },
  { key: 'gradeClass', label: 'ថ្នាក់', hints: ['grade', 'class', 'ថ្នាក់'], width: 12, align: 'center' },
  { key: 'gender', label: 'ភេទ', hints: ['gender', 'sex', 'ភេទ'], width: 10, align: 'center' },
  { key: 'status', label: 'ស្ថានភាពវត្តមាន', hints: ['status', 'វត្តមាន', 'ស្ថានភាព'], width: 16, align: 'center' },
  { key: 'reason', label: 'មូលហេតុអវត្តមាន', hints: ['reason', 'note', 'មូលហេតុ', 'ផ្សេងៗ'], width: 24 },
  { key: 'recordedBy', label: 'អ្នកកត់ត្រា', hints: ['recordedby', 'teacher', 'អ្នកកត់ត្រា'], width: 18 },
];

interface DraftRow {
  student: StudentRecord;
  status: AttendanceStatus;
  reason: string;
  alreadySaved: boolean;
}

export const DailyAttendanceView: React.FC<DailyAttendanceViewProps> = ({
  students,
  attendanceRecords,
  hasAttendanceTab,
  isLoading,
  selectedDate,
  onChangeDate,
  recordedByLabel,
  schoolTitle = 'សាលារៀន',
  schoolProfile,
  onSaveAttendanceBatch,
  onInitializeMissingTabs,
}) => {
  const activeStudents = useMemo(
    () => students.filter((s) => s.status === 'កំពុងសិក្សា'),
    [students]
  );

  const uniqueClasses = useMemo(() => {
    const set = new Set<string>();
    activeStudents.forEach((s) => {
      if (s.gradeClass) set.add(s.gradeClass);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [activeStudents]);

  const [selectedClass, setSelectedClass] = useState<string>('ALL');
  const [draftMap, setDraftMap] = useState<
    Record<string, { status: AttendanceStatus; reason: string }>
  >({});

  // Hydrate existing records for selectedDate from Google Sheets
  const existingForDate = useMemo(() => {
    const map = new Map<string, AttendanceRecord>();
    attendanceRecords
      .filter((r) => r.date === selectedDate)
      .forEach((r) => {
        map.set(r.studentId, r);
      });
    return map;
  }, [attendanceRecords, selectedDate]);

  useEffect(() => {
    const nextDraft: Record<string, { status: AttendanceStatus; reason: string }> = {};
    activeStudents.forEach((s) => {
      const existing = existingForDate.get(s.studentId);
      nextDraft[s.studentId] = {
        status: existing ? existing.status : 'មករៀន',
        reason: existing ? existing.reason : '',
      };
    });
    setDraftMap(nextDraft);
  }, [activeStudents, existingForDate]);

  const visibleRows: DraftRow[] = useMemo(() => {
    return activeStudents
      .filter((s) => selectedClass === 'ALL' || s.gradeClass === selectedClass)
      .map((student) => {
        const draft = draftMap[student.studentId] || { status: 'មករៀន', reason: '' };
        return {
          student,
          status: draft.status,
          reason: draft.reason,
          alreadySaved: existingForDate.has(student.studentId),
        };
      });
  }, [activeStudents, selectedClass, draftMap, existingForDate]);

  const summary = useMemo(() => {
    const total = visibleRows.length;
    const present = visibleRows.filter((r) => r.status === 'មករៀន').length;
    const excused = visibleRows.filter((r) => r.status === 'ច្បាប់').length;
    const unexcused = visibleRows.filter((r) => r.status === 'ឥតច្បាប់').length;
    const rate = total > 0 ? Math.round((present / total) * 1000) / 10 : 0;
    return { total, present, excused, unexcused, rate };
  }, [visibleRows]);

  const setStudentStatus = (studentId: string, status: AttendanceStatus) => {
    setDraftMap((prev) => ({
      ...prev,
      [studentId]: {
        status,
        reason: status === 'មករៀន' ? '' : prev[studentId]?.reason || '',
      },
    }));
  };

  const setStudentReason = (studentId: string, reason: string) => {
    setDraftMap((prev) => ({
      ...prev,
      [studentId]: {
        status: prev[studentId]?.status || 'មករៀន',
        reason,
      },
    }));
  };

  const handleMarkAllPresent = () => {
    setDraftMap((prev) => {
      const next = { ...prev };
      visibleRows.forEach((row) => {
        next[row.student.studentId] = { status: 'មករៀន', reason: '' };
      });
      return next;
    });
  };

  const handleSubmitBatch = () => {
    if (visibleRows.length === 0) return;
    const payload: Array<Omit<AttendanceRecord, 'rowNumber'>> = visibleRows.map((row) => ({
      date: selectedDate,
      studentId: row.student.studentId,
      studentName: row.student.fullName,
      gradeClass: row.student.gradeClass,
      gender: row.student.gender,
      status: row.status,
      reason: row.reason.trim(),
      recordedBy: recordedByLabel,
    }));
    onSaveAttendanceBatch(
      selectedDate,
      selectedClass === 'ALL' ? 'គ្រប់ថ្នាក់' : `ថ្នាក់ ${selectedClass}`,
      payload
    );
  };

  const handleExportAttendanceExcel = (templateOnly = false) => {
    const classLabel = selectedClass === 'ALL' ? 'គ្រប់ថ្នាក់ទាំងអស់' : `ថ្នាក់ ${selectedClass}`;
    exportTableToAppendixExcel({
      filename: templateOnly
        ? `គំរូ_វត្តមានសិស្សប្រចាំថ្ងៃ.xlsx`
        : `វត្តមានសិស្ស_${selectedDate}_${selectedClass === 'ALL' ? 'ទាំងអស់' : selectedClass}.xlsx`,
      sheetName: 'Daily_Attendance',
      appendixCode: 'ឧបសម្ព័ន្ធ · វត្តមានសិស្សប្រចាំថ្ងៃ',
      titleKm: 'តារាងស្រង់វត្តមានសិស្សប្រចាំថ្ងៃ (បញ្ជីហៅឈ្មោះសិស្ស)',
      subtitleKm: `កាលបរិច្ឆេទ៖ ${selectedDate} · ${classLabel}`,
      schoolTitle,
      schoolProfile,
      metaRows: [
        { label: 'កាលបរិច្ឆេទ', value: selectedDate },
        { label: 'ថ្នាក់រៀន', value: classLabel },
        {
          label: 'សង្ខេបវត្តមាន',
          value: `សរុប ${summary.total} · មករៀន ${summary.present} (${summary.rate}%) · ច្បាប់ ${summary.excused} · ឥតច្បាប់ ${summary.unexcused}`,
        },
      ],
      columns: ATTENDANCE_APPENDIX_COLUMNS,
      rows: templateOnly
        ? visibleRows.map((row) => ({
            date: selectedDate,
            studentId: row.student.studentId,
            studentName: row.student.fullName,
            gradeClass: row.student.gradeClass,
            gender: row.student.gender,
            status: 'មករៀន',
            reason: '',
            recordedBy: recordedByLabel,
          }))
        : visibleRows.map((row) => ({
            date: selectedDate,
            studentId: row.student.studentId,
            studentName: row.student.fullName,
            gradeClass: row.student.gradeClass,
            gender: row.student.gender,
            status: row.status,
            reason: row.reason,
            recordedBy: recordedByLabel,
          })),
      footerSummaryRows: templateOnly
        ? []
        : [
            [
              'សរុប',
              `${summary.total} នាក់`,
              `មករៀន ${summary.present}`,
              `ច្បាប់ ${summary.excused}`,
              `ឥតច្បាប់ ${summary.unexcused}`,
              `${summary.rate}%`,
              '',
              '',
            ],
          ],
      signatureRoles: ['បានឃើញ និងឯកភាព (នាយកសាលា)', 'គ្រូបន្ទុកថ្នាក់ / អ្នកស្រង់វត្តមាន'],
      isTemplateOnly: templateOnly && visibleRows.length === 0,
    });
  };

  const handleImportAttendanceExcel = async (file: File): Promise<string> => {
    const { allRows } = await readExcelFileRows(file);
    const records = parseTableFromExcelRows(allRows, ATTENDANCE_APPENDIX_COLUMNS);
    if (records.length === 0) {
      throw new Error('មិនរកឃើញជួរវត្តមានសិស្សក្នុងឯកសារ Excel នេះទេ។ សូមប្រើ «គំរូ Excel»។');
    }

    const byId = new Map<string, StudentRecord>();
    const byName = new Map<string, StudentRecord>();
    activeStudents.forEach((s) => {
      byId.set(s.studentId.trim().toLowerCase(), s);
      byName.set(s.fullName.trim().toLowerCase(), s);
    });

    let matched = 0;
    setDraftMap((prev) => {
      const next = { ...prev };
      records.forEach((rec) => {
        const stu =
          (rec.studentId && byId.get(rec.studentId.trim().toLowerCase())) ||
          (rec.studentName && byName.get(rec.studentName.trim().toLowerCase()));
        if (!stu) return;
        const rawSt = (rec.status || '').trim().toLowerCase();
        let status: AttendanceStatus = 'មករៀន';
        if (rawSt.includes('ឥត') || rawSt === 'a' || rawSt === 'unexcused' || rawSt === 'absent') {
          status = 'ឥតច្បាប់';
        } else if (rawSt.includes('ច្បាប់') || rawSt === 'p' || rawSt === 'e' || rawSt === 'excused' || rawSt === 'permission') {
          status = 'ច្បាប់';
        }
        next[stu.studentId] = {
          status,
          reason: status === 'មករៀន' ? '' : (rec.reason || '').trim(),
        };
        matched += 1;
      });
      return next;
    });

    if (matched === 0) {
      throw new Error('មិនមានអត្តលេខ ឬឈ្មោះសិស្សណាត្រូវគ្នានឹងបញ្ជីសិស្សសាលាទេ។');
    }
    return `បាននាំចូលវត្តមាន ${matched} នាក់ — ចុច «រក្សាទុកវត្តមានចូល Google Sheet» ដើម្បីរក្សាទុក`;
  };

  const handleExportAttendancePdf = () => {
    const classLabel = selectedClass === 'ALL' ? 'គ្រប់ថ្នាក់ទាំងអស់' : `ថ្នាក់ ${selectedClass}`;
    exportOfficialAppendixPdf({
      titleKm: 'តារាងស្រង់វត្តមានសិស្សប្រចាំថ្ងៃ (បញ្ជីហៅឈ្មោះសិស្ស)',
      subtitleKm: `កាលបរិច្ឆេទ៖ ${selectedDate} · ${classLabel}`,
      appendixCode: 'ឧបសម្ព័ន្ធ · វត្តមានប្រចាំថ្ងៃ',
      schoolTitle,
      schoolProfile,
      orientation: 'portrait',
      dateText: selectedDate,
      kpis: [
        { label: 'សិស្សក្នុងបញ្ជី', value: `${summary.total} នាក់` },
        { label: 'មករៀន', value: `${summary.present} (${summary.rate}%)` },
        { label: 'មានច្បាប់', value: `${summary.excused} នាក់` },
        { label: 'ឥតច្បាប់', value: `${summary.unexcused} នាក់` },
      ],
      sections: [
        {
          heading: 'បញ្ជីវត្តមានសិស្សលម្អិត',
          kind: 'table',
          columns: ATTENDANCE_APPENDIX_COLUMNS.filter((c) => c.key !== 'date' && c.key !== 'recordedBy'),
          rows: visibleRows.map((row) => ({
            studentId: row.student.studentId,
            studentName: row.student.fullName,
            gradeClass: row.student.gradeClass,
            gender: row.student.gender,
            status: row.status,
            reason: row.reason || '—',
          })),
        },
      ],
      signatureRoles: ['បានឃើញ និងឯកភាព (នាយកសាលា)', 'គ្រូបន្ទុកថ្នាក់ / អ្នកស្រង់វត្តមាន'],
    });
  };

  if (!hasAttendanceTab) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-10 text-center">
        <CheckSquare className="w-10 h-10 text-slate-400 mx-auto mb-3" />
        <h2 className="text-lg font-semibold text-slate-900">
          មិនទាន់មានផ្ទាំង «Daily_Attendance» ក្នុង Google Sheet នេះទេ
        </h2>
        <p className="text-sm text-slate-600 mt-1.5 max-w-md mx-auto">
          សូមបន្ថែមផ្ទាំងវត្តមានប្រចាំថ្ងៃដោយស្វ័យប្រវត្តិ ដើម្បីចាប់ផ្តើមស្រង់វត្តមានសិស្ស។
        </p>
        <button
          type="button"
          onClick={onInitializeMissingTabs}
          className="mt-5 px-4 py-2 text-sm font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer"
        >
          បន្ថែមផ្ទាំងទិន្នន័យដែលខ្វះដោយស្វ័យប្រវត្តិ
        </button>
      </div>
    );
  }

  return (
    <div className="space-y-6">
      {/* Controls Bar */}
      <div className="bg-white border border-slate-200 rounded-xl p-5 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        <div className="flex flex-wrap items-center gap-3">
          <div className="flex items-center gap-2 border border-slate-300 rounded-lg px-3 py-2 bg-white">
            <Calendar className="w-4 h-4 text-slate-500" />
            <input
              type="date"
              value={selectedDate}
              onChange={(e) => onChangeDate(e.target.value)}
              aria-label="កាលបរិច្ឆេទស្រង់វត្តមាន"
              className="text-sm font-mono text-slate-800 focus:outline-none"
            />
          </div>

          <select
            value={selectedClass}
            onChange={(e) => setSelectedClass(e.target.value)}
            aria-label="ជ្រើសរើសថ្នាក់"
            className="px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white text-slate-700"
          >
            <option value="ALL">គ្រប់ថ្នាក់ទាំងអស់ ({activeStudents.length})</option>
            {uniqueClasses.map((cls) => (
              <option key={cls} value={cls}>
                ថ្នាក់ {cls}
              </option>
            ))}
          </select>

          <button
            type="button"
            onClick={handleMarkAllPresent}
            disabled={visibleRows.length === 0}
            className="px-3.5 py-2 text-sm font-medium text-emerald-800 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-lg transition-colors flex items-center gap-2 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
          >
            <UserCheck className="w-4 h-4" />
            <span>កំណត់ «មករៀនទាំងអស់»</span>
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <ExcelPdfToolbar
            compact
            onExportExcel={() => handleExportAttendanceExcel(false)}
            onDownloadTemplate={() => handleExportAttendanceExcel(true)}
            onImportExcel={handleImportAttendanceExcel}
            onExportPdf={handleExportAttendancePdf}
          />
          <button
            type="button"
            onClick={handleSubmitBatch}
            disabled={visibleRows.length === 0}
            className="px-4 py-2 text-sm font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg transition-colors flex items-center gap-2 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
          >
            <Save className="w-4 h-4" />
            <span>រក្សាទុកវត្តមានចូល Google Sheet</span>
          </button>
        </div>
      </div>

      {/* Real-time Draft Summary Metrics */}
      <div className="grid grid-cols-2 lg:grid-cols-5 gap-4">
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs text-slate-500">សិស្សក្នុងបញ្ជី</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-slate-900 mt-1">
            {summary.total}
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs text-slate-500">មករៀន</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-emerald-700 mt-1">
            {summary.present}
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs text-slate-500">មានច្បាប់</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-amber-700 mt-1">
            {summary.excused}
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs text-slate-500">អវត្តមានឥតច្បាប់</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-red-700 mt-1">
            {summary.unexcused}
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4 col-span-2 lg:col-span-1">
          <p className="text-xs text-slate-500">អត្រាវត្តមាន</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-blue-900 mt-1">
            {summary.rate}%
          </p>
        </div>
      </div>

      {existingForDate.size > 0 && (
        <div className="flex items-center gap-2 text-xs text-slate-600 px-1">
          <AlertCircle className="w-4 h-4 text-blue-800 shrink-0" />
          <span>
            មានទិន្នន័យវត្តមានចំនួន{' '}
            <strong className="font-mono tabular-nums text-slate-900">
              {existingForDate.size}
            </strong>{' '}
            កំណត់ត្រាសម្រាប់ថ្ងៃទី <span className="font-mono">{selectedDate}</span> រួចហើយនៅក្នុង
            Google Sheet។ ការរក្សាទុកថ្មីនឹងបន្ថែម ឬធ្វើបច្ចុប្បន្នភាពជួរដែលមានស្រាប់។
          </span>
        </div>
      )}

      {/* Roll Call Table */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        {isLoading ? (
          <div className="p-6 space-y-3">
            {[1, 2, 3, 4].map((n) => (
              <div key={n} className="h-10 bg-slate-100 rounded animate-pulse" />
            ))}
          </div>
        ) : visibleRows.length === 0 ? (
          <div className="p-12 text-center">
            <CheckSquare className="w-10 h-10 text-slate-300 mx-auto mb-3" />
            <h3 className="text-base font-semibold text-slate-900">
              មិនទាន់មានសិស្សសកម្មសម្រាប់ស្រង់វត្តមានទេ
            </h3>
            <p className="text-sm text-slate-500 mt-1 max-w-md mx-auto">
              សូមបន្ថែមបញ្ជីឈ្មោះសិស្សនៅក្នុងផ្ទាំង «ទិន្នន័យសិស្ស» ជាមុនសិន
              ដើម្បីប្រើប្រាស់មុខងារស្រង់វត្តមានប្រចាំថ្ងៃដោយស្វ័យប្រវត្តិ។
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                  <th className="py-3 px-4 whitespace-nowrap">អត្តលេខ</th>
                  <th className="py-3 px-4 whitespace-nowrap">គោត្តនាម-នាម</th>
                  <th className="py-3 px-4 whitespace-nowrap">ភេទ</th>
                  <th className="py-3 px-4 whitespace-nowrap">ថ្នាក់</th>
                  <th className="py-3 px-4 whitespace-nowrap">ស្ថានភាពវត្តមាន</th>
                  <th className="py-3 px-4 whitespace-nowrap">មូលហេតុ/កំណត់សម្គាល់</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {visibleRows.map(({ student, status, reason, alreadySaved }) => (
                  <tr key={student.studentId} className="hover:bg-slate-50 transition-colors">
                    <td className="py-2.5 px-4 font-mono text-xs tabular-nums text-slate-700 whitespace-nowrap">
                      {student.studentId}
                    </td>
                    <td className="py-2.5 px-4 whitespace-nowrap">
                      <span className="font-medium text-slate-900">{student.fullName}</span>
                      {alreadySaved && (
                        <span className="ml-2 text-xs text-slate-400">· បានរក្សាទុក</span>
                      )}
                    </td>
                    <td className="py-2.5 px-4 text-slate-600 whitespace-nowrap">
                      {student.gender}
                    </td>
                    <td className="py-2.5 px-4 font-mono text-xs text-slate-700 whitespace-nowrap">
                      {student.gradeClass}
                    </td>
                    <td className="py-2.5 px-4 whitespace-nowrap">
                      <div className="inline-flex items-center p-0.5 bg-slate-100 rounded-lg border border-slate-200">
                        {(['មករៀន', 'ច្បាប់', 'ឥតច្បាប់'] as AttendanceStatus[]).map((opt) => {
                          const active = status === opt;
                          const activeColor =
                            opt === 'មករៀន'
                              ? 'bg-emerald-700 text-white'
                              : opt === 'ច្បាប់'
                              ? 'bg-amber-600 text-white'
                              : 'bg-red-700 text-white';
                          return (
                            <button
                              key={opt}
                              type="button"
                              onClick={() => setStudentStatus(student.studentId, opt)}
                              className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                                active ? activeColor : 'text-slate-600 hover:text-slate-900'
                              }`}
                            >
                              {opt}
                            </button>
                          );
                        })}
                      </div>
                    </td>
                    <td className="py-2.5 px-4 min-w-[220px]">
                      <input
                        type="text"
                        value={reason}
                        onChange={(e) => setStudentReason(student.studentId, e.target.value)}
                        placeholder={status === 'មករៀន' ? '—' : 'បញ្ជាក់មូលហេតុ...'}
                        disabled={status === 'មករៀន'}
                        className="w-full px-2.5 py-1.5 text-xs border border-slate-200 rounded-md focus:outline-none focus:ring-1 focus:ring-blue-700 disabled:bg-slate-50 disabled:text-slate-400"
                      />
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};
