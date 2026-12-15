import React, { useMemo, useState } from 'react';
import {
  Plus,
  Search,
  Pencil,
  Trash2,
  Users,
  X,
  RefreshCw,
  ExternalLink,
  SlidersHorizontal,
  Eye,
  Database,
  Columns3,
  CheckCircle2,
} from 'lucide-react';
import {
  SchoolProfile,
  Source1ColumnDef,
  Source1MasterSummary,
  StudentRecord,
  StudentStatus,
} from '../types/governance';
import { CORE_SHEET_NAMES } from '../data/governanceBooks';
import {
  AppendixExportColumn,
  exportOfficialAppendixPdf,
  exportTableToAppendixExcel,
  parseTableFromExcelRows,
  readExcelFileRows,
} from '../services/appendixExportImport';
import { buildStudentFromDynamicFields } from '../services/source1MasterStudents';
import { ExcelPdfToolbar } from './ExcelPdfToolbar';

interface StudentsManagerProps {
  students: StudentRecord[];
  hasStudentsTab: boolean;
  isLoading: boolean;
  schoolTitle?: string;
  schoolProfile?: SchoolProfile;
  source1Master?: Source1MasterSummary | null;
  activeStudentColumns?: Source1ColumnDef[];
  isStudentsTabSchemaSynced?: boolean;
  onSyncColumnsToSystemSheet?: () => void;
  onRefreshSource1?: () => void;
  onOpenSource1Settings?: () => void;
  onAddStudent: (student: Omit<StudentRecord, 'rowNumber'>) => void;
  onUpdateStudent: (rowNumber: number, student: Omit<StudentRecord, 'rowNumber'>) => void;
  onDeleteStudent: (student: StudentRecord) => void;
  onImportStudents?: (students: Array<Omit<StudentRecord, 'rowNumber'>>) => void;
  onInitializeMissingTabs: () => void;
}

const STUDENT_APPENDIX_COLUMNS: AppendixExportColumn[] = [
  { key: 'studentId', label: 'អត្តលេខសិស្ស', hints: ['studentid', 'id', 'អត្តលេខ', 'លេខកូដ'], width: 15 },
  { key: 'fullName', label: 'គោត្តនាម និងនាម', hints: ['fullname', 'name', 'ឈ្មោះ', 'សិស្ស'], width: 24 },
  { key: 'gender', label: 'ភេទ', hints: ['gender', 'sex', 'ភេទ'], width: 10, align: 'center' },
  { key: 'dob', label: 'ថ្ងៃខែឆ្នាំកំណើត', hints: ['dob', 'birth', 'កំណើត'], width: 16, align: 'center' },
  { key: 'gradeClass', label: 'ថ្នាក់', hints: ['grade', 'class', 'ថ្នាក់'], width: 12, align: 'center' },
  { key: 'guardianName', label: 'ឈ្មោះអាណាព្យាបាល', hints: ['guardian', 'parent', 'អាណាព្យាបាល', 'ឪពុក', 'ម្តាយ'], width: 22 },
  { key: 'guardianPhone', label: 'ទូរស័ព្ទអាណាព្យាបាល', hints: ['phone', 'tel', 'ទូរស័ព្ទ'], width: 16 },
  { key: 'status', label: 'ស្ថានភាព', hints: ['status', 'ស្ថានភាព'], width: 15, align: 'center' },
  { key: 'note', label: 'ផ្សេងៗ', hints: ['note', 'remark', 'ផ្សេងៗ', 'កំណត់សម្គាល់'], width: 20 },
];

const EMPTY_FORM: Omit<StudentRecord, 'rowNumber'> = {
  studentId: '',
  fullName: '',
  gender: 'ប្រុស',
  dob: '',
  gradeClass: '',
  guardianName: '',
  guardianPhone: '',
  status: 'កំពុងសិក្សា',
  note: '',
};

export const StudentsManager: React.FC<StudentsManagerProps> = ({
  students,
  hasStudentsTab,
  isLoading,
  schoolTitle = 'សាលារៀន',
  schoolProfile,
  source1Master,
  activeStudentColumns = [],
  isStudentsTabSchemaSynced = true,
  onSyncColumnsToSystemSheet,
  onRefreshSource1,
  onOpenSource1Settings,
  onAddStudent,
  onUpdateStudent,
  onDeleteStudent,
  onImportStudents,
  onInitializeMissingTabs,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const [classFilter, setClassFilter] = useState<string>('ALL');
  const [statusFilter, setStatusFilter] = useState<string>('ALL');
  const [tableViewMode, setTableViewMode] = useState<'full' | 'compact'>('full');
  const [detailStudent, setDetailStudent] = useState<StudentRecord | null>(null);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingRow, setEditingRow] = useState<number | null>(null);
  const [formState, setFormState] = useState<Omit<StudentRecord, 'rowNumber'>>(EMPTY_FORM);
  const [dynamicFields, setDynamicFields] = useState<Record<string, string>>({});

  const isSource1Active = Boolean(
    source1Master && source1Master.active && source1Master.columns.length > 0
  );
  const effectiveColumns = useMemo<Source1ColumnDef[]>(() => {
    if (isSource1Active && source1Master) return source1Master.columns;
    return activeStudentColumns;
  }, [isSource1Active, source1Master, activeStudentColumns]);

  const hasDynamicSchema = effectiveColumns.length > 0;
  const showFullColumns = hasDynamicSchema && tableViewMode === 'full';

  const uniqueClasses = useMemo(() => {
    const set = new Set<string>();
    students.forEach((s) => {
      if (s.gradeClass) set.add(s.gradeClass);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [students]);

  const filteredStudents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return students.filter((s) => {
      if (classFilter !== 'ALL' && s.gradeClass !== classFilter) return false;
      if (statusFilter !== 'ALL' && s.status !== statusFilter) return false;
      if (!q) return true;
      if (
        s.studentId.toLowerCase().includes(q) ||
        s.fullName.toLowerCase().includes(q) ||
        s.gradeClass.toLowerCase().includes(q) ||
        s.guardianName.toLowerCase().includes(q) ||
        s.guardianPhone.toLowerCase().includes(q) ||
        s.note.toLowerCase().includes(q)
      ) {
        return true;
      }
      if (s.extraFields) {
        return Object.values(s.extraFields).some((v) => v.toLowerCase().includes(q));
      }
      return false;
    });
  }, [students, searchQuery, classFilter, statusFilter]);

  const femaleCount = useMemo(
    () => filteredStudents.filter((s) => s.gender === 'ស្រី').length,
    [filteredStudents]
  );

  const openCreateModal = () => {
    setEditingRow(null);
    const nextNum = String(students.length + 1).padStart(4, '0');
    if (hasDynamicSchema) {
      const init: Record<string, string> = {};
      effectiveColumns.forEach((col) => {
        const lower = col.label.toLowerCase();
        if (lower.includes('ថ្នាក់') || lower.includes('class') || lower.includes('grade')) {
          init[col.label] = classFilter !== 'ALL' ? classFilter : '';
        } else if (lower.includes('ស្ថានភាព') || lower.includes('status')) {
          init[col.label] = 'កំពុងសិក្សា';
        } else {
          init[col.label] = '';
        }
      });
      setDynamicFields(init);
    } else {
      setFormState({
        ...EMPTY_FORM,
        studentId: `ST-${nextNum}`,
        gradeClass: classFilter !== 'ALL' ? classFilter : '',
      });
    }
    setIsModalOpen(true);
  };

  const openEditModal = (student: StudentRecord) => {
    setEditingRow(student.rowNumber);
    if (hasDynamicSchema) {
      const init: Record<string, string> = {};
      effectiveColumns.forEach((col) => {
        init[col.label] = student.extraFields?.[col.label] ?? '';
      });
      setDynamicFields(init);
    } else {
      setFormState({
        studentId: student.studentId,
        fullName: student.fullName,
        gender: student.gender,
        dob: student.dob,
        gradeClass: student.gradeClass,
        guardianName: student.guardianName,
        guardianPhone: student.guardianPhone,
        status: student.status,
        note: student.note,
      });
    }
    setIsModalOpen(true);
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (hasDynamicSchema) {
      const hasAnyValue = Object.values(dynamicFields).some((v) => v.trim() !== '');
      if (!hasAnyValue) return;
      const built = buildStudentFromDynamicFields(
        dynamicFields,
        effectiveColumns,
        students.length
      );
      if (editingRow !== null) {
        onUpdateStudent(editingRow, built);
      } else {
        onAddStudent(built);
      }
      setIsModalOpen(false);
      return;
    }

    if (!formState.studentId.trim() || !formState.fullName.trim()) return;
    if (editingRow !== null) {
      onUpdateStudent(editingRow, formState);
    } else {
      onAddStudent(formState);
    }
    setIsModalOpen(false);
  };

  const handleExportStudentsExcel = (templateOnly = false) => {
    const today = new Date().toISOString().slice(0, 10);
    const classLabel = classFilter === 'ALL' ? 'គ្រប់ថ្នាក់ទាំងអស់' : `ថ្នាក់ ${classFilter}`;

    const exportCols: AppendixExportColumn[] = hasDynamicSchema
      ? effectiveColumns.map((c) => ({
          key: `col_${c.index}`,
          label: c.label,
          width: 18,
        }))
      : STUDENT_APPENDIX_COLUMNS;

    const exportRows = templateOnly
      ? []
      : hasDynamicSchema
      ? filteredStudents.map((s) => {
          const rec: Record<string, string> = {};
          effectiveColumns.forEach((c) => {
            rec[`col_${c.index}`] = s.extraFields?.[c.label] || '';
          });
          return rec;
        })
      : filteredStudents.map((s) => ({
          studentId: s.studentId,
          fullName: s.fullName,
          gender: s.gender,
          dob: s.dob,
          gradeClass: s.gradeClass,
          guardianName: s.guardianName,
          guardianPhone: s.guardianPhone,
          status: s.status,
          note: s.note,
        }));

    exportTableToAppendixExcel({
      filename: templateOnly
        ? `គំរូ_បញ្ជីសិស្ស_${exportCols.length}ជួរឈរ.xlsx`
        : `បញ្ជីឈ្មោះសិស្ស_${classFilter === 'ALL' ? 'ទាំងអស់' : classFilter}_${today}.xlsx`,
      sheetName: 'Students',
      appendixCode: 'ឧបសម្ព័ន្ធ · បញ្ជីឈ្មោះសិស្សសម្រេច',
      titleKm: 'បញ្ជីឈ្មោះសិស្ស និងព័ត៌មានលម្អិតពេញលេញ (ប្រភពទី ១)',
      subtitleKm: `តម្រងថ្នាក់៖ ${classLabel} · ស្ថានភាព៖ ${statusFilter === 'ALL' ? 'ទាំងអស់' : statusFilter}`,
      schoolTitle,
      schoolProfile,
      metaRows: [
        { label: 'ថ្នាក់រៀន', value: classLabel },
        { label: 'សិស្សសរុប / ស្រី', value: `${filteredStudents.length} នាក់ (ស្រី ${femaleCount} នាក់)` },
        {
          label: 'រចនាសម្ព័ន្ធជួរឈរ',
          value: `${exportCols.length} ជួរឈរ (${
            isSource1Active && source1Master
              ? `${source1Master.spreadsheetTitle} · ${source1Master.tabTitle}`
              : CORE_SHEET_NAMES.STUDENTS
          })`,
        },
        { label: 'កាលបរិច្ឆេទនាំចេញ', value: today },
      ],
      columns: exportCols,
      rows: exportRows,
      footerSummaryRows: templateOnly
        ? []
        : [['សរុប', `${filteredStudents.length} នាក់`, `ស្រី ${femaleCount}`]],
      signatureRoles: ['បានឃើញ និងឯកភាព (នាយកសាលា)', 'គ្រូបន្ទុកថ្នាក់ / លេខាធិការសាលា'],
      isTemplateOnly: templateOnly,
    });
  };

  const handleImportStudentsExcel = async (file: File): Promise<string> => {
    if (!onImportStudents) {
      throw new Error('មិនមានសិទ្ធិនាំចូលទិន្នន័យសិស្សទេ។');
    }
    const { allRows } = await readExcelFileRows(file);

    if (hasDynamicSchema) {
      const dynamicImportCols: AppendixExportColumn[] = effectiveColumns.map((c) => ({
        key: c.label,
        label: c.label,
        hints: [c.label, c.colLetter],
      }));
      const records = parseTableFromExcelRows(allRows, dynamicImportCols);
      if (records.length === 0) {
        throw new Error(
          `មិនរកឃើញជួរទិន្នន័យសិស្សត្រឹមត្រូវតាម ${effectiveColumns.length} ជួរឈរទេ។ សូមទាញយក «គំរូ Excel» ជាគំរូ។`
        );
      }
      const parsed: Array<Omit<StudentRecord, 'rowNumber'>> = [];
      records.forEach((rec, idx) => {
        const hasVal = Object.values(rec).some((v) => (v || '').trim() !== '');
        if (!hasVal) return;
        parsed.push(
          buildStudentFromDynamicFields(rec, effectiveColumns, students.length + idx)
        );
      });
      if (parsed.length === 0) {
        throw new Error('មិនមានទិន្នន័យសិស្សត្រឹមត្រូវសម្រាប់នាំចូលទេ។');
      }
      onImportStudents(parsed);
      return `បានអានសិស្ស ${parsed.length} នាក់ (${effectiveColumns.length} ជួរឈរ) — សូមបញ្ជាក់ការរក្សាទុក`;
    }

    const records = parseTableFromExcelRows(allRows, STUDENT_APPENDIX_COLUMNS);
    if (records.length === 0) {
      throw new Error('មិនរកឃើញជួរទិន្នន័យសិស្សត្រឹមត្រូវក្នុងឯកសារ Excel នេះទេ។ សូមទាញយក «គំរូ Excel» ជាគំរូ។');
    }
    const baseNum = students.length;
    const parsed: Array<Omit<StudentRecord, 'rowNumber'>> = [];
    records.forEach((rec, idx) => {
      const fullName = (rec.fullName || '').trim();
      if (!fullName) return;
      const rawGender = (rec.gender || '').trim().toLowerCase();
      const gender: 'ប្រុស' | 'ស្រី' =
        rawGender === 'ស្រី' || rawGender === 'f' || rawGender === 'female' || rawGender === 'ស'
          ? 'ស្រី'
          : 'ប្រុស';
      const rawStatus = (rec.status || '').trim();
      const status: StudentStatus =
        rawStatus === 'ផ្អាកការសិក្សា' || rawStatus === 'ផ្លាស់ចេញ' ? rawStatus : 'កំពុងសិក្សា';
      parsed.push({
        studentId:
          (rec.studentId || '').trim() || `ST-${String(baseNum + idx + 1).padStart(4, '0')}`,
        fullName,
        gender,
        dob: (rec.dob || '').trim(),
        gradeClass:
          (rec.gradeClass || '').trim() || (classFilter !== 'ALL' ? classFilter : ''),
        guardianName: (rec.guardianName || '').trim(),
        guardianPhone: (rec.guardianPhone || '').trim(),
        status,
        note: (rec.note || '').trim(),
      });
    });

    if (parsed.length === 0) {
      throw new Error('មិនមានឈ្មោះសិស្សត្រឹមត្រូវសម្រាប់នាំចូលទេ។');
    }
    onImportStudents(parsed);
    return `បានអានសិស្ស ${parsed.length} នាក់ — សូមបញ្ជាក់ការរក្សាទុក`;
  };

  const handleExportStudentsPdf = () => {
    const classLabel = classFilter === 'ALL' ? 'គ្រប់ថ្នាក់ទាំងអស់' : `ថ្នាក់ ${classFilter}`;

    const sections: Array<{
      heading: string;
      kind: 'table';
      columns: AppendixExportColumn[];
      rows: Array<Record<string, string>>;
    }> = [];

    if (showFullColumns && effectiveColumns.length > 0) {
      // Export 100% of ALL columns cleanly (splitting into legible landscape groups if > 11 columns)
      const MAX_PER_TABLE = 11;
      if (effectiveColumns.length <= MAX_PER_TABLE) {
        sections.push({
          heading: `តារាងបញ្ជីឈ្មោះសិស្សផ្លូវការ (${effectiveColumns.length} ជួរឈរពេញលេញ)`,
          kind: 'table',
          columns: effectiveColumns.map((c) => ({
            key: `col_${c.index}`,
            label: c.label,
            width: 14,
          })),
          rows: filteredStudents.map((s) => {
            const rec: Record<string, string> = {};
            effectiveColumns.forEach((c) => {
              rec[`col_${c.index}`] = s.extraFields?.[c.label] || '—';
            });
            return rec;
          }),
        });
      } else {
        const chunkSize = 10;
        for (let start = 0; start < effectiveColumns.length; start += chunkSize) {
          const slice = effectiveColumns.slice(start, start + chunkSize);
          const partIndex = Math.floor(start / chunkSize) + 1;
          const totalParts = Math.ceil(effectiveColumns.length / chunkSize);
          const includeNameAnchor = start > 0;
          const cols: AppendixExportColumn[] = [
            ...(includeNameAnchor
              ? [{ key: '__name', label: 'គោត្តនាម-នាម', width: 18 }]
              : []),
            ...slice.map((c) => ({
              key: `col_${c.index}`,
              label: c.label,
              width: 14,
            })),
          ];
          sections.push({
            heading: `ផ្នែកទី ${partIndex}/${totalParts} · ជួរឈរ ${slice[0].colLetter}–${slice[slice.length - 1].colLetter}`,
            kind: 'table',
            columns: cols,
            rows: filteredStudents.map((s) => {
              const rec: Record<string, string> = includeNameAnchor
                ? { __name: s.fullName }
                : {};
              slice.forEach((c) => {
                rec[`col_${c.index}`] = s.extraFields?.[c.label] || '—';
              });
              return rec;
            }),
          });
        }
      }
    } else {
      sections.push({
        heading: 'តារាងបញ្ជីឈ្មោះសិស្សផ្លូវការ',
        kind: 'table',
        columns: STUDENT_APPENDIX_COLUMNS,
        rows: filteredStudents.map((s) => ({
          studentId: s.studentId,
          fullName: s.fullName,
          gender: s.gender,
          dob: s.dob,
          gradeClass: s.gradeClass,
          guardianName: s.guardianName,
          guardianPhone: s.guardianPhone,
          status: s.status,
          note: s.note,
        })),
      });
    }

    exportOfficialAppendixPdf({
      titleKm: 'បញ្ជីឈ្មោះសិស្សសម្រេចតាមថ្នាក់រៀន និងព័ត៌មានពេញលេញ',
      subtitleKm: `តម្រង៖ ${classLabel} · ស្ថានភាព៖ ${statusFilter === 'ALL' ? 'ទាំងអស់' : statusFilter}`,
      appendixCode: 'ឧបសម្ព័ន្ធ · បញ្ជីសិស្សសាលារៀន (ប្រភពទី ១)',
      schoolTitle,
      schoolProfile,
      orientation: 'landscape',
      kpis: [
        { label: 'សិស្សសរុប', value: `${filteredStudents.length} នាក់` },
        { label: 'សិស្សស្រី', value: `${femaleCount} នាក់` },
        { label: 'សិស្សប្រុស', value: `${filteredStudents.length - femaleCount} នាក់` },
        {
          label: 'ជួរឈរព័ត៌មាន',
          value: `${hasDynamicSchema ? effectiveColumns.length : STUDENT_APPENDIX_COLUMNS.length} ជួរឈរ`,
        },
      ],
      sections,
      signatureRoles: ['បានឃើញ និងឯកភាព (នាយកសាលា)', 'គ្រូបន្ទុកថ្នាក់ / លេខាធិការសាលា'],
    });
  };

  if (!hasStudentsTab && !isSource1Active && students.length === 0) {
    return (
      <div className="surface-card rounded-2xl p-10 text-center">
        <Users className="w-10 h-10 text-slate-400 mx-auto mb-3" />
        <h2 className="text-lg font-semibold text-slate-900">
          មិនទាន់មានផ្ទាំងទិន្នន័យ «Students» ឬប្រភពទី ១ នៅឡើយទេ
        </h2>
        <p className="text-sm text-slate-600 mt-1.5 max-w-md mx-auto">
          អ្នកអាចភ្ជាប់ប្រភពទី ១ (ព័ត៌មានសិស្សសម្រេច) ឬបង្កើតផ្ទាំង Students ក្នុង Google Sheet នេះ។
        </p>
        <div className="mt-5 flex flex-wrap items-center justify-center gap-3">
          {onOpenSource1Settings && (
            <button
              type="button"
              onClick={onOpenSource1Settings}
              className="px-4 py-2 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-xl transition-colors cursor-pointer"
            >
              ភ្ជាប់ប្រភពទី ១ · ព័ត៌មានសិស្សសម្រេច
            </button>
          )}
          <button
            type="button"
            onClick={onInitializeMissingTabs}
            className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-xl transition-colors cursor-pointer"
          >
            បន្ថែមផ្ទាំង Students
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-6">
      {/* Authoritative Source 1 Master Directory & Exact Column Mirror Banner */}
      {isSource1Active && source1Master && (
        <div className="surface-card rounded-2xl p-5 space-y-4">
          <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
            <div className="flex items-start gap-3.5 min-w-0">
              <div className="w-10 h-10 rounded-xl bg-blue-50 text-blue-700 flex items-center justify-center shrink-0">
                <Database className="w-5 h-5" />
              </div>
              <div className="min-w-0 space-y-0.5">
                <p className="text-xs font-semibold text-blue-700">
                  ប្រភពសិស្សសម្រេចក្នុងប្រព័ន្ធ (ប្រភពទី ១ · បង្កើតជួរឈរដូចគ្នា ១០០%)
                </p>
                <h3 className="text-sm font-bold text-slate-900 truncate">
                  {source1Master.spreadsheetTitle} · សន្លឹក {source1Master.tabTitle}
                </h3>
                <p className="text-xs text-slate-500">
                  Range <span className="font-mono text-slate-700">{source1Master.range}</span>
                  <span aria-hidden="true"> · </span>
                  <span className="font-mono tabular-nums font-semibold text-slate-800">
                    {students.length} នាក់
                  </span>
                  <span aria-hidden="true"> · </span>
                  <span className="font-mono tabular-nums font-semibold text-blue-700">
                    {source1Master.columns.length} ជួរឈរដូចប្រភពទី ១
                  </span>
                  <span aria-hidden="true"> · </span>
                  <span>ទាញចុងក្រោយ {source1Master.syncedAt}</span>
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2 shrink-0">
              {onSyncColumnsToSystemSheet && !isStudentsTabSchemaSynced && (
                <button
                  type="button"
                  disabled={isLoading}
                  onClick={onSyncColumnsToSystemSheet}
                  className="px-3.5 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer disabled:opacity-50"
                >
                  <Columns3 className="w-3.5 h-3.5" />
                  <span>បង្កើត {source1Master.columns.length} ជួរឈរក្នុង Sheet ប្រព័ន្ធ</span>
                </button>
              )}
              {isStudentsTabSchemaSynced && (
                <span className="px-2.5 py-1.5 text-xs font-medium text-emerald-700 bg-emerald-50 border border-emerald-200 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap">
                  <CheckCircle2 className="w-3.5 h-3.5" />
                  <span>ជួរឈរផ្ទាំង Students ដូចប្រភពទី ១ ({source1Master.columns.length})</span>
                </span>
              )}
              {onRefreshSource1 && (
                <button
                  type="button"
                  disabled={isLoading}
                  onClick={onRefreshSource1}
                  className="px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer disabled:opacity-50"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${isLoading ? 'animate-spin' : ''}`} />
                  <span>ទាញឡើងវិញ</span>
                </button>
              )}
              <a
                href={source1Master.spreadsheetUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap"
              >
                <ExternalLink className="w-3.5 h-3.5 text-slate-500" />
                <span>បើក Sheet</span>
              </a>
              {onOpenSource1Settings && (
                <button
                  type="button"
                  onClick={onOpenSource1Settings}
                  className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
                >
                  <SlidersHorizontal className="w-3.5 h-3.5 text-slate-500" />
                  <span>ប្តូរប្រភពទី ១</span>
                </button>
              )}
            </div>
          </div>

          {/* Exact Mirrored Columns Directory Strip */}
          <div className="pt-3 border-t border-slate-100">
            <p className="text-[11px] font-semibold text-slate-500 mb-2">
              ជួរឈរទាំង {source1Master.columns.length} ដែលបានបង្កើតក្នុងប្រព័ន្ធដូចប្រភពទី ១៖
            </p>
            <div className="flex flex-wrap gap-1.5">
              {source1Master.columns.map((col) => (
                <span
                  key={col.index}
                  className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] bg-slate-50 border border-slate-200 rounded-md text-slate-700"
                >
                  <span className="font-mono text-[10px] font-semibold text-blue-700">
                    {col.colLetter}
                  </span>
                  <span>{col.label}</span>
                </span>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* Toolbar */}
      <div className="surface-card rounded-2xl p-5 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-3 flex-1">
          <div className="relative flex-1 max-w-sm">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="ស្វែងរកគ្រប់ជួរឈរព័ត៌មានសិស្ស..."
              className="w-full pl-9 pr-3 py-2 text-sm border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-blue-700/20 focus:border-blue-700"
            />
          </div>

          <select
            value={classFilter}
            onChange={(e) => setClassFilter(e.target.value)}
            aria-label="ច្រោះតាមថ្នាក់"
            className="px-3 py-2 text-sm border border-slate-300 rounded-xl bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-700/20"
          >
            <option value="ALL">គ្រប់ថ្នាក់ទាំងអស់</option>
            {uniqueClasses.map((cls) => (
              <option key={cls} value={cls}>
                ថ្នាក់ {cls}
              </option>
            ))}
          </select>

          <select
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value)}
            aria-label="ច្រោះតាមស្ថានភាព"
            className="px-3 py-2 text-sm border border-slate-300 rounded-xl bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-700/20"
          >
            <option value="ALL">គ្រប់ស្ថានភាព</option>
            <option value="កំពុងសិក្សា">កំពុងសិក្សា</option>
            <option value="ផ្អាកការសិក្សា">ផ្អាកការសិក្សា</option>
            <option value="ផ្លាស់ចេញ">ផ្លាស់ចេញ</option>
          </select>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <ExcelPdfToolbar
            compact
            onExportExcel={() => handleExportStudentsExcel(false)}
            onDownloadTemplate={() => handleExportStudentsExcel(true)}
            onImportExcel={onImportStudents ? handleImportStudentsExcel : undefined}
            onExportPdf={handleExportStudentsPdf}
          />
          <button
            type="button"
            onClick={openCreateModal}
            className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl transition-colors flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Plus className="w-4 h-4" />
            <span>
              បន្ថែមសិស្សថ្មី{hasDynamicSchema ? ` (${effectiveColumns.length} ជួរឈរ)` : ''}
            </span>
          </button>
        </div>
      </div>

      {/* Metadata strip & Full vs Compact Columns Toggle */}
      <div className="flex flex-wrap items-center justify-between gap-3 px-1">
        <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs text-slate-600">
          <span>
            សិស្សបង្ហាញសរុប៖{' '}
            <strong className="font-mono tabular-nums text-slate-900">
              {filteredStudents.length}
            </strong>{' '}
            នាក់
          </span>
          <span aria-hidden="true">·</span>
          <span>
            សិស្សស្រី៖{' '}
            <strong className="font-mono tabular-nums text-slate-900">{femaleCount}</strong> នាក់
          </span>
          <span aria-hidden="true">·</span>
          <span>
            ជួរឈរក្នុងប្រព័ន្ធ៖{' '}
            <strong className="font-mono tabular-nums text-blue-700">
              {hasDynamicSchema ? effectiveColumns.length : STUDENT_APPENDIX_COLUMNS.length} ជួរឈរ
            </strong>
          </span>
        </div>

        {hasDynamicSchema && (
          <div className="inline-flex items-center p-1 bg-slate-200/70 rounded-xl">
            <button
              type="button"
              onClick={() => setTableViewMode('full')}
              className={`px-3 py-1 text-xs font-medium rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
                tableViewMode === 'full'
                  ? 'bg-white text-slate-900 shadow-2xs font-semibold'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              ជួរឈរទាំងអស់ ({effectiveColumns.length} ជួរឈរ)
            </button>
            <button
              type="button"
              onClick={() => setTableViewMode('compact')}
              className={`px-3 py-1 text-xs font-medium rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
                tableViewMode === 'compact'
                  ? 'bg-white text-slate-900 shadow-2xs font-semibold'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              ទិដ្ឋភាពសង្ខេប
            </button>
          </div>
        )}
      </div>

      {/* Students Table */}
      <div className="surface-card rounded-2xl overflow-hidden">
        {isLoading ? (
          <div className="p-6 space-y-3">
            {[1, 2, 3, 4, 5].map((n) => (
              <div key={n} className="h-10 bg-slate-100 rounded-lg animate-pulse" />
            ))}
          </div>
        ) : filteredStudents.length === 0 ? (
          <div className="p-12 text-center">
            <Users className="w-10 h-10 text-slate-300 mx-auto mb-3" />
            <h3 className="text-base font-semibold text-slate-900">
              {students.length === 0
                ? 'មិនទាន់មានទិន្នន័យសិស្សក្នុងប្រព័ន្ធនៅឡើយទេ'
                : 'មិនមានសិស្សត្រូវនឹងលក្ខខណ្ឌស្វែងរកទេ'}
            </h3>
            <p className="text-sm text-slate-500 mt-1 max-w-md mx-auto">
              {students.length === 0
                ? 'សូមភ្ជាប់ប្រភពទី ១ (ព័ត៌មានសិស្សសម្រេច) ឬបន្ថែមសិស្សដំបូងពីទីនេះ។'
                : 'សូមសាកល្បងប្ដូរពាក្យស្វែងរក ឬតម្រងថ្នាក់រៀន។'}
            </p>
            {students.length === 0 && (
              <div className="mt-5 flex flex-wrap items-center justify-center gap-2.5">
                {onOpenSource1Settings && (
                  <button
                    type="button"
                    onClick={onOpenSource1Settings}
                    className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl transition-colors cursor-pointer"
                  >
                    ភ្ជាប់ប្រភពទី ១ · ព័ត៌មានសិស្ស
                  </button>
                )}
                <button
                  type="button"
                  onClick={openCreateModal}
                  className="px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-xl transition-colors cursor-pointer"
                >
                  បន្ថែមសិស្សដំបូង
                </button>
              </div>
            )}
          </div>
        ) : showFullColumns ? (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-700">
                  <th className="py-3 px-3 font-mono text-slate-400 whitespace-nowrap">#</th>
                  {effectiveColumns.map((col) => (
                    <th key={col.index} className="py-3 px-3.5 whitespace-nowrap">
                      <span className="font-mono text-[10px] text-blue-700 mr-1">
                        [{col.colLetter}]
                      </span>
                      <span>{col.label}</span>
                    </th>
                  ))}
                  <th className="py-3 px-3.5 text-right whitespace-nowrap sticky right-0 bg-slate-50 border-l border-slate-200">
                    សកម្មភាព
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs">
                {filteredStudents.map((student, idx) => (
                  <tr
                    key={`${student.rowNumber}-${idx}`}
                    className="hover:bg-blue-50/30 transition-colors"
                  >
                    <td className="py-2.5 px-3 font-mono tabular-nums text-slate-400 whitespace-nowrap">
                      {idx + 1}
                    </td>
                    {effectiveColumns.map((col) => {
                      const val = student.extraFields?.[col.label] || '';
                      return (
                        <td
                          key={col.index}
                          className="py-2.5 px-3.5 text-slate-800 whitespace-nowrap max-w-[240px] truncate"
                          title={val}
                        >
                          {val || '—'}
                        </td>
                      );
                    })}
                    <td className="py-2.5 px-3.5 text-right whitespace-nowrap sticky right-0 bg-white border-l border-slate-100">
                      <div className="inline-flex items-center gap-1">
                        <button
                          type="button"
                          onClick={() => setDetailStudent(student)}
                          aria-label={`មើលពេញ ${student.fullName}`}
                          className="p-1.5 text-slate-500 hover:text-blue-700 hover:bg-blue-50 rounded-md transition-colors cursor-pointer"
                        >
                          <Eye className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => openEditModal(student)}
                          aria-label={`កែសម្រួល ${student.fullName}`}
                          className="p-1.5 text-slate-500 hover:text-blue-900 hover:bg-blue-50 rounded-md transition-colors cursor-pointer"
                        >
                          <Pencil className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => onDeleteStudent(student)}
                          aria-label={`លុប ${student.fullName}`}
                          className="p-1.5 text-slate-500 hover:text-red-700 hover:bg-red-50 rounded-md transition-colors cursor-pointer"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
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
                  <th className="py-3 px-4 whitespace-nowrap">ថ្ងៃខែឆ្នាំកំណើត</th>
                  <th className="py-3 px-4 whitespace-nowrap">អាណាព្យាបាល</th>
                  <th className="py-3 px-4 whitespace-nowrap">ទូរស័ព្ទ</th>
                  <th className="py-3 px-4 whitespace-nowrap">ស្ថានភាព</th>
                  <th className="py-3 px-4 text-right whitespace-nowrap">សកម្មភាព</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {filteredStudents.map((student) => (
                  <tr key={student.rowNumber} className="hover:bg-slate-50 transition-colors">
                    <td className="py-2.5 px-4 font-mono text-xs tabular-nums text-slate-700 whitespace-nowrap">
                      {student.studentId}
                    </td>
                    <td className="py-2.5 px-4 font-medium text-slate-900 whitespace-nowrap">
                      {student.fullName}
                    </td>
                    <td className="py-2.5 px-4 text-slate-600 whitespace-nowrap">
                      {student.gender}
                    </td>
                    <td className="py-2.5 px-4 font-mono text-xs text-slate-800 whitespace-nowrap">
                      {student.gradeClass || '—'}
                    </td>
                    <td className="py-2.5 px-4 font-mono text-xs tabular-nums text-slate-600 whitespace-nowrap">
                      {student.dob || '—'}
                    </td>
                    <td className="py-2.5 px-4 text-slate-700 whitespace-nowrap">
                      {student.guardianName || '—'}
                    </td>
                    <td className="py-2.5 px-4 font-mono text-xs tabular-nums text-slate-600 whitespace-nowrap">
                      {student.guardianPhone || '—'}
                    </td>
                    <td className="py-2.5 px-4 whitespace-nowrap">
                      <span
                        className={`text-xs font-medium ${
                          student.status === 'កំពុងសិក្សា'
                            ? 'text-emerald-700'
                            : student.status === 'ផ្អាកការសិក្សា'
                            ? 'text-amber-700'
                            : 'text-red-700'
                        }`}
                      >
                        {student.status}
                      </span>
                    </td>
                    <td className="py-2.5 px-4 text-right whitespace-nowrap">
                      <div className="inline-flex items-center gap-1">
                        {student.extraFields && Object.keys(student.extraFields).length > 0 && (
                          <button
                            type="button"
                            onClick={() => setDetailStudent(student)}
                            aria-label={`មើលព័ត៌មានពេញ ${student.fullName}`}
                            className="p-1.5 text-slate-500 hover:text-blue-700 hover:bg-blue-50 rounded-md transition-colors cursor-pointer"
                          >
                            <Eye className="w-4 h-4" />
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => openEditModal(student)}
                          aria-label={`កែសម្រួល ${student.fullName}`}
                          className="p-1.5 text-slate-500 hover:text-blue-900 hover:bg-blue-50 rounded-md transition-colors cursor-pointer"
                        >
                          <Pencil className="w-4 h-4" />
                        </button>
                        <button
                          type="button"
                          onClick={() => onDeleteStudent(student)}
                          aria-label={`លុប ${student.fullName}`}
                          className="p-1.5 text-slate-500 hover:text-red-700 hover:bg-red-50 rounded-md transition-colors cursor-pointer"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Full Student Profile Detail Modal (ALL Exact Columns) */}
      {detailStudent && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 backdrop-blur-xs p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white border border-slate-200 rounded-2xl shadow-2xl max-w-2xl w-full max-h-[88vh] flex flex-col overflow-hidden animate-ui-modal">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between gap-3">
              <div>
                <p className="text-xs font-medium text-blue-700">
                  ព័ត៌មានសិស្សពេញលេញ ({effectiveColumns.length || 9} ជួរឈរ · ជួរទី {detailStudent.rowNumber})
                </p>
                <h3 className="text-base font-bold text-slate-900 mt-0.5">
                  {detailStudent.fullName}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setDetailStudent(null)}
                aria-label="បិទ"
                className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-lg cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-6 overflow-y-auto">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
                {detailStudent.extraFields && Object.keys(detailStudent.extraFields).length > 0 ? (
                  Object.entries(detailStudent.extraFields).map(([label, value]) => (
                    <div
                      key={label}
                      className="p-3 rounded-xl bg-slate-50 border border-slate-200/70"
                    >
                      <p className="text-slate-500 font-medium">{label}</p>
                      <p className="text-slate-900 font-semibold mt-1 break-words">
                        {value || '—'}
                      </p>
                    </div>
                  ))
                ) : (
                  [
                    ['អត្តលេខសិស្ស', detailStudent.studentId],
                    ['គោត្តនាម-នាម', detailStudent.fullName],
                    ['ភេទ', detailStudent.gender],
                    ['ថ្ងៃខែឆ្នាំកំណើត', detailStudent.dob],
                    ['ថ្នាក់', detailStudent.gradeClass],
                    ['អាណាព្យាបាល', detailStudent.guardianName],
                    ['លេខទូរស័ព្ទ', detailStudent.guardianPhone],
                    ['ស្ថានភាព', detailStudent.status],
                    ['ផ្សេងៗ', detailStudent.note],
                  ].map(([label, value]) => (
                    <div
                      key={label}
                      className="p-3 rounded-xl bg-slate-50 border border-slate-200/70"
                    >
                      <p className="text-slate-500 font-medium">{label}</p>
                      <p className="text-slate-900 font-semibold mt-1">{value || '—'}</p>
                    </div>
                  ))
                )}
              </div>
            </div>

            <div className="px-6 py-3.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between gap-2">
              <button
                type="button"
                onClick={() => {
                  const s = detailStudent;
                  setDetailStudent(null);
                  openEditModal(s);
                }}
                className="px-3.5 py-2 text-xs font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
              >
                <Pencil className="w-3.5 h-3.5" />
                <span>កែសម្រួលព័ត៌មានសិស្ស</span>
              </button>
              <button
                type="button"
                onClick={() => setDetailStudent(null)}
                className="px-4 py-2 text-xs font-semibold text-white bg-[#0B1324] hover:bg-slate-800 rounded-xl cursor-pointer"
              >
                បិទផ្ទាំង
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Dynamic N-Column Add / Edit Student Modal */}
      {isModalOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 backdrop-blur-xs p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white border border-slate-200 rounded-2xl shadow-2xl max-w-2xl w-full max-h-[90vh] flex flex-col overflow-hidden animate-ui-modal">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between gap-3">
              <div>
                <h3 className="text-base font-bold text-slate-900">
                  {editingRow !== null ? 'កែសម្រួលព័ត៌មានសិស្ស' : 'បន្ថែមសិស្សថ្មីចូល Google Sheet'}
                </h3>
                {hasDynamicSchema && (
                  <p className="text-xs text-blue-700 mt-0.5">
                    ទម្រង់បញ្ចូលទាំង {effectiveColumns.length} ជួរឈរ ដូចគ្នាទាំងស្រុងនឹងប្រភពទី ១
                  </p>
                )}
              </div>
              <button
                type="button"
                onClick={() => setIsModalOpen(false)}
                aria-label="បិទ"
                className="text-slate-400 hover:text-slate-700 p-1 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSubmit} className="flex flex-col flex-1 overflow-hidden">
              <div className="p-6 overflow-y-auto space-y-4">
                {hasDynamicSchema ? (
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    {effectiveColumns.map((col) => (
                      <div key={col.index}>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          <span className="font-mono text-[10px] font-semibold text-blue-700 mr-1.5">
                            [{col.colLetter}]
                          </span>
                          <span>{col.label}</span>
                        </label>
                        <input
                          type="text"
                          value={dynamicFields[col.label] || ''}
                          onChange={(e) =>
                            setDynamicFields((prev) => ({
                              ...prev,
                              [col.label]: e.target.value,
                            }))
                          }
                          className="w-full px-3 py-2 text-sm border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-blue-700/20 focus:border-blue-700"
                        />
                      </div>
                    ))}
                  </div>
                ) : (
                  <>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          អត្តលេខសិស្ស (ID) *
                        </label>
                        <input
                          type="text"
                          required
                          value={formState.studentId}
                          onChange={(e) => setFormState({ ...formState, studentId: e.target.value })}
                          className="w-full px-3 py-2 text-sm font-mono border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-blue-700"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          គោត្តនាម-នាម *
                        </label>
                        <input
                          type="text"
                          required
                          value={formState.fullName}
                          onChange={(e) => setFormState({ ...formState, fullName: e.target.value })}
                          className="w-full px-3 py-2 text-sm border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-blue-700"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">ភេទ</label>
                        <select
                          value={formState.gender}
                          onChange={(e) =>
                            setFormState({
                              ...formState,
                              gender: e.target.value as 'ប្រុស' | 'ស្រី',
                            })
                          }
                          className="w-full px-3 py-2 text-sm border border-slate-300 rounded-xl bg-white"
                        >
                          <option value="ប្រុស">ប្រុស</option>
                          <option value="ស្រី">ស្រី</option>
                        </select>
                      </div>
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          ថ្នាក់/កម្រិត *
                        </label>
                        <input
                          type="text"
                          required
                          placeholder="ឧ. 12A, 10B, 9C"
                          value={formState.gradeClass}
                          onChange={(e) => setFormState({ ...formState, gradeClass: e.target.value })}
                          className="w-full px-3 py-2 text-sm border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-blue-700"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          ថ្ងៃខែឆ្នាំកំណើត
                        </label>
                        <input
                          type="date"
                          value={formState.dob}
                          onChange={(e) => setFormState({ ...formState, dob: e.target.value })}
                          className="w-full px-3 py-2 text-sm font-mono border border-slate-300 rounded-xl"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          ស្ថានភាពសិក្សា
                        </label>
                        <select
                          value={formState.status}
                          onChange={(e) =>
                            setFormState({
                              ...formState,
                              status: e.target.value as StudentStatus,
                            })
                          }
                          className="w-full px-3 py-2 text-sm border border-slate-300 rounded-xl bg-white"
                        >
                          <option value="កំពុងសិក្សា">កំពុងសិក្សា</option>
                          <option value="ផ្អាកការសិក្សា">ផ្អាកការសិក្សា</option>
                          <option value="ផ្លាស់ចេញ">ផ្លាស់ចេញ</option>
                        </select>
                      </div>
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          ឈ្មោះអាណាព្យាបាល
                        </label>
                        <input
                          type="text"
                          value={formState.guardianName}
                          onChange={(e) =>
                            setFormState({ ...formState, guardianName: e.target.value })
                          }
                          className="w-full px-3 py-2 text-sm border border-slate-300 rounded-xl"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          លេខទូរស័ព្ទអាណាព្យាបាល
                        </label>
                        <input
                          type="tel"
                          value={formState.guardianPhone}
                          onChange={(e) =>
                            setFormState({ ...formState, guardianPhone: e.target.value })
                          }
                          placeholder="012 345 678"
                          className="w-full px-3 py-2 text-sm font-mono border border-slate-300 rounded-xl"
                        />
                      </div>
                    </div>

                    <div>
                      <label className="block text-xs font-medium text-slate-700 mb-1">
                        កំណត់សម្គាល់ផ្សេងៗ
                      </label>
                      <textarea
                        rows={2}
                        value={formState.note}
                        onChange={(e) => setFormState({ ...formState, note: e.target.value })}
                        className="w-full px-3 py-2 text-sm border border-slate-300 rounded-xl"
                      />
                    </div>
                  </>
                )}
              </div>

              <div className="px-6 py-4 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-3 shrink-0">
                <button
                  type="button"
                  onClick={() => setIsModalOpen(false)}
                  className="px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 cursor-pointer"
                >
                  បោះបង់
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl cursor-pointer"
                >
                  បន្តទៅការបញ្ជាក់រក្សាទុក
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
