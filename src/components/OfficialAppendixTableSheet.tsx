import React, { useEffect, useMemo, useState } from 'react';
import {
  CheckSquare,
  ChevronLeft,
  ChevronRight,
  ExternalLink,
  FileSpreadsheet,
  Plus,
  Printer,
  RotateCcw,
  Save,
  Square,
  Trash2,
  Users,
} from 'lucide-react';
import {
  GovernanceBookConfig,
  SchoolProfile,
  StudentRecord,
} from '../types/governance';
import {
  AppendixFieldSpec,
  AppendixToolSpec,
  RosterItemTemplate,
} from '../data/appendixDefinitions';
import {
  exportOfficialAppendixPdf,
  exportTableToAppendixExcel,
  parseKeyValueFormFromExcelRows,
  parseTableFromExcelRows,
  readExcelFileRows,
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

interface OfficialAppendixTableSheetProps {
  book: GovernanceBookConfig;
  tool: AppendixToolSpec;
  students: StudentRecord[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  tabExists: boolean;
  onAddEntry: (book: GovernanceBookConfig, values: Record<string, string>) => void;
}

interface CustomRosterRow {
  code: string;
  labelKm: string;
}

interface PersistedAppendixState {
  academicYear: string;
  buddhistDateLine: string;
  solarDateLine: string;
  formValues: Record<string, string>;
  rosterChecked: Record<string, boolean>;
  rosterNotes: Record<string, string>;
  extraRosterRows: CustomRosterRow[];
  registerRows: Array<Record<string, string>>;
  sigNames: Record<string, string>;
}

const STORAGE_PREFIX = 'sg_official_appendix_sheet_v1_';

function detectEducationLevel(gradeClass: string): string {
  const normalized = gradeClass.replace(/[០-៩]/g, (d) =>
    String('០១២៣៤៥៦៧៨៩'.indexOf(d))
  );
  if (/10|11|12/.test(normalized)) {
    return 'មធ្យមសិក្សាទុតិយភូមិ (ទី១០-១២)';
  }
  return 'មធ្យមសិក្សាបឋមភូមិ (ទី៧-៩)';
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

function isMultiRowRegisterTool(tool: AppendixToolSpec): boolean {
  if (tool.kind !== 'form-builder') return false;
  if (tool.id === 't1-app-1-2') return false; // Official single-student Pathway choice table (Page 14)
  if (tool.supportsStudentPicker) return true;
  if (tool.code.startsWith('តារាង')) return true;
  return false;
}

function createEmptyRegisterRow(fields: AppendixFieldSpec[]): Record<string, string> {
  const row: Record<string, string> = {};
  const today = new Date().toISOString().slice(0, 10);
  fields.forEach((f) => {
    if (f.defaultValue !== undefined) row[f.key] = f.defaultValue;
    else if (f.type === 'date') row[f.key] = today;
    else if (f.type === 'select' && f.options && f.options.length > 0) row[f.key] = f.options[0];
    else row[f.key] = '';
  });
  return row;
}

function fillRowFromStudent(
  baseRow: Record<string, string>,
  student: StudentRecord,
  fields: AppendixFieldSpec[]
): Record<string, string> {
  const next = { ...baseRow };
  const cells = student.extraFields;
  const fullName = extractFullNameFromCells(cells) || student.fullName;
  const cls =
    extractGradeClassFromCells(cells) ||
    formatGradeRoomClass(student.gradeClass) ||
    student.gradeClass;
  const parentName =
    extractParentsWithOccupationFromCells(cells) ||
    student.guardianName ||
    pickCellFromRecord(cells, ['ឈ្មោះឪពុក', 'ឈ្មោះម្តាយ', 'អាណាព្យាបាល']);
  const parentPhone =
    student.guardianPhone ||
    pickCellFromRecord(cells, ['លេខទូរស័ព្ទ (AR)', 'លេខទូរស័ព្ទ (AO)', 'លេខទូរស័ព្ទសិស្ស']);

  const keys = new Set(fields.map((f) => f.key));
  if (keys.has('studentName')) next.studentName = fullName;
  if (keys.has('studentOrGroup')) next.studentOrGroup = fullName;
  if (keys.has('gender')) next.gender = student.gender;
  if (keys.has('gradeClass')) next.gradeClass = cls;
  if (keys.has('educationLevel')) next.educationLevel = detectEducationLevel(cls);
  if (keys.has('parentName')) next.parentName = parentName;
  if (keys.has('guardianName')) next.guardianName = parentName;
  if (keys.has('parentPhone')) next.parentPhone = parentPhone;
  if (keys.has('phone')) next.phone = parentPhone;
  return next;
}

function buildFreshState(
  tool: AppendixToolSpec,
  schoolProfile?: SchoolProfile
): PersistedAppendixState {
  const fields = tool.fields || [];
  const defaultRows = isMultiRowRegisterTool(tool)
    ? [createEmptyRegisterRow(fields), createEmptyRegisterRow(fields), createEmptyRegisterRow(fields)]
    : [];
  return {
    academicYear: schoolProfile?.academicYear || '២០២៥-២០២៦',
    buddhistDateLine: 'ថ្ងៃ ................... ខែ ............... ឆ្នាំ .................. ព.ស ២៥....',
    solarDateLine: '........................ ថ្ងៃទី ....... ខែ .............. ឆ្នាំ២០២...',
    formValues: buildInitialFormValues(tool),
    rosterChecked: {},
    rosterNotes: buildInitialRosterNotes(tool),
    extraRosterRows: [],
    registerRows: defaultRows,
    sigNames: {},
  };
}

function loadSavedState(
  storageKey: string,
  tool: AppendixToolSpec,
  schoolProfile?: SchoolProfile
): PersistedAppendixState {
  const fresh = buildFreshState(tool, schoolProfile);
  try {
    const raw = localStorage.getItem(`${STORAGE_PREFIX}${storageKey}`);
    if (!raw) return fresh;
    const parsed = JSON.parse(raw) as Partial<PersistedAppendixState>;
    return {
      academicYear: parsed.academicYear || fresh.academicYear,
      buddhistDateLine: parsed.buddhistDateLine || fresh.buddhistDateLine,
      solarDateLine: parsed.solarDateLine || fresh.solarDateLine,
      formValues: { ...fresh.formValues, ...(parsed.formValues || {}) },
      rosterChecked: parsed.rosterChecked || {},
      rosterNotes: { ...fresh.rosterNotes, ...(parsed.rosterNotes || {}) },
      extraRosterRows: Array.isArray(parsed.extraRosterRows) ? parsed.extraRosterRows : [],
      registerRows:
        Array.isArray(parsed.registerRows) && parsed.registerRows.length > 0
          ? parsed.registerRows
          : fresh.registerRows,
      sigNames: parsed.sigNames || {},
    };
  } catch {
    return fresh;
  }
}

export const OfficialAppendixTableSheet: React.FC<OfficialAppendixTableSheetProps> = ({
  book,
  tool,
  students,
  schoolTitle,
  schoolProfile,
  tabExists,
  onAddEntry,
}) => {
  const displaySchoolName = schoolProfile?.schoolName || schoolTitle || 'សាលារៀន';
  const fields = tool.fields || [];
  const isRegister = isMultiRowRegisterTool(tool);
  const storageKey = `${book.id}_${tool.id}`;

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
  const [viewMode, setViewMode] = useState<'register' | 'document'>(
    isRegister ? 'register' : 'document'
  );
  const [state, setState] = useState<PersistedAppendixState>(() =>
    loadSavedState(storageKey, tool, schoolProfile)
  );
  const [savedNotice, setSavedNotice] = useState<string | null>(null);
  const [importFeedback, setImportFeedback] = useState<string | null>(null);

  useEffect(() => {
    setState(loadSavedState(storageKey, tool, schoolProfile));
    setViewMode(isMultiRowRegisterTool(tool) ? 'register' : 'document');
    setSelectedStudentId('');
    setSavedNotice(null);
    setImportFeedback(null);
  }, [storageKey, tool, schoolProfile]);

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

  const selectedStudentIndex = useMemo(() => {
    if (!selectedStudentId) return -1;
    return filteredStudents.findIndex((s) => s.studentId === selectedStudentId);
  }, [filteredStudents, selectedStudentId]);

  const commitState = (updater: (prev: PersistedAppendixState) => PersistedAppendixState) => {
    setState((prev) => {
      const next = updater(prev);
      try {
        localStorage.setItem(`${STORAGE_PREFIX}${storageKey}`, JSON.stringify(next));
      } catch {
        // Ignore storage quota errors
      }
      return next;
    });
    const now = new Date();
    const hh = String(now.getHours()).padStart(2, '0');
    const mm = String(now.getMinutes()).padStart(2, '0');
    setSavedNotice(`រក្សាទុកស្វ័យប្រវត្តិ ${hh}:${mm}`);
  };

  const applyStudentToDocument = (student: StudentRecord) => {
    commitState((prev) => ({
      ...prev,
      formValues: fillRowFromStudent(prev.formValues, student, fields),
    }));
  };

  const handleSelectStudent = (studentId: string) => {
    setSelectedStudentId(studentId);
    const match = activeStudents.find((s) => s.studentId === studentId);
    if (!match) return;
    if (viewMode === 'register' && tool.kind === 'form-builder') {
      commitState((prev) => {
        const emptyIdx = prev.registerRows.findIndex(
          (r) => !(r.studentName || r.studentOrGroup || '').trim()
        );
        const filled = fillRowFromStudent(createEmptyRegisterRow(fields), match, fields);
        if (emptyIdx >= 0) {
          const nextRows = [...prev.registerRows];
          nextRows[emptyIdx] = filled;
          return { ...prev, registerRows: nextRows };
        }
        return { ...prev, registerRows: [...prev.registerRows, filled] };
      });
    } else {
      applyStudentToDocument(match);
    }
  };

  const handleFillWholeClass = () => {
    const batch = filteredStudents.slice(0, 80);
    if (batch.length === 0) return;
    commitState((prev) => ({
      ...prev,
      registerRows: batch.map((stu) =>
        fillRowFromStudent(createEmptyRegisterRow(fields), stu, fields)
      ),
    }));
    setSavedNotice(`បានទាញសិស្ស ${batch.length} នាក់ចូលតារាង`);
  };

  const handleReset = () => {
    try {
      localStorage.removeItem(`${STORAGE_PREFIX}${storageKey}`);
    } catch {
      // Ignore
    }
    setState(buildFreshState(tool, schoolProfile));
    setSelectedStudentId('');
    setSavedNotice('បានសម្អាតទម្រង់ឡើងវិញ');
  };

  const allRosterItems: RosterItemTemplate[] = useMemo(
    () => [
      ...(tool.rosterItems || []),
      ...state.extraRosterRows.map((r) => ({ code: r.code, labelKm: r.labelKm })),
    ],
    [tool.rosterItems, state.extraRosterRows]
  );

  const checkedCount = allRosterItems.filter((it) => Boolean(state.rosterChecked[it.code])).length;

  const signatories = tool.signatories || [
    'អ្នករៀបចំ / គ្រូបន្ទុកថ្នាក់',
    'ប្រធាន គគថ',
    'នាយកសាលា',
    'ប្រធាន គគស',
  ];

  // Separate short header metadata fields vs detailed body fields for document mode
  const shortHeaderFields = useMemo(
    () => fields.filter((f) => f.type !== 'textarea' && !f.fullWidth),
    [fields]
  );
  const detailTableFields = useMemo(
    () => fields.filter((f) => f.type === 'textarea' || f.fullWidth),
    [fields]
  );

  // Active row used when saving to Google Sheet
  const primarySaveValues = useMemo(() => {
    if (tool.kind === 'form-builder' && viewMode === 'register') {
      const firstPopulated =
        state.registerRows.find((r) =>
          Object.values(r).some((v) => String(v || '').trim().length > 0)
        ) || state.registerRows[0];
      return firstPopulated || state.formValues;
    }
    return state.formValues;
  }, [tool.kind, viewMode, state.registerRows, state.formValues]);

  const missingRequiredField = fields.some(
    (f) => f.required && !(primarySaveValues[f.key] || '').trim()
  );

  const canSaveToSheet =
    tabExists && Boolean(tool.mapToSheetRow) && !missingRequiredField;

  const handleSaveToSheet = () => {
    if (!tool.mapToSheetRow || !tabExists || missingRequiredField) return;
    const mapped = tool.mapToSheetRow(
      primarySaveValues,
      state.rosterChecked,
      state.rosterNotes,
      book
    );
    onAddEntry(book, mapped);
  };

  const todayStamp = new Date().toISOString().slice(0, 10);
  const safeBaseName = `${book.code}_${tool.code}_${todayStamp}`;
  const docTitle = tool.formalDocHeader || tool.titleKm;

  // ==================== EXCEL EXPORT ====================
  const handleExportExcel = () => {
    if (tool.kind === 'roster-checklist') {
      exportTableToAppendixExcel({
        filename: safeBaseName,
        sheetName: tool.code,
        appendixCode: tool.code,
        titleKm: docTitle,
        subtitleKm: tool.subtitleKm,
        schoolTitle: displaySchoolName,
        schoolProfile,
        metaRows: fields.map((f) => ({ label: f.labelKm, value: state.formValues[f.key] || '' })),
        columns: [
          { key: 'idx', label: 'ល.រ', width: 8 },
          { key: 'code', label: 'កូដ', width: 12 },
          { key: 'label', label: tool.rosterColumn1Label || 'បរិយាយ / តួនាទី', width: 42 },
          { key: 'checked', label: 'ស្ថានភាព (✓/☐)', width: 14 },
          { key: 'note', label: tool.rosterColumn2Label || 'ឈ្មោះ / កំណត់សម្គាល់ជាក់ស្តែង', width: 38 },
        ],
        rows: allRosterItems.map((item, idx) => ({
          idx: idx + 1,
          code: item.code,
          label: item.labelKm,
          checked: state.rosterChecked[item.code] ? '✓' : '☐',
          note: state.rosterNotes[item.code] || '',
        })),
        signatureRoles: signatories,
      });
      return;
    }

    if (viewMode === 'register' && fields.length > 0) {
      exportTableToAppendixExcel({
        filename: safeBaseName,
        sheetName: tool.code,
        appendixCode: tool.code,
        titleKm: docTitle,
        subtitleKm: tool.subtitleKm,
        schoolTitle: displaySchoolName,
        schoolProfile,
        metaRows: [
          { label: 'ឆ្នាំសិក្សា', value: state.academicYear },
          { label: 'ថ្នាក់ / ក្រុម', value: selectedClass === 'ALL' ? 'ទាំងអស់' : selectedClass },
        ],
        columns: [
          { key: 'idx', label: 'ល.រ', width: 7 },
          ...fields.map((f) => ({
            key: f.key,
            label: f.labelKm,
            width: f.type === 'textarea' ? 36 : 20,
          })),
        ],
        rows: state.registerRows.map((row, idx) => ({
          idx: idx + 1,
          ...row,
        })),
        signatureRoles: signatories,
      });
      return;
    }

    exportTableToAppendixExcel({
      filename: safeBaseName,
      sheetName: tool.code,
      appendixCode: tool.code,
      titleKm: docTitle,
      subtitleKm: tool.subtitleKm,
      schoolTitle: displaySchoolName,
      schoolProfile,
      metaRows: [{ label: 'ឆ្នាំសិក្សា', value: state.academicYear }],
      columns: [
        { key: 'idx', label: 'ល.រ', width: 8 },
        { key: 'label', label: 'ខ្លឹមសារ / ប្រអប់ព័ត៌មាន', width: 38 },
        { key: 'value', label: 'ព័ត៌មានបំពេញជាក់ស្តែង', width: 52 },
      ],
      rows: fields.map((f, idx) => ({
        idx: idx + 1,
        label: f.labelKm,
        value: state.formValues[f.key] || '',
      })),
      signatureRoles: signatories,
    });
  };

  // ==================== EXCEL IMPORT ====================
  const handleImportExcelFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const { allRows } = await readExcelFileRows(file);
      if (allRows.length === 0) throw new Error('ឯកសារ Excel ទំនេរ។');

      if (tool.kind === 'roster-checklist') {
        const headerFields = parseKeyValueFormFromExcelRows(
          allRows,
          fields.map((f) => ({ key: f.key, label: f.labelKm }))
        );
        const parsed = parseTableFromExcelRows(allRows, [
          { key: 'code', label: 'កូដ', hints: ['លេខកូដ', 'code'] },
          { key: 'label', label: tool.rosterColumn1Label || 'បរិយាយ / តួនាទី', hints: ['តួនាទី', 'បរិយាយ'] },
          { key: 'checked', label: 'ស្ថានភាព (✓/☐)', hints: ['ស្ថានភាព', 'check'] },
          { key: 'note', label: tool.rosterColumn2Label || 'ឈ្មោះ / កំណត់សម្គាល់ជាក់ស្តែង', hints: ['ឈ្មោះ', 'កំណត់សម្គាល់'] },
        ]);
        commitState((prev) => {
          const nextChecked = { ...prev.rosterChecked };
          const nextNotes = { ...prev.rosterNotes };
          parsed.forEach((row, idx) => {
            const target =
              allRosterItems.find((it) => it.code === row.code || it.labelKm === row.label) ||
              allRosterItems[idx];
            if (!target) return;
            const cVal = row.checked.toLowerCase();
            nextChecked[target.code] =
              cVal.includes('✓') || cVal === 'yes' || cVal === 'true' || cVal === '1' || cVal.includes('មាន');
            if (row.note) nextNotes[target.code] = row.note;
          });
          return {
            ...prev,
            formValues: { ...prev.formValues, ...headerFields },
            rosterChecked: nextChecked,
            rosterNotes: nextNotes,
          };
        });
        setImportFeedback(`បាននាំចូល ${parsed.length} ជួរពី Excel`);
        return;
      }

      if (viewMode === 'register' && fields.length > 0) {
        const parsedRows = parseTableFromExcelRows(
          allRows,
          fields.map((f) => ({ key: f.key, label: f.labelKm }))
        );
        if (parsedRows.length > 0) {
          commitState((prev) => ({
            ...prev,
            registerRows: parsedRows.map((r) => ({ ...createEmptyRegisterRow(fields), ...r })),
          }));
          setImportFeedback(`បាននាំចូល ${parsedRows.length} ជួរពី Excel`);
          return;
        }
      }

      const parsedMap = parseKeyValueFormFromExcelRows(
        allRows,
        fields.map((f) => ({ key: f.key, label: f.labelKm }))
      );
      commitState((prev) => ({
        ...prev,
        formValues: { ...prev.formValues, ...parsedMap },
      }));
      setImportFeedback(`បាននាំចូលទិន្នន័យ ${Object.keys(parsedMap).length} ចំណុចពី Excel`);
    } catch (err) {
      setImportFeedback(err instanceof Error ? err.message : 'មិនអាចអានឯកសារ Excel បានទេ');
    }
  };

  // ==================== OFFICIAL A4 PDF EXPORT ====================
  const handleExportPdf = () => {
    const bookLabel = `${book.code} · ${book.titleKm}`;

    if (tool.kind === 'roster-checklist') {
      exportOfficialAppendixPdf({
        titleKm: docTitle,
        subtitleKm: tool.subtitleKm,
        appendixCode: tool.code,
        bookLabel,
        schoolTitle: displaySchoolName,
        schoolProfile,
        orientation: 'portrait',
        metaRows: fields.map((f) => ({ label: f.labelKm, value: state.formValues[f.key] || '' })),
        sections: [
          {
            kind: 'table',
            heading: `${tool.rosterTitle || 'តារាងផ្ទៀងផ្ទាត់ និងកត់ត្រា'} (${checkedCount}/${allRosterItems.length})`,
            columns: [
              { key: 'idx', label: 'ល.រ', align: 'center' },
              { key: 'code', label: 'កូដ', align: 'center' },
              { key: 'label', label: tool.rosterColumn1Label || 'បរិយាយ / តួនាទី' },
              { key: 'checked', label: 'ស្ថានភាព', align: 'center' },
              { key: 'note', label: tool.rosterColumn2Label || 'ឈ្មោះ / កំណត់សម្គាល់ជាក់ស្តែង' },
            ],
            rows: allRosterItems.map((item, idx) => ({
              idx: idx + 1,
              code: item.code,
              label: item.labelKm,
              checked: state.rosterChecked[item.code] ? '✓' : '☐',
              note: state.rosterNotes[item.code] || '',
            })),
          },
        ],
        signatureRoles: signatories,
      });
      return;
    }

    if (viewMode === 'register' && fields.length > 0) {
      exportOfficialAppendixPdf({
        titleKm: docTitle,
        subtitleKm: tool.subtitleKm,
        appendixCode: tool.code,
        bookLabel,
        schoolTitle: displaySchoolName,
        schoolProfile,
        orientation: fields.length >= 5 ? 'landscape' : 'portrait',
        metaRows: [
          { label: 'ឆ្នាំសិក្សា', value: state.academicYear },
          ...(selectedClass !== 'ALL' ? [{ label: 'ថ្នាក់រៀន', value: selectedClass }] : []),
        ],
        sections: [
          {
            kind: 'table',
            heading: `${tool.code} — ${tool.titleKm}`,
            columns: [
              { key: 'idx', label: 'ល.រ', align: 'center' },
              ...fields.map((f) => ({
                key: f.key,
                label: f.labelKm,
                align: f.type === 'number' ? ('right' as const) : ('left' as const),
              })),
            ],
            rows: state.registerRows.map((row, idx) => ({
              idx: idx + 1,
              ...row,
            })),
          },
        ],
        signatureRoles: signatories,
      });
      return;
    }

    exportOfficialAppendixPdf({
      titleKm: docTitle,
      subtitleKm: tool.subtitleKm,
      appendixCode: tool.code,
      bookLabel,
      schoolTitle: displaySchoolName,
      schoolProfile,
      orientation: 'portrait',
      metaRows: shortHeaderFields.map((f) => ({
        label: f.labelKm,
        value: state.formValues[f.key] || '',
      })),
      sections: [
        {
          kind: 'table',
          heading: 'ខ្លឹមសារ និងព័ត៌មានលម្អិតផ្លូវការ',
          columns: [
            { key: 'idx', label: 'ល.រ', align: 'center' },
            { key: 'label', label: 'ខ្លឹមសារ / លក្ខខណ្ឌគោល' },
            { key: 'value', label: 'ព័ត៌មានបំពេញជាក់ស្តែង' },
          ],
          rows: (detailTableFields.length > 0 ? detailTableFields : fields).map((f, idx) => ({
            idx: idx + 1,
            label: f.labelKm,
            value: state.formValues[f.key] || '—',
          })),
        },
      ],
      signatureRoles: signatories,
    });
  };

  return (
    <div className="space-y-4">
      {/* Clean Single-Row Action & Class/Student Picker Bar (Matching ផែនការសិស្ស ១.១) */}
      <div className="no-print bg-slate-50 border border-slate-200 rounded-xl p-3.5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-600 min-w-0">
            <span className="font-mono font-bold text-blue-900">{book.code}</span>
            <span aria-hidden="true">·</span>
            <span className="font-semibold text-slate-900">{tool.code}</span>
            {savedNotice && (
              <>
                <span aria-hidden="true">·</span>
                <span className="text-emerald-700 font-medium whitespace-nowrap">{savedNotice}</span>
              </>
            )}
            {importFeedback && (
              <>
                <span aria-hidden="true">·</span>
                <span className="text-blue-800 font-medium">{importFeedback}</span>
              </>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {isRegister && (
              <div className="inline-flex items-center p-0.5 bg-slate-200/80 rounded-lg">
                <button
                  type="button"
                  onClick={() => setViewMode('register')}
                  className={`px-2.5 py-1 text-xs rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                    viewMode === 'register'
                      ? 'bg-white text-slate-950 font-semibold shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  តារាងបញ្ជីច្រើនជួរ
                </button>
                <button
                  type="button"
                  onClick={() => setViewMode('document')}
                  className={`px-2.5 py-1 text-xs rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                    viewMode === 'document'
                      ? 'bg-white text-slate-950 font-semibold shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  ទម្រង់ឯកសារ ១ នាក់
                </button>
              </div>
            )}

            {tool.externalLinks &&
              tool.externalLinks.map((lnk) => (
                <a
                  key={lnk.url}
                  href={lnk.url}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="px-2.5 py-1.5 text-xs font-medium text-blue-900 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-lg inline-flex items-center gap-1 whitespace-nowrap shrink-0"
                >
                  <span>{lnk.label}</span>
                  <ExternalLink className="w-3 h-3" />
                </a>
              ))}

            <button
              type="button"
              onClick={handleReset}
              className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>កំណត់ឡើងវិញ</span>
            </button>

            <label className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer">
              <FileSpreadsheet className="w-3.5 h-3.5 text-slate-600" />
              <span>នាំចូល Excel</span>
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleImportExcelFile}
                className="hidden"
              />
            </label>

            <button
              type="button"
              onClick={handleExportExcel}
              className="px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>Excel (.xlsx)</span>
            </button>

            <button
              type="button"
              onClick={handleExportPdf}
              className="px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>បោះពុម្ព / PDF</span>
            </button>

            {tool.mapToSheetRow && (
              <button
                type="button"
                disabled={!canSaveToSheet}
                onClick={handleSaveToSheet}
                className="px-3 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-45"
              >
                <Save className="w-3.5 h-3.5" />
                <span>រក្សាទុក Sheet</span>
              </button>
            )}
          </div>
        </div>

        {/* Optional Class & Student Auto-Fill Strip (Source 1) */}
        {(tool.supportsStudentPicker || isRegister) && activeStudents.length > 0 && (
          <div className="pt-2.5 border-t border-slate-200/80 flex flex-wrap items-center gap-2.5">
            <select
              value={selectedClass}
              onChange={(e) => {
                setSelectedClass(e.target.value);
                setSelectedStudentId('');
              }}
              className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-800"
            >
              <option value="ALL">ថ្នាក់ទាំងអស់ ({activeStudents.length} នាក់)</option>
              {classOptions.map((cls) => (
                <option key={cls} value={cls}>
                  ថ្នាក់ {cls}
                </option>
              ))}
            </select>

            <select
              value={selectedStudentId}
              onChange={(e) => handleSelectStudent(e.target.value)}
              className="flex-1 min-w-[220px] max-w-md px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-800"
            >
              <option value="">
                -- ជ្រើសរើសសិស្សពីប្រភពទី ១ (បំពេញស្វ័យប្រវត្តិ) --
              </option>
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

            {viewMode === 'document' && filteredStudents.length > 1 && (
              <div className="inline-flex items-center gap-1">
                <button
                  type="button"
                  disabled={selectedStudentIndex <= 0}
                  onClick={() => {
                    const prev = filteredStudents[selectedStudentIndex - 1];
                    if (prev) handleSelectStudent(prev.studentId);
                  }}
                  aria-label="សិស្សមុន"
                  className="p-1.5 text-slate-600 hover:text-slate-900 bg-white border border-slate-200 rounded-lg disabled:opacity-40 cursor-pointer"
                >
                  <ChevronLeft className="w-3.5 h-3.5" />
                </button>
                <span className="text-xs font-mono tabular-nums text-slate-600 px-1">
                  {selectedStudentIndex >= 0 ? selectedStudentIndex + 1 : 0} / {filteredStudents.length}
                </span>
                <button
                  type="button"
                  disabled={selectedStudentIndex >= filteredStudents.length - 1}
                  onClick={() => {
                    const next =
                      filteredStudents[selectedStudentIndex >= 0 ? selectedStudentIndex + 1 : 0];
                    if (next) handleSelectStudent(next.studentId);
                  }}
                  aria-label="សិស្សបន្ទាប់"
                  className="p-1.5 text-slate-600 hover:text-slate-900 bg-white border border-slate-200 rounded-lg disabled:opacity-40 cursor-pointer"
                >
                  <ChevronRight className="w-3.5 h-3.5" />
                </button>
              </div>
            )}

            {viewMode === 'register' && tool.kind === 'form-builder' && (
              <button
                type="button"
                onClick={handleFillWholeClass}
                className="px-3 py-1.5 text-xs font-semibold text-blue-900 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
              >
                <Users className="w-3.5 h-3.5" />
                <span>
                  ទាញសិស្សទាំងថ្នាក់ ({Math.min(filteredStudents.length, 80)} នាក់)
                </span>
              </button>
            )}
          </div>
        )}
      </div>

      {/* ==================== AUTHENTIC OFFICIAL MoEYS PAPER CANVAS (Matching ផែនការសិស្ស ១.១) ==================== */}
      <div className="bg-white border border-slate-300 rounded-xl shadow-xs p-5 sm:p-8 space-y-5 text-slate-900">
        {/* Official Kingdom & School Header */}
        <div className="space-y-3">
          <div className="text-center space-y-0.5">
            <p className="text-sm font-bold tracking-wide text-slate-900">
              ព្រះរាជាណាចក្រកម្ពុជា
            </p>
            <p className="text-xs font-semibold text-slate-800">
              ជាតិ សាសនា ព្រះមហាក្សត្រ
            </p>
            <div className="w-24 h-px bg-slate-300 mx-auto my-2" />
          </div>

          <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-2 text-xs text-slate-700">
            <div className="space-y-0.5">
              <p>
                មន្ទីរអប់រំ យុវជន និងកីឡា{' '}
                <span className="font-medium text-slate-900">
                  {schoolProfile?.province || 'ខេត្ត/រាជធានី ................'}
                </span>
              </p>
              <p>
                ការិយាល័យអប់រំ យុវជន និងកីឡា{' '}
                <span className="font-medium text-slate-900">
                  {schoolProfile?.district || 'ក្រុង/ស្រុក/ខណ្ឌ ................'}
                </span>
              </p>
              <p className="font-bold text-slate-950">{displaySchoolName}</p>
            </div>
            <div className="sm:text-right space-y-0.5">
              <label className="inline-flex items-center gap-1.5">
                <span>ឆ្នាំសិក្សា៖</span>
                <input
                  type="text"
                  value={state.academicYear}
                  onChange={(e) =>
                    commitState((prev) => ({ ...prev, academicYear: e.target.value }))
                  }
                  className="w-28 text-center font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none bg-transparent"
                />
              </label>
              <p className="font-mono text-[11px] text-slate-500">
                {book.code} · {tool.code}
              </p>
            </div>
          </div>

          <div className="text-center pt-1">
            <p className="text-xs font-bold text-blue-900">{tool.code}</p>
            <h4 className="text-base sm:text-lg font-bold text-slate-950 mt-0.5 text-balance">
              {docTitle}
            </h4>
          </div>
        </div>

        {/* ==================== ROSTER / CHECKLIST OFFICIAL TABLE ==================== */}
        {tool.kind === 'roster-checklist' && (
          <div className="space-y-4">
            {/* Inline Dotted-Underline Metadata Fields */}
            {fields.length > 0 && (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-x-5 gap-y-2.5 text-xs pt-2 border-t border-slate-200">
                {fields.map((f) => (
                  <label
                    key={f.key}
                    className={`flex items-baseline gap-1.5 ${f.fullWidth ? 'sm:col-span-2 lg:col-span-3' : ''}`}
                  >
                    <span className="font-semibold text-slate-700 whitespace-nowrap">
                      {f.labelKm}៖
                    </span>
                    {f.type === 'select' ? (
                      <select
                        value={state.formValues[f.key] || ''}
                        onChange={(e) =>
                          commitState((prev) => ({
                            ...prev,
                            formValues: { ...prev.formValues, [f.key]: e.target.value },
                          }))
                        }
                        className="flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
                      >
                        {(f.options || []).map((opt) => (
                          <option key={opt} value={opt}>
                            {opt}
                          </option>
                        ))}
                      </select>
                    ) : (
                      <input
                        type={f.type === 'textarea' ? 'text' : f.type}
                        value={state.formValues[f.key] || ''}
                        onChange={(e) =>
                          commitState((prev) => ({
                            ...prev,
                            formValues: { ...prev.formValues, [f.key]: e.target.value },
                          }))
                        }
                        placeholder={f.placeholder || '........................'}
                        className="flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
                      />
                    )}
                  </label>
                ))}
              </div>
            )}

            {/* Quick Checklist Controls */}
            <div className="no-print flex flex-wrap items-center justify-between gap-2 text-xs pt-1">
              <span className="text-slate-600 font-mono tabular-nums">
                បានធីកបញ្ជាក់៖ <strong className="text-slate-900">{checkedCount}</strong> / {allRosterItems.length} ចំណុច
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    const all: Record<string, boolean> = {};
                    allRosterItems.forEach((it) => {
                      all[it.code] = true;
                    });
                    commitState((prev) => ({ ...prev, rosterChecked: all }));
                  }}
                  className="px-2.5 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
                >
                  ធីកទាំងអស់
                </button>
                <button
                  type="button"
                  onClick={() => commitState((prev) => ({ ...prev, rosterChecked: {} }))}
                  className="px-2.5 py-1 text-xs font-medium text-slate-600 bg-white border border-slate-200 hover:bg-slate-50 rounded-md cursor-pointer"
                >
                  ដកទាំងអស់
                </button>
                <button
                  type="button"
                  onClick={() =>
                    commitState((prev) => ({
                      ...prev,
                      extraRosterRows: [
                        ...prev.extraRosterRows,
                        {
                          code: `បន្ថែម-${prev.extraRosterRows.length + 1}`,
                          labelKm: '',
                        },
                      ],
                    }))
                  }
                  className="px-2.5 py-1 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-md inline-flex items-center gap-1 cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>បន្ថែមជួរ</span>
                </button>
              </div>
            </div>

            {/* Official Black-Bordered Table */}
            <div className="overflow-x-auto">
              <table className="w-full border-collapse border border-slate-800 text-xs">
                <thead>
                  <tr className="bg-slate-100 text-slate-900">
                    <th className="border border-slate-800 px-2 py-2 w-10 text-center font-bold">
                      ល.រ
                    </th>
                    <th className="border border-slate-800 px-2 py-2 w-20 text-center font-bold">
                      កូដ
                    </th>
                    <th className="border border-slate-800 px-3 py-2 text-left font-bold min-w-[230px]">
                      {tool.rosterColumn1Label || 'បរិយាយ / តួនាទី'}
                    </th>
                    <th className="border border-slate-800 px-2 py-2 w-16 text-center font-bold">
                      ស្ថានភាព
                    </th>
                    <th className="border border-slate-800 px-3 py-2 text-left font-bold min-w-[240px]">
                      {tool.rosterColumn2Label || 'ឈ្មោះ / កំណត់សម្គាល់ជាក់ស្តែង'}
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {allRosterItems.map((item, idx) => {
                    const isChecked = Boolean(state.rosterChecked[item.code]);
                    const isCustom = idx >= (tool.rosterItems || []).length;
                    const customIdx = idx - (tool.rosterItems || []).length;
                    return (
                      <tr
                        key={`${item.code}-${idx}`}
                        className={isChecked ? 'bg-blue-50/35' : 'bg-white'}
                      >
                        <td className="border border-slate-800 px-2 py-1.5 text-center font-mono tabular-nums text-slate-700">
                          {idx + 1}
                        </td>
                        <td className="border border-slate-800 px-2 py-1.5 text-center font-mono font-semibold text-slate-900 whitespace-nowrap">
                          {item.code}
                        </td>
                        <td className="border border-slate-800 px-2.5 py-1.5 text-slate-900 font-medium">
                          {isCustom ? (
                            <input
                              type="text"
                              value={item.labelKm}
                              onChange={(e) =>
                                commitState((prev) => {
                                  const nextExtra = [...prev.extraRosterRows];
                                  nextExtra[customIdx] = {
                                    ...nextExtra[customIdx],
                                    labelKm: e.target.value,
                                  };
                                  return { ...prev, extraRosterRows: nextExtra };
                                })
                              }
                              placeholder="វាយបញ្ចូលចំណុចបន្ថែម..."
                              className="w-full bg-transparent focus:outline-none focus:bg-blue-50/60 px-1 py-0.5"
                            />
                          ) : (
                            item.labelKm
                          )}
                        </td>
                        <td className="border border-slate-800 px-2 py-1.5 text-center">
                          <button
                            type="button"
                            onClick={() =>
                              commitState((prev) => ({
                                ...prev,
                                rosterChecked: {
                                  ...prev.rosterChecked,
                                  [item.code]: !prev.rosterChecked[item.code],
                                },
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
                        <td className="border border-slate-800 p-0">
                          <input
                            type="text"
                            value={state.rosterNotes[item.code] ?? ''}
                            onChange={(e) =>
                              commitState((prev) => ({
                                ...prev,
                                rosterNotes: {
                                  ...prev.rosterNotes,
                                  [item.code]: e.target.value,
                                },
                              }))
                            }
                            placeholder="បំពេញឈ្មោះ លេខទូរស័ព្ទ ឬព័ត៌មាន..."
                            className="w-full h-full px-2.5 py-1.5 text-xs bg-transparent focus:outline-none focus:bg-blue-50/60"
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

        {/* ==================== MULTI-ROW OFFICIAL REGISTER TABLE ==================== */}
        {tool.kind === 'form-builder' && viewMode === 'register' && (
          <div className="space-y-3">
            <div className="no-print flex items-center justify-between gap-2 text-xs">
              <span className="text-slate-600 font-mono tabular-nums">
                ចំនួនជួរក្នុងតារាង៖ <strong className="text-slate-900">{state.registerRows.length}</strong> ជួរ
              </span>
              <button
                type="button"
                onClick={() =>
                  commitState((prev) => ({
                    ...prev,
                    registerRows: [...prev.registerRows, createEmptyRegisterRow(fields)],
                  }))
                }
                className="px-2.5 py-1 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-md inline-flex items-center gap-1 cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>បន្ថែមជួរថ្មី</span>
              </button>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full border-collapse border border-slate-800 text-xs">
                <thead>
                  <tr className="bg-slate-100 text-slate-900">
                    <th className="border border-slate-800 px-2 py-2 w-10 text-center font-bold">
                      ល.រ
                    </th>
                    {fields.map((f) => (
                      <th
                        key={f.key}
                        className="border border-slate-800 px-2 py-2 text-center font-bold min-w-[120px]"
                      >
                        {f.labelKm}
                      </th>
                    ))}
                    <th className="no-print border border-slate-800 px-1.5 py-2 w-9 text-center font-bold">
                      លុប
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {state.registerRows.map((row, rIdx) => (
                    <tr key={rIdx} className="bg-white hover:bg-slate-50/50">
                      <td className="border border-slate-800 px-2 py-1.5 text-center font-mono tabular-nums text-slate-700">
                        {rIdx + 1}
                      </td>
                      {fields.map((f) => (
                        <td key={f.key} className="border border-slate-800 p-0 align-top">
                          {f.type === 'select' ? (
                            <select
                              value={row[f.key] || ''}
                              onChange={(e) =>
                                commitState((prev) => {
                                  const nextRows = [...prev.registerRows];
                                  nextRows[rIdx] = { ...nextRows[rIdx], [f.key]: e.target.value };
                                  return { ...prev, registerRows: nextRows };
                                })
                              }
                              className="w-full px-2 py-1.5 text-xs bg-transparent focus:outline-none focus:bg-blue-50/60"
                            >
                              {(f.options || []).map((opt) => (
                                <option key={opt} value={opt}>
                                  {opt}
                                </option>
                              ))}
                            </select>
                          ) : f.type === 'textarea' ? (
                            <textarea
                              rows={1}
                              value={row[f.key] || ''}
                              onChange={(e) =>
                                commitState((prev) => {
                                  const nextRows = [...prev.registerRows];
                                  nextRows[rIdx] = { ...nextRows[rIdx], [f.key]: e.target.value };
                                  return { ...prev, registerRows: nextRows };
                                })
                              }
                              placeholder="..."
                              className="w-full px-2 py-1.5 text-xs bg-transparent focus:outline-none focus:bg-blue-50/60 resize-y"
                            />
                          ) : (
                            <input
                              type={f.type}
                              value={row[f.key] || ''}
                              onChange={(e) =>
                                commitState((prev) => {
                                  const nextRows = [...prev.registerRows];
                                  nextRows[rIdx] = { ...nextRows[rIdx], [f.key]: e.target.value };
                                  return { ...prev, registerRows: nextRows };
                                })
                              }
                              placeholder="..."
                              className={`w-full px-2 py-1.5 text-xs bg-transparent focus:outline-none focus:bg-blue-50/60 ${
                                f.type === 'number' ? 'font-mono tabular-nums text-right' : ''
                              }`}
                            />
                          )}
                        </td>
                      ))}
                      <td className="no-print border border-slate-800 px-1 py-1 text-center">
                        <button
                          type="button"
                          disabled={state.registerRows.length <= 1}
                          onClick={() =>
                            commitState((prev) => ({
                              ...prev,
                              registerRows: prev.registerRows.filter((_, i) => i !== rIdx),
                            }))
                          }
                          aria-label="លុបជួរ"
                          className="p-1 text-slate-400 hover:text-rose-600 disabled:opacity-30 cursor-pointer"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* ==================== SINGLE OFFICIAL DOCUMENT & SPECIFICATION TABLE ==================== */}
        {tool.kind === 'form-builder' && viewMode === 'document' && (
          <div className="space-y-5">
            {/* Inline Dotted-Underline Profile/Header Block */}
            {shortHeaderFields.length > 0 && (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-x-5 gap-y-2.5 text-xs pt-2 border-t border-slate-200">
                {shortHeaderFields.map((f) => (
                  <label key={f.key} className="flex items-baseline gap-1.5">
                    <span className="font-semibold text-slate-700 whitespace-nowrap">
                      {f.labelKm}
                      {f.required && <span className="text-rose-600 ml-0.5">*</span>}៖
                    </span>
                    {f.type === 'select' ? (
                      <select
                        value={state.formValues[f.key] || ''}
                        onChange={(e) =>
                          commitState((prev) => ({
                            ...prev,
                            formValues: { ...prev.formValues, [f.key]: e.target.value },
                          }))
                        }
                        className="flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
                      >
                        {(f.options || []).map((opt) => (
                          <option key={opt} value={opt}>
                            {opt}
                          </option>
                        ))}
                      </select>
                    ) : (
                      <input
                        type={f.type}
                        value={state.formValues[f.key] || ''}
                        onChange={(e) =>
                          commitState((prev) => ({
                            ...prev,
                            formValues: { ...prev.formValues, [f.key]: e.target.value },
                          }))
                        }
                        placeholder={f.placeholder || '........................'}
                        className={`flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent ${
                          f.type === 'number' ? 'font-mono tabular-nums' : ''
                        }`}
                      />
                    )}
                  </label>
                ))}
              </div>
            )}

            {/* Official Black-Bordered Detailed Content Table */}
            <div className="overflow-x-auto">
              <table className="w-full border-collapse border border-slate-800 text-xs">
                <thead>
                  <tr className="bg-slate-100 text-slate-900">
                    <th className="border border-slate-800 px-2.5 py-2 w-12 text-center font-bold">
                      ល.រ
                    </th>
                    <th className="border border-slate-800 px-3 py-2 text-left font-bold w-[34%]">
                      ខ្លឹមសារ / លក្ខខណ្ឌគោល
                    </th>
                    <th className="border border-slate-800 px-3 py-2 text-left font-bold">
                      ព័ត៌មានបំពេញជាក់ស្តែង / គោលដៅ
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {(detailTableFields.length > 0 ? detailTableFields : fields).map((f, idx) => (
                    <tr key={f.key} className="bg-white">
                      <td className="border border-slate-800 px-2 py-2 text-center font-mono tabular-nums text-slate-700 align-top">
                        {idx + 1}
                      </td>
                      <td className="border border-slate-800 px-3 py-2 font-semibold text-slate-900 align-top">
                        {f.labelKm}
                        {f.required && <span className="text-rose-600 ml-0.5">*</span>}
                      </td>
                      <td className="border border-slate-800 p-0 align-top">
                        {f.type === 'textarea' ? (
                          <textarea
                            rows={3}
                            value={state.formValues[f.key] || ''}
                            onChange={(e) =>
                              commitState((prev) => ({
                                ...prev,
                                formValues: { ...prev.formValues, [f.key]: e.target.value },
                              }))
                            }
                            placeholder={f.placeholder || 'វាយបញ្ចូលព័ត៌មានលម្អិតនៅទីនេះ...'}
                            className="w-full px-3 py-2 text-xs leading-relaxed bg-transparent focus:outline-none focus:bg-blue-50/50 resize-y"
                          />
                        ) : f.type === 'select' ? (
                          <select
                            value={state.formValues[f.key] || ''}
                            onChange={(e) =>
                              commitState((prev) => ({
                                ...prev,
                                formValues: { ...prev.formValues, [f.key]: e.target.value },
                              }))
                            }
                            className="w-full px-3 py-2 text-xs bg-transparent focus:outline-none focus:bg-blue-50/50"
                          >
                            {(f.options || []).map((opt) => (
                              <option key={opt} value={opt}>
                                {opt}
                              </option>
                            ))}
                          </select>
                        ) : (
                          <input
                            type={f.type}
                            value={state.formValues[f.key] || ''}
                            onChange={(e) =>
                              commitState((prev) => ({
                                ...prev,
                                formValues: { ...prev.formValues, [f.key]: e.target.value },
                              }))
                            }
                            placeholder={f.placeholder || 'វាយបញ្ចូល...'}
                            className={`w-full px-3 py-2 text-xs bg-transparent focus:outline-none focus:bg-blue-50/50 ${
                              f.type === 'number' ? 'font-mono tabular-nums' : ''
                            }`}
                          />
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* ==================== OFFICIAL CAMBODIAN ADMINISTRATIVE FOOTER ==================== */}
        <div className="pt-4 space-y-5 text-xs text-slate-900">
          <div className="flex justify-end">
            <div className="w-full sm:w-auto sm:min-w-[340px] text-center space-y-1">
              <input
                type="text"
                value={state.buddhistDateLine}
                onChange={(e) =>
                  commitState((prev) => ({ ...prev, buddhistDateLine: e.target.value }))
                }
                className="w-full text-center text-xs text-slate-800 bg-transparent focus:outline-none focus:bg-blue-50/50"
              />
              <input
                type="text"
                value={state.solarDateLine}
                onChange={(e) =>
                  commitState((prev) => ({ ...prev, solarDateLine: e.target.value }))
                }
                className="w-full text-center text-xs text-slate-800 bg-transparent focus:outline-none focus:bg-blue-50/50"
              />
            </div>
          </div>

          <div
            className={`grid gap-6 text-center ${
              signatories.length <= 2
                ? 'grid-cols-2'
                : signatories.length === 3
                ? 'grid-cols-1 sm:grid-cols-3'
                : 'grid-cols-2 sm:grid-cols-4'
            }`}
          >
            {signatories.map((roleLabel) => (
              <div key={roleLabel} className="space-y-10">
                <p className="font-bold text-slate-900 leading-snug">{roleLabel}</p>
                <input
                  type="text"
                  value={state.sigNames[roleLabel] || ''}
                  onChange={(e) =>
                    commitState((prev) => ({
                      ...prev,
                      sigNames: { ...prev.sigNames, [roleLabel]: e.target.value },
                    }))
                  }
                  placeholder="........................................"
                  className="w-full text-center text-xs text-slate-700 bg-transparent border-b border-dotted border-slate-300 focus:border-blue-700 focus:outline-none pb-0.5"
                />
              </div>
            ))}
          </div>
        </div>

        {tool.mapToSheetRow && !tabExists && (
          <p className="no-print text-xs text-amber-800 bg-amber-50 border border-amber-200 rounded-lg px-3.5 py-2">
            ផ្ទាំង «{book.sheetName}» មិនទាន់មានក្នុង Google Sheet ទេ — អ្នកអាចបោះពុម្ព PDF / Excel បានភ្លាម ឬបង្កើត Tab ដើម្បីរក្សាទុកចូល Sheet។
          </p>
        )}
      </div>
    </div>
  );
};
