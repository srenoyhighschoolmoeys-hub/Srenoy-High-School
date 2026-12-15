import React, { useEffect, useMemo, useState } from 'react';
import {
  BookOpen,
  Plus,
  Search,
  Pencil,
  Trash2,
  SlidersHorizontal,
  X,
  PlusCircle,
  AlertCircle,
  ClipboardList,
  Table2,
  FileBarChart2,
  RefreshCw,
  Layers,
} from 'lucide-react';
import {
  BookColumn,
  BookColumnType,
  BookEntryRow,
  GovernanceBookConfig,
  GovernanceRole,
  SchoolProfile,
  SheetTabInfo,
  StudentRecord,
} from '../types/governance';
import {
  findAppendixToolByCode,
  getAppendixToolsForBook,
} from '../data/appendixDefinitions';
import {
  exportOfficialAppendixPdf,
  exportTableToAppendixExcel,
  parseTableFromExcelRows,
  readExcelFileRows,
} from '../services/appendixExportImport';
import { ExcelPdfToolbar } from './ExcelPdfToolbar';
import { TeacherBookPart1Guide } from './TeacherBookPart1Guide';
import { TeacherBookPart3Report } from './TeacherBookPart3Report';
import { AppendixWorkspace } from './AppendixWorkspace';

type BookSectionTab = 'part2' | 'appendices' | 'part1' | 'part3';

interface GovernanceBooksViewProps {
  role: GovernanceRole;
  books: GovernanceBookConfig[];
  selectedBookId: string;
  onSelectBook: (bookId: string) => void;
  bookEntriesMap: Record<string, BookEntryRow[]>;
  bookSheetHeadersMap: Record<string, string[]>;
  availableTabs: SheetTabInfo[];
  students: StudentRecord[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  generatedByLabel: string;
  isLoading: boolean;
  onAddEntry: (book: GovernanceBookConfig, values: Record<string, string>) => void;
  onImportBookEntries?: (book: GovernanceBookConfig, rows: Array<Record<string, string>>) => void;
  onUpdateEntry: (
    book: GovernanceBookConfig,
    rowNumber: number,
    values: Record<string, string>
  ) => void;
  onDeleteEntry: (book: GovernanceBookConfig, row: BookEntryRow) => void;
  onUpdateBookConfig: (updatedBook: GovernanceBookConfig, syncHeadersToSheet: boolean) => void;
  onInitializeMissingTabs: () => void;
  requestedSection?: BookSectionTab;
  requestedSectionNonce?: number;
  renderStudentPlanSheet?: () => React.ReactNode;
}

function detectEducationLevelFromClass(gradeClass: string): string {
  const normalized = gradeClass.replace(/[០-៩]/g, (d) =>
    String('០១២៣៤៥៦៧៨៩'.indexOf(d))
  );
  if (/10|11|12/.test(normalized)) {
    return 'មធ្យមសិក្សាទុតិយភូមិ (ទី១០-១២)';
  }
  return 'មធ្យមសិក្សាបឋមភូមិ (ទី៧-៩)';
}

export const GovernanceBooksView: React.FC<GovernanceBooksViewProps> = ({
  role,
  books,
  selectedBookId,
  onSelectBook,
  bookEntriesMap,
  bookSheetHeadersMap,
  availableTabs,
  students,
  schoolTitle,
  schoolProfile,
  generatedByLabel,
  isLoading,
  onAddEntry,
  onImportBookEntries,
  onUpdateEntry,
  onDeleteEntry,
  onUpdateBookConfig,
  onInitializeMissingTabs,
  requestedSection,
  requestedSectionNonce,
  renderStudentPlanSheet,
}) => {
  const roleBooks = useMemo(
    () => books.filter((b) => b.role === role).sort((a, b) => a.order - b.order),
    [books, role]
  );

  const activeBook = useMemo(
    () => roleBooks.find((b) => b.id === selectedBookId) || roleBooks[0],
    [roleBooks, selectedBookId]
  );

  const [activeSection, setActiveSection] = useState<BookSectionTab>(requestedSection || 'part2');
  const [selectedAppendixId, setSelectedAppendixId] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [isEntryModalOpen, setIsEntryModalOpen] = useState(false);
  const [editingRowNumber, setEditingRowNumber] = useState<number | null>(null);
  const [entryForm, setEntryForm] = useState<Record<string, string>>({});
  const [selectedPickerStudentId, setSelectedPickerStudentId] = useState('');

  useEffect(() => {
    if (requestedSection) {
      setActiveSection(requestedSection);
    }
  }, [requestedSection, requestedSectionNonce]);

  const appendixTools = useMemo(
    () => (activeBook ? getAppendixToolsForBook(activeBook.id) : []),
    [activeBook]
  );

  const handleOpenAppendixByCode = (code: string) => {
    if (!activeBook) return;
    const match = findAppendixToolByCode(activeBook.id, code);
    if (!match) return;
    if (match.kind === 'part3-redirect') {
      setActiveSection('part3');
      return;
    }
    setSelectedAppendixId(match.id);
    setActiveSection('appendices');
  };

  // Book Schema Customizer Modal
  const [isSchemaModalOpen, setIsSchemaModalOpen] = useState(false);
  const [schemaDraft, setSchemaDraft] = useState<GovernanceBookConfig | null>(null);
  const [syncHeadersFlag, setSyncHeadersFlag] = useState(true);

  const activeStudents = useMemo(
    () => students.filter((s) => s.status === 'កំពុងសិក្សា'),
    [students]
  );

  const tabExists = useMemo(
    () => availableTabs.some((t) => t.title === activeBook?.sheetName),
    [availableTabs, activeBook]
  );

  const entries = useMemo(
    () => (activeBook ? bookEntriesMap[activeBook.id] || [] : []),
    [bookEntriesMap, activeBook]
  );

  // Check if live Row 1 headers in Google Sheet differ from the book's official columns
  const hasHeaderMismatch = useMemo(() => {
    if (!activeBook || !tabExists) return false;
    const liveHeaders = bookSheetHeadersMap[activeBook.id] || [];
    if (liveHeaders.length === 0) return true;
    const expected = activeBook.columns.map((c) => c.labelKm.trim());
    if (liveHeaders.length < expected.length) return true;
    return expected.some((label, idx) => (liveHeaders[idx] || '').trim() !== label);
  }, [activeBook, tabExists, bookSheetHeadersMap]);

  const filteredEntries = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return entries;
    return entries.filter((row) =>
      Object.values(row.values).some((val) => val.toLowerCase().includes(q))
    );
  }, [entries, searchQuery]);

  const openAddEntryModal = () => {
    if (!activeBook) return;
    setEditingRowNumber(null);
    setSelectedPickerStudentId('');
    const today = new Date().toISOString().slice(0, 10);
    const initial: Record<string, string> = {};
    activeBook.columns.forEach((col) => {
      if (col.type === 'date') {
        initial[col.key] = today;
      } else if (col.type === 'select' && col.options && col.options.length > 0) {
        initial[col.key] = col.options[0];
      } else {
        initial[col.key] = '';
      }
    });
    setEntryForm(initial);
    setIsEntryModalOpen(true);
  };

  const openEditEntryModal = (row: BookEntryRow) => {
    setEditingRowNumber(row.rowNumber);
    setSelectedPickerStudentId('');
    setEntryForm({ ...row.values });
    setIsEntryModalOpen(true);
  };

  const handleStudentPickerChange = (studentId: string) => {
    setSelectedPickerStudentId(studentId);
    const match = activeStudents.find((s) => s.studentId === studentId);
    if (!match || !activeBook) return;

    setEntryForm((prev) => {
      const next = { ...prev };
      const colKeys = new Set(activeBook.columns.map((c) => c.key));
      if (colKeys.has('studentName')) next.studentName = match.fullName;
      if (colKeys.has('studentOrGroup')) next.studentOrGroup = match.fullName;
      if (colKeys.has('groupName') && !next.groupName) next.groupName = match.fullName;
      if (colKeys.has('gender')) next.gender = match.gender;
      if (colKeys.has('gradeClass')) next.gradeClass = match.gradeClass;
      if (colKeys.has('educationLevel')) {
        next.educationLevel = detectEducationLevelFromClass(match.gradeClass);
      }
      return next;
    });
  };

  const handleEntrySubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!activeBook) return;
    if (editingRowNumber !== null) {
      onUpdateEntry(activeBook, editingRowNumber, entryForm);
    } else {
      onAddEntry(activeBook, entryForm);
    }
    setIsEntryModalOpen(false);
  };

  const openSchemaEditor = () => {
    if (!activeBook) return;
    setSchemaDraft({
      ...activeBook,
      columns: activeBook.columns.map((c) => ({
        ...c,
        options: c.options ? [...c.options] : undefined,
      })),
    });
    setSyncHeadersFlag(true);
    setIsSchemaModalOpen(true);
  };

  const handleAddSchemaColumn = () => {
    if (!schemaDraft) return;
    const newCol: BookColumn = {
      key: `col_${Date.now()}`,
      labelKm: 'ជួរឈរថ្មី',
      labelEn: 'New Column',
      type: 'text',
    };
    setSchemaDraft({
      ...schemaDraft,
      columns: [...schemaDraft.columns, newCol],
    });
  };

  const handleSchemaSave = (e: React.FormEvent) => {
    e.preventDefault();
    if (!schemaDraft) return;
    const cleanedColumns = schemaDraft.columns.filter((c) => c.labelKm.trim() !== '');
    if (cleanedColumns.length === 0) return;
    onUpdateBookConfig(
      {
        ...schemaDraft,
        columns: cleanedColumns,
      },
      syncHeadersFlag
    );
    setIsSchemaModalOpen(false);
  };

  const bookAppendixCode =
    activeBook?.moeysGuide?.appendices?.[0]?.code || activeBook?.code || 'ឧបសម្ព័ន្ធ';

  const handleExportBookExcel = (isTemplateOnly = false) => {
    if (!activeBook) return;
    const today = new Date().toISOString().slice(0, 10);
    exportTableToAppendixExcel({
      filename: `${activeBook.sheetName}_${isTemplateOnly ? 'template' : today}`,
      sheetName: activeBook.code,
      appendixCode: `${activeBook.code} (${bookAppendixCode})`,
      titleKm: activeBook.titleKm,
      subtitleKm: activeBook.descriptionKm,
      schoolTitle,
      schoolProfile,
      columns: activeBook.columns.map((c) => ({
        key: c.key,
        label: c.labelKm,
        hints: [c.labelEn, c.key],
      })),
      rows: filteredEntries.map((row) => row.values),
      signatureRoles: activeBook.moeysGuide?.signatories || [
        'បានឃើញ និងឯកភាព (នាយកសាលា)',
        'អ្នករៀបចំតារាង / គ្រូបង្រៀន',
      ],
      isTemplateOnly,
    });
  };

  const handleImportBookExcel = async (file: File): Promise<string> => {
    if (!activeBook) return '';
    if (!tabExists) {
      throw new Error(`មិនទាន់មានផ្ទាំង «${activeBook.sheetName}» ក្នុង Google Sheet ទេ។ សូមបង្កើត Tabs ដែលខ្វះជាមុន។`);
    }
    const { allRows } = await readExcelFileRows(file);
    const parsed = parseTableFromExcelRows(
      allRows,
      activeBook.columns.map((c) => ({
        key: c.key,
        label: c.labelKm,
        hints: [c.labelEn, c.key],
      }))
    );
    if (parsed.length === 0) {
      throw new Error('មិនរកឃើញជួរទិន្នន័យត្រូវគ្នាក្នុងឯកសារ Excel នេះទេ។ សូមទាញ «គំរូ Excel» ដើម្បីមើលជួរឈរត្រឹមត្រូវ។');
    }
    const today = new Date().toISOString().slice(0, 10);
    const normalizedRows = parsed.map((r) => {
      const rec: Record<string, string> = {};
      activeBook.columns.forEach((col) => {
        rec[col.key] = r[col.key] || (col.type === 'date' ? today : '');
      });
      return rec;
    });
    if (onImportBookEntries) {
      onImportBookEntries(activeBook, normalizedRows);
      return `បានអាន ${normalizedRows.length} កំណត់ត្រា — សូមបញ្ជាក់ការរក្សាទុកចូល Google Sheet`;
    }
    if (normalizedRows[0]) {
      onAddEntry(activeBook, normalizedRows[0]);
    }
    return `បានអាន ${normalizedRows.length} កំណត់ត្រាពី Excel`;
  };

  const handleExportBookPdf = () => {
    if (!activeBook) return;
    exportOfficialAppendixPdf({
      titleKm: activeBook.titleKm,
      subtitleKm: activeBook.descriptionKm,
      appendixCode: `${activeBook.code} · ${bookAppendixCode}`,
      bookLabel: activeBook.moeysGuide?.editionLabel || `Tab: ${activeBook.sheetName}`,
      schoolTitle,
      schoolProfile,
      orientation: activeBook.columns.length > 6 ? 'landscape' : 'portrait',
      sections: [
        {
          kind: 'table',
          heading: `ផ្នែកទី២៖ តារាងកត់ត្រា និងតាមដាន (${filteredEntries.length} កំណត់ត្រា)`,
          columns: [
            { key: '__idx', label: 'ល.រ', align: 'center' },
            ...activeBook.columns.map((c) => ({
              key: c.key,
              label: c.labelKm,
              align: (c.type === 'number' ? 'right' : 'left') as 'left' | 'right',
            })),
          ],
          rows: filteredEntries.map((row, idx) => ({
            __idx: idx + 1,
            ...row.values,
          })),
        },
      ],
      signatureRoles: activeBook.moeysGuide?.signatories || [
        'បានឃើញ និងឯកភាព\nនាយកសាលា',
        'អ្នករៀបចំតារាង\nគ្រូបង្រៀន',
      ],
    });
  };

  if (!activeBook) return null;

  const hasMoeysGuide = Boolean(activeBook.moeysGuide);

  return (
    <div className="space-y-6">
      {/* Modern 6-Book Switcher Grid */}
      <div className="no-print grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-3.5">
        {roleBooks.map((book) => {
          const isSelected = book.id === activeBook.id;
          const count = (bookEntriesMap[book.id] || []).length;
          const hasTab = availableTabs.some((t) => t.title === book.sheetName);

          return (
            <button
              key={book.id}
              type="button"
              onClick={() => {
                onSelectBook(book.id);
                setSearchQuery('');
                setActiveSection('part2');
                setSelectedAppendixId(null);
              }}
              className={`text-left p-4.5 rounded-2xl transition-all cursor-pointer ${
                isSelected
                  ? 'bg-[#0B1324] text-white border border-[#0B1324] shadow-md shadow-slate-900/15'
                  : 'surface-card-interactive text-slate-900'
              }`}
            >
              <div className="flex items-center justify-between gap-2 text-xs">
                <span
                  className={`font-mono font-bold ${
                    isSelected ? 'text-blue-300' : 'text-blue-700'
                  }`}
                >
                  {book.code} · {book.sheetName}
                </span>
                <span
                  className={`font-mono tabular-nums ${
                    isSelected ? 'text-slate-300' : 'text-slate-400'
                  }`}
                >
                  {hasTab ? `${count} កំណត់ត្រា` : 'មិនទាន់មាន Tab'}
                </span>
              </div>
              <p className="mt-2 text-sm font-bold leading-snug line-clamp-2">
                {book.titleKm}
              </p>
            </button>
          );
        })}
      </div>

      {/* Active Book Container */}
      <div className="surface-card rounded-2xl p-6">
        {/* Book Title & Action Toolbar */}
        <div className="no-print flex flex-col lg:flex-row lg:items-start justify-between gap-4 pb-5 border-b border-slate-100">
          <div>
            <p className="text-xs text-slate-500">
              <span>
                {activeBook.moeysGuide?.editionLabel ||
                  (role === 'principal'
                    ? 'សៀវភៅអភិបាលកិច្ចគណៈគ្រប់គ្រង / នាយក'
                    : 'សៀវភៅអភិបាលកិច្ចគ្រូបង្រៀន')}
              </span>
              <span className="mx-2" aria-hidden="true">·</span>
              <span className="font-mono font-semibold text-blue-700">{activeBook.code}</span>
              <span className="mx-2" aria-hidden="true">·</span>
              <span className="font-mono text-slate-600">{activeBook.sheetName}</span>
            </p>
            <h2 className="text-xl font-bold text-slate-950 mt-1.5 tracking-tight">
              {activeBook.titleKm}
            </h2>
            <p className="text-sm text-slate-600 mt-1 max-w-3xl leading-relaxed">
              {activeBook.descriptionKm}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <ExcelPdfToolbar
              compact
              onImportExcel={tabExists ? handleImportBookExcel : undefined}
              onDownloadTemplate={() => handleExportBookExcel(true)}
              onExportExcel={() => handleExportBookExcel(false)}
              onExportPdf={handleExportBookPdf}
            />

            <button
              type="button"
              onClick={openSchemaEditor}
              className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200/90 hover:bg-slate-50 hover:border-slate-300 rounded-xl transition-colors flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <SlidersHorizontal className="w-3.5 h-3.5 text-slate-500" />
              <span>កែជួរឈរ</span>
            </button>

            <button
              type="button"
              onClick={openAddEntryModal}
              disabled={!tabExists}
              className="px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl shadow-xs transition-colors flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>បន្ថែមកំណត់ត្រាថ្មី</span>
            </button>
          </div>
        </div>

        {/* Official MoEYS 3-Part + Interactive Appendices Sub-Navigation Tabs */}
        {hasMoeysGuide && (
          <div className="no-print pt-4 pb-3 border-b border-slate-100 flex flex-wrap items-center gap-1.5">
            {(
              [
                {
                  id: 'part2' as const,
                  label: `ផ្នែកទី២៖ តារាងកត់ត្រា និងតាមដាន (${entries.length})`,
                  icon: Table2,
                },
                {
                  id: 'appendices' as const,
                  label: `ឧបសម្ព័ន្ធជាមុខងារ (${appendixTools.length})`,
                  icon: Layers,
                },
                {
                  id: 'part1' as const,
                  label: 'ផ្នែកទី១៖ សេចក្តីណែនាំអនុវត្ត',
                  icon: ClipboardList,
                },
                {
                  id: 'part3' as const,
                  label: 'ផ្នែកទី៣៖ របាយការណ៍សរុបជូនការិយាល័យអប់រំ',
                  icon: FileBarChart2,
                },
              ] as const
            ).map((tab) => {
              const Icon = tab.icon;
              const isActive = activeSection === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setActiveSection(tab.id)}
                  className={`px-3.5 py-2 text-xs sm:text-sm font-semibold rounded-xl inline-flex items-center gap-2 transition-all whitespace-nowrap cursor-pointer ${
                    isActive
                      ? 'bg-[#0B1324] text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-950 hover:bg-slate-100'
                  }`}
                >
                  <Icon className="w-4 h-4 shrink-0" />
                  <span>{tab.label}</span>
                </button>
              );
            })}
          </div>
        )}

        {/* Interactive Appendices Workspace (All Official Appendices as Live Tools) */}
        {hasMoeysGuide && activeSection === 'appendices' && (
          <div className="pt-5">
            <AppendixWorkspace
              book={activeBook}
              entries={entries}
              students={students}
              schoolTitle={schoolTitle}
              schoolProfile={schoolProfile}
              tabExists={tabExists}
              selectedAppendixId={selectedAppendixId}
              onSelectAppendix={(id) => setSelectedAppendixId(id)}
              onAddEntry={onAddEntry}
              onOpenPart3={() => setActiveSection('part3')}
              renderStudentPlanSheet={renderStudentPlanSheet}
            />
          </div>
        )}

        {/* Section 1: Official MoEYS Implementation Guide & Interactive Forms */}
        {hasMoeysGuide && activeSection === 'part1' && (
          <div className="pt-5">
            <TeacherBookPart1Guide
              book={activeBook}
              schoolTitle={schoolProfile?.schoolName || schoolTitle}
              students={students}
              tabExists={tabExists}
              onQuickLogEntry={
                activeBook.id === 'teacher-1' || activeBook.id === 'principal-2'
                  ? (values) => onAddEntry(activeBook, values)
                  : undefined
              }
              onOpenAppendix={handleOpenAppendixByCode}
              onOpenPart3={() => setActiveSection('part3')}
            />
          </div>
        )}

        {/* Section 3: Automated Live MoEYS Part 3 School Report to DOE */}
        {hasMoeysGuide && activeSection === 'part3' && (
          <div className="pt-5">
            <TeacherBookPart3Report
              book={activeBook}
              entries={entries}
              schoolTitle={schoolTitle}
              schoolProfile={schoolProfile}
              generatedByLabel={generatedByLabel}
            />
          </div>
        )}

        {/* Section 2: Live Google Sheets Monitoring Table (Default) */}
        {(!hasMoeysGuide || activeSection === 'part2') && (
          <>
            {!tabExists ? (
              <div className="py-10 text-center">
                <AlertCircle className="w-9 h-9 text-amber-600 mx-auto mb-3" />
                <h3 className="text-base font-semibold text-slate-900">
                  មិនទាន់មានផ្ទាំង «{activeBook.sheetName}» ក្នុង Google Sheet នេះទេ
                </h3>
                <p className="text-sm text-slate-600 mt-1 max-w-lg mx-auto">
                  អ្នកអាចចុច «បង្កើត Tab ដែលខ្វះដោយស្វ័យប្រវត្តិ» ដើម្បីបង្កើតផ្ទាំងតាមស្តង់ដារក្រសួងអប់រំ ២០២៦
                  ឬចុច «ផ្គូផ្គងទៅ Tab ដែលមានស្រាប់»។
                </p>
                <div className="mt-5 flex flex-wrap items-center justify-center gap-3">
                  <button
                    type="button"
                    onClick={openSchemaEditor}
                    className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg cursor-pointer"
                  >
                    ផ្គូផ្គងទៅ Tab ដែលមានស្រាប់
                  </button>
                  <button
                    type="button"
                    onClick={onInitializeMissingTabs}
                    className="px-4 py-2 text-sm font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg cursor-pointer"
                  >
                    បង្កើត Tab ដែលខ្វះដោយស្វ័យប្រវត្តិ
                  </button>
                </div>
              </div>
            ) : (
              <div className="pt-5 space-y-4">
                {/* Optional Header Sync Strip when connected Sheet headers differ from MoEYS 2026 */}
                {hasHeaderMismatch && (
                  <div className="bg-blue-50 border border-blue-200 rounded-lg p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                    <div className="text-xs text-blue-950">
                      <p className="font-semibold">
                        ក្បាលតារាងជួរទី ១ ក្នុង Google Sheet មិនទាន់ត្រូវតាមជួរឈរស្តង់ដារក្រសួងអប់រំ ២០២៦ ទេ
                      </p>
                      <p className="text-blue-800 mt-0.5">
                        ចុចប៊ូតុងខាងស្តាំ ដើម្បីធ្វើបច្ចុប្បន្នភាពជួរទី ១ (Row 1) ក្នុងផ្ទាំង «{activeBook.sheetName}» ឱ្យត្រូវតាមសៀវភៅផ្លូវការ។
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => onUpdateBookConfig(activeBook, true)}
                      className="px-3.5 py-1.5 text-xs font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      <RefreshCw className="w-3.5 h-3.5" />
                      <span>អាប់ដេតក្បាលតារាង Row 1</span>
                    </button>
                  </div>
                )}

                {/* Search Filter */}
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div className="relative max-w-md w-full">
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="ស្វែងរកកំណត់ត្រាក្នុងសៀវភៅនេះ..."
                      className="w-full pl-9 pr-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
                    />
                  </div>
                  <p className="text-xs text-slate-500">
                    កំណត់ត្រាសរុប៖{' '}
                    <strong className="font-mono tabular-nums text-slate-900">
                      {filteredEntries.length}
                    </strong>
                  </p>
                </div>

                {/* Live Book Entries Table */}
                {isLoading ? (
                  <div className="space-y-3 py-4">
                    {[1, 2, 3, 4].map((n) => (
                      <div key={n} className="h-10 bg-slate-100 rounded animate-pulse" />
                    ))}
                  </div>
                ) : filteredEntries.length === 0 ? (
                  <div className="py-12 text-center border border-dashed border-slate-200 rounded-xl">
                    <BookOpen className="w-9 h-9 text-slate-300 mx-auto mb-3" />
                    <h3 className="text-sm font-semibold text-slate-900">
                      {entries.length === 0
                        ? 'មិនទាន់មានកំណត់ត្រាក្នុងសៀវភៅនេះនៅឡើយទេ'
                        : 'មិនមានកំណត់ត្រាត្រូវនឹងការស្វែងរកទេ'}
                    </h3>
                    <p className="text-xs text-slate-500 mt-1 max-w-md mx-auto">
                      ចាប់ផ្តើមបញ្ចូលកំណត់ត្រាតាមដានប្រចាំខែ/ត្រីមាស ដើម្បីរក្សាទុកចូល Google Sheet
                      និងបង្កើតរបាយការណ៍ផ្នែកទី៣ ដោយស្វ័យប្រវត្តិ។
                    </p>
                    {entries.length === 0 && (
                      <button
                        type="button"
                        onClick={openAddEntryModal}
                        className="mt-4 px-4 py-2 text-sm font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg cursor-pointer"
                      >
                        បញ្ចូលកំណត់ត្រាដំបូង
                      </button>
                    )}
                  </div>
                ) : (
                  <div className="overflow-x-auto border border-slate-200 rounded-lg">
                    <table className="w-full text-left border-collapse">
                      <thead>
                        <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                          <th className="py-3 px-3 font-mono whitespace-nowrap">#</th>
                          {activeBook.columns.map((col) => (
                            <th
                              key={col.key}
                              className={`py-3 px-3 whitespace-nowrap ${
                                col.type === 'number' ? 'text-right' : 'text-left'
                              }`}
                            >
                              {col.labelKm}
                            </th>
                          ))}
                          <th className="py-3 px-3 text-right whitespace-nowrap">សកម្មភាព</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-sm">
                        {filteredEntries.map((row, idx) => (
                          <tr key={row.rowNumber} className="hover:bg-slate-50 transition-colors">
                            <td className="py-2.5 px-3 font-mono text-xs tabular-nums text-slate-400">
                              {idx + 1}
                            </td>
                            {activeBook.columns.map((col) => (
                              <td
                                key={col.key}
                                className={`py-2.5 px-3 ${
                                  col.type === 'number'
                                    ? 'text-right font-mono tabular-nums text-slate-900 whitespace-nowrap'
                                    : col.type === 'date'
                                    ? 'font-mono text-xs tabular-nums text-slate-700 whitespace-nowrap'
                                    : 'text-slate-800 max-w-xs'
                                }`}
                              >
                                <div
                                  className={
                                    col.type === 'textarea'
                                      ? 'line-clamp-2 text-xs leading-relaxed'
                                      : 'truncate'
                                  }
                                >
                                  {row.values[col.key] || '—'}
                                </div>
                              </td>
                            ))}
                            <td className="py-2.5 px-3 text-right whitespace-nowrap">
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => openEditEntryModal(row)}
                                  aria-label="កែសម្រួល"
                                  className="p-1.5 text-slate-500 hover:text-blue-900 hover:bg-blue-50 rounded-md cursor-pointer"
                                >
                                  <Pencil className="w-4 h-4" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => onDeleteEntry(activeBook, row)}
                                  aria-label="លុប"
                                  className="p-1.5 text-slate-500 hover:text-red-700 hover:bg-red-50 rounded-md cursor-pointer"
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
            )}
          </>
        )}
      </div>

      {/* Add / Edit Entry Modal */}
      {isEntryModalOpen && (
        <div
          className="fixed inset-0 z-40 flex items-center justify-center bg-slate-950/50 p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white border border-slate-200 rounded-xl shadow-xl max-w-2xl w-full max-h-[90vh] flex flex-col overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  {editingRowNumber !== null ? 'កែសម្រួលកំណត់ត្រា' : 'បន្ថែមកំណត់ត្រាថ្មី'}
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  {activeBook.code} · {activeBook.titleKm}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setIsEntryModalOpen(false)}
                aria-label="បិទ"
                className="text-slate-400 hover:text-slate-700 p-1 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleEntrySubmit} className="p-6 space-y-4 overflow-y-auto">
              {/* Auto-fill from Students Google Sheet Tab */}
              {activeBook.supportsStudentPicker && activeStudents.length > 0 && (
                <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-lg">
                  <label className="block text-xs font-semibold text-blue-900 mb-1.5">
                    ទាញព័ត៌មានសិស្សស្វ័យប្រវត្តិពីបញ្ជី Students ({activeStudents.length} នាក់)
                  </label>
                  <select
                    value={selectedPickerStudentId}
                    onChange={(e) => handleStudentPickerChange(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                  >
                    <option value="">-- ជ្រើសរើសសិស្ស ដើម្បីបំពេញឈ្មោះ ភេទ និងថ្នាក់ដោយស្វ័យប្រវត្តិ --</option>
                    {activeStudents.map((s) => (
                      <option key={s.studentId} value={s.studentId}>
                        {s.studentId} · {s.fullName} ({s.gender} · ថ្នាក់ {s.gradeClass})
                      </option>
                    ))}
                  </select>
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                {activeBook.columns.map((col) => (
                  <div
                    key={col.key}
                    className={col.type === 'textarea' ? 'sm:col-span-2' : ''}
                  >
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      {col.labelKm}
                      {col.required && <span className="text-red-600 ml-0.5">*</span>}
                    </label>
                    {col.type === 'textarea' ? (
                      <textarea
                        rows={3}
                        required={col.required}
                        value={entryForm[col.key] || ''}
                        onChange={(e) => setEntryForm({ ...entryForm, [col.key]: e.target.value })}
                        className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
                      />
                    ) : col.type === 'select' && col.options ? (
                      <select
                        required={col.required}
                        value={entryForm[col.key] || col.options[0] || ''}
                        onChange={(e) => setEntryForm({ ...entryForm, [col.key]: e.target.value })}
                        className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                      >
                        {col.options.map((opt) => (
                          <option key={opt} value={opt}>
                            {opt}
                          </option>
                        ))}
                      </select>
                    ) : (
                      <input
                        type={col.type === 'number' ? 'number' : col.type === 'date' ? 'date' : 'text'}
                        required={col.required}
                        value={entryForm[col.key] || ''}
                        onChange={(e) => setEntryForm({ ...entryForm, [col.key]: e.target.value })}
                        className={`w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700 ${
                          col.type === 'number' || col.type === 'date' ? 'font-mono' : ''
                        }`}
                      />
                    )}
                  </div>
                ))}
              </div>

              <div className="pt-4 border-t border-slate-200 flex items-center justify-end gap-3">
                <button
                  type="button"
                  onClick={() => setIsEntryModalOpen(false)}
                  className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                >
                  បោះបង់
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 text-sm font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg cursor-pointer"
                >
                  បន្តទៅការបញ្ជាក់រក្សាទុក
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Customize Book Schema & Google Sheet Tab Mapper Modal */}
      {isSchemaModalOpen && schemaDraft && (
        <div
          className="fixed inset-0 z-40 flex items-center justify-center bg-slate-950/50 p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white border border-slate-200 rounded-xl shadow-xl max-w-2xl w-full max-h-[90vh] flex flex-col overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  កែសម្រួលរចនាសម្ព័ន្ធសៀវភៅ និងផ្គូផ្គង Tab Google Sheet
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  ប្ដូរឈ្មោះសៀវភៅ ជួរឈរ ឬភ្ជាប់ទៅ Tab ជាក់ស្តែង ដើម្បីឱ្យត្រូវតាមសៀវភៅអភិបាលកិច្ចទាំង ៦ របស់អ្នក។
                </p>
              </div>
              <button
                type="button"
                onClick={() => setIsSchemaModalOpen(false)}
                aria-label="បិទ"
                className="text-slate-400 hover:text-slate-700 p-1 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSchemaSave} className="p-6 space-y-5 overflow-y-auto">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    ឈ្មោះសៀវភៅអភិបាលកិច្ច
                  </label>
                  <input
                    type="text"
                    required
                    value={schemaDraft.titleKm}
                    onChange={(e) => setSchemaDraft({ ...schemaDraft, titleKm: e.target.value })}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    ផ្គូផ្គងជាមួយ Tab ក្នុង Google Sheet
                  </label>
                  <select
                    value={schemaDraft.sheetName}
                    onChange={(e) => setSchemaDraft({ ...schemaDraft, sheetName: e.target.value })}
                    className="w-full px-3 py-2 text-sm font-mono border border-slate-300 rounded-lg bg-white"
                  >
                    {!availableTabs.some((t) => t.title === schemaDraft.sheetName) && (
                      <option value={schemaDraft.sheetName}>
                        {schemaDraft.sheetName} (លំនាំដើម)
                      </option>
                    )}
                    {availableTabs.map((tab) => (
                      <option key={tab.sheetId} value={tab.title}>
                        {tab.title}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div>
                <div className="flex items-center justify-between mb-2">
                  <label className="text-xs font-medium text-slate-700">
                    បញ្ជីជួរឈរ (Columns) របស់សៀវភៅនេះ
                  </label>
                  <button
                    type="button"
                    onClick={handleAddSchemaColumn}
                    className="text-xs font-medium text-blue-900 hover:text-blue-700 flex items-center gap-1 cursor-pointer"
                  >
                    <PlusCircle className="w-3.5 h-3.5" />
                    <span>បន្ថែមជួរឈរ</span>
                  </button>
                </div>

                <div className="space-y-2">
                  {schemaDraft.columns.map((col, idx) => (
                    <div
                      key={col.key}
                      className="flex items-center gap-2 p-2.5 bg-slate-50 border border-slate-200 rounded-lg"
                    >
                      <span className="font-mono text-xs text-slate-400 w-5">{idx + 1}.</span>
                      <input
                        type="text"
                        value={col.labelKm}
                        onChange={(e) => {
                          const nextCols = [...schemaDraft.columns];
                          nextCols[idx] = { ...col, labelKm: e.target.value };
                          setSchemaDraft({ ...schemaDraft, columns: nextCols });
                        }}
                        placeholder="ឈ្មោះជួរឈរជាភាសាខ្មែរ"
                        className="flex-1 px-2.5 py-1.5 text-sm bg-white border border-slate-300 rounded-md"
                      />
                      <select
                        value={col.type}
                        onChange={(e) => {
                          const nextCols = [...schemaDraft.columns];
                          nextCols[idx] = { ...col, type: e.target.value as BookColumnType };
                          setSchemaDraft({ ...schemaDraft, columns: nextCols });
                        }}
                        className="px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
                      >
                        <option value="text">អត្ថបទខ្លី</option>
                        <option value="textarea">អត្ថបទវែង</option>
                        <option value="date">កាលបរិច្ឆេទ</option>
                        <option value="number">លេខ</option>
                        <option value="select">ជម្រើស</option>
                      </select>
                      <button
                        type="button"
                        disabled={schemaDraft.columns.length <= 1}
                        onClick={() => {
                          const nextCols = schemaDraft.columns.filter((_, i) => i !== idx);
                          setSchemaDraft({ ...schemaDraft, columns: nextCols });
                        }}
                        aria-label="ដកជួរឈរ"
                        className="p-1.5 text-slate-400 hover:text-red-700 disabled:opacity-30 cursor-pointer"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  ))}
                </div>
              </div>

              <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={syncHeadersFlag}
                  onChange={(e) => setSyncHeadersFlag(e.target.checked)}
                  className="mt-0.5 rounded border-slate-300"
                />
                <span>
                  ធ្វើបច្ចុប្បន្នភាពក្បាលតារាងជួរទី ១ (Row 1) នៅក្នុង Google Sheet Tab «
                  <span className="font-mono">{schemaDraft.sheetName}</span>» ផងដែរ (នឹងសុំការបញ្ជាក់មុនពេលកែ)
                </span>
              </label>

              <div className="pt-4 border-t border-slate-200 flex items-center justify-end gap-3">
                <button
                  type="button"
                  onClick={() => setIsSchemaModalOpen(false)}
                  className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                >
                  បោះបង់
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 text-sm font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg cursor-pointer"
                >
                  រក្សាទុករចនាសម្ព័ន្ធ
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
