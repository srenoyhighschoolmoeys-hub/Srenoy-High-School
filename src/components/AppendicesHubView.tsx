import React, { useEffect, useMemo, useState } from 'react';
import {
  Briefcase,
  BookOpen,
  GraduationCap,
  Table2,
  FileBarChart2,
  Target,
  Calendar,
  Compass,
  ClipboardCheck,
  ChevronRight,
  FileSpreadsheet,
} from 'lucide-react';
import {
  BookEntryRow,
  GovernanceBookConfig,
  GovernanceRole,
  SchoolProfile,
  SheetTabInfo,
  StudentRecord,
} from '../types/governance';
import { getAppendixToolsForBook } from '../data/appendixDefinitions';
import { AppendixWorkspace } from './AppendixWorkspace';
import { TeacherBook1ScheduleSheet } from './TeacherBook1ScheduleSheet';
import { TeacherBook1TablesSheet } from './TeacherBook1TablesSheet';
import { StudentHandbookSheet } from './StudentHandbookSheet';

export type TwoPillarMode = 'principal' | 'teacher';

type StudentBookSubTab =
  | 'student-plan-1-1'
  | 'student-schedule-1-1'
  | 'student-pathway-1-2'
  | 'student-handbook';

interface AppendicesHubViewProps {
  books: GovernanceBookConfig[];
  isManager: boolean;
  bookEntriesMap: Record<string, BookEntryRow[]>;
  availableTabs: SheetTabInfo[];
  students: StudentRecord[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  initialPillar?: TwoPillarMode;
  initialPillarNonce?: number;
  onAddEntry: (book: GovernanceBookConfig, values: Record<string, string>) => void;
  onOpenBookSection: (role: GovernanceRole, bookId: string, section: 'part2' | 'part3') => void;
  renderStudentPlanSheet?: () => React.ReactNode;
}

const BOOK_TILE_COLORS = [
  'bg-emerald-500',
  'bg-blue-600',
  'bg-indigo-500',
  'bg-violet-500',
  'bg-cyan-500',
  'bg-amber-500',
];

export const AppendicesHubView: React.FC<AppendicesHubViewProps> = ({
  books,
  isManager,
  bookEntriesMap,
  availableTabs,
  students,
  schoolTitle,
  schoolProfile,
  initialPillar,
  initialPillarNonce,
  onAddEntry,
  onOpenBookSection,
  renderStudentPlanSheet,
}) => {
  const defaultPillar: TwoPillarMode =
    initialPillar === 'principal' && isManager
      ? 'principal'
      : initialPillar === 'teacher'
      ? 'teacher'
      : isManager
      ? 'principal'
      : 'teacher';

  const [pillar, setPillar] = useState<TwoPillarMode>(defaultPillar);
  const [selectedPrincipalBookId, setSelectedPrincipalBookId] = useState<string>('principal-1');
  const [selectedTeacherSelection, setSelectedTeacherSelection] = useState<string>('student-books');
  const [studentBookTab, setStudentBookTab] = useState<StudentBookSubTab>('student-plan-1-1');
  const [activeAppendixByBook, setActiveAppendixByBook] = useState<Record<string, string>>({});

  useEffect(() => {
    if (!initialPillar) return;
    if (initialPillar === 'principal' && !isManager) {
      setPillar('teacher');
      return;
    }
    setPillar(initialPillar);
  }, [initialPillar, initialPillarNonce, isManager]);

  const principalBooks = useMemo(
    () => books.filter((b) => b.role === 'principal').sort((a, b) => a.order - b.order),
    [books]
  );

  const teacherBooks = useMemo(
    () => books.filter((b) => b.role === 'teacher').sort((a, b) => a.order - b.order),
    [books]
  );

  const teacherBook1 = useMemo(
    () => teacherBooks.find((b) => b.id === 'teacher-1') || teacherBooks[0],
    [teacherBooks]
  );

  const activeBook = useMemo(() => {
    if (pillar === 'principal') {
      return principalBooks.find((b) => b.id === selectedPrincipalBookId) || principalBooks[0] || null;
    }
    if (selectedTeacherSelection === 'student-books') return null;
    return teacherBooks.find((b) => b.id === selectedTeacherSelection) || teacherBooks[0] || null;
  }, [pillar, principalBooks, selectedPrincipalBookId, teacherBooks, selectedTeacherSelection]);

  const handleSelectAppendix = (bookId: string, appendixId: string) => {
    setActiveAppendixByBook((prev) => ({ ...prev, [bookId]: appendixId }));
  };

  const tabExistsFor = (sheetName?: string) =>
    Boolean(sheetName && availableTabs.some((t) => t.title === sheetName));

  return (
    <div className="space-y-5">
      {/* ==================== CLEAN TOP HEADER CARD (Matching Screenshot Style) ==================== */}
      <div className="no-print bg-white border border-slate-200/80 rounded-2xl p-5 flex flex-col lg:flex-row lg:items-center justify-between gap-4 shadow-2xs">
        <div className="flex items-center gap-4 min-w-0">
          <div
            className={`w-12 h-12 rounded-xl text-white flex items-center justify-center shrink-0 shadow-xs ${
              pillar === 'principal' ? 'bg-blue-600' : 'bg-emerald-500'
            }`}
          >
            {pillar === 'principal' ? (
              <Briefcase className="w-6 h-6" />
            ) : (
              <BookOpen className="w-6 h-6" />
            )}
          </div>
          <div className="min-w-0">
            <h2 className="text-lg sm:text-xl font-bold text-slate-900 tracking-tight truncate">
              {pillar === 'principal'
                ? 'គណៈគ្រប់គ្រង — តារាងឧបសម្ព័ន្ធសៀវភៅនាយក'
                : 'គ្រូបង្រៀន — សៀវភៅសិស្ស និងតារាងឧបសម្ព័ន្ធគ្រូ'}
            </h2>
            <p className="text-xs sm:text-sm text-slate-500 mt-0.5 truncate">
              បំពេញផ្ទាល់លើតារាងផ្លូវការ MoEYS ២០២៦ · ទាញសិស្សស្វ័យប្រវត្តិ · នាំចេញ Excel & PDF A4
            </p>
          </div>
        </div>

        {/* Clean 2-Pillar Segmented Switcher */}
        <div className="inline-flex items-center p-1 bg-slate-100 rounded-xl self-start shrink-0">
          {isManager && (
            <button
              type="button"
              onClick={() => setPillar('principal')}
              className={`px-4 py-2 text-xs sm:text-sm font-semibold rounded-lg transition-all inline-flex items-center gap-2 whitespace-nowrap shrink-0 cursor-pointer ${
                pillar === 'principal'
                  ? 'bg-white text-blue-700 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Briefcase className="w-4 h-4 shrink-0" />
              <span>គណៈគ្រប់គ្រង</span>
            </button>
          )}
          <button
            type="button"
            onClick={() => setPillar('teacher')}
            className={`px-4 py-2 text-xs sm:text-sm font-semibold rounded-lg transition-all inline-flex items-center gap-2 whitespace-nowrap shrink-0 cursor-pointer ${
              pillar === 'teacher'
                ? 'bg-white text-emerald-700 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <BookOpen className="w-4 h-4 shrink-0" />
            <span>គ្រូបង្រៀន & សៀវភៅសិស្ស</span>
          </button>
        </div>
      </div>

      {/* ==================== CLEAN 3-COLUMN HORIZONTAL ACTION CARDS ==================== */}
      <div className="no-print grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-3.5">
        {pillar === 'principal' ? (
          principalBooks.map((book, idx) => {
            const isSelected = activeBook?.id === book.id;
            const toolCount = getAppendixToolsForBook(book.id).length;
            const tileBg = BOOK_TILE_COLORS[idx % BOOK_TILE_COLORS.length];
            return (
              <button
                key={book.id}
                type="button"
                onClick={() => setSelectedPrincipalBookId(book.id)}
                className={`group text-left bg-white rounded-2xl p-4 border transition-all flex items-center justify-between gap-3.5 cursor-pointer ${
                  isSelected
                    ? 'border-blue-400 ring-2 ring-blue-100 shadow-xs'
                    : 'border-slate-200/80 hover:border-slate-300 hover:shadow-xs'
                }`}
              >
                <div className="flex items-center gap-3.5 min-w-0">
                  <div
                    className={`w-11 h-11 rounded-xl ${tileBg} text-white flex items-center justify-center shrink-0 font-mono text-xs font-bold shadow-xs`}
                  >
                    {book.code}
                  </div>
                  <div className="min-w-0">
                    <p className="text-sm font-bold text-slate-900 truncate">{book.titleKm}</p>
                    <p className="text-xs text-slate-500 mt-0.5 truncate">
                      {toolCount} តារាងផ្លូវការ · {(bookEntriesMap[book.id] || []).length} កំណត់ត្រា
                    </p>
                  </div>
                </div>
                <ChevronRight
                  className={`w-4 h-4 shrink-0 transition-transform ${
                    isSelected ? 'text-blue-600 translate-x-0.5' : 'text-slate-400 group-hover:translate-x-0.5'
                  }`}
                />
              </button>
            );
          })
        ) : (
          <>
            {/* Student Books Card */}
            <button
              type="button"
              onClick={() => setSelectedTeacherSelection('student-books')}
              className={`group text-left bg-white rounded-2xl p-4 border transition-all flex items-center justify-between gap-3.5 cursor-pointer ${
                selectedTeacherSelection === 'student-books'
                  ? 'border-emerald-400 ring-2 ring-emerald-100 shadow-xs'
                  : 'border-slate-200/80 hover:border-slate-300 hover:shadow-xs'
              }`}
            >
              <div className="flex items-center gap-3.5 min-w-0">
                <div className="w-11 h-11 rounded-xl bg-emerald-500 text-white flex items-center justify-center shrink-0 shadow-xs">
                  <GraduationCap className="w-5 h-5" />
                </div>
                <div className="min-w-0">
                  <p className="text-sm font-bold text-slate-900 truncate">សៀវភៅសិស្ស (៤ តារាង)</p>
                  <p className="text-xs text-slate-500 mt-0.5 truncate">
                    ផែនការសិស្ស ១.១ · កាលវិភាគ · គន្លងអប់រំ · តាមដាន
                  </p>
                </div>
              </div>
              <ChevronRight
                className={`w-4 h-4 shrink-0 transition-transform ${
                  selectedTeacherSelection === 'student-books'
                    ? 'text-emerald-600 translate-x-0.5'
                    : 'text-slate-400 group-hover:translate-x-0.5'
                }`}
              />
            </button>

            {teacherBooks.map((book, idx) => {
              const isSelected = selectedTeacherSelection === book.id;
              const toolCount = getAppendixToolsForBook(book.id).length;
              const tileBg = BOOK_TILE_COLORS[(idx + 1) % BOOK_TILE_COLORS.length];
              return (
                <button
                  key={book.id}
                  type="button"
                  onClick={() => setSelectedTeacherSelection(book.id)}
                  className={`group text-left bg-white rounded-2xl p-4 border transition-all flex items-center justify-between gap-3.5 cursor-pointer ${
                    isSelected
                      ? 'border-blue-400 ring-2 ring-blue-100 shadow-xs'
                      : 'border-slate-200/80 hover:border-slate-300 hover:shadow-xs'
                  }`}
                >
                  <div className="flex items-center gap-3.5 min-w-0">
                    <div
                      className={`w-11 h-11 rounded-xl ${tileBg} text-white flex items-center justify-center shrink-0 font-mono text-xs font-bold shadow-xs`}
                    >
                      {book.code}
                    </div>
                    <div className="min-w-0">
                      <p className="text-sm font-bold text-slate-900 truncate">{book.titleKm}</p>
                      <p className="text-xs text-slate-500 mt-0.5 truncate">
                        {toolCount} តារាងផ្លូវការ · {(bookEntriesMap[book.id] || []).length} កំណត់ត្រា
                      </p>
                    </div>
                  </div>
                  <ChevronRight
                    className={`w-4 h-4 shrink-0 transition-transform ${
                      isSelected ? 'text-blue-600 translate-x-0.5' : 'text-slate-400 group-hover:translate-x-0.5'
                    }`}
                  />
                </button>
              );
            })}
          </>
        )}
      </div>

      {/* Active Book Quick Jump Bar */}
      {activeBook && (
        <div className="no-print bg-white border border-slate-200/80 rounded-2xl px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
          <div className="flex items-center gap-2.5 min-w-0 text-xs sm:text-sm">
            <FileSpreadsheet className="w-4 h-4 text-blue-600 shrink-0" />
            <span className="font-mono font-bold text-blue-700 shrink-0">{activeBook.code}</span>
            <span className="text-slate-300" aria-hidden="true">·</span>
            <span className="font-semibold text-slate-900 truncate">{activeBook.titleKm}</span>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => onOpenBookSection(activeBook.role, activeBook.id, 'part2')}
              className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-50 border border-slate-200 hover:bg-slate-100 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
            >
              <Table2 className="w-3.5 h-3.5" />
              <span>បញ្ជីទិន្នន័យសៀវភៅ</span>
            </button>
            <button
              type="button"
              onClick={() => onOpenBookSection(activeBook.role, activeBook.id, 'part3')}
              className="px-3 py-1.5 text-xs font-medium text-blue-700 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
            >
              <FileBarChart2 className="w-3.5 h-3.5" />
              <span>របាយការណ៍ផ្នែកទី៣</span>
            </button>
          </div>
        </div>
      )}

      {/* ==================== WORKSPACE A: សៀវភៅសិស្ស (4 Official Student Tables) ==================== */}
      {pillar === 'teacher' && selectedTeacherSelection === 'student-books' && (
        <div className="space-y-4">
          <div className="no-print grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            {(
              [
                {
                  id: 'student-plan-1-1' as const,
                  code: 'ឧបសម្ព័ន្ធ ១.១',
                  title: 'ផែនការសិក្សារបស់សិស្ស (ទី៧ & ទី៨–១២)',
                  tile: 'bg-blue-600',
                  icon: Target,
                },
                {
                  id: 'student-schedule-1-1' as const,
                  code: 'គ-០១ · ១.១',
                  title: 'កាលវិភាគរៀនពេញមួយថ្ងៃ',
                  tile: 'bg-emerald-500',
                  icon: Calendar,
                },
                {
                  id: 'student-pathway-1-2' as const,
                  code: 'គ-០១ · ១.២',
                  title: 'តារាងជ្រើសរើសគន្លងអប់រំសិស្ស',
                  tile: 'bg-indigo-500',
                  icon: Compass,
                },
                {
                  id: 'student-handbook' as const,
                  code: 'សៀវភៅសិស្ស',
                  title: 'តារាងតាមដានវត្តមាន EdTech & បំណិនជីវិត',
                  tile: 'bg-cyan-500',
                  icon: ClipboardCheck,
                },
              ] as const
            ).map((item) => {
              const Icon = item.icon;
              const isSelected = studentBookTab === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => setStudentBookTab(item.id)}
                  className={`text-left bg-white p-3.5 rounded-2xl border transition-all flex items-center gap-3 cursor-pointer ${
                    isSelected
                      ? 'border-emerald-400 ring-2 ring-emerald-100 shadow-xs'
                      : 'border-slate-200/80 hover:border-slate-300'
                  }`}
                >
                  <div
                    className={`w-9 h-9 rounded-xl ${item.tile} text-white flex items-center justify-center shrink-0`}
                  >
                    <Icon className="w-4 h-4" />
                  </div>
                  <div className="min-w-0">
                    <p className="text-[11px] font-mono font-semibold text-slate-500">{item.code}</p>
                    <p className="text-xs sm:text-sm font-bold text-slate-900 leading-snug line-clamp-2">
                      {item.title}
                    </p>
                  </div>
                </button>
              );
            })}
          </div>

          {studentBookTab === 'student-plan-1-1' && renderStudentPlanSheet && (
            <div>{renderStudentPlanSheet()}</div>
          )}

          {studentBookTab === 'student-schedule-1-1' && teacherBook1 && (
            <TeacherBook1ScheduleSheet
              book={teacherBook1}
              students={students}
              schoolTitle={schoolTitle}
              schoolProfile={schoolProfile}
              tabExists={tabExistsFor(teacherBook1.sheetName)}
              onSaveToSheet={onAddEntry}
            />
          )}

          {studentBookTab === 'student-pathway-1-2' && teacherBook1 && (
            <TeacherBook1TablesSheet
              variant="t1-app-1-2"
              book={teacherBook1}
              students={students}
              entries={bookEntriesMap[teacherBook1.id] || []}
              schoolTitle={schoolTitle}
              schoolProfile={schoolProfile}
              tabExists={tabExistsFor(teacherBook1.sheetName)}
              onSaveToSheet={onAddEntry}
            />
          )}

          {studentBookTab === 'student-handbook' && (
            <StudentHandbookSheet
              students={students}
              schoolTitle={schoolTitle}
              schoolProfile={schoolProfile}
            />
          )}
        </div>
      )}

      {/* ==================== WORKSPACE B: ACTIVE GOVERNANCE BOOK APPENDICES ==================== */}
      {activeBook && (
        <AppendixWorkspace
          book={activeBook}
          entries={bookEntriesMap[activeBook.id] || []}
          students={students}
          schoolTitle={schoolTitle}
          schoolProfile={schoolProfile}
          tabExists={tabExistsFor(activeBook.sheetName)}
          selectedAppendixId={activeAppendixByBook[activeBook.id] || null}
          onSelectAppendix={(id) => handleSelectAppendix(activeBook.id, id)}
          onAddEntry={onAddEntry}
          onOpenPart3={() => onOpenBookSection(activeBook.role, activeBook.id, 'part3')}
          renderStudentPlanSheet={renderStudentPlanSheet}
        />
      )}
    </div>
  );
};
