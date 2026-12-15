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
} from 'lucide-react';
import {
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
import { AppendixWorkspace } from './AppendixWorkspace';
import { TeacherBook1ScheduleSheet } from './TeacherBook1ScheduleSheet';
import { OfficialAppendixTableSheet } from './OfficialAppendixTableSheet';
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

  const teacher1PathwayTool = useMemo(
    () => (teacherBook1 ? findAppendixToolByCode(teacherBook1.id, 'ឧបសម្ព័ន្ធ ១.២') || null : null),
    [teacherBook1]
  );

  const activeBook = useMemo(() => {
    if (pillar === 'principal') {
      return principalBooks.find((b) => b.id === selectedPrincipalBookId) || principalBooks[0] || null;
    }
    if (selectedTeacherSelection === 'student-books') return null;
    return teacherBooks.find((b) => b.id === selectedTeacherSelection) || teacherBooks[0] || null;
  }, [pillar, principalBooks, selectedPrincipalBookId, teacherBooks, selectedTeacherSelection]);

  const principalTotalTools = useMemo(
    () => principalBooks.reduce((sum, b) => sum + getAppendixToolsForBook(b.id).length, 0),
    [principalBooks]
  );

  const teacherTotalTools = useMemo(
    () => teacherBooks.reduce((sum, b) => sum + getAppendixToolsForBook(b.id).length, 0) + 4,
    [teacherBooks]
  );

  const handleSelectAppendix = (bookId: string, appendixId: string) => {
    setActiveAppendixByBook((prev) => ({ ...prev, [bookId]: appendixId }));
  };

  const tabExistsFor = (sheetName?: string) =>
    Boolean(sheetName && availableTabs.some((t) => t.title === sheetName));

  return (
    <div className="space-y-5">
      {/* ==================== 2 MAIN FUNCTIONAL PILLARS (គណៈគ្រប់គ្រង | គ្រូបង្រៀន) ==================== */}
      <div className="no-print bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="min-w-0">
            <p className="text-xs text-slate-500">
              ទម្រង់តារាងផ្លូវការ MoEYS ២០២៦ · បំពេញផ្ទាល់លើតារាង · នាំចេញ Excel / PDF A4 · រក្សាទុក Google Sheet
            </p>
            <h2 className="text-lg sm:text-xl font-bold text-slate-950 mt-0.5 tracking-tight">
              {pillar === 'principal'
                ? '១. គណៈគ្រប់គ្រង — តារាងឧបសម្ព័ន្ធសៀវភៅនាយក (ន-០១ – ន-០៦)'
                : '២. គ្រូបង្រៀន — សៀវភៅសិស្ស និងតារាងឧបសម្ព័ន្ធគ្រូ (គ-០១ – គ-០៦)'}
            </h2>
          </div>

          {/* 2-Pillar Primary Switcher */}
          <div className="inline-flex items-center p-1 bg-slate-100 rounded-xl self-start shrink-0">
            {isManager && (
              <button
                type="button"
                onClick={() => setPillar('principal')}
                className={`px-4 py-2 text-xs sm:text-sm font-semibold rounded-lg transition-all inline-flex items-center gap-2 whitespace-nowrap shrink-0 cursor-pointer ${
                  pillar === 'principal'
                    ? 'bg-blue-950 text-white shadow-xs'
                    : 'text-slate-600 hover:text-slate-950'
                }`}
              >
                <Briefcase className="w-4 h-4 shrink-0" />
                <span>គណៈគ្រប់គ្រង</span>
                <span
                  className={`font-mono tabular-nums text-[11px] ${
                    pillar === 'principal' ? 'text-blue-200' : 'text-slate-400'
                  }`}
                >
                  ({principalTotalTools})
                </span>
              </button>
            )}
            <button
              type="button"
              onClick={() => setPillar('teacher')}
              className={`px-4 py-2 text-xs sm:text-sm font-semibold rounded-lg transition-all inline-flex items-center gap-2 whitespace-nowrap shrink-0 cursor-pointer ${
                pillar === 'teacher'
                  ? 'bg-blue-950 text-white shadow-xs'
                  : 'text-slate-600 hover:text-slate-950'
              }`}
            >
              <BookOpen className="w-4 h-4 shrink-0" />
              <span>គ្រូបង្រៀន & សៀវភៅសិស្ស</span>
              <span
                className={`font-mono tabular-nums text-[11px] ${
                  pillar === 'teacher' ? 'text-blue-200' : 'text-slate-400'
                }`}
              >
                ({teacherTotalTools})
              </span>
            </button>
          </div>
        </div>

        {/* Clean Single-Row Book Selector Strip */}
        <div className="pt-3 border-t border-slate-100 flex flex-wrap items-center gap-2">
          {pillar === 'principal' ? (
            principalBooks.map((book) => {
              const isSelected = activeBook?.id === book.id;
              const toolCount = getAppendixToolsForBook(book.id).length;
              return (
                <button
                  key={book.id}
                  type="button"
                  onClick={() => setSelectedPrincipalBookId(book.id)}
                  className={`px-3 py-2 rounded-xl border text-left transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    isSelected
                      ? 'bg-blue-700 text-white border-blue-700'
                      : 'bg-slate-50 text-slate-800 border-slate-200 hover:bg-white hover:border-slate-300'
                  }`}
                >
                  <span className="font-mono font-bold text-xs">{book.code}</span>
                  <span
                    className={`ml-1.5 text-xs ${
                      isSelected ? 'text-blue-100' : 'text-slate-500'
                    }`}
                  >
                    · {toolCount} តារាង
                  </span>
                </button>
              );
            })
          ) : (
            <>
              <button
                type="button"
                onClick={() => setSelectedTeacherSelection('student-books')}
                className={`px-3.5 py-2 rounded-xl border text-left transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer ${
                  selectedTeacherSelection === 'student-books'
                    ? 'bg-emerald-700 text-white border-emerald-700'
                    : 'bg-emerald-50/70 text-emerald-950 border-emerald-200 hover:bg-emerald-50'
                }`}
              >
                <GraduationCap className="w-4 h-4 shrink-0" />
                <span className="text-xs font-bold">សៀវភៅសិស្ស</span>
                <span
                  className={`text-xs font-mono tabular-nums ${
                    selectedTeacherSelection === 'student-books'
                      ? 'text-emerald-100'
                      : 'text-emerald-700'
                  }`}
                >
                  · 4 តារាង
                </span>
              </button>

              {teacherBooks.map((book) => {
                const isSelected = selectedTeacherSelection === book.id;
                const toolCount = getAppendixToolsForBook(book.id).length;
                return (
                  <button
                    key={book.id}
                    type="button"
                    onClick={() => setSelectedTeacherSelection(book.id)}
                    className={`px-3 py-2 rounded-xl border text-left transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                      isSelected
                        ? 'bg-blue-700 text-white border-blue-700'
                        : 'bg-slate-50 text-slate-800 border-slate-200 hover:bg-white hover:border-slate-300'
                    }`}
                  >
                    <span className="font-mono font-bold text-xs">{book.code}</span>
                    <span
                      className={`ml-1.5 text-xs ${
                        isSelected ? 'text-blue-100' : 'text-slate-500'
                      }`}
                    >
                      · {toolCount} តារាង
                    </span>
                  </button>
                );
              })}
            </>
          )}
        </div>

        {/* Active Book Context Line (when a governance book is selected) */}
        {activeBook && (
          <div className="pt-2.5 border-t border-slate-100 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
            <div className="min-w-0">
              <p className="text-xs text-slate-500">
                <span className="font-mono font-bold text-blue-900">{activeBook.code}</span>
                <span className="mx-1.5" aria-hidden="true">·</span>
                <span>{activeBook.sheetName}</span>
                <span className="mx-1.5" aria-hidden="true">·</span>
                <span className="font-mono tabular-nums">
                  {(bookEntriesMap[activeBook.id] || []).length} កំណត់ត្រាក្នុង Sheet
                </span>
              </p>
              <h3 className="text-sm font-bold text-slate-900 truncate mt-0.5">
                {activeBook.titleKm}
              </h3>
            </div>

            <div className="flex items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={() => onOpenBookSection(activeBook.role, activeBook.id, 'part2')}
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Table2 className="w-3.5 h-3.5" />
                <span>បញ្ជីទិន្នន័យសៀវភៅ</span>
              </button>
              <button
                type="button"
                onClick={() => onOpenBookSection(activeBook.role, activeBook.id, 'part3')}
                className="px-3 py-1.5 text-xs font-medium text-blue-900 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <FileBarChart2 className="w-3.5 h-3.5" />
                <span>របាយការណ៍ផ្នែកទី៣</span>
              </button>
            </div>
          </div>
        )}
      </div>

      {/* ==================== WORKSPACE A: សៀវភៅសិស្ស (4 Official Student Tables) ==================== */}
      {pillar === 'teacher' && selectedTeacherSelection === 'student-books' && (
        <div className="space-y-4">
          <div className="no-print bg-slate-50 border border-slate-200 rounded-xl p-3.5">
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
              {(
                [
                  {
                    id: 'student-plan-1-1' as const,
                    code: 'ឧបសម្ព័ន្ធ ១.១',
                    title: 'ផែនការសិក្សារបស់សិស្ស (ទី៧ & ទី៨–១២)',
                    icon: Target,
                  },
                  {
                    id: 'student-schedule-1-1' as const,
                    code: 'គ-០១ · ១.១',
                    title: 'កាលវិភាគរៀនពេញមួយថ្ងៃ',
                    icon: Calendar,
                  },
                  {
                    id: 'student-pathway-1-2' as const,
                    code: 'គ-០១ · ១.២',
                    title: 'តារាងជ្រើសរើសគន្លងអប់រំសិស្ស',
                    icon: Compass,
                  },
                  {
                    id: 'student-handbook' as const,
                    code: 'សៀវភៅសិស្ស',
                    title: 'តារាងតាមដានវត្តមាន EdTech & បំណិនជីវិត',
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
                        {item.code}
                      </span>
                      <Icon
                        className={`w-3.5 h-3.5 shrink-0 ${
                          isSelected ? 'text-blue-200' : 'text-slate-400'
                        }`}
                      />
                    </div>
                    <p className="mt-1 text-xs sm:text-sm font-semibold leading-snug">
                      {item.title}
                    </p>
                  </button>
                );
              })}
            </div>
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

          {studentBookTab === 'student-pathway-1-2' && teacherBook1 && teacher1PathwayTool && (
            <OfficialAppendixTableSheet
              book={teacherBook1}
              tool={teacher1PathwayTool}
              students={students}
              schoolTitle={schoolTitle}
              schoolProfile={schoolProfile}
              tabExists={tabExistsFor(teacherBook1.sheetName)}
              onAddEntry={onAddEntry}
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
