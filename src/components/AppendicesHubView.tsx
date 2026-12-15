import React, { useMemo, useState } from 'react';
import {
  Search,
  ArrowLeft,
  ArrowRight,
  Calendar,
  Calculator,
  FileText,
  ListChecks,
  BarChart3,
  FileBarChart2,
  BookOpen,
  Table2,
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
  AppendixToolKind,
  getAppendixToolsForBook,
} from '../data/appendixDefinitions';
import { AppendixWorkspace } from './AppendixWorkspace';

interface AppendicesHubViewProps {
  books: GovernanceBookConfig[];
  isManager: boolean;
  bookEntriesMap: Record<string, BookEntryRow[]>;
  availableTabs: SheetTabInfo[];
  students: StudentRecord[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  onAddEntry: (book: GovernanceBookConfig, values: Record<string, string>) => void;
  onOpenBookSection: (role: GovernanceRole, bookId: string, section: 'part2' | 'part3') => void;
}

function getKindMeta(kind: AppendixToolKind): {
  label: string;
  icon: React.ComponentType<{ className?: string }>;
} {
  switch (kind) {
    case 'schedule-matrix':
      return { label: 'តារាងកាលវិភាគ ៦×៧', icon: Calendar };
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

export const AppendicesHubView: React.FC<AppendicesHubViewProps> = ({
  books,
  isManager,
  bookEntriesMap,
  availableTabs,
  students,
  schoolTitle,
  schoolProfile,
  onAddEntry,
  onOpenBookSection,
}) => {
  const [roleScope, setRoleScope] = useState<'all' | 'principal' | 'teacher'>(
    isManager ? 'all' : 'teacher'
  );
  const [selectedBookFilter, setSelectedBookFilter] = useState<string>('all');
  const [searchQuery, setSearchQuery] = useState('');

  // Focused live tool state
  const [activeBookId, setActiveBookId] = useState<string | null>(null);
  const [activeAppendixId, setActiveAppendixId] = useState<string | null>(null);

  const allowedBooks = useMemo(() => {
    return books
      .filter((b) => isManager || b.role === 'teacher')
      .sort((a, b) => {
        if (a.role !== b.role) return a.role === 'principal' ? -1 : 1;
        return a.order - b.order;
      });
  }, [books, isManager]);

  const roleFilteredBooks = useMemo(() => {
    return allowedBooks.filter((b) => roleScope === 'all' || b.role === roleScope);
  }, [allowedBooks, roleScope]);

  const directoryGroups = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return roleFilteredBooks
      .filter((b) => selectedBookFilter === 'all' || b.id === selectedBookFilter)
      .map((book) => {
        const allTools = getAppendixToolsForBook(book.id);
        const filteredTools = q
          ? allTools.filter(
              (t) =>
                t.code.toLowerCase().includes(q) ||
                t.titleKm.toLowerCase().includes(q) ||
                t.subtitleKm.toLowerCase().includes(q) ||
                book.titleKm.toLowerCase().includes(q) ||
                book.code.toLowerCase().includes(q)
            )
          : allTools;
        return { book, tools: filteredTools };
      })
      .filter((g) => g.tools.length > 0);
  }, [roleFilteredBooks, selectedBookFilter, searchQuery]);

  const totalToolsCount = useMemo(
    () => allowedBooks.reduce((sum, b) => sum + getAppendixToolsForBook(b.id).length, 0),
    [allowedBooks]
  );

  const visibleToolsCount = useMemo(
    () => directoryGroups.reduce((sum, g) => sum + g.tools.length, 0),
    [directoryGroups]
  );

  const activeBook = useMemo(
    () => (activeBookId ? allowedBooks.find((b) => b.id === activeBookId) || null : null),
    [allowedBooks, activeBookId]
  );

  // ==================== FOCUSED APPENDIX WORKSPACE ====================
  if (activeBook) {
    const tabExists = availableTabs.some((t) => t.title === activeBook.sheetName);
    const entries = bookEntriesMap[activeBook.id] || [];

    return (
      <div className="space-y-5">
        {/* Top Back & Book Context Bar */}
        <div className="no-print bg-white border border-slate-200 rounded-xl p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => {
                setActiveBookId(null);
                setActiveAppendixId(null);
              }}
              className="px-3 py-2 text-xs font-semibold text-slate-700 bg-slate-50 border border-slate-300 hover:bg-slate-100 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <ArrowLeft className="w-3.5 h-3.5" />
              <span>បញ្ជីឧបសម្ព័ន្ធទាំងអស់</span>
            </button>
            <div className="min-w-0">
              <p className="text-xs font-mono text-blue-900 font-semibold">
                {activeBook.code} · {activeBook.sheetName} · {entries.length} កំណត់ត្រា
              </p>
              <h2 className="text-sm font-bold text-slate-900 truncate">{activeBook.titleKm}</h2>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => onOpenBookSection(activeBook.role, activeBook.id, 'part2')}
              className="px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Table2 className="w-3.5 h-3.5" />
              <span>មើលតារាងទិន្នន័យសៀវភៅ</span>
            </button>
            <button
              type="button"
              onClick={() => onOpenBookSection(activeBook.role, activeBook.id, 'part3')}
              className="px-3 py-2 text-xs font-medium text-blue-900 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <FileBarChart2 className="w-3.5 h-3.5" />
              <span>របាយការណ៍ផ្នែកទី៣</span>
            </button>
          </div>
        </div>

        <AppendixWorkspace
          book={activeBook}
          entries={entries}
          students={students}
          schoolTitle={schoolTitle}
          schoolProfile={schoolProfile}
          tabExists={tabExists}
          selectedAppendixId={activeAppendixId}
          onSelectAppendix={(id) => setActiveAppendixId(id)}
          onAddEntry={onAddEntry}
          onOpenPart3={() => onOpenBookSection(activeBook.role, activeBook.id, 'part3')}
        />
      </div>
    );
  }

  // ==================== FULL APPENDICES DIRECTORY ====================
  return (
    <div className="space-y-6">
      {/* Header & Filter Bar */}
      <div className="surface-card rounded-2xl p-6 space-y-5">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div>
            <p className="text-xs font-semibold text-blue-700">
              ក្រសួងអប់រំ យុវជន និងកីឡា ២០២៦ · {allowedBooks.length} សៀវភៅ ·{' '}
              <span className="font-mono tabular-nums">{totalToolsCount}</span> មុខងារឧបសម្ព័ន្ធ
            </p>
            <h2 className="text-xl font-bold text-slate-950 mt-1 tracking-tight">
              មជ្ឈមណ្ឌលមុខងារឧបសម្ព័ន្ធ និងតារាងផ្លូវការនីមួយៗ
            </h2>
            <p className="text-sm text-slate-600 mt-1">
              ចុចលើឧបសម្ព័ន្ធណាមួយខាងក្រោមដើម្បីបំពេញទម្រង់ គណនាពិន្ទុ/និទ្ទេស នាំចេញ/នាំចូល Excel ឬ PDF និងរក្សាទុកចូល Google Sheet។
            </p>
          </div>

          {isManager && (
            <div className="inline-flex items-center p-1 bg-slate-200/70 rounded-xl self-start shrink-0">
              {(
                [
                  { id: 'all' as const, label: 'ទាំង ១២ សៀវភៅ' },
                  { id: 'principal' as const, label: 'សៀវភៅនាយក (៦)' },
                  { id: 'teacher' as const, label: 'សៀវភៅគ្រូ (៦)' },
                ] as const
              ).map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => {
                    setRoleScope(opt.id);
                    setSelectedBookFilter('all');
                  }}
                  className={`px-3.5 py-1.5 text-xs font-semibold rounded-lg transition-all whitespace-nowrap cursor-pointer ${
                    roleScope === opt.id
                      ? 'bg-white text-slate-950 shadow-xs'
                      : 'text-slate-600 hover:text-slate-950'
                  }`}
                >
                  {opt.label}
                </button>
              ))}
            </div>
          )}
        </div>

        {/* Search + Book Filter */}
        <div className="grid grid-cols-1 md:grid-cols-12 gap-3 pt-3 border-t border-slate-100">
          <div className="md:col-span-7 relative">
            <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="ស្វែងរកឧបសម្ព័ន្ធ (ឧ. ឧបសម្ព័ន្ធ ១.១, កិច្ចព្រមព្រៀង, គគថ, តេស្ត, STEAM, បំប៉ន)..."
              className="w-full pl-10 pr-3.5 py-2.5 text-sm border border-slate-200 rounded-xl bg-slate-50/50 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-600/25 focus:border-blue-600 transition-colors"
            />
          </div>
          <div className="md:col-span-5">
            <select
              value={selectedBookFilter}
              onChange={(e) => setSelectedBookFilter(e.target.value)}
              className="w-full px-3.5 py-2.5 text-sm border border-slate-200 rounded-xl bg-slate-50/50 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-600/25 focus:border-blue-600 transition-colors"
            >
              <option value="all">គ្រប់សៀវភៅទាំងអស់ ({visibleToolsCount} មុខងារ)</option>
              {roleFilteredBooks.map((b) => (
                <option key={b.id} value={b.id}>
                  {b.code} · {b.titleKm}
                </option>
              ))}
            </select>
          </div>
        </div>
      </div>

      {/* Book-by-Book Appendix Feature Grids */}
      {directoryGroups.length === 0 ? (
        <div className="surface-card rounded-2xl p-10 text-center">
          <p className="text-sm font-medium text-slate-700">
            មិនមានឧបសម្ព័ន្ធត្រូវនឹងពាក្យស្វែងរក «{searchQuery}» ទេ។
          </p>
        </div>
      ) : (
        <div className="space-y-5">
          {directoryGroups.map(({ book, tools }) => {
            const count = (bookEntriesMap[book.id] || []).length;
            return (
              <section
                key={book.id}
                className="surface-card rounded-2xl overflow-hidden"
              >
                <div className="px-6 py-4 bg-slate-50/70 border-b border-slate-100 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                  <div className="min-w-0">
                    <p className="text-xs text-slate-500">
                      <span className="font-mono font-bold text-blue-700">{book.code}</span>
                      <span className="mx-2" aria-hidden="true">·</span>
                      <span>
                        {book.role === 'principal' ? 'សៀវភៅគណៈគ្រប់គ្រង / នាយក' : 'សៀវភៅគ្រូបង្រៀន'}
                      </span>
                      <span className="mx-2" aria-hidden="true">·</span>
                      <span className="font-mono tabular-nums text-slate-700">
                        {tools.length} មុខងារឧបសម្ព័ន្ធ
                      </span>
                      <span className="mx-2" aria-hidden="true">·</span>
                      <span className="font-mono tabular-nums text-slate-500">
                        {count} កំណត់ត្រា
                      </span>
                    </p>
                    <h3 className="text-base font-bold text-slate-950 mt-0.5">{book.titleKm}</h3>
                  </div>

                  <button
                    type="button"
                    onClick={() => onOpenBookSection(book.role, book.id, 'part2')}
                    className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 self-start sm:self-center cursor-pointer"
                  >
                    <BookOpen className="w-3.5 h-3.5 text-blue-900" />
                    <span>បើកសៀវភៅ</span>
                  </button>
                </div>

                <div className="p-4 grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-3">
                  {tools.map((tool) => {
                    const meta = getKindMeta(tool.kind);
                    const KindIcon = meta.icon;
                    return (
                      <button
                        key={tool.id}
                        type="button"
                        onClick={() => {
                          if (tool.kind === 'part3-redirect') {
                            onOpenBookSection(book.role, book.id, 'part3');
                            return;
                          }
                          setActiveBookId(book.id);
                          setActiveAppendixId(tool.id);
                        }}
                        className="text-left p-4 rounded-xl border border-slate-200 bg-white hover:border-blue-900 hover:bg-slate-50/70 transition-colors flex flex-col justify-between gap-3 cursor-pointer group"
                      >
                        <div>
                          <div className="flex items-center justify-between gap-2 text-xs">
                            <span className="font-mono font-bold text-blue-900">{tool.code}</span>
                            <span className="inline-flex items-center gap-1 text-slate-500">
                              <KindIcon className="w-3.5 h-3.5 shrink-0" />
                              <span className="truncate">{meta.label}</span>
                            </span>
                          </div>
                          <p className="text-sm font-bold text-slate-900 mt-1.5 leading-snug">
                            {tool.titleKm}
                          </p>
                          <p className="text-xs text-slate-600 mt-1 leading-relaxed line-clamp-2">
                            {tool.subtitleKm}
                          </p>
                        </div>

                        <div className="pt-2 border-t border-slate-100 flex items-center justify-between text-xs font-semibold text-blue-900">
                          <span>
                            {tool.kind === 'part3-redirect'
                              ? 'បើករបាយការណ៍ផ្នែកទី៣'
                              : 'បើកប្រើមុខងារ'}
                          </span>
                          <ArrowRight className="w-3.5 h-3.5 transition-transform group-hover:translate-x-0.5" />
                        </div>
                      </button>
                    );
                  })}
                </div>
              </section>
            );
          })}
        </div>
      )}
    </div>
  );
};
