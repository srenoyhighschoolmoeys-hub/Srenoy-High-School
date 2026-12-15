import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Search,
  BookOpen,
  Briefcase,
  Users,
  ArrowRight,
  X,
  RefreshCw,
  FolderSync,
  Building2,
  CornerDownLeft,
} from 'lucide-react';
import {
  ActiveView,
  GovernanceBookConfig,
  StudentRecord,
} from '../types/governance';

interface CommandItem {
  id: string;
  group: string;
  label: string;
  sublabel?: string;
  icon: React.ComponentType<{ className?: string }>;
  onSelect: () => void;
}

interface CommandPaletteModalProps {
  isOpen: boolean;
  onClose: () => void;
  navItems: Array<{
    id: ActiveView;
    label: string;
    icon: React.ComponentType<{ className?: string }>;
  }>;
  books: GovernanceBookConfig[];
  students: StudentRecord[];
  isManager: boolean;
  onNavigateView: (view: ActiveView) => void;
  onNavigateBook: (role: 'principal' | 'teacher', bookId: string) => void;
  onRefreshData: () => void;
  onSwitchSheet: () => void;
  onOpenSchoolProfile?: () => void;
}

export const CommandPaletteModal: React.FC<CommandPaletteModalProps> = ({
  isOpen,
  onClose,
  navItems,
  books,
  students,
  isManager,
  onNavigateView,
  onNavigateBook,
  onRefreshData,
  onSwitchSheet,
  onOpenSchoolProfile,
}) => {
  const [query, setQuery] = useState('');
  const [activeIndex, setActiveIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (isOpen) {
      setQuery('');
      setActiveIndex(0);
      setTimeout(() => inputRef.current?.focus(), 20);
    }
  }, [isOpen]);

  const allItems = useMemo<CommandItem[]>(() => {
    const list: CommandItem[] = [];

    // 1. Primary Views
    navItems.forEach((nav) => {
      list.push({
        id: `nav-${nav.id}`,
        group: 'មុខងារចម្បង',
        label: nav.label,
        sublabel: 'បើកទំព័រមុខងារ',
        icon: nav.icon,
        onSelect: () => {
          onNavigateView(nav.id);
          onClose();
        },
      });
    });

    // 2. 12 Governance Books
    books
      .filter((b) => isManager || b.role === 'teacher')
      .forEach((book) => {
        list.push({
          id: `book-${book.id}`,
          group: book.role === 'principal' ? 'សៀវភៅនាយក (ន-០១ – ន-០៦)' : 'សៀវភៅគ្រូបង្រៀន (គ-០១ – គ-០៦)',
          label: `${book.code} · ${book.titleKm}`,
          sublabel: `Tab: ${book.sheetName}`,
          icon: book.role === 'principal' ? Briefcase : BookOpen,
          onSelect: () => {
            onNavigateBook(book.role, book.id);
            onClose();
          },
        });
      });

    // 3. Quick System Actions
    list.push({
      id: 'act-refresh',
      group: 'សកម្មភាពរហ័ស',
      label: 'ធ្វើបច្ចុប្បន្នភាពទិន្នន័យពី Google Sheets',
      sublabel: 'ទាញយកទិន្នន័យថ្មីបំផុត',
      icon: RefreshCw,
      onSelect: () => {
        onRefreshData();
        onClose();
      },
    });
    list.push({
      id: 'act-switch-sheet',
      group: 'សកម្មភាពរហ័ស',
      label: 'ប្ដូរ ឬភ្ជាប់ឯកសារ Google Sheet ផ្សេង',
      sublabel: 'បើកផ្ទាំងភ្ជាប់ឯកសារ',
      icon: FolderSync,
      onSelect: () => {
        onSwitchSheet();
        onClose();
      },
    });
    if (isManager && onOpenSchoolProfile) {
      list.push({
        id: 'act-school-profile',
        group: 'សកម្មភាពរហ័ស',
        label: 'កំណត់ព័ត៌មានសាលារៀន និងក្បាលរបាយការណ៍ផ្លូវការ',
        sublabel: 'ឈ្មោះសាលា នាយក ប្រធាន គគស ឆ្នាំសិក្សា',
        icon: Building2,
        onSelect: () => {
          onOpenSchoolProfile();
          onClose();
        },
      });
    }

    return list;
  }, [
    navItems,
    books,
    isManager,
    onNavigateView,
    onNavigateBook,
    onRefreshData,
    onSwitchSheet,
    onOpenSchoolProfile,
    onClose,
  ]);

  const filteredItems = useMemo<CommandItem[]>(() => {
    const q = query.trim().toLowerCase();
    if (!q) {
      return allItems.slice(0, 12);
    }

    const matchedCommands = allItems.filter(
      (item) =>
        item.label.toLowerCase().includes(q) ||
        (item.sublabel || '').toLowerCase().includes(q) ||
        item.group.toLowerCase().includes(q)
    );

    const matchedStudents: CommandItem[] = students
      .filter(
        (s) =>
          s.fullName.toLowerCase().includes(q) ||
          s.studentId.toLowerCase().includes(q) ||
          s.gradeClass.toLowerCase().includes(q)
      )
      .slice(0, 6)
      .map((s) => ({
        id: `stu-${s.studentId}-${s.rowNumber}`,
        group: 'បញ្ជីឈ្មោះសិស្ស',
        label: `${s.fullName} (${s.studentId})`,
        sublabel: `ថ្នាក់ ${s.gradeClass || '—'} · ${s.gender} · ${s.status}`,
        icon: Users,
        onSelect: () => {
          onNavigateView('students');
          onClose();
        },
      }));

    return [...matchedCommands, ...matchedStudents].slice(0, 16);
  }, [query, allItems, students, onNavigateView, onClose]);

  useEffect(() => {
    setActiveIndex(0);
  }, [query]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      } else if (e.key === 'ArrowDown') {
        e.preventDefault();
        setActiveIndex((prev) =>
          filteredItems.length > 0 ? (prev + 1) % filteredItems.length : 0
        );
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        setActiveIndex((prev) =>
          filteredItems.length > 0
            ? (prev - 1 + filteredItems.length) % filteredItems.length
            : 0
        );
      } else if (e.key === 'Enter' && filteredItems[activeIndex]) {
        e.preventDefault();
        filteredItems[activeIndex].onSelect();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isOpen, filteredItems, activeIndex, onClose]);

  if (!isOpen) return null;

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-start justify-center pt-[12vh] px-4 bg-slate-950/50 backdrop-blur-xs"
      onClick={onClose}
      role="dialog"
      aria-modal="true"
      aria-label="ស្វែងរករហ័សក្នុងប្រព័ន្ធ"
    >
      <div
        className="animate-ui-modal w-full max-w-xl bg-white rounded-2xl border border-slate-200/90 shadow-2xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Search Input Row */}
        <div className="flex items-center gap-3 px-4 py-3.5 border-b border-slate-100">
          <Search className="w-4 h-4 text-slate-400 shrink-0" />
          <input
            ref={inputRef}
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder="ស្វែងរកសៀវភៅទាំង ១២, ឈ្មោះសិស្ស, មុខងារ ឬសកម្មភាពរហ័ស..."
            className="flex-1 text-sm text-slate-900 placeholder:text-slate-400 bg-transparent focus:outline-none"
          />
          {query && (
            <button
              type="button"
              onClick={() => setQuery('')}
              aria-label="សម្អាតពាក្យស្វែងរក"
              className="p-1 text-slate-400 hover:text-slate-700 rounded-md cursor-pointer"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          )}
          <button
            type="button"
            onClick={onClose}
            className="px-2 py-1 text-[11px] font-mono text-slate-500 bg-slate-100 hover:bg-slate-200 rounded-md cursor-pointer"
          >
            ESC
          </button>
        </div>

        {/* Results List */}
        <div className="max-h-[55vh] overflow-y-auto p-2">
          {filteredItems.length === 0 ? (
            <div className="py-12 text-center">
              <p className="text-sm font-medium text-slate-700">
                រកមិនឃើញលទ្ធផលសម្រាប់ «{query}»
              </p>
              <p className="text-xs text-slate-400 mt-1">
                សាកល្បងស្វែងរកតាមកូដសៀវភៅ (ន-០១, គ-០៣) ឬឈ្មោះសិស្ស
              </p>
            </div>
          ) : (
            <div className="space-y-0.5">
              {filteredItems.map((item, idx) => {
                const Icon = item.icon;
                const isSelected = idx === activeIndex;
                const prevGroup = idx > 0 ? filteredItems[idx - 1].group : null;
                const showGroupHeader = item.group !== prevGroup;

                return (
                  <React.Fragment key={item.id}>
                    {showGroupHeader && (
                      <p className="px-3 pt-2.5 pb-1 text-[11px] font-semibold text-slate-400">
                        {item.group}
                      </p>
                    )}
                    <button
                      type="button"
                      onMouseEnter={() => setActiveIndex(idx)}
                      onClick={item.onSelect}
                      className={`w-full flex items-center justify-between gap-3 px-3 py-2.5 rounded-xl text-left transition-colors cursor-pointer ${
                        isSelected
                          ? 'bg-blue-50/90 text-blue-950'
                          : 'text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        <div
                          className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 ${
                            isSelected
                              ? 'bg-blue-700 text-white'
                              : 'bg-slate-100 text-slate-500'
                          }`}
                        >
                          <Icon className="w-4 h-4" />
                        </div>
                        <div className="min-w-0">
                          <p className="text-sm font-medium truncate">{item.label}</p>
                          {item.sublabel && (
                            <p className="text-xs text-slate-500 truncate">{item.sublabel}</p>
                          )}
                        </div>
                      </div>
                      {isSelected ? (
                        <CornerDownLeft className="w-3.5 h-3.5 text-blue-700 shrink-0" />
                      ) : (
                        <ArrowRight className="w-3.5 h-3.5 text-slate-300 shrink-0" />
                      )}
                    </button>
                  </React.Fragment>
                );
              })}
            </div>
          )}
        </div>

        {/* Footer Hints */}
        <div className="px-4 py-2.5 border-t border-slate-100 bg-slate-50/80 flex items-center justify-between text-[11px] text-slate-500">
          <div className="flex items-center gap-3">
            <span>↑↓ រំកិល</span>
            <span>Enter ជ្រើសរើស</span>
            <span>Esc បិទ</span>
          </div>
          <span className="font-mono text-slate-400">
            {filteredItems.length} លទ្ធផល
          </span>
        </div>
      </div>
    </div>
  );
};
