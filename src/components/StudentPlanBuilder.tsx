import React, { useMemo, useState } from 'react';
import {
  FileSpreadsheet,
  Loader2,
  Printer,
  RefreshCw,
  Search,
} from 'lucide-react';
import {
  GovernanceBookConfig,
  SchoolProfile,
  SpreadsheetSummary,
} from '../types/governance';
import { StudentPlanDraft } from '../services/studentPlanGenerator';
import {
  StudentPlanTemplateType,
  buildBlankStudentPlanFormState,
  buildStudentPlanFormState,
  detectStudentPlanTemplateType,
  exportOfficialStudentPlanExcel,
  exportOfficialStudentPlanPdf,
} from '../services/studentPlanTemplate';
import { OfficialStudentPlanSheet } from './OfficialStudentPlanSheet';

interface StudentPlanBuilderProps {
  drafts: StudentPlanDraft[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  p2Book: GovernanceBookConfig | null;
  hasP2Tab: boolean;
  isAutoSyncing: boolean;
  lastSyncedAt: string | null;
  source1Summary: {
    connected: boolean;
    title: string;
    tab: string;
    count: number;
    error: string | null;
  };
  source2Summary: {
    connected: boolean;
    sheetInput: string;
    title: string;
    tab: string;
    count: number;
    matchedCount: number;
    subjects?: Array<{ subject: string; maxScore: number }>;
    error: string | null;
  };
  source3Summary?: {
    connected: boolean;
    title: string;
    tab: string;
    count: number;
    columnsCount: number;
    matchedAll3: number;
    matchedS1S3: number;
    error: string | null;
  };
  source2ExactColumns?: Array<{ index: number; colLetter: string; label: string }>;
  source2ExactRows?: Array<{ sheetRowNum: number; cells: string[] }>;
  source1Tabs?: string[];
  selectedHomeroomTab?: string;
  homeroomMatchedClassCount?: number;
  isLoadingHomeroom?: boolean;
  onSelectHomeroomTab?: (tabTitle: string) => void;
  currentSpreadsheet: SpreadsheetSummary;
  onAutoSyncBoth: (overrideScoreSheetInput?: string) => Promise<void>;
  onScoreSheetInputChange: (val: string) => void;
  onOpenSourceTab: (tab: 'students-source' | 'scores-source' | 'book-source' | 'tri-join') => void;
  onSavePlansToP2: (book: GovernanceBookConfig, rows: Array<Record<string, string>>) => void;
  onInitializeMissingTabs: () => void;
}

export const StudentPlanBuilder: React.FC<StudentPlanBuilderProps> = ({
  drafts,
  schoolTitle,
  schoolProfile,
  isAutoSyncing,
  source1Tabs = [],
  selectedHomeroomTab = '',
  homeroomMatchedClassCount = 0,
  isLoadingHomeroom = false,
  onSelectHomeroomTab,
  onAutoSyncBoth,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const [gradeGroupFilter, setGradeGroupFilter] = useState<'all' | StudentPlanTemplateType>('all');
  const [classFilter, setClassFilter] = useState('all');
  const [blankTemplateType, setBlankTemplateType] = useState<StudentPlanTemplateType>('grade8_12');
  const [selectedStudentKey, setSelectedStudentKey] = useState<string>('');

  const gradeGroupCounts = useMemo(() => {
    let grade7 = 0;
    let grade8_12 = 0;
    drafts.forEach((d) => {
      if (detectStudentPlanTemplateType(d.gradeClass) === 'grade7') {
        grade7 += 1;
      } else {
        grade8_12 += 1;
      }
    });
    return { all: drafts.length, grade7, grade8_12 };
  }, [drafts]);

  const draftsInGradeGroup = useMemo(() => {
    if (gradeGroupFilter === 'all') return drafts;
    return drafts.filter(
      (d) => detectStudentPlanTemplateType(d.gradeClass) === gradeGroupFilter
    );
  }, [drafts, gradeGroupFilter]);

  const classOptions = useMemo(() => {
    const set = new Set<string>();
    draftsInGradeGroup.forEach((d) => {
      if (d.gradeClass) set.add(d.gradeClass);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'km'));
  }, [draftsInGradeGroup]);

  const filteredDrafts = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return draftsInGradeGroup.filter((d) => {
      if (classFilter !== 'all' && d.gradeClass !== classFilter) return false;
      if (q) {
        const hay = `${d.studentId4} ${d.studentId} ${d.studentName} ${d.gradeClass}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [draftsInGradeGroup, classFilter, searchQuery]);

  const activeStudent = useMemo(() => {
    if (selectedStudentKey === '__blank__') return null;
    if (selectedStudentKey) {
      const hit = filteredDrafts.find((d) => d.key === selectedStudentKey);
      if (hit) return hit;
    }
    return filteredDrafts[0] || null;
  }, [selectedStudentKey, filteredDrafts]);

  const activeIndex = useMemo(() => {
    if (!activeStudent) return -1;
    return filteredDrafts.findIndex((d) => d.key === activeStudent.key);
  }, [activeStudent, filteredDrafts]);

  const handleGradeGroupChange = (nextGroup: 'all' | StudentPlanTemplateType) => {
    setGradeGroupFilter(nextGroup);
    setClassFilter('all');
    if (nextGroup === 'grade7' || nextGroup === 'grade8_12') {
      setBlankTemplateType(nextGroup);
    }
    if (selectedStudentKey !== '__blank__') {
      setSelectedStudentKey('');
    }
  };

  const buildBatchOfficialForms = () => {
    if (filteredDrafts.length === 0) {
      const fallbackType: StudentPlanTemplateType =
        gradeGroupFilter === 'all' ? blankTemplateType : gradeGroupFilter;
      return [
        buildBlankStudentPlanFormState({
          templateType: fallbackType,
          schoolTitle,
          schoolProfile,
        }),
      ];
    }
    // Every student strictly uses their own grade's official template (Grade 7 -> Grade 7, Grades 8–12 -> Grades 8–12)
    return filteredDrafts.map((plan) =>
      buildStudentPlanFormState({
        plan,
        schoolTitle,
        schoolProfile,
      })
    );
  };

  return (
    <div className="space-y-4">
      {/* Compact Grade-Group & Student Selection Bar */}
      <div className="surface-card rounded-2xl p-4 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5">
          {/* Strict Grade-Group Segmented Filter */}
          <div className="inline-flex items-center p-1 bg-slate-100 rounded-xl">
            <button
              type="button"
              onClick={() => handleGradeGroupChange('all')}
              className={`px-2.5 py-1.5 text-xs rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                gradeGroupFilter === 'all'
                  ? 'bg-white text-slate-900 shadow-xs font-bold'
                  : 'text-slate-600 hover:text-slate-900 font-medium'
              }`}
            >
              ទាំងអស់ ({gradeGroupCounts.all})
            </button>
            <button
              type="button"
              onClick={() => handleGradeGroupChange('grade7')}
              className={`px-2.5 py-1.5 text-xs rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                gradeGroupFilter === 'grade7'
                  ? 'bg-white text-blue-900 shadow-xs font-bold'
                  : 'text-slate-600 hover:text-slate-900 font-medium'
              }`}
            >
              ថ្នាក់ទី ៧ ({gradeGroupCounts.grade7})
            </button>
            <button
              type="button"
              onClick={() => handleGradeGroupChange('grade8_12')}
              className={`px-2.5 py-1.5 text-xs rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                gradeGroupFilter === 'grade8_12'
                  ? 'bg-white text-blue-900 shadow-xs font-bold'
                  : 'text-slate-600 hover:text-slate-900 font-medium'
              }`}
            >
              ថ្នាក់ទី ៨–១២ ({gradeGroupCounts.grade8_12})
            </button>
          </div>

          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="ស្វែងរកអត្តលេខ ឬឈ្មោះ..."
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-xl bg-white w-44 focus:outline-none focus:ring-2 focus:ring-blue-700/20 focus:border-blue-700"
            />
          </div>

          <select
            value={classFilter}
            onChange={(e) => setClassFilter(e.target.value)}
            aria-label="ជ្រើសថ្នាក់រៀន"
            className="px-3 py-1.5 text-xs border border-slate-300 rounded-xl bg-white focus:outline-none focus:ring-2 focus:ring-blue-700/20"
          >
            <option value="all">
              {gradeGroupFilter === 'grade7'
                ? `គ្រប់ថ្នាក់ទី ៧ (${draftsInGradeGroup.length})`
                : gradeGroupFilter === 'grade8_12'
                ? `គ្រប់ថ្នាក់ទី ៨–១២ (${draftsInGradeGroup.length})`
                : `គ្រប់ថ្នាក់ (${draftsInGradeGroup.length})`}
            </option>
            {classOptions.map((cls) => (
              <option key={cls} value={cls}>
                ថ្នាក់ {cls}
              </option>
            ))}
          </select>

          <select
            value={activeStudent ? activeStudent.key : '__blank__'}
            onChange={(e) => setSelectedStudentKey(e.target.value)}
            aria-label="ជ្រើសសិស្ស"
            className="px-3 py-1.5 text-xs border border-slate-300 rounded-xl bg-white max-w-[290px] focus:outline-none focus:ring-2 focus:ring-blue-700/20"
          >
            <option value="__blank__">— គំរូទម្រង់ទទេ —</option>
            {filteredDrafts.map((d) => {
              const detected = detectStudentPlanTemplateType(d.gradeClass);
              const displayId =
                d.studentId && !d.studentId.startsWith('S1-') ? d.studentId : d.studentId4;
              return (
                <option key={d.key} value={d.key}>
                  {displayId ? `[${displayId}] ` : ''}
                  {d.studentName} · ថ្នាក់ {d.gradeClass} (
                  {detected === 'grade7' ? 'ទម្រង់ទី ៧' : 'ទម្រង់ទី ៨–១២'})
                </option>
              );
            })}
          </select>

          {source1Tabs.length > 1 && onSelectHomeroomTab && (
            <select
              value={selectedHomeroomTab}
              onChange={(e) => onSelectHomeroomTab(e.target.value)}
              disabled={isLoadingHomeroom}
              aria-label="សន្លឹកគ្រូបន្ទុកថ្នាក់ (ប្រភពទី ១)"
              title="ជ្រើសសន្លឹកគ្រូបន្ទុកថ្នាក់ក្នុងប្រភពទី ១"
              className="px-3 py-1.5 text-xs border border-slate-300 rounded-xl bg-white max-w-[230px] focus:outline-none focus:ring-2 focus:ring-blue-700/20 disabled:opacity-50"
            >
              <option value="">
                {isLoadingHomeroom
                  ? 'កំពុងអានសន្លឹកគ្រូបន្ទុកថ្នាក់...'
                  : '— សន្លឹកគ្រូបន្ទុកថ្នាក់ (ប្រភពទី ១) —'}
              </option>
              {source1Tabs.map((tabName) => (
                <option key={tabName} value={tabName}>
                  គ្រូបន្ទុក៖ {tabName}
                  {tabName === selectedHomeroomTab && homeroomMatchedClassCount > 0
                    ? ` (${homeroomMatchedClassCount} ថ្នាក់)`
                    : ''}
                </option>
              ))}
            </select>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            disabled={isAutoSyncing}
            onClick={() => void onAutoSyncBoth()}
            className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer disabled:opacity-50"
          >
            {isAutoSyncing ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <RefreshCw className="w-3.5 h-3.5" />
            )}
            <span>{isAutoSyncing ? 'កំពុងទាញទិន្នន័យ...' : 'ទាញទិន្នន័យឡើងវិញ'}</span>
          </button>

          {filteredDrafts.length > 1 && (
            <>
              <button
                type="button"
                onClick={() => exportOfficialStudentPlanExcel(buildBatchOfficialForms())}
                className="px-3 py-1.5 text-xs font-semibold text-emerald-900 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                <span>Excel ទាំងអស់ ({filteredDrafts.length})</span>
              </button>
              <button
                type="button"
                onClick={() => exportOfficialStudentPlanPdf(buildBatchOfficialForms())}
                className="px-3 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
              >
                <Printer className="w-3.5 h-3.5" />
                <span>បោះពុម្ពទាំងអស់ ({filteredDrafts.length})</span>
              </button>
            </>
          )}
        </div>
      </div>

      {/* Only the Official MoEYS Student Plan Template (Grade 7 -> Grade 7 ONLY, Grades 8–12 -> Grades 8–12 ONLY) */}
      <div className="surface-card rounded-2xl p-5">
        {isAutoSyncing && drafts.length === 0 ? (
          <div className="py-16 flex flex-col items-center justify-center text-center gap-3">
            <Loader2 className="w-7 h-7 text-blue-700 animate-spin" />
            <p className="text-sm font-semibold text-slate-800">
              កំពុងទាញទិន្នន័យសិស្ស និងពិន្ទុដោយស្វ័យប្រវត្តិ...
            </p>
          </div>
        ) : (
          <OfficialStudentPlanSheet
            plan={activeStudent}
            blankTemplateType={blankTemplateType}
            schoolTitle={schoolTitle}
            schoolProfile={schoolProfile}
            studentIndex={activeIndex >= 0 ? activeIndex : undefined}
            totalStudents={activeStudent ? filteredDrafts.length : undefined}
            onPrevStudent={
              activeIndex > 0
                ? () => setSelectedStudentKey(filteredDrafts[activeIndex - 1].key)
                : undefined
            }
            onNextStudent={
              activeIndex >= 0 && activeIndex < filteredDrafts.length - 1
                ? () => setSelectedStudentKey(filteredDrafts[activeIndex + 1].key)
                : undefined
            }
            onBlankTemplateTypeChange={(nextType) => setBlankTemplateType(nextType)}
          />
        )}
      </div>
    </div>
  );
};
